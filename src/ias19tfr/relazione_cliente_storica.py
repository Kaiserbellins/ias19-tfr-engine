"""Relazione sul template documentale per il cliente con la struttura della relazione dell'anno precedente.

La relazione viene prima generata sul modello storico (`relazione.scrivi_relazione`: testi, tabelle,
formule, allegati e informativa IAS 19 aggiornati), poi il corpo viene trasferito sul template documentale
(`template_cliente.DocumentoCliente`): stessi titoli, paragrafi, elenchi, tabelle, formule, figure e firme,
nello stile del template. Le note a piè di pagina diventano richiami numerati con una sezione "Note" finale.
Le tabelle statistiche sul collettivo aggiunte dal generatore vengono omesse se il modello non le prevede.
"""
from __future__ import annotations

import io
import os
import re
import shutil
import subprocess
import tempfile
from typing import Dict, List, Optional, Tuple

from .relazione import DatiRelazione, _e_p, _e_tbl, _ns, _paragrafo, _primo_rpr, _run, _stile, _testo, data_lunga, \
    scrivi_relazione
from .template_cliente import LARGHEZZA_CM, DocumentoCliente

# tabelle aggiunte dal generatore che non fanno parte della struttura storica
DIDASCALIE_ESCLUSE = ("Caratteristiche del collettivo", "Distribuzione dei dipendenti per età",
                      "Retribuzione media e TFR medio")
APICI = str.maketrans("0123456789", "⁰¹²³⁴⁵⁶⁷⁸⁹")
NS_V = "urn:schemas-microsoft-com:vml"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"


def _png(blob: bytes, nome: str) -> bytes:
    """Immagine in PNG: WMF/EMF convertiti con LibreOffice (via PDF, 300 dpi, ritagliati)."""
    est = os.path.splitext(nome)[1].lower()
    if est in (".png", ".jpg", ".jpeg", ".gif", ".bmp"):
        return blob
    from PIL import Image, ImageChops
    with tempfile.TemporaryDirectory() as d:
        src = os.path.join(d, "img" + est)
        with open(src, "wb") as f:
            f.write(blob)
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if not soffice:
            raise RuntimeError("LibreOffice necessario per convertire le formule WMF/EMF")
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", d, src],
                       check=True, capture_output=True, timeout=120)
        subprocess.run(["pdftoppm", "-r", "300", "-png", "-singlefile", os.path.join(d, "img.pdf"),
                        os.path.join(d, "out")], check=True, capture_output=True, timeout=120)
        im = Image.open(os.path.join(d, "out.png")).convert("RGB")
        bg = Image.new("RGB", im.size, (255, 255, 255))
        box = ImageChops.difference(im, bg).getbbox()
        if box:
            im = im.crop((max(box[0] - 4, 0), max(box[1] - 4, 0), min(box[2] + 4, im.width),
                          min(box[3] + 4, im.height)))
        out = io.BytesIO()
        im.save(out, "PNG")
        return out.getvalue()


def _larghezza_cm(el) -> Optional[float]:
    """Larghezza di un'immagine nel modello (drawing: wp:extent; oggetto: v:shape style)."""
    ext = el.find(f".//{{{NS_WP}}}extent")
    if ext is not None:
        return int(ext.get("cx")) / 360000.0
    sh = el.find(f".//{{{NS_V}}}shape")
    if sh is not None:
        m = re.search(r"width:([\d\.]+)pt", sh.get("style") or "")
        if m:
            return float(m.group(1)) * 2.54 / 72.0
    return None


class _Trasferimento:
    def __init__(self, src_doc, dc: DocumentoCliente):
        self.src = src_doc
        self.dc = dc
        self.qn = _ns()
        self.note_testi = self._note()
        self.note: List[str] = []
        self.formati = self._formati_elenchi()
        self.contatori: Dict[Tuple[str, int], int] = {}

    # -------------------------------------------------- note e numerazione degli elenchi
    def _note(self) -> Dict[str, str]:
        qn = self.qn
        for rel in self.src.part.rels.values():
            if rel.reltype.endswith("/footnotes"):
                from lxml import etree
                xml = etree.fromstring(rel.target_part.blob)
                return {fn.get(qn("w:id")): "".join(t.text or "" for t in fn.iter(qn("w:t"))).strip()
                        for fn in xml.findall(qn("w:footnote"))}
        return {}

    def _formati_elenchi(self) -> Dict[Tuple[str, int], str]:
        qn = self.qn
        try:
            num = self.src.part.numbering_part.element
        except Exception:
            return {}
        astratti = {}
        for a in num.findall(qn("w:abstractNum")):
            astratti[a.get(qn("w:abstractNumId"))] = {
                int(l.get(qn("w:ilvl"))): (l.find(qn("w:numFmt")).get(qn("w:val")) if l.find(qn("w:numFmt")) is not None
                                           else "bullet") for l in a.findall(qn("w:lvl"))}
        out = {}
        for n in num.findall(qn("w:num")):
            a = n.find(qn("w:abstractNumId")).get(qn("w:val"))
            for lv, fmt in astratti.get(a, {}).items():
                out[(n.get(qn("w:numId")), lv)] = fmt
        return out

    def _segno_elenco(self, p) -> Optional[str]:
        qn = self.qn
        numpr = p.find(f"{qn('w:pPr')}/{qn('w:numPr')}")
        if numpr is None:
            return None
        nid = numpr.find(qn("w:numId"))
        il = numpr.find(qn("w:ilvl"))
        nid = nid.get(qn("w:val")) if nid is not None else "0"
        il = int(il.get(qn("w:val"))) if il is not None else 0
        if nid == "0":
            return None
        fmt = self.formati.get((nid, il), "bullet")
        if fmt == "bullet":
            return ("–" if il else "•", il)
        k = (nid, il)
        self.contatori[k] = self.contatori.get(k, 0) + 1
        n = self.contatori[k]
        if fmt in ("lowerLetter", "upperLetter"):
            s = chr(ord("a") + n - 1) + ")"
            return (s.upper() if fmt == "upperLetter" else s, il)
        if fmt in ("lowerRoman", "upperRoman"):
            return (["i", "ii", "iii", "iv", "v", "vi"][n - 1] + ")", il)
        return (f"{n}.", il)

    # -------------------------------------------------- paragrafi
    def _run_testo(self, testo: str, grassetto: bool):
        return _run(testo, _primo_rpr(self.dc.proto["corpo"]), True if grassetto else None)

    def _run_immagine(self, el):
        qn = self.qn
        rid = None
        blip = el.find(f".//{{{NS_A}}}blip")
        if blip is not None:
            rid = blip.get(f"{{{NS_R}}}embed")
        else:
            imd = el.find(f".//{{{NS_V}}}imagedata")
            if imd is not None:
                rid = imd.get(f"{{{NS_R}}}id")
        if rid is None or rid not in self.src.part.related_parts:
            return None
        part = self.src.part.related_parts[rid]
        png = _png(part.blob, str(part.partname))
        larg = _larghezza_cm(el) or 3.0
        from docx.shared import Cm
        p = self.dc.doc.add_paragraph()
        p.add_run().add_picture(io.BytesIO(png), width=Cm(min(larg, LARGHEZZA_CM)))
        r = p._p.find(qn("w:r"))
        p._p.getparent().remove(p._p)
        return r

    def paragrafo(self, p, centrato: bool = False):
        """Copia un paragrafo del modello (testo con grassetti, richiami di nota, immagini e formule)."""
        import copy
        from docx.oxml import OxmlElement
        qn = self.qn
        nuovo = copy.deepcopy(self.dc.proto["corpo"])
        for c in list(nuovo):
            if c.tag != qn("w:pPr"):
                nuovo.remove(c)
        segno = self._segno_elenco(p)
        ppr = nuovo.find(qn("w:pPr"))
        if ppr is None:
            ppr = OxmlElement("w:pPr")
            nuovo.insert(0, ppr)
        if segno:
            ind = OxmlElement("w:ind")
            ind.set(qn("w:left"), str(360 + 360 * (segno[1] + 1)))
            ind.set(qn("w:hanging"), "360")
            ppr.append(ind)
            nuovo.append(self._run_testo(segno[0] + "\t", False))
        jc_src = p.find(f"{qn('w:pPr')}/{qn('w:jc')}")
        if centrato or (jc_src is not None and jc_src.get(qn("w:val")) == "center"):
            for j in ppr.findall(qn("w:jc")):
                ppr.remove(j)
            jc = OxmlElement("w:jc")
            jc.set(qn("w:val"), "center")
            ppr.append(jc)
        stile_b = _stile(p) in ("Titolo", "Title")
        ha_contenuto = False
        for r in p.iter(qn("w:r")):
            if r.getparent().tag == qn("w:r"):
                continue
            if r.find(qn("w:drawing")) is not None or r.find(qn("w:object")) is not None or r.find(qn("w:pict")) is not None:
                ri = self._run_immagine(r)
                if ri is not None:
                    nuovo.append(ri)
                    ha_contenuto = True
                continue
            fr = r.find(qn("w:footnoteReference"))
            if fr is not None:
                testo_nota = self.note_testi.get(fr.get(qn("w:id")), "")
                if testo_nota:
                    self.note.append(testo_nota)
                    nuovo.append(self._run_testo(str(len(self.note)).translate(APICI), False))
                continue
            if r.find(qn("w:instrText")) is not None:
                continue
            testo = "".join((c.text or "") if c.tag == qn("w:t") else " " for c in r
                            if c.tag in (qn("w:t"), qn("w:tab")))
            testo = re.sub(r"[ \t]{2,}", " ", testo.replace("\t", " "))
            if not testo:
                continue
            rpr = r.find(qn("w:rPr"))
            b = rpr is not None and rpr.find(qn("w:b")) is not None and \
                rpr.find(qn("w:b")).get(qn("w:val")) not in ("0", "false")
            nuovo.append(self._run_testo(testo, b or stile_b))
            if testo.strip():
                ha_contenuto = True
        return nuovo if ha_contenuto else None

    # -------------------------------------------------- tabelle
    def tabella(self, tbl):
        qn = self.qn
        firme = any(r.find(f".//{qn('w:drawing')}") is not None for r in tbl.iter(qn("w:r")))
        if firme:
            return self._tabella_firme(tbl)
        grid = [int(g.get(qn("w:w")) or 0) for g in tbl.find(qn("w:tblGrid")).findall(qn("w:gridCol"))]
        righe = []
        for tr in tbl.findall(qn("w:tr")):
            riga = []
            for tc in tr.findall(qn("w:tc")):
                span = tc.find(f"{qn('w:tcPr')}/{qn('w:gridSpan')}")
                n = int(span.get(qn("w:val"))) if span is not None else 1
                testo = "\n".join(" ".join(_testo(p).split()) for p in tc.findall(qn("w:p")) if _testo(p).strip())
                riga += [testo] + [""] * (n - 1)
            righe.append(riga)
        ncol = max(len(r) for r in righe)
        righe = [r + [""] * (ncol - len(r)) for r in righe]
        righe = [r for r in righe if any(c.strip() for c in r)]
        if not righe:
            return None
        piene = [j for j in range(ncol) if any(r[j].strip() for r in righe)]
        righe = [[r[j] for j in piene] for r in righe]
        grid = (grid + [0] * ncol)[:ncol]
        pesi = [max(grid[j], 400) for j in piene]
        larg = [LARGHEZZA_CM * w / sum(pesi) for w in pesi]
        numerico = re.compile(r"^-?[\d\.]+(,\d+)?%?$")

        def intestazione(riga):
            return not any(numerico.match(c.strip()) for c in riga if c.strip())
        grassetto = [1] if len(righe) > 2 and len(righe) <= 15 and intestazione(righe[1]) else []
        dim = 8 if len(righe[0]) <= 5 else 7
        allinea = ["l"] + ["r"] * (len(righe[0]) - 1)
        return self.dc.tabella(righe, larg, grassetto=grassetto, allinea=allinea, dimensione=dim)

    def _tabella_firme(self, tbl):
        """Tabella delle firme: nomi, qualifiche e immagini delle firme, senza bordi."""
        from docx.enum.table import WD_TABLE_ALIGNMENT
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Cm
        qn = self.qn
        trs = tbl.findall(qn("w:tr"))
        ncol = max(len(tr.findall(qn("w:tc"))) for tr in trs)
        t = self.dc.doc.add_table(rows=len(trs), cols=ncol)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        for i, tr in enumerate(trs):
            for j, tc in enumerate(tr.findall(qn("w:tc"))[:ncol]):
                cell = t.cell(i, j)
                cell.width = Cm(LARGHEZZA_CM / ncol)
                cp = cell.paragraphs[0]
                cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for r in tc.iter(qn("w:r")):
                    if r.find(qn("w:drawing")) is not None:
                        ri = self._run_immagine(r)
                        if ri is not None:
                            cp._p.append(ri)
                testo = " ".join(_testo(p).strip() for p in tc.findall(qn("w:p")) if _testo(p).strip())
                if testo:
                    cp.add_run(testo)
        el = t._tbl
        el.getparent().remove(el)
        return el


def scrivi_relazione_cliente_storica(modello_cliente: str, modello_storico: str, uscita: str, r: DatiRelazione,
                                     autore: str = "", societa_autore: str = "Eurokleis") -> None:
    import docx
    qn = _ns()
    with tempfile.TemporaryDirectory() as d:
        tmp = os.path.join(d, "storica.docx")
        scrivi_relazione(modello_storico, tmp, r)
        src = docx.Document(tmp)
    dv_data = data_lunga(r.data_valutazione)
    titolo = (f"Relazione di valutazione al {dv_data} del fondo di Trattamento di Fine Rapporto sulla base del "
              f"principio contabile IAS 19")
    dc_ = r.data_valutazione.strftime("%d/%m/%Y")
    dc = DocumentoCliente(modello_cliente, uscita, titolo, r.cliente, keywords=f"TFR, IAS19, {r.cliente}",
                          oggetto=f"{r.cliente} - valutazione IAS 19 del TFR al {dc_}", autore=autore,
                          societa_autore=societa_autore, data_emissione=r.data_emissione)
    tr = _Trasferimento(src, dc)
    body = src.element.body
    elementi = list(body)
    inizio = next(i for i, el in enumerate(elementi) if _e_p(el) and _testo(el).strip().startswith("Al Consiglio"))
    out: List = []
    salta_tabella = False
    i = inizio
    while i < len(elementi):
        el = elementi[i]
        i += 1
        if el.tag == qn("w:sectPr"):
            break
        if _e_tbl(el):
            # didascalia successiva: le tabelle statistiche aggiunte non fanno parte della struttura storica
            j = i
            while j < len(elementi) and _e_p(elementi[j]) and not _testo(elementi[j]).strip():
                j += 1
            cap = _testo(elementi[j]).strip() if j < len(elementi) and _e_p(elementi[j]) else ""
            if any(x in cap for x in DIDASCALIE_ESCLUSE):
                salta_tabella = True
                continue
            t = tr.tabella(el)
            if t is not None:
                out.append(t)
            continue
        if not _e_p(el):
            continue
        testo = _testo(el).strip()
        st = _stile(el)
        m = re.match(r"^(Tabella|Figura)\s+\d+\s*[-–]\s*(.*)$", testo)
        if m:
            if salta_tabella:
                salta_tabella = False
                continue
            out.append(dc.didascalia(m.group(1), m.group(2).strip()))
            continue
        if st in ("Titolo1", "Heading1", "Titolo2", "Heading2"):
            if not testo:
                continue
            il = el.find(".//" + qn("w:ilvl"))
            livello2 = st in ("Titolo2", "Heading2") or (il is not None and il.get(qn("w:val")) == "1")
            if testo.startswith("Scheda di valutazione") or testo == "Analisi di sensitività":
                livello2 = True
            out.append(dc.H2(testo) if livello2 else dc.H1(testo))
            continue
        p = tr.paragrafo(el)
        if p is not None:
            out.append(p)
    if tr.note:
        out.append(dc.H1("Note"))
        for n, t in enumerate(tr.note, start=1):
            out.append(dc.P(f"{n}. {t}"))
    dc.salva(out)
