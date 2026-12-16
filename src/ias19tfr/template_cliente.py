"""Template documentale Eurokleis per i documenti destinati al cliente (es. "Relazione-Cliente.docx").

Il template fornisce copertina, metadati, tabella delle revisioni, sommario, intestazioni e stili; i
paragrafi di esempio del corpo ("Titolo 1", "Sed ut perspiciatis...") vengono sostituiti dal contenuto
generato. `DocumentoCliente` compila copertina e metadati, ricava i prototipi dei paragrafi e offre i
costruttori del corpo (titoli, occhiello, testo, tabelle, immagini, didascalie); `salva` inserisce il
contenuto al posto del testo di esempio.
"""
from __future__ import annotations

import copy
import os
import re
from datetime import date
from typing import List, Optional, Sequence

from .relazione import (_e_p, _inserisci_dopo, _ns, _paragrafo, _primo_rpr, _rigenera_indici, _rimuovi, _run,
                        _sostituisci, _stile, _testo)

BLU = "1328C9"
GRIGIO = "F2F2F2"
LARGHEZZA_CM = 17.0


class DocumentoCliente:
    def __init__(self, modello: str, uscita: str, titolo: str, cliente: str, keywords: str, oggetto: str = "",
                 autore: str = "", societa_autore: str = "Eurokleis", data_emissione: Optional[date] = None):
        import docx

        qn = _ns()
        self.uscita = uscita
        self.doc = doc = docx.Document(modello)
        self.body = body = doc.element.body
        emissione = (data_emissione or date.today()).strftime("%d/%m/%Y")
        self._n = {"Tabella": 0, "Figura": 0}

        # --- copertina, intestazioni e metadati
        parti = [body] + [h._element for s in doc.sections for h in
                          (s.header, s.footer, s.first_page_header, s.first_page_footer)]
        for parte in parti:
            for p in parte.iter(qn("w:p")):
                _sostituisci(p, "[TITOLO DOCUMENTO]", titolo)
                if autore:
                    _sostituisci(p, "[digitare Autore/i del documento]", autore)
                _sostituisci(p, "[MAX 5], ", keywords)
                _sostituisci(p, "[MAX 5]", keywords)
                for vecchia in re.findall(r"\d{2}/\d{2}/\d{4} \d{2}:\d{2}:\d{2}", _testo(p)):
                    _sostituisci(p, vecchia, emissione)
        # segnaposto MACROBUTTON della copertina ("[digitare Autore/i del documento]")
        if autore:
            for it in list(body.iter(qn("w:instrText"))):
                if "MACROBUTTON" in (it.text or "") and "Autore" in (it.text or ""):
                    par = it.getparent().getparent()
                    rpr = _primo_rpr(par)
                    for r in par.findall(qn("w:r")):
                        par.remove(r)
                    par.append(_run(autore, rpr))
        cp = doc.core_properties
        cp.title = titolo
        cp.subject = oggetto
        cp.keywords = keywords
        if autore:
            cp.author = autore
        nome_file = os.path.basename(uscita)
        for r in body.iter(qn("w:instrText")):
            if "FILENAME" in (r.text or ""):
                run = r.getparent()
                el = run.getnext()
                while el is not None:
                    fc = el.find(qn("w:fldChar"))
                    if fc is not None and fc.get(qn("w:fldCharType")) == "end":
                        break
                    for t in el.findall(qn("w:t")):
                        t.text = os.path.splitext(nome_file)[0] if "-AU" in _testo(run.getparent()) else nome_file
                    el = el.getnext()

        # elenchi dei metadati (Autori, Gruppo di lavoro, Revisione)
        paragrafi = [el for el in body if _e_p(el)]

        def elenco_dopo(etichetta):
            i = next((n for n, p in enumerate(paragrafi) if _testo(p).strip() == etichetta), None)
            out = []
            if i is None:
                return out
            for p in paragrafi[i + 1:]:
                if not _testo(p).strip():
                    break
                out.append(p)
            return out

        if autore:
            aut = elenco_dopo("Autori")
            if aut:
                _inserisci_dopo(aut[-1], [_paragrafo(aut[0], [(autore, None)])])
                for p in aut:
                    _rimuovi(p)
            gru = elenco_dopo("Gruppo di lavoro")
            if gru:
                _inserisci_dopo(gru[-1], [_paragrafo(gru[0], [(f"{autore} / {societa_autore}", None)]),
                                          _paragrafo(gru[0], [(f"{cliente} / Cliente", None)])])
                for p in gru:
                    _rimuovi(p)
        for p in elenco_dopo("Revisione / Approvazione"):
            etich = _testo(p).split(":")[0]
            p.addprevious(_paragrafo(p, [(f"{etich}:\t[da compilare]", None)]))
            _rimuovi(p)
        rev = next((t for t in body.iter(qn("w:tbl")) if _testo(t).startswith("Ver.")), None)
        if rev is not None:
            trs = rev.findall(qn("w:tr"))
            if len(trs) > 1:
                celle = trs[1].findall(qn("w:tc"))
                valori = ["1.0", emissione, "Prima emissione del documento", autore or ""]
                for tc, v in zip(celle, valori):
                    ts = list(tc.iter(qn("w:t")))
                    if ts:
                        ts[0].text = v
                        for t in ts[1:]:
                            t.text = ""

        # --- corpo: prototipi dal testo di esempio, che viene poi rimosso
        paragrafi = [el for el in body if _e_p(el)]
        h1 = next(p for p in paragrafi if _stile(p) in ("Titolo1", "Heading1"))
        h2 = next((p for p in paragrafi if _stile(p) in ("Titolo2", "Heading2")), h1)
        occhiello = next((p for p in paragrafi if _stile(p) in ("Sottotitolo", "Subtitle")), None)
        i_h1 = paragrafi.index(h1)
        corpo = next(p for p in paragrafi[i_h1 + 1:] if _stile(p) == "" and len(_testo(p)) > 50)
        self.proto = {k: copy.deepcopy(v) for k, v in (("h1", h1), ("h2", h2), ("corpo", corpo),
                                                        ("occhiello", occhiello)) if v is not None}
        for k in ("h1", "h2"):
            for b in list(self.proto[k].iter(qn("w:bookmarkStart"))) + list(self.proto[k].iter(qn("w:bookmarkEnd"))):
                b.getparent().remove(b)
        self.sect = body.find(qn("w:sectPr"))
        el = h1
        while el is not None and el is not self.sect:
            nxt = el.getnext()
            _rimuovi(el)
            el = nxt

    # ------------------------------------------------------------ costruttori del corpo
    def P(self, testo: str):
        return _paragrafo(self.proto["corpo"], [(testo, None)])

    def H1(self, testo: str):
        return _paragrafo(self.proto["h1"], [(testo, None)])

    def H2(self, testo: str):
        return _paragrafo(self.proto["h2"], [(testo, None)])

    def vuoto(self):
        from docx.oxml import OxmlElement
        return OxmlElement("w:p")

    def occhiello(self, testo: str):
        from docx.oxml import OxmlElement
        qn = _ns()
        if "occhiello" not in self.proto:
            return self.P(testo)
        q = copy.deepcopy(self.proto["occhiello"])
        runs = q.findall(qn("w:r"))
        # primo run = punto colorato del template; il testo prende lo stile dell'ultimo run
        for r in runs[1:-1]:
            q.remove(r)
        ultimo_run = runs[-1]
        for t in ultimo_run.findall(qn("w:t")):
            ultimo_run.remove(t)
        t = OxmlElement("w:t")
        t.text = " " + testo
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        ultimo_run.append(t)
        return q

    def didascalia(self, tipo: str, testo: str):
        """Didascalia centrata e in corsivo, numerata progressivamente per tipo (Tabella, Figura)."""
        from docx.oxml import OxmlElement
        qn = _ns()
        self._n[tipo] += 1
        p = self.P(f"{tipo} {self._n[tipo]} – {testo}")
        ppr = p.find(qn("w:pPr"))
        if ppr is None:
            ppr = OxmlElement("w:pPr")
            p.insert(0, ppr)
        for jc in ppr.findall(qn("w:jc")):
            ppr.remove(jc)
        jc = OxmlElement("w:jc")
        jc.set(qn("w:val"), "center")
        ppr.append(jc)
        for r in p.findall(qn("w:r")):
            rpr = r.find(qn("w:rPr"))
            if rpr is None:
                rpr = OxmlElement("w:rPr")
                r.insert(0, rpr)
            rpr.append(OxmlElement("w:i"))
            sz = OxmlElement("w:sz")
            sz.set(qn("w:val"), "16")
            rpr.append(sz)
        return p

    def tabella(self, righe: Sequence[Sequence[str]], larghezze: Sequence[float], grassetto: Sequence[int] = (),
                allinea: Optional[Sequence[str]] = None, dimensione: float = 8):
        """Tabella nello stile della tabella delle revisioni del template: intestazione blu, testo bianco."""
        from docx.enum.table import WD_TABLE_ALIGNMENT
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml import OxmlElement
        from docx.shared import Cm, Pt, RGBColor
        qn = _ns()
        doc = self.doc
        ncol = len(larghezze)
        t = doc.add_table(rows=len(righe), cols=ncol)
        stili = [s.name for s in doc.styles if s.type == 3]
        if "Table Grid" in stili:
            t.style = doc.styles["Table Grid"]
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        allinea = allinea or (["l"] + ["r"] * (ncol - 1))
        mappa = {"l": WD_ALIGN_PARAGRAPH.LEFT, "r": WD_ALIGN_PARAGRAPH.RIGHT, "c": WD_ALIGN_PARAGRAPH.CENTER}
        for i, riga in enumerate(righe):
            for j in range(ncol):
                cell = t.cell(i, j)
                cell.width = Cm(larghezze[j])
                p = cell.paragraphs[0]
                pf = p.paragraph_format
                pf.space_before = Pt(1)
                pf.space_after = Pt(1)
                p.alignment = mappa["c" if i == 0 and j else allinea[j]]
                run = p.add_run(riga[j] if j < len(riga) else "")
                run.font.size = Pt(dimensione)
                fill = None
                if i == 0:
                    run.bold = True
                    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                    fill = BLU
                elif i in grassetto:
                    run.bold = True
                    fill = GRIGIO
                if fill:
                    tcpr = cell._tc.get_or_add_tcPr()
                    shd = OxmlElement("w:shd")
                    shd.set(qn("w:val"), "clear")
                    shd.set(qn("w:color"), "auto")
                    shd.set(qn("w:fill"), fill)
                    tcpr.append(shd)
        el = t._tbl
        grid = el.find(qn("w:tblGrid"))
        for g in list(grid):
            grid.remove(g)
        for w in larghezze:
            g = OxmlElement("w:gridCol")
            g.set(qn("w:w"), str(int(w * 567)))
            grid.append(g)
        trs = el.findall(qn("w:tr"))
        if len(trs) <= 25:   # tabelle brevi non spezzate tra pagine (keepNext su tutte le righe tranne l'ultima)
            for tr in trs[:-1]:
                for par in tr.iter(qn("w:p")):
                    ppr = par.find(qn("w:pPr"))
                    if ppr is None:
                        ppr = OxmlElement("w:pPr")
                        par.insert(0, ppr)
                    ppr.insert(0, OxmlElement("w:keepNext"))
        for i, tr in enumerate(trs):
            trpr = tr.get_or_add_trPr()
            trpr.append(OxmlElement("w:cantSplit"))
            if i == 0:
                trpr.append(OxmlElement("w:tblHeader"))
        el.getparent().remove(el)
        return el

    def immagine(self, png: bytes, larghezza_cm: float):
        import io
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Cm
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(io.BytesIO(png), width=Cm(larghezza_cm))
        el = p._p
        el.getparent().remove(el)
        return el

    # ------------------------------------------------------------ salvataggio
    def salva(self, contenuto: List) -> None:
        from docx.oxml import OxmlElement
        qn = _ns()
        corpo_stile = _stile(self.proto["corpo"])
        spaziato = []
        for i, el in enumerate(contenuto):
            spaziato.append(el)
            succ = contenuto[i + 1] if i + 1 < len(contenuto) else None
            if (succ is not None and _e_p(el) and _e_p(succ) and _testo(el).strip() and _testo(succ).strip()
                    and _stile(el) == corpo_stile and _stile(succ) == corpo_stile):
                spaziato.append(OxmlElement("w:p"))
        for el in spaziato:
            self.sect.addprevious(el)
        _rigenera_indici(self.body)
        settings = self.doc.settings.element
        if settings.find(qn("w:updateFields")) is None:
            u = OxmlElement("w:updateFields")
            u.set(qn("w:val"), "true")
            dopo = next((c for c in settings if c.tag in {qn("w:hdrShapeDefaults"), qn("w:footnotePr"),
                                                           qn("w:endnotePr"), qn("w:compat"), qn("w:docVars"),
                                                           qn("w:rsids")}), None)
            (dopo.addprevious(u) if dopo is not None else settings.append(u))
        self.doc.save(self.uscita)
