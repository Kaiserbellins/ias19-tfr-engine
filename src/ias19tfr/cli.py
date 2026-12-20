"""Riga di comando.

    ias19tfr esegui valutazione.yaml       valutazione completa da file di configurazione
    ias19tfr valuta --dati ... --ipotesi ... --uscita ...   valutazione rapida senza movimentazione
    ias19tfr ifrs18 q1.yaml q2.yaml q3.yaml --uscita prospetto.xlsx   movimentazioni trimestrali per IFRS 18

Esempio di valutazione.yaml (vedi esempi/valutazione_esempio.yaml):

    data_valutazione: 2026-09-30
    metodo: financial                  # oppure: lineare
    dati: {file: "Schema dati TFR 30.09.2026.xlsx", formato: cliente}
    ipotesi: "Ipotesi 2026_09.xlsx"    # fogli Tax e Tav
    aziende_almeno_50: [1, 2, 3, 5, 10, 17, 22, 23, 28, 29, 30]
    aziende_escluse: [27]
    trasferimenti: {32: 921968.00}
    precedente:
      data: 2025-12-31
      file: "TFR Garofalo_2025_12.xlsx"   # foglio storico: dati e ipotesi di apertura
    sensitivity_assoluta: true
    uscita: "Risultati IAS19 2026_09.xlsx"
    relazione:                         # facoltativo: relazione tecnica Word
      modello: "Relazione GHCSPA IAS19 2026_09.docx"   # relazione precedente usata come modello
      uscita: "Relazione IAS19 2026_09.docx"
      cliente: "Garofalo Healthcare S.p.A."            # default: parole chiave del modello
      categorie: {1: "Dirigenti", 2: "Quadri", 3: "Impiegati"}   # nomi dei codici carriera
      sintetica: false                 # true: relazione riassuntiva (metodologia, basi tecniche, duration)
      template: relazione              # cliente: relazione sul template documentale (Relazione-Cliente.docx)
      autore: "Nome Cognome"           # con template cliente: autore in copertina e nei metadati

Con `dati: {file: ..., formato: unico}` dati e basi tecniche stanno nello stesso file e `ipotesi` non serve.
"""
from __future__ import annotations

import argparse
import sys
from datetime import date, datetime
from pathlib import Path

from .engine import valuta
from .io_excel import dati_da_datitfr, dati_da_foglio_storico, dati_da_schema_cliente, file_unico, ipotesi_da_excel
from .output import scrivi_risultati
from .riconciliazione import movimentazione
from .scenari import griglia_sensitivity, scomposizione_csl, sensitivity_assoluta


def _data(v) -> date:
    if isinstance(v, date):
        return v
    return datetime.strptime(str(v), "%Y-%m-%d").date()


def _lista_int(s: str):
    return {int(x) for x in s.split(",") if x.strip()} if s else None


def _carica_dati(spec: dict, base: Path, cfg: dict):
    f = str(base / spec["file"])
    if spec.get("formato") == "unico":
        return file_unico(f)[0]
    if spec.get("formato") == "datitfr":
        return dati_da_datitfr(f)
    if spec.get("formato", "cliente") == "storico":
        return dati_da_foglio_storico(f)
    return dati_da_schema_cliente(
        f,
        aziende_almeno_50=set(cfg.get("aziende_almeno_50") or []) or None,
        aziende_escluse=set(cfg.get("aziende_escluse") or []) or None,
        carriera_default=int(cfg.get("carriera_default", 3)),
    )


def _movimentazione_cfg(cfg: dict, base: Path, dv, ip, metodo: str):
    """Movimentazione rispetto alla valutazione `precedente` del YAML: (movimenti, ipotesi apertura, trasferimenti)."""
    prec = cfg.get("precedente")
    if not prec:
        return None, None, {}
    fprev = str(base / prec["file"])
    ip_prev = ipotesi_da_excel(fprev)
    if "dbo_apertura" in prec:
        apertura = {int(k): float(v) for k, v in prec["dbo_apertura"].items()}
    else:
        dprev = dati_da_foglio_storico(fprev)
        apertura = {k: r.dbo_metodo(metodo) for k, r in valuta(dprev.dipendenti, ip_prev).items() if k}
    sc = {k: a.accantonamento for k, a in dv.aziende.items()}
    vf = {k: a.utilizzi for k, a in dv.aziende.items()}
    sc.update({int(k): float(v) for k, v in (cfg.get("service_cost") or {}).items()})
    vf.update({int(k): float(v) for k, v in (cfg.get("variazioni_fondo") or {}).items()})
    tr = {int(k): float(v) for k, v in (cfg.get("trasferimenti") or {}).items()}
    mov = movimentazione(dv.dipendenti, ip_prev, ip, apertura, sc, vf,
                         _data(prec["data"]), _data(cfg["data_valutazione"]), metodo, tr)
    return mov, ip_prev, tr


def ifrs18(configs, uscita: str, cliente: str = "", trimestri: bool = False, nota_modello: str = "",
           nota_uscita: str = "", autore: str = "") -> int:
    """Prospetto trimestrale IFRS 18 da piu configurazioni YAML dello stesso esercizio."""
    import yaml
    from .ifrs18 import Periodo, scrivi_prospetto

    periodi, nomi = [], {}
    for c in configs:
        base = Path(c).resolve().parent
        cfg = yaml.safe_load(Path(c).read_text(encoding="utf-8"))
        ip = ipotesi_da_excel(str(base / cfg["ipotesi"]))
        dv = _carica_dati(cfg["dati"], base, cfg)
        mov, ip_prev, _ = _movimentazione_cfg(cfg, base, dv, ip, cfg.get("metodo", "financial"))
        if mov is None:
            raise SystemExit(f"{c}: manca la sezione 'precedente'")
        periodi.append(Periodo(_data(cfg["data_valutazione"]), mov))
        nomi.update({k: a.nome for k, a in dv.aziende.items()})
        cliente = cliente or (cfg.get("relazione") or {}).get("cliente", "")
    scrivi_prospetto(uscita, periodi, nomi, cliente or "Gruppo", trimestri=trimestri)
    print(f"Prospetto IFRS 18 scritto in {uscita}")
    if nota_modello:
        from .nota_ifrs18 import scrivi_nota
        nota_uscita = nota_uscita or str(Path(uscita).with_suffix(".docx"))
        scrivi_nota(nota_modello, nota_uscita, periodi, nomi, cliente or "Gruppo", autore=autore,
                    tasso_nie=float(ip_prev.finanziarie.attualizzazione[0]) if ip_prev else None)
        print(f"Nota per il cliente scritta in {nota_uscita}")
    return 0


def esegui(cfg_path: str) -> int:
    import yaml

    base = Path(cfg_path).resolve().parent
    cfg = yaml.safe_load(Path(cfg_path).read_text(encoding="utf-8"))
    metodo = cfg.get("metodo", "financial")
    if cfg.get("ipotesi"):
        ip = ipotesi_da_excel(str(base / cfg["ipotesi"]))
    elif cfg["dati"].get("formato") == "unico":
        ip = file_unico(str(base / cfg["dati"]["file"]))[1]
    else:
        raise SystemExit("manca 'ipotesi' (obbligatoria salvo dati in formato unico)")
    dv = _carica_dati(cfg["dati"], base, cfg)
    for w in dv.avvisi:
        print("AVVISO:", w, file=sys.stderr)

    res = valuta(dv.dipendenti, ip)
    csl = scomposizione_csl(dv.dipendenti, ip, res)
    sens = griglia_sensitivity(dv.dipendenti, ip, metodo)
    sa = sensitivity_assoluta(dv.dipendenti, ip, metodo) if cfg.get("sensitivity_assoluta") else None

    mov, ip_prev, tr = _movimentazione_cfg(cfg, base, dv, ip, metodo)
    prec = cfg.get("precedente")

    uscita = str(base / cfg["uscita"])
    scrivi_risultati(uscita, dv, res, csl, sens, metodo, ip=ip, movimenti=mov, sens_assoluta=sa,
                     data_valutazione=_data(cfg["data_valutazione"]).strftime("%d/%m/%Y"))
    rel = cfg.get("relazione")
    if rel:
        import docx
        from .relazione import DatiRelazione, scrivi_relazione
        modello = str(base / rel["modello"])
        cliente = rel.get("cliente") or (docx.Document(modello).core_properties.keywords or "").strip()
        dr = DatiRelazione(
            cliente=cliente, data_valutazione=_data(cfg["data_valutazione"]), dv=dv, res=res, csl=csl,
            sens=sens, ip=ip, metodo=metodo, movimenti=mov, sens_assoluta=sa,
            data_precedente=_data(prec["data"]) if prec else None, ip_precedente=ip_prev, trasferimenti=tr,
            categorie={int(k): str(v) for k, v in (rel.get("categorie") or {}).items()},
            data_emissione=_data(rel["data_emissione"]) if rel.get("data_emissione") else None,
            sintetica=bool(rel.get("sintetica")),
            categorie_mostrate=[int(x) for x in rel["categorie_mostrate"]] if rel.get("categorie_mostrate") else None,
            nota_movimenti=str(rel.get("nota_movimenti") or ""))
        if rel.get("template") == "cliente" and rel.get("struttura"):
            from .relazione_cliente_storica import scrivi_relazione_cliente_storica
            scrivi_relazione_cliente_storica(modello, str(base / rel["struttura"]), str(base / rel["uscita"]), dr,
                                             autore=rel.get("autore", ""))
        elif rel.get("template") == "cliente":
            from .relazione_cliente import scrivi_relazione_cliente
            scrivi_relazione_cliente(modello, str(base / rel["uscita"]), dr, autore=rel.get("autore", ""))
        else:
            scrivi_relazione(modello, str(base / rel["uscita"]), dr)
        print(f"Relazione scritta in {base / rel['uscita']}")

    t = res[0]
    print(f"Dipendenti {t.n}  CCP {t.ccp:,.2f}  DBO {t.dbo_metodo(metodo):,.2f}")
    if mov:
        m = mov[0]
        print(f"DBO apertura {m.dbo_apertura:,.2f}  SC {m.service_cost:,.2f}  NIE {m.nie:,.2f}  "
              f"VF {m.variazioni_fondo:,.2f}  Utile/(perdita) {m.utile:,.2f}")
    print(f"Risultati scritti in {uscita}")
    return 0


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="ias19tfr")
    sub = ap.add_subparsers(dest="cmd", required=True)
    e = sub.add_parser("esegui", help="valutazione completa da file di configurazione YAML")
    e.add_argument("config")
    f = sub.add_parser("ifrs18", help="prospetto trimestrale IFRS 18 da piu valutazioni dello stesso esercizio")
    f.add_argument("config", nargs="+")
    f.add_argument("--uscita", required=True)
    f.add_argument("--cliente", default="")
    f.add_argument("--nota-modello", default="", help="template Word della nota per il cliente")
    f.add_argument("--nota-uscita", default="")
    f.add_argument("--autore", default="")
    f.add_argument("--trimestri", action="store_true",
                   help="singoli trimestri per differenza (default: progressivi dall'inizio dell'esercizio)")
    v = sub.add_parser("valuta", help="valutazione rapida e Excel dei risultati")
    v.add_argument("--dati", required=True)
    v.add_argument("--ipotesi", default="", help="cartella con i fogli Tax e Tav (non serve con --formato unico)")
    v.add_argument("--formato", choices=["cliente", "storico", "unico"], default="cliente",
                   help="unico: un solo file con i fogli Input, Tassi e Tavole")
    v.add_argument("--aziende-50", default="", help="codici aziende con almeno 50 dipendenti")
    v.add_argument("--metodo", choices=["financial", "lineare"], default="financial")
    v.add_argument("--uscita", required=True)
    a = ap.parse_args(argv)

    if a.cmd == "esegui":
        return esegui(a.config)
    if a.cmd == "ifrs18":
        return ifrs18(a.config, a.uscita, a.cliente, a.trimestri, a.nota_modello, a.nota_uscita, a.autore)

    if a.formato == "unico":
        dv, ip = file_unico(a.dati)
        if a.ipotesi:
            ip = ipotesi_da_excel(a.ipotesi)
    elif not a.ipotesi:
        ap.error("--ipotesi obbligatorio con i formati cliente e storico")
    else:
        ip = ipotesi_da_excel(a.ipotesi)
    if a.formato == "unico":
        pass
    elif a.formato == "storico":
        dv = dati_da_foglio_storico(a.dati)
    else:
        dv = dati_da_schema_cliente(a.dati, aziende_almeno_50=_lista_int(a.aziende_50))
    for w in dv.avvisi:
        print("AVVISO:", w, file=sys.stderr)
    res = valuta(dv.dipendenti, ip)
    csl = scomposizione_csl(dv.dipendenti, ip, res)
    sens = griglia_sensitivity(dv.dipendenti, ip, a.metodo)
    scrivi_risultati(a.uscita, dv, res, csl, sens, a.metodo, ip=ip)
    t = res[0]
    print(f"Dipendenti {t.n}  CCP {t.ccp:,.2f}  PSL {t.psl:,.2f}  CSL {t.csl:,.2f}  DBO {t.dbo:,.2f}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
