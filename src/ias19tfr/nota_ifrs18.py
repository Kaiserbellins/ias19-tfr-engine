"""Nota per il cliente sulla movimentazione del TFR ai fini dell'IFRS 18, dal template documentale.

Il template (es. "Relazione-Cliente.docx") fornisce copertina, metadati, tabella delle revisioni,
sommario, intestazioni e stili; i paragrafi di esempio del corpo ("Titolo 1", "Sed ut
perspiciatis...") vengono sostituiti dal contenuto generato dal prospetto IFRS 18.
"""
from __future__ import annotations

from datetime import date
from typing import List, Mapping, Optional, Sequence

from .ifrs18 import Periodo, colonne
from .relazione import euro, pct
from .template_cliente import LARGHEZZA_CM, DocumentoCliente

RIGHE = [
    ("dbo_apertura", "Passività (DBO) di inizio periodo", True),
    ("service_cost", "Service cost (categoria operativa)", False),
    ("nie", "Net interest expense (categoria di finanziamento)", False),
    ("ce", "Totale a conto economico", True),
    ("perdite_finanziarie", "(Utili)/perdite attuariali: ipotesi finanziarie", False),
    ("perdite_demografiche", "(Utili)/perdite attuariali: ipotesi demografiche", False),
    ("perdite_esperienza", "(Utili)/perdite attuariali: esperienza", False),
    ("oci", "Totale altre componenti del conto economico complessivo", True),
    ("variazioni_fondo", "Benefici pagati, trasferimenti e altre variazioni", False),
    ("dbo_chiusura", "Passività (DBO) di fine periodo", True),
]


def _tabella(dc: DocumentoCliente, righe, larghezze, grassetto=(), allinea=None, dimensione: float = 8):
    return dc.tabella(righe, larghezze, grassetto=grassetto, allinea=allinea, dimensione=dimensione)


def _tabella_movimenti(doc, periodi, k):
    cols = colonne(periodi, k)
    righe = [["Voce"] + [c[0] for c in cols]]
    tot = []
    for chiave, descr, grassetto in RIGHE:
        righe.append([descr] + [euro(c[1][chiave]) for c in cols])
        if grassetto:
            tot.append(len(righe) - 1)
    n = len(cols)
    return _tabella(doc, righe, [LARGHEZZA_CM - 3.2 * n] + [3.2] * n, grassetto=tot)


def scrivi_nota(modello: str, uscita: str, periodi: Sequence[Periodo], nomi: Mapping[int, str], cliente: str,
                autore: str = "", societa_autore: str = "Eurokleis", data_emissione: Optional[date] = None,
                tasso_nie: Optional[float] = None, note: Sequence[str] = ()) -> None:
    from docx.oxml import OxmlElement

    periodi = sorted(periodi, key=lambda p: p.fine)
    anno = periodi[-1].fine.year
    apertura = f"31/12/{anno - 1}"
    titolo = f"TFR IAS 19 – Movimentazione {anno} per la transizione all'IFRS 18"
    dc = DocumentoCliente(modello, uscita, titolo, cliente, keywords=f"TFR, IAS 19, IFRS 18, {cliente}",
                          oggetto=f"{cliente} - movimentazione TFR {anno}", autore=autore,
                          societa_autore=societa_autore, data_emissione=data_emissione)
    doc = dc
    P, H1, H2, occh = dc.P, dc.H1, dc.H2, dc.occhiello

    vuoto = lambda: OxmlElement("w:p")  # noqa: E731
    g = {c[0]: c[1] for c in colonne(periodi, 0)}
    ultimo = list(g.values())[-1]
    etich_ultimo = list(g)[-1]
    date_val = ", ".join(f"{p.fine:%d/%m/%Y}" for p in periodi)
    contenuto: List = [
        H1("Premessa"),
        occh(f"{cliente} – TFR al " + (", ".join(f"{p.fine:%d/%m}" for p in periodi[:-1]) + " e " if len(periodi) > 1 else "")
             + f"{periodi[-1].fine:%d/%m/%Y}"),
        P(f"L'IFRS 18 «Presentazione e informativa nel bilancio» sostituisce lo IAS 1 a partire dagli esercizi che "
          f"iniziano il 1° gennaio 2027. Il principio si applica retroattivamente: il conto economico dell'esercizio "
          f"comparativo {anno} deve essere ripresentato secondo le nuove categorie e, nei bilanci intermedi "
          f"{anno + 1}, i dati dei corrispondenti periodi {anno} devono essere riesposti."),
        P(f"La presente nota riporta, per il Gruppo e per ciascuna società, la movimentazione della passività per "
          f"Trattamento di Fine Rapporto valutata secondo lo IAS 19 alle date del {date_val}, con le componenti "
          f"di costo classificate secondo l'IFRS 18. Ogni periodo parte dalla passività al {apertura}."),
        vuoto(),
        H1("Classificazione delle componenti secondo l'IFRS 18"),
        P("Le componenti della movimentazione del TFR sono presentate come segue:"),
        _tabella(doc, [["Componente", "Prospetto", "Categoria IFRS 18"],
                       ["Service cost", "Conto economico", "Operativa"],
                       ["Net interest expense (interest cost)", "Conto economico", "Di finanziamento"],
                       ["Utili e perdite attuariali", "Altre componenti del conto economico complessivo",
                        "Non riclassificabili a conto economico"],
                       ["Benefici pagati, trasferimenti e altre variazioni", "Stato patrimoniale", "-"]],
                 [5.0, 6.0, 6.0], allinea=["l", "l", "l"]),
        vuoto(),
        P("Il net interest expense è un interesse su una passività che non deriva da operazioni di sola raccolta "
          "di finanziamenti e per questo rientra nella categoria di finanziamento; il service cost, costo del "
          "personale, resta nella categoria operativa. Il trattamento degli utili e delle perdite attuariali non "
          "cambia rispetto allo IAS 19."),
        vuoto(),
        H1("Movimentazione della passività del Gruppo"),
        _tabella_movimenti(doc, periodi, 0),
        vuoto(),
        P(f"Nel periodo chiuso al {etich_ultimo.split(' ')[0]} il conto economico accoglie oneri per "
          f"{euro(ultimo['ce'])} euro, di cui {euro(ultimo['service_cost'])} euro nella categoria operativa e "
          f"{euro(ultimo['nie'])} euro nella categoria di finanziamento. Le altre componenti del conto economico "
          f"complessivo registrano {'un utile' if ultimo['oci'] < 0 else 'una perdita'} attuariale di "
          f"{euro(abs(ultimo['oci']))} euro"
          + (f", dovut{'o' if ultimo['oci'] < 0 else 'a'} principalmente alla variazione delle ipotesi finanziarie"
             if abs(ultimo["perdite_finanziarie"]) > abs(ultimo["perdite_esperienza"]) else
             ", dovut{} principalmente all'esperienza".format('o' if ultimo['oci'] < 0 else 'a'))
          + f". I benefici pagati e le altre variazioni del fondo ammontano a {euro(ultimo['variazioni_fondo'])} euro."),
        vuoto(),
        H1("Movimentazione per società"),
    ]
    chiavi = sorted({k for p in periodi for k in p.movimenti if k})
    for k in chiavi:
        contenuto += [H2(nomi.get(k, f"Società {k}")), _tabella_movimenti(doc, periodi, k), vuoto()]
    testo_nie = (f"al tasso forward del primo anno della valutazione al {apertura} ({pct(tasso_nie, 4)}), "
                 if tasso_nie is not None else
                 f"al tasso forward del primo anno della valutazione al {apertura}, ")
    contenuto += [
        H1("Note metodologiche"),
        P("Le passività sono valutate secondo lo IAS 19 con il metodo della proiezione unitaria del credito "
          "(Projected Unit Credit Method), nella versione Financial Proration che tiene conto delle anticipazioni "
          "e dei versamenti alla previdenza complementare."),
        P(f"Il net interest expense è calcolato sulla passività al {apertura} {testo_nie}per i giorni trascorsi "
          f"su 365. Il service cost e le variazioni del fondo sono quelli comunicati dalle società."),
        P("Gli utili e le perdite attuariali sono scomposti tra effetto della variazione delle ipotesi finanziarie "
          "(tassi di attualizzazione, inflazione, incrementi retributivi), delle ipotesi demografiche ed effetto "
          "dell'esperienza (scostamento tra quanto ipotizzato e quanto effettivamente verificatosi)."),
    ] + [P(n) for n in note]
    dc.salva(contenuto)
