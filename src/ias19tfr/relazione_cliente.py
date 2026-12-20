"""Relazione IAS 19 del TFR sul template documentale Eurokleis per il cliente ("Relazione-Cliente.docx").

Relazione riassuntiva: incarico, metodologia (PUCM con Financial Proration), basi tecniche demografiche e
finanziarie, caratteristiche del collettivo, risultati, duration, service cost pro futuro ed erogazioni
attese, sensitivity. Senza valutazione precedente (`movimenti` assente) non sono esposti interest cost,
utili/perdite attuariali e riconciliazione della passivita, e una nota lo spiega.
"""
from __future__ import annotations

from typing import List

import numpy as np

from .relazione import (FASCE_DBO, _testo_movimenti, quote_dbo, ETA_INGRESSO, CLASSI_ANZ, CLASSI_ETA, DatiRelazione, _categorie_usate, _descrivi_serie, _grafico, _it,
                        _nome, _nome_categoria, _ordine, _tasso_equivalente, data_lunga, euro, numero, pct)
from .template_cliente import LARGHEZZA_CM, DocumentoCliente


def _frequenze(r: DatiRelazione, indice: int) -> str:
    comp = r.ip.tavola.componenti
    if comp is None:
        return "-"
    valori = set()
    for sesso in (1, 2):
        for p in _categorie_usate(r):
            v = comp[indice][(sesso, p)][ETA_INGRESSO + 1:66]
            valori.add(pct(float(v[0])) if np.allclose(v, v[0]) else f"da {pct(float(v.min()))} a {pct(float(v.max()))}")
    return "; ".join(sorted(valori))


def _solo_attualizzazione(r: DatiRelazione) -> bool:
    if not r.ip_precedente:
        return False
    f0, f1 = r.ip_precedente.finanziarie, r.ip.finanziarie
    return bool(np.allclose(f0.inflazione, f1.inflazione)
                and all(np.allclose(f0.incremento_reale[p], f1.incremento_reale[p]) for p in f1.incremento_reale))


def scrivi_relazione_cliente(modello: str, uscita: str, r: DatiRelazione, autore: str = "",
                             societa_autore: str = "Eurokleis") -> None:
    dv_data = data_lunga(r.data_valutazione)
    dc_ = r.data_valutazione.strftime("%d/%m/%Y")
    titolo = f"Valutazione IAS 19 del Trattamento di Fine Rapporto al {dv_data}"
    dc = DocumentoCliente(modello, uscita, titolo, r.cliente, keywords=f"TFR, IAS 19, {r.cliente}",
                          oggetto=f"{r.cliente} - valutazione IAS 19 del TFR al {dc_}", autore=autore,
                          societa_autore=societa_autore, data_emissione=r.data_emissione)
    P, H1, H2, T, D = dc.P, dc.H1, dc.H2, dc.tabella, dc.didascalia
    t = r.res[0]
    dbo = t.dbo_metodo(r.metodo)
    fin = r.ip.finanziarie
    una = r.una_societa
    soggetto = "della Società" if una else "del Gruppo"
    societa = [k for k in _ordine(r.res) if k] or [0]
    out: List = []

    # 1. premessa
    out += [
        H1("Premessa"),
        dc.occhiello(f"{r.cliente} – TFR al {dc_}"),
        P(f"Su incarico di {r.cliente} è stata svolta la valutazione attuariale al {dv_data} del Fondo di "
          f"Trattamento di Fine Rapporto (art. 2120 c.c.) {soggetto} secondo il principio contabile internazionale "
          f"IAS 19 «Benefici per i dipendenti», come recepito dal Regolamento (CE) n. 1725/2003 e successive "
          f"modifiche, incluso il Regolamento (UE) n. 475/2012. Il TFR è trattato come piano a benefici definiti "
          f"(§55-150)."),
        P("La responsabilità dei dati anagrafici, retributivi e contabili forniti per la valutazione compete alla "
          "Società; compete a Eurokleis la definizione del modello di calcolo e delle basi tecniche, l'esecuzione "
          "dei calcoli e la certificazione attuariale dei risultati."),
        P("La presente relazione espone sinteticamente la metodologia, le basi tecniche, i risultati e la duration "
          "della passività. Trattandosi di una valutazione priva di un termine di raffronto (valutazione "
          "precedente), non sono determinati l'interest cost e gli utili e le perdite attuariali del periodo.")
        if not r.movimenti else
        P(f"La presente relazione espone la metodologia, le basi tecniche, i risultati, la movimentazione della "
          f"passività rispetto alla valutazione al {data_lunga(r.data_precedente)} con la scomposizione degli utili "
          f"e delle perdite attuariali, l'analisi di sensitività e la duration della passività."),
    ]

    # 2. metodologia
    out += [
        H1("Metodologia attuariale"),
        P("I paragrafi 67-69 dello IAS 19 prevedono la valutazione dell'obbligazione con il metodo della proiezione "
          "unitaria del credito (Projected Unit Credit Method, PUCM): la passività è il valore attuale medio delle "
          "prestazioni future attribuibili al servizio già prestato alla data di valutazione, stimate tenendo conto "
          "delle probabilità di uscita del dipendente, della rivalutazione del fondo e della dinamica retributiva."),
        P("Il metodo è applicato nella versione Financial Proration, che attribuisce la prestazione al servizio "
          "prestato in proporzione finanziaria anziché lineare (anni di anzianità sul totale). In questo modo si tiene "
          "conto in modo analitico delle anticipazioni del TFR ottenute dai dipendenti e dell'eventuale adesione alla "
          "previdenza complementare, che rendono non lineare il rapporto tra benefici e anni di lavoro."),
        P("La passività è ottenuta come somma di due componenti, calcolate dipendente per dipendente:"),
        T([["Componente", "Sigla", "Definizione"],
           ["Current Concern Provision", "CCP", "Fondo TFR contabile alla data di valutazione"],
           ["Differenziale di valutazione", "DW", "Differenza tra il valore attuale del TFR maturato, rivalutato fino "
                                                  "all'epoca di uscita, e il fondo contabile"],
           ["Past Service Liability", "PSL", "CCP + DW: valore attuale medio del TFR già maturato"],
           ["Current Service Liability", "CSL", "Valore attuale delle quote future rivalutate al netto delle quote "
                                                "stesse attualizzate all'epoca di maturazione"],
           ["Defined Benefit Obligation", "DBO", "PSL + CSL: passività da iscrivere in bilancio"]],
          [5.0, 1.6, LARGHEZZA_CM - 6.6], allinea=["l", "c", "l"]),
        D("Tabella", "Componenti della valutazione"),
        P("Per le società con almeno 50 dipendenti le quote maturate dal 1° gennaio 2007 sono versate al Fondo di "
          "Tesoreria INPS o alla previdenza complementare e non concorrono alla passività; la CSL è quindi nulla e "
          "la DBO coincide con la PSL."),
    ]

    # 3. basi tecniche
    righe_cat = [[f"Incremento salariale reale, categoria {_nome_categoria(r, p)}",
                  _descrivi_serie(fin.incremento_reale[p])] for p in _categorie_usate(r)]
    pv = float(t.per_anno["pv_pagamenti"].sum())
    equivalente = _tasso_equivalente(t.per_anno["pagamenti"], pv) if pv else float(fin.attualizzazione[0])
    out += [
        H1("Basi tecniche"),
        P("Le basi tecniche comprendono ipotesi demografiche, che descrivono l'uscita dei dipendenti dal collettivo, "
          "e ipotesi finanziarie, che descrivono la rivalutazione del fondo, la dinamica retributiva e "
          "l'attualizzazione (§75-98)."),
        H2("Ipotesi demografiche"),
        P("La permanenza in servizio è descritta dalla tavola RG48 della Ragioneria Generale dello Stato, distinta "
          "per sesso, integrata con le uscite per dimissioni e altre cause e con le anticipazioni del TFR, che "
          "costituiscono un'uscita di natura finanziaria. Il pensionamento è previsto al termine dell'orizzonte di "
          "servizio indicato per ciascun dipendente."),
        T([["Ipotesi", "Valore"],
           ["Mortalità", "Tavola RG48 della Ragioneria Generale dello Stato, distinta per sesso"],
           ["Frequenza annua di dimissione e altre cause", _frequenze(r, 1)],
           ["Frequenza annua di anticipazione", _frequenze(r, 2)],
           ["Pensionamento", "Al termine dell'orizzonte futuro di servizio comunicato per ciascun dipendente"]],
          [6.0, LARGHEZZA_CM - 6.0], allinea=["l", "l"]),
        D("Tabella", "Ipotesi demografiche"),
        H2("Ipotesi finanziarie"),
        P("Il tasso di rivalutazione del TFR è pari all'1,50% più il 75% dell'inflazione, al netto dell'imposta "
          "sostitutiva del 17% sulle rivalutazioni. I tassi di attualizzazione sono desunti, per ciascuna scadenza, "
          "dalla curva dei rendimenti di titoli obbligazionari di primarie società (rating AA o superiore) "
          "denominati in euro, in coerenza con il §83 dello IAS 19."),
        T([["Ipotesi", "Valore"],
           ["Tasso di inflazione", _descrivi_serie(fin.inflazione)],
           ["Tasso di rivalutazione del TFR", _descrivi_serie(fin.tasso_rivalutazione(), 4)],
           ["Tasso di attualizzazione", f"curva per scadenza: {pct(float(fin.attualizzazione[0]), 4)} il primo anno, "
                                        f"{pct(float(fin.attualizzazione[9]), 4)} il decimo; tasso costante "
                                        f"equivalente {pct(equivalente, 2)}"]] + righe_cat,
          [6.0, LARGHEZZA_CM - 6.0], allinea=["l", "l"]),
        D("Tabella", "Ipotesi finanziarie"),
    ]
    anni = [1, 2, 3, 4, 5, 10, 15, 20, 30, 40, 50]
    riv = fin.tasso_rivalutazione()
    fin0 = r.ip_precedente.finanziarie if (r.movimenti and r.ip_precedente) else None
    if fin0 is None:
        out += [
            P("Si riportano i tassi annui utilizzati per alcune scadenze:"),
            T([["Anno", "Inflazione", "Rivalutazione TFR", "Attualizzazione"]]
              + [[str(a), pct(float(fin.inflazione[a - 1]), 2), pct(float(riv[a - 1]), 4),
                  pct(float(fin.attualizzazione[a - 1]), 4)] for a in anni if a <= len(fin.attualizzazione)],
              [2.5, 3.5, 3.5, 3.5], allinea=["c", "r", "r", "r"]),
            D("Tabella", "Tassi annui di inflazione, rivalutazione e attualizzazione"),
        ]
    else:
        dp = r.data_precedente.strftime("%d/%m/%Y")
        out += [
            P(f"Si riportano i tassi annui utilizzati per alcune scadenze, con il confronto dei tassi di "
              f"attualizzazione della valutazione precedente al {dp}:"),
            T([["Anno", "Inflazione", "Rivalutazione TFR", f"Attualizzazione {dc_}", f"Attualizzazione {dp}"]]
              + [[str(a), pct(float(fin.inflazione[a - 1]), 2), pct(float(riv[a - 1]), 4),
                  pct(float(fin.attualizzazione[a - 1]), 4), pct(float(fin0.attualizzazione[a - 1]), 4)]
                 for a in anni if a <= len(fin.attualizzazione)],
              [2.0, 3.0, 3.6, 4.2, 4.2], allinea=["c", "r", "r", "r", "r"]),
            D("Tabella", "Tassi annui di inflazione, rivalutazione e attualizzazione"),
        ]

    # 4. collettivo
    dip = r.dv.dipendenti
    n = len(dip)
    out += [
        H1("Caratteristiche del collettivo"),
        P(f"La valutazione ha riguardato n. {numero(n, 0)} dipendenti, sulla base dei dati forniti dagli uffici "
          f"{soggetto} (codice, età, sesso, anzianità, orizzonte futuro di servizio, categoria, retribuzione annua, "
          f"fondo TFR contabile e aliquota di adesione alla previdenza complementare)."),
    ]
    righe = [["Società", "N.", "Età media", "Anzianità media", "Retribuzione media", "TFR medio", "TFR totale"]]
    gruppi = {}
    for e in dip:
        gruppi.setdefault(e.azienda, []).append(e)
    chiavi = sorted(gruppi) + ([] if una else [0])
    for k in chiavi:
        g = dip if k == 0 else gruppi[k]
        righe.append([_nome(r, k) if k else "Totale", numero(len(g), 0), numero(np.mean([e.eta for e in g]), 1),
                      numero(np.mean([e.anzianita for e in g]), 1), euro(np.mean([e.salario for e in g])),
                      euro(np.mean([e.tfr for e in g])), euro(sum(e.tfr for e in g))])
    out += [T(righe, [4.6, 1.2, 1.6, 2.0, 2.6, 2.3, 2.7], grassetto=[] if una else [len(righe) - 1]),
            D("Tabella", "Caratteristiche del collettivo")]
    m = np.zeros((len(CLASSI_ETA), len(CLASSI_ANZ)))
    for e in dip:
        i = next(i for i, c in enumerate(CLASSI_ETA) if c[0] <= e.eta <= c[1])
        j = next(j for j, c in enumerate(CLASSI_ANZ) if c[0] <= e.anzianita <= c[1])
        m[i, j] += 1
    righe = [["Età \\ Anzianità"] + [c[2] for c in CLASSI_ANZ] + ["Totale"]]
    for i, c in enumerate(CLASSI_ETA):
        righe.append([c[2]] + [numero(x, 0) if x else "-" for x in m[i]] + [numero(m[i].sum(), 0)])
    righe.append(["Totale"] + [numero(x, 0) for x in m.sum(axis=0)] + [numero(m.sum(), 0)])
    out += [T(righe, [2.9] + [1.75] * len(CLASSI_ANZ) + [1.85], grassetto=[len(righe) - 1], allinea=["l"] + ["c"] * 8),
            D("Tabella", "Distribuzione dei dipendenti per età e anzianità di servizio")]

    # 5. risultati
    out += [H1("Risultati della valutazione"),
            P(f"Applicando il modello alle basi tecniche descritte, la passività IAS 19 (DBO) al {dv_data} risulta "
              f"pari a {euro(dbo)} euro, a fronte di un fondo contabile (CCP) di {euro(t.ccp)} euro "
              f"(rapporto DBO/CCP {pct(dbo / t.ccp) if t.ccp else '-'}).")]
    for k in societa:
        x, d = r.res[k], r.csl[k]
        voci = [("Current Concern Provision", "CCP", x.ccp), ("Differenziale di valutazione", "DW", x.dw),
                ("Past Service Liability", "PSL", x.psl), ("CSL: rivalutazione e anticipazioni", "DC-R/A", d["DC-R/A"]),
                ("CSL: inflazione", "DC-Inf", d["DC-Inf"]), ("CSL: dinamica salariale", "DC-Sal", d["DC-Sal"]),
                ("Current Service Liability", "CSL", x.csl), ("Defined Benefit Obligation", "DBO", x.dbo_metodo(r.metodo))]
        righe = [["Voce", "Sigla", "Importo", "Media per dipendente", "Su CCP"]]
        for nome, sigla, v in voci:
            righe.append([nome, sigla, euro(v), euro(v / x.n) if x.n else "-", pct(v / x.ccp) if x.ccp else "-"])
        if not una:
            out.append(H2(_nome(r, k)))
        out += [T(righe, [6.0, 1.8, 3.3, 3.3, 2.6], grassetto=[3, 7, 8], allinea=["l", "c", "r", "r", "r"]),
                D("Tabella", f"Scheda di valutazione – {_nome(r, k)}")]
    out.append(P("Le componenti DC-R/A, DC-Inf e DC-Sal scompongono la CSL tra effetto della rivalutazione e delle "
                 "anticipazioni, dell'inflazione e della dinamica salariale."))
    if not r.movimenti:
        out.append(P("In assenza di un termine di raffronto (valutazione precedente con la relativa passività di "
                     "apertura e le relative basi tecniche) non sono determinati l'interest cost (Net Interest "
                     "Expense), gli utili e le perdite attuariali del periodo e la riconciliazione della passività "
                     "(§140-141). Tali componenti potranno essere determinate a partire dalla prossima valutazione, "
                     "assumendo la presente come valutazione di apertura."))
    out += [dc.immagine(_grafico(r, societa[0] if una else 0), 15.0),
            D("Figura", "Andamento prospettico del fondo TFR e delle variazioni periodiche")]

    if r.movimenti:
        m = r.movimenti[0]
        dp = data_lunga(r.data_precedente)
        esito = "un utile" if m.utile >= 0 else "una perdita"
        out += [H1("Movimentazione della passività e utili/perdite attuariali"),
                P(f"La tabella seguente riconcilia la passività al {dp} con quella al {dv_data}. Gli utili e le "
                  f"perdite attuariali sono rilevati tra le altre componenti del conto economico complessivo "
                  f"(§120 e §127). Nel periodo si registra {esito} attuariale di {euro(abs(m.utile))} euro.")]
        righe = [["Voce", "Importo"],
                 [f"Passività IAS 19 (DBO) al {dp}", euro(m.dbo_apertura)],
                 ["Service Cost (SC)", euro(m.service_cost)],
                 ["Net Interest Expense (NIE)", euro(m.nie)],
                 ["Variazioni del fondo (VF)", euro(m.variazioni_fondo)],
                 ["Passività attesa (DBO + SC + NIE + VF)", euro(m.dbo_atteso)],
                 [f"Passività IAS 19 (DBO) al {dv_data}", euro(m.dbo_chiusura)],
                 ["Utile/(Perdita) attuariale", euro(m.utile)]]
        out += [T(righe, [11.0, 6.0], grassetto=[1, 6, 7]),
                D("Tabella", "Movimentazione della passività"),
                P("Gli utili e le perdite attuariali sono scomposti tra effetto dell'esperienza, della variazione delle "
                  "ipotesi demografiche e della variazione delle ipotesi finanziarie (valori positivi = utili, cioè "
                  "riduzione della passività):")]
        righe = [["Componente", "Utile/(Perdita)"],
                 ["Da esperienza", euro(m.utile_esperienza)],
                 ["Da variazione delle ipotesi demografiche", euro(m.utile_demografiche)],
                 ["Da variazione delle ipotesi finanziarie (tasso di attualizzazione)"
                  if _solo_attualizzazione(r) else "Da variazione delle ipotesi finanziarie", euro(m.utile_finanziarie)],
                 ["Totale utile/(perdita) attuariale", euro(m.utile)]]
        out += [T(righe, [11.0, 6.0], grassetto=[4]),
                D("Tabella", "Scomposizione degli utili e delle perdite attuariali"),
                P(_testo_movimenti(r))]

    # 6. duration, service cost, ripartizione temporale della DBO
    sc_tot = t.sc_fin if r.metodo == "financial" else t.sc_lin
    pa = t.per_anno
    psl_t = np.asarray(pa["w2"], dtype=float)
    csl_t = np.asarray(pa["c2"], dtype=float) - np.asarray(pa["c1"], dtype=float)
    dbo_t = psl_t + csl_t
    fasce = [("Anno 1", slice(0, 1)), ("Anni 2-3", slice(1, 3)), ("Anni 4-5", slice(3, 5)),
             ("Oltre 5 anni", slice(5, None))]
    out += [H1("Duration, service cost e ripartizione temporale della passività"),
            P(f"La duration della passività è pari a {numero(t.duration, 2)} anni. È calcolata come media degli anni "
              f"di uscita ponderata con la quota di DBO attribuita a ciascun anno (duration di Macaulay), con le "
              f"stesse quote riportate per fasce nella tabella seguente. Il service cost atteso per l'esercizio "
              f"successivo (service cost pro futuro) è "
              + (f"pari a {euro(sc_tot)} euro." if abs(sc_tot) >= 0.005 else "nullo.")),
            P("La tabella seguente ripartisce la passività per epoca di uscita prevista dei dipendenti: per ciascuna "
              "fascia è riportato il valore attuale alla data di valutazione della quota di PSL e di CSL attribuibile "
              "alle uscite attese in quella fascia, così che la somma delle fasce restituisce la DBO; nell'ultima "
              "colonna i valori sono cumulati ai diversi tempi del prospetto (importi in euro).")]
    righe = [["Epoca di uscita", "PSL", "CSL", "DBO", "Quota della DBO", "DBO cumulata"]]
    cum = 0.0
    for nome, sl in fasce:
        d = float(dbo_t[sl].sum())
        cum += d
        righe.append([nome, euro(float(psl_t[sl].sum())), euro(float(csl_t[sl].sum())), euro(d),
                      pct(d / dbo) if dbo else "-", euro(cum)])
    righe.append(["Totale", euro(float(psl_t.sum())), euro(float(csl_t.sum())), euro(float(dbo_t.sum())),
                  pct(float(dbo_t.sum()) / dbo) if dbo else "-", ""])
    out += [T(righe, [3.2, 2.9, 2.3, 2.9, 2.6, 3.1], grassetto=[len(righe) - 1]),
            D("Tabella", "Ripartizione della passività per epoca di uscita"),
            ] + ([P("I valori negativi della CSL nelle fasce più lontane derivano dal fatto che le quote future, "
                    "versate al fondo, sono rivalutate a un tasso inferiore a quello di attualizzazione.")]
                 if float(csl_t.min()) < -0.005 else [])

    # 7. sensitivity
    out += [H1("Analisi di sensitività"),
            P("Come richiesto dal §145 dello IAS 19, si riporta l'effetto sulla passività di variazioni "
              "ragionevolmente possibili delle ipotesi principali, ciascuna considerata separatamente a parità delle "
              "altre: tasso di attualizzazione ±0,50% su tutta la curva, tasso di incremento salariale ±0,50%, "
              "frequenze di dimissione ±5 punti percentuali.")]
    from .scenari import sensitivity_disclosure
    nomi_it = {"Discount rate": "Tasso di attualizzazione", "Salary growth rate": "Tasso di incremento salariale",
               "Withdrawn rate": "Frequenza di dimissione"}
    righe = [["Ipotesi", "Variazione", "DBO con aumento", "Effetto %", "DBO con diminuzione", "Effetto %"]]
    for nome, d, su, giu in sensitivity_disclosure(dip, r.ip, r.metodo, base=dbo):
        righe.append([nomi_it.get(nome, nome),
                      "±" + numero(100 * d, 0) + " p.p." if nome == "Withdrawn rate" else "±" + numero(100 * d, 2) + "%", euro(dbo * (1 + su)), pct(su, 2),
                      euro(dbo * (1 + giu)), pct(giu, 2)])
    out += [T(righe, [4.2, 1.9, 3.1, 1.9, 3.1, 1.9]),
            D("Tabella", f"Sensitività della passività {soggetto} alle ipotesi principali")]
    if r.sens_assoluta and not r.movimenti:
        righe = [["Ipotesi", "DBO", "Variazione", "Variazione %"], ["Valutazione base", euro(dbo), "-", "-"]]
        for nome, v in r.sens_assoluta.items():
            x = v.get(0, 0.0)
            righe.append([_it(nome), euro(x), euro(x - dbo), pct((x - dbo) / dbo) if dbo else "-"])
        out += [T(righe, [6.4, 3.6, 3.6, 3.4], grassetto=[1]),
                D("Tabella", f"Sensitività della passività {soggetto} alle ipotesi principali")]
    g = r.sens.get(0)
    if g is not None:
        etich = ["-10%", "base", "+10%"]
        righe = [["Inflazione \\ Attualizzazione"] + [f"Attualizzazione {e}" for e in etich]]
        for i in range(3):
            righe.append([f"Inflazione {etich[i]}"] + [euro(float(g[i][j])) for j in range(3)])
        out += [P("Si riporta infine la passività ricalcolata con variazioni relative del 10% dei tassi di "
                  "inflazione e di attualizzazione:"),
                T(righe, [5.0, 4.0, 4.0, 4.0], grassetto=[2]),
                D("Tabella", "Sensitività a variazioni relative del 10% di inflazione e attualizzazione")]

    # 8. conclusioni
    out += [H1("Conclusioni"),
            P(f"La valutazione è stata condotta secondo i principi e i criteri dello IAS 19, verificando la "
              f"correttezza delle basi tecniche e la ragionevolezza delle stime. La passività per Trattamento di "
              f"Fine Rapporto {soggetto} al {dv_data} è pari a {euro(dbo)} euro, con una duration di "
              f"{numero(t.duration, 2)} anni"
              + (f"; la movimentazione del periodo evidenzia {'un utile' if r.movimenti[0].utile >= 0 else 'una perdita'} "
                 f"attuariale di {euro(abs(r.movimenti[0].utile))} euro" if r.movimenti else "")
              + f". Il dettaglio dei risultati per dipendente è disponibile nel file dei "
              f"risultati della valutazione.")]
    dc.salva(out)
