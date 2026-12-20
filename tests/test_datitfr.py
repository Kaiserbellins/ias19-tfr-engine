"""Lettura del foglio DatiTFR (dati gia normalizzati dal foglio storico)."""
import openpyxl

from ias19tfr.io_excel import dati_da_datitfr


def test_dati_da_datitfr(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DatiTFR"
    ws.append(["Numero", "Codice", "Azienda"])
    ws.append([None, "k", "H(k)"])
    ws.append([1, 5156, 1, 1, 36, 2, 9.72, 24, 1, 0, 7, 0.069074])
    ws.append([2, 7940, 1, 1, 25, 2, 3.19, 35, 1, 0, 0, 0.069074])
    ws.append([" ", " "])
    pil = wb.create_sheet("Pilota")
    for _ in range(11):
        pil.append([])
    pil.append([1, "JOLLY Hotels", 2, 1, 2])
    pil.append([2, "Az02", 0, 3, 2])
    f = tmp_path / "foglio.xlsx"
    wb.save(f)
    dv = dati_da_datitfr(str(f))
    assert [e.codice for e in dv.dipendenti] == [5156, 7940]
    e = dv.dipendenti[0]
    assert (e.eta, e.sesso, e.anzianita, e.futuro, e.tfr, e.fip) == (36, 2, 9, 24, 7.0, 0.069074)
    assert list(dv.aziende) == [1] and dv.aziende[1].nome == "JOLLY Hotels"
