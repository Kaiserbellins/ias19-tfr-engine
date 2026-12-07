"""Lettura del file unico (fogli Input, Tassi, Tavole) su una cartella sintetica."""
import numpy as np
import openpyxl
import pytest

from ias19tfr.engine import valuta
from ias19tfr.io_excel import file_unico
from ias19tfr.model import ALIQUOTA_TFR


def _crea(path, incr_p3=0.025):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Input"
    ws.append(["progr.", "Periodo", "Cod Dip", "Azienda", "C.Costo", "Eta", "Sesso", "Anzianita",
               "Futuro", "Carriera", "RAL", "TFR", "FIP"])
    ws.append([1, "2026_09", 1, 34, 1, 45.7, 2, 10.2, 20.5, 3, 30000.9, 12000.4, 0])
    ws.append([2, "2026_09", 2, 34, 1, 50.1, 1, 0.3, 0, 3, 25000, 5000, 6.9074])
    tx = wb.create_sheet("Tassi")
    tx.append(["Anno", "Infla", "Rivalutazione", "Attualizzazione", "Incremento"])
    for t in range(1, 51):
        tx.append([t, 0.023, (0.015 + 0.75 * 0.023) * 0.83, 0.035, 0.015, 0.02, incr_p3] + [0] * 7)
    tv = wb.create_sheet("Tavole")
    for x in range(112):
        tv.cell(2 + x, 24, 100000 * np.exp(-0.0001 * x * x) if x < 111 else 0)
        tv.cell(2 + x, 25, 100000 * np.exp(-0.00008 * x * x) if x < 111 else 0)
        for c in range(2, 22):
            tv.cell(116 + x, c, 0.05 if x >= 16 else 0)
            tv.cell(230 + x, c, 0.02 if x >= 16 else 0)
    wb.save(path)


def test_file_unico(tmp_path):
    f = tmp_path / "dati.xlsx"
    _crea(f)
    dv, ip = file_unico(str(f))
    a, b = dv.dipendenti
    assert (a.eta, a.anzianita, a.futuro, a.salario, a.tfr, a.fip) == (45, 10, 20, 30000.0, 12000.0, 0.0)
    assert (b.anzianita, b.futuro, b.fip) == (1, 1, ALIQUOTA_TFR)
    assert dv.aziende[34].dipendenti == 2
    # incrementi salariali della categoria p in colonna E + (p - 1)
    assert ip.finanziarie.incremento_reale[3][0] == pytest.approx(0.025)
    assert ip.finanziarie.incremento_reale[1][0] == pytest.approx(0.015)
    res = valuta(dv.dipendenti, ip)[0]
    assert res.n == 2 and res.ccp == 17000.0 and res.dbo > 0
