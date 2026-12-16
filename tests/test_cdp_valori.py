# -*- coding: utf-8 -*-
"""
Il CdP emesso contiene valori, non formule (LeenoContab._congela_formule_cdp).
Documento reale: gira solo con LEENO_TEST_UNO=1 e LibreOffice; usa una copia di
tests/data/LeenO_Esempio.ods.
"""
import ast
import unittest
from pathlib import Path

try:
    from tests import uno_harness
except ImportError:
    import uno_harness

RADICE = Path(__file__).resolve().parent.parent
ESEMPIO = RADICE / "tests" / "data" / "LeenO_Esempio.ods"
CONTAB = RADICE / "src" / "Ultimus.oxt" / "python" / "pythonpath" / "LeenoContab.py"


def _carica():
    tree = ast.parse(CONTAB.read_text(encoding="utf-8"))
    nodi = [n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == "_congela_formule_cdp"]
    ns = {}
    exec(compile(ast.Module(body=nodi, type_ignores=[]), "LeenoContab.py", "exec"), ns)
    return ns["_congela_formule_cdp"]


@unittest.skipUnless(uno_harness.uno_disponibile(ESEMPIO),
                     "richiede LEENO_TEST_UNO=1, uno, soffice e LeenO_Esempio.ods")
class TestCdpValori(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.sessione = uno_harness.SessioneUno()
        cls.addClassCleanup(cls.sessione.chiudi)
        cls.sessione.avvia()

    def test_nessuna_formula_e_stessi_valori(self):
        doc = self.sessione.apri_copia(ESEMPIO, "cdp_valori")
        foglio = doc.Sheets.getByName("CdP")
        a = foglio.getPrintAreas()[0]
        da, fino, col = a.StartRow, a.EndRow, a.EndColumn
        area = foglio.getCellRangeByPosition(0, da, col, fino)
        doc.calculateAll()
        prima = [[(c.String, c.Value) for c in (foglio.getCellByPosition(x, y) for x in range(col + 1))]
                 for y in range(da, fino + 1)]
        self.assertTrue(area.queryContentCells(16).getRangeAddresses(), "il CdP di prova non ha formule")
        _carica()(doc, foglio, da, fino, col)
        self.assertFalse(area.queryContentCells(16).getRangeAddresses())
        dopo = [[(c.String, c.Value) for c in (foglio.getCellByPosition(x, y) for x in range(col + 1))]
                for y in range(da, fino + 1)]
        self.assertEqual(prima, dopo)


if __name__ == "__main__":
    unittest.main()
