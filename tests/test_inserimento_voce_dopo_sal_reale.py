# -*- coding: utf-8 -*-
"""
Inserimento di una voce in CONTABILITA subito dopo un SAL registrato, su documento reale
(opzionale, LEENO_TEST_UNO=1).

Caso segnalato: dopo le firme il filler di chiusura dell'area _Lib_n ha stile 'Ultimus_' e non
'uuuuu'; la riga di inserimento coincideva con l'ultima riga dell'area, che si allargava
e la nuova voce risultava registrata (pesca_cod: "Questa voce risulta gia' registrata").

    LEENO_TEST_UNO=1 python3 -m unittest tests.test_inserimento_voce_dopo_sal_reale -v
"""
import re
import unittest
from pathlib import Path
from unittest.mock import MagicMock

try:
    from tests import uno_harness
    from tests.estrai_sorgente import carica
except ImportError:  # esecuzione con la cartella tests nel percorso di ricerca
    import uno_harness
    from estrai_sorgente import carica

ROOT = Path(__file__).resolve().parent.parent
PYTHONPATH_DIR = ROOT / "src/Ultimus.oxt/python/pythonpath"
ESEMPIO = ROOT / "tests/data/LeenO_Esempio.ods"


@unittest.skipUnless(uno_harness.uno_disponibile(ESEMPIO), "serve LEENO_TEST_UNO=1 con LibreOffice e uno")
class TestInserimentoVoceDopoSalReale(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.sessione = uno_harness.SessioneUno()
        cls.addClassCleanup(cls.sessione.chiudi)
        cls.sessione.avvia()
        ns = {"LeenoUtils": MagicMock(), "LeenoGlobals": MagicMock(), "re": re}
        carica(PYTHONPATH_DIR / "LeenoContab.py",
               ("_ultima_riga_voce", "_sal_sbloccati", "intervalli_registrati", "sal_della_riga",
                "is_voce_registrata", "riga_dopo_area_registrata"),
               ("_STILI_FINE_VOCE", "_RE_NOME_LIB"), ns)
        cls.ns = ns
        cls.n = 0

    def _doc(self):
        type(self).n += 1
        doc = self.sessione.apri_copia(ESEMPIO, "inserimento%d" % self.n)
        return doc, doc.Sheets.getByName("CONTABILITA")

    @staticmethod
    def _riga_dopo_firme(sh, lrow):
        """Replica il ramo 'Ultimus_centro_bordi_lati' di insertVoceContabilita."""
        stile = sh.getCellByPosition(0, lrow).CellStyle
        while sh.getCellByPosition(0, lrow).CellStyle == stile:
            lrow += 1
        if sh.getCellByPosition(0, lrow).CellStyle == "uuuuu":
            lrow += 1
        return lrow

    def _inserisci(self, doc, sh, lrow):
        s5 = doc.Sheets.getByName("S5")
        src = s5.getCellRangeByPosition(0, 22, 48, 26).getRangeAddress()
        sh.getRows().insertByIndex(lrow, 5)
        sh.copyRange(sh.getCellByPosition(0, lrow).getCellAddress(), src)

    def _area(self, doc, nome="_Lib_4"):
        a = doc.NamedRanges.getByName(nome).ReferredCells.RangeAddress
        return a.StartRow, a.EndRow

    def test_baseline_senza_correzione_la_voce_risulta_registrata(self):
        """Riproduce il difetto: la riga d'inserimento coincide con la fine dell'area."""
        doc, sh = self._doc()
        da, a = self._area(doc)
        lrow = self._riga_dopo_firme(sh, a - 5)
        self.assertEqual(lrow, a, "il documento di prova non riproduce il difetto")
        self._inserisci(doc, sh, lrow)
        self.assertGreater(self._area(doc)[1], a)
        self.assertTrue(self.ns["is_voce_registrata"](sh, lrow, doc))

    def test_con_correzione_la_voce_resta_fuori_dall_area(self):
        doc, sh = self._doc()
        da, a = self._area(doc)
        lrow = self.ns["riga_dopo_area_registrata"](sh, self._riga_dopo_firme(sh, a - 5), doc)
        self.assertEqual(lrow, a + 1)
        self._inserisci(doc, sh, lrow)
        self.assertEqual(self._area(doc), (da, a))
        self.assertFalse(any(self.ns["is_voce_registrata"](sh, r, doc) for r in range(lrow, lrow + 5)))

    def test_riga_fuori_dalle_aree_non_cambia(self):
        doc, sh = self._doc()
        _, a = self._area(doc, "_Lib_4")
        fn = self.ns["riga_dopo_area_registrata"]
        self.assertEqual(fn(sh, a + 10, doc), a + 10)
        self.assertEqual(fn(sh, 0, doc), 0)


if __name__ == "__main__":
    unittest.main()
