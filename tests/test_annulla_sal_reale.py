# -*- coding: utf-8 -*-
"""
Annullamento di un SAL su documento reale (opzionale, LEENO_TEST_UNO=1).

Caso segnalato: con un foglio attivo diverso da CONTABILITA l'eliminazione del libretto
falliva (TypeError su seleziona_voce) e lasciava righe, firme, filler e il nome area '_Lib_n'
mentre Registro, SAL e CdP erano gia' stati tolti. Con oggetti finti non si vede.

    LEENO_TEST_UNO=1 python3 -m unittest tests.test_annulla_sal_reale -v
"""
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
STILI_FINE = ("Comp End Attributo", "Comp End Attributo_R")


def _testi(foglio):
    cursore = foglio.createCursor()
    cursore.gotoEndOfUsedArea(False)
    dati = foglio.getCellRangeByPosition(2, 0, 2, cursore.RangeAddress.EndRow).getDataArray()
    return [str(r[0]) for r in dati]


@unittest.skipUnless(uno_harness.uno_disponibile(ESEMPIO), "serve LEENO_TEST_UNO=1 con LibreOffice e uno")
class TestAnnullaSalReale(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.sessione = uno_harness.SessioneUno()
        cls.addClassCleanup(cls.sessione.chiudi)
        cls.sessione.avvia()
        ns = {"VALUE": 1, "STRING": 4, "FORMULA": 16, "HARDATTR": 32, "LeenoUtils": MagicMock(),
              "DocUtils": MagicMock()}
        carica(PYTHONPATH_DIR / "LeenoContab.py", ("_ultima_riga_voce", "_rimuovi_libretto", "_rimuovi_nomi_area_orfani"),
               ("_STILI_FINE_VOCE", "_PREFISSO_IMPRONTA"), ns)
        cls.rimuovi_libretto = staticmethod(ns["_rimuovi_libretto"])
        cls.rimuovi_orfani = staticmethod(ns["_rimuovi_nomi_area_orfani"])
        cls.n = 0

    def _doc(self, attivo):
        type(self).n += 1
        doc = self.sessione.apri_copia(ESEMPIO, "annulla%d" % self.n)
        doc.CurrentController.setActiveSheet(doc.Sheets.getByName(attivo))
        return doc

    def _controlla_libretto_5_rimosso(self, doc):
        sh = doc.Sheets.getByName("CONTABILITA")
        prima = _testi(sh)
        area4 = doc.NamedRanges.getByName("_Lib_4").ReferredCells.RangeAddress
        self.rimuovi_libretto(doc, "5")
        dopo = _testi(sh)

        self.assertFalse(doc.NamedRanges.hasByName("_Lib_5"))
        self.assertTrue(doc.NamedRanges.hasByName("_Lib_4"))
        area4_dopo = doc.NamedRanges.getByName("_Lib_4").ReferredCells.RangeAddress
        self.assertEqual((area4.StartRow, area4.EndRow), (area4_dopo.StartRow, area4_dopo.EndRow))
        self.assertEqual(sum(t.startswith("segue Libretto") for t in prima), 5)
        self.assertEqual(sum(t.startswith("segue Libretto") for t in dopo), 4)
        self.assertEqual(sum("Direttore dei Lavori" in t for t in dopo), 4)
        self.assertLess(len(dopo), len(prima))
        # dopo l'ultima voce del libretto 4 non restano righe dell'atto eliminato
        self.assertFalse(any(t.startswith("–––") for t in dopo[area4.EndRow + 1:]))

    def test_con_foglio_attivo_diverso_da_contabilita(self):
        self._controlla_libretto_5_rimosso(self._doc("S2"))

    def test_con_contabilita_attiva(self):
        self._controlla_libretto_5_rimosso(self._doc("CONTABILITA"))

    def test_annotazioni_del_sal_svuotate_sulle_voci(self):
        doc = self._doc("S2")
        sh = doc.Sheets.getByName("CONTABILITA")
        a = doc.NamedRanges.getByName("_Lib_5").ReferredCells.RangeAddress
        self.rimuovi_libretto(doc, "5")
        # le voci del SAL 5 restano ma senza il numero SAL in colonna T
        residui = [r for r in range(a.StartRow - 1, a.StartRow + 700)
                   if sh.getCellByPosition(0, r).CellStyle in STILI_FINE and str(sh.getCellByPosition(19, r).String) == "5"]
        self.assertEqual(residui, [])

    def test_nome_area_inesistente_non_fa_nulla(self):
        doc = self._doc("S2")
        self.assertIsNone(self.rimuovi_libretto(doc, "99"))

    def test_nomi_orfani_di_un_foglio_eliminato(self):
        doc = self._doc("S2")
        doc.Sheets.removeByName("Registro")
        self.rimuovi_orfani(doc, "5")
        self.assertFalse(doc.NamedRanges.hasByName("_Reg_5"))
        # i nomi dei fogli ancora presenti restano: indicano righe da rimuovere
        self.assertTrue(doc.NamedRanges.hasByName("_SAL_5"))


if __name__ == "__main__":
    unittest.main()
