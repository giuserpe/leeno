# Copyright (C) Giuseppe Vizziello - supporto@leeno.org. Licenza LGPL 2.1 (vedi LICENSE nella radice del repository).
# -*- coding: utf-8 -*-
"""
Tetto al recupero anticipazione in aggiorna_S2_sal su documento reale (opzionale,
LEENO_TEST_UNO=1). Con oggetti finti il MIN(...) resta solo una formula da ispezionare:
qui si verifica il valore effettivo che aggiorna_S2_sal converte in S2, su una copia
di LeenO_Esempio.ods, con UNO e SheetUtils.uFindString/uFindStringCol reali e
DLG/LeenoUtils finti.

    LEENO_TEST_UNO=1 python3 -m unittest tests.test_s2_tetto_anticipazione_reale -v
"""
import unittest
from pathlib import Path
from types import SimpleNamespace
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

NSAL = 1        # il SAL corrente occupa la colonna F della SITUAZIONE CONTABILE (yS2 + 1)
MDO = 0.0       # manodopera: non influenza il recupero anticipazione


@unittest.skipUnless(uno_harness.uno_disponibile(ESEMPIO),
                     "richiede LEENO_TEST_UNO=1, uno, soffice e LeenO_Esempio.ods")
class TestS2TettoAnticipazioneReale(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.sessione = uno_harness.SessioneUno()
        cls.addClassCleanup(cls.sessione.chiudi)
        cls.sessione.avvia()

        # Le tre funzioni di SheetUtils realmente usate, compilate dal sorgente senza
        # importare il modulo (importarlo trascinerebbe uno e LibreOffice).
        ns_su = {}
        carica(PYTHONPATH_DIR / "SheetUtils.py",
               ("uFindString", "uFindStringCol", "colonnaInLettera"), ns=ns_su)
        cls.sheet_utils = SimpleNamespace(
            uFindString=ns_su["uFindString"],
            uFindStringCol=ns_su["uFindStringCol"],
            colonnaInLettera=ns_su["colonnaInLettera"],
        )

        cls.dlg = MagicMock()
        cls.leeno_utils = MagicMock()
        ns = {
            "SheetUtils": cls.sheet_utils,
            "DLG": cls.dlg,
            "LeenoUtils": cls.leeno_utils,
        }
        carica(PYTHONPATH_DIR / "LeenoContab.py",
               ("aggiorna_S2_sal", "_cerca_riga_S2", "_col_letter",
                "_riferimento_anticipazione_S2"), ns=ns)
        cls.aggiorna = staticmethod(ns["aggiorna_S2_sal"])
        cls.cerca_riga_S2 = staticmethod(ns["_cerca_riga_S2"])

    def _ins_row_riepilogo(self, sal):
        """Riga 0-indexed di inizio del riepilogo SAL, come la calcola firme_contabili_sal."""
        riga = self.sheet_utils.uFindStringCol("Appalto: a misura", 1, sal, start=0, equal=1)
        self.assertIsNotNone(riga, "etichetta 'Appalto: a misura' non trovata nel foglio SAL")
        return riga - 3

    def _colonna_sal_e_riga_marker(self, s2):
        y_s2, x_s2 = self.sheet_utils.uFindString("SITUAZIONE CONTABILE", s2)
        return y_s2 + NSAL, x_s2

    def _prepara(self, incidenza, tetto):
        """Nuova copia temporanea con valori noti in SAL/S2; calcolo automatico attivo."""
        doc = self.sessione.apri_copia(ESEMPIO, "s2_tetto_%.2f_%.2f" % (incidenza, tetto))
        sal = doc.Sheets.getByName("SAL")
        s2 = doc.Sheets.getByName("S2")

        ins_row = self._ins_row_riepilogo(sal)

        # Valori noti nel riepilogo SAL (colonna F, riferimenti Calc base 1):
        # sicurezza in F{ins_row + 1 + 7}, importo ribassato in F{ins_row + 1 + 11}.
        sal.getCellByPosition(5, ins_row + 7).Value = 20000.0
        sal.getCellByPosition(5, ins_row + 11).Value = 100000.0

        # Incidenza anticipazione (anagrafica S2, riga 'Incidenza Anticipazione:').
        riga_inc = self.sheet_utils.uFindStringCol("Incidenza Anticipazione:", 1, s2, start=0, equal=1)
        self.assertIsNotNone(riga_inc, "etichetta 'Incidenza Anticipazione:' non trovata in S2")
        cella_inc = s2.getCellByPosition(2, riga_inc)
        cella_inc.Value = incidenza
        # BUG NOTO: la cella accanto a "Incidenza Anticipazione:" (C86 nel template del computo, C90 nel documento di esempio) ha formato "0" con CalcAsShown attivo: 0,2 viene letto come 0 dalle formule. Il test forza "0,00" per aggirarlo.
        cella_inc.NumberFormat = 2

        # Importo anticipazione annotato: e' il tetto del recupero. 0 significa nessun tetto.
        riga_tetto = self.sheet_utils.uFindStringCol("Anticipazione:", 1, s2, start=0, equal=1)
        self.assertIsNotNone(riga_tetto, "etichetta 'Anticipazione:' non trovata in S2")
        s2.getCellByPosition(2, riga_tetto).Value = tetto

        # Calcolo automatico attivo prima della chiamata: senza, le formule scritte in S2
        # non vengono valutate prima della conversione in valore fatta da aggiorna_S2_sal.
        doc.enableAutomaticCalculation(True)
        doc.calculateAll()

        return doc, sal, s2, ins_row

    def _verifica(self, incidenza, tetto, atteso, residuo_atteso=None):
        doc, _sal, s2, ins_row = self._prepara(incidenza, tetto)
        self.dlg.reset_mock()
        self.leeno_utils.reset_mock()

        self.aggiorna(doc, NSAL, ins_row, MDO)

        self.dlg.errore.assert_not_called()

        col, x_s2 = self._colonna_sal_e_riga_marker(s2)

        # Righe individuate per etichetta, come fa aggiorna_S2_sal in colonna E.
        r_anticipo = self.cerca_riga_S2(s2, "anticipazione", x_s2)
        self.assertIsNotNone(r_anticipo, "etichetta 'anticipazione' non trovata in S2")
        cella_ant = s2.getCellByPosition(col, r_anticipo)
        self.assertEqual(cella_ant.Type.value, "VALUE")
        self.assertAlmostEqual(cella_ant.Value, atteso, places=4)

        if residuo_atteso is not None:
            r_residuo = self.cerca_riga_S2(s2, "ancora da recuperare", x_s2)
            self.assertIsNotNone(r_residuo, "etichetta 'ancora da recuperare' non trovata in S2")
            cella_res = s2.getCellByPosition(col, r_residuo)
            self.assertEqual(cella_res.Type.value, "VALUE")
            self.assertAlmostEqual(cella_res.Value, residuo_atteso, places=4)

    def test_incidenza_020_tetto_15000_atteso_15000(self):
        self._verifica(0.20, 15000.0, 15000.0, residuo_atteso=0.0)

    def test_incidenza_005_tetto_15000_atteso_6000(self):
        self._verifica(0.05, 15000.0, 6000.0, residuo_atteso=9000.0)

    def test_incidenza_020_senza_tetto_atteso_24000(self):
        self._verifica(0.20, 0.0, 24000.0)


if __name__ == "__main__":
    unittest.main()
