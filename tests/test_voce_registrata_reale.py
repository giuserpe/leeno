# -*- coding: utf-8 -*-
"""
Criterio "voce registrata" su documento reale (opzionale, LEENO_TEST_UNO=1).

Le voci dei SAL registrati si riconoscono dai nomi area '_Lib_n' (vedi
LeenoContab.intervalli_registrati). Con oggetti finti non si vede cosa succede
con i libretti veri, le firme in fondo, le celle sovrascritte o un SAL annullato.

    LEENO_TEST_UNO=1 python3 -m unittest tests.test_voce_registrata_reale -v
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
INIZIO_VOCE = ("Comp Start Attributo", "Comp Start Attributo_R")
FINE_VOCE = ("Comp End Attributo", "Comp End Attributo_R")
COL_REG = 22  # colonna W: '#reg'


def _blocchi_voce(foglio):
    """[(riga_inizio, riga_fine)] di tutte le voci di CONTABILITA, dagli stili di colonna A."""
    cursore = foglio.createCursor()
    cursore.gotoEndOfUsedArea(False)
    ultima = cursore.RangeAddress.EndRow
    blocchi, inizio = [], None
    for r in range(ultima + 1):
        stile = foglio.getCellByPosition(0, r).CellStyle
        if stile in INIZIO_VOCE:
            inizio = r
        elif stile in FINE_VOCE and inizio is not None:
            blocchi.append((inizio, r))
            inizio = None
    return blocchi


@unittest.skipUnless(uno_harness.uno_disponibile(ESEMPIO), "serve LEENO_TEST_UNO=1 con LibreOffice e uno")
class TestVoceRegistrataReale(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.sessione = uno_harness.SessioneUno()
        cls.addClassCleanup(cls.sessione.chiudi)
        cls.sessione.avvia()
        cls.leeno_utils = MagicMock()
        ns = {"re": re, "VALUE": 1, "STRING": 4, "FORMULA": 16, "HARDATTR": 32, "LeenoUtils": cls.leeno_utils}
        carica(PYTHONPATH_DIR / "LeenoContab.py",
               ("_ultima_riga_voce", "intervalli_registrati", "sal_della_riga", "is_voce_registrata",
                "_rimuovi_libretto"),
               ("_RE_NOME_LIB", "_STILI_FINE_VOCE"), ns)
        cls.ns = ns
        cls.n = 0

    def _doc(self):
        type(self).n += 1
        doc = self.sessione.apri_copia(ESEMPIO, "voce_reg%d" % self.n)
        return doc, doc.Sheets.getByName("CONTABILITA")

    def _aree(self, doc):
        nr = doc.NamedRanges
        return {n: nr.getByName(n).ReferredCells.RangeAddress
                for n in nr.ElementNames if re.fullmatch(r"_Lib_\d+", n)}

    def test_cinque_sal_con_intervalli_che_escludono_le_firme(self):
        doc, sh = self._doc()
        aree = self._aree(doc)
        intervalli = self.ns["intervalli_registrati"](sh, doc)
        self.assertEqual(sorted(i[0] for i in intervalli), [1, 2, 3, 4, 5])
        for nSal, da, a in intervalli:
            area = aree["_Lib_%d" % nSal]
            self.assertEqual(da, area.StartRow)
            self.assertLess(a, area.EndRow, "SAL %d: firme e chiusura devono restare fuori" % nSal)
            self.assertIn(sh.getCellByPosition(0, a).CellStyle, FINE_VOCE)
            # sotto l'ultima voce non ce ne sono altre fino a fine area
            self.assertFalse(any(sh.getCellByPosition(0, r).CellStyle in FINE_VOCE
                                 for r in range(a + 1, area.EndRow + 1)))

    def test_ogni_riga_di_ogni_voce_con_reg_e_registrata(self):
        """Nessuna regressione rispetto al vecchio criterio (#reg): tutte le righe delle voci."""
        doc, sh = self._doc()
        intervalli = self.ns["intervalli_registrati"](sh, doc)
        is_reg = self.ns["is_voce_registrata"]
        blocchi = _blocchi_voce(sh)
        con_reg = [b for b in blocchi if any(sh.getCellByPosition(COL_REG, r).String == "#reg"
                                              for r in range(b[0], b[1] + 1))]
        self.assertEqual(len(con_reg), len(blocchi), "nel documento di esempio tutte le voci sono registrate")
        self.assertGreater(len(con_reg), 200)
        for da, a in con_reg:
            for r in range(da, a + 1):
                self.assertTrue(is_reg(sh, r, intervalli=intervalli), "riga %d" % r)

    def test_righe_fuori_dai_libretti_e_firme_non_sono_registrate(self):
        doc, sh = self._doc()
        aree = self._aree(doc)
        intervalli = self.ns["intervalli_registrati"](sh, doc)
        is_reg = self.ns["is_voce_registrata"]
        primo = min(a.StartRow for a in aree.values())
        for r in range(0, primo):
            self.assertFalse(is_reg(sh, r, intervalli=intervalli), "prima dei libretti, riga %d" % r)
        ordinate = sorted(aree.values(), key=lambda a: a.StartRow)
        for prec, succ in zip(ordinate, ordinate[1:]):
            for r in range(prec.EndRow + 1, succ.StartRow):
                self.assertFalse(is_reg(sh, r, intervalli=intervalli), "tra due libretti, riga %d" % r)
        for nSal, _da, a in intervalli:
            fine_area = aree["_Lib_%d" % nSal].EndRow
            for r in range(a + 1, fine_area + 1):
                self.assertFalse(is_reg(sh, r, intervalli=intervalli),
                                 "firme/chiusura SAL %d, riga %d: li' si inseriscono le nuove voci" % (nSal, r))
        ultima = max(a.EndRow for a in aree.values())
        self.assertFalse(is_reg(sh, ultima + 1, intervalli=intervalli))

    def test_sovrascrivere_la_colonna_w_non_toglie_la_protezione(self):
        """Con il vecchio criterio, incollando sopra la voce il '#reg' spariva e la voce si sbloccava."""
        doc, sh = self._doc()
        blocchi = _blocchi_voce(sh)
        da, a = blocchi[10]
        sh.getCellRangeByPosition(COL_REG, da, COL_REG, a).clearContents(1 + 4 + 16)
        self.assertFalse(any(sh.getCellByPosition(COL_REG, r).String == "#reg" for r in range(da, a + 1)))
        for r in range(da, a + 1):
            self.assertTrue(self.ns["is_voce_registrata"](sh, r, oDoc=doc), "riga %d" % r)

    def test_la_protezione_segue_le_righe_se_se_ne_inseriscono_sopra(self):
        doc, sh = self._doc()
        da, a = _blocchi_voce(sh)[10]
        sh.Rows.insertByIndex(1, 3)  # tre righe sopra il primo libretto
        self.assertTrue(self.ns["is_voce_registrata"](sh, da + 3, oDoc=doc))
        self.assertTrue(self.ns["is_voce_registrata"](sh, a + 3, oDoc=doc))
        self.assertFalse(self.ns["is_voce_registrata"](sh, 1, oDoc=doc))

    def test_dopo_annulla_sal_5_le_sue_voci_tornano_modificabili(self):
        doc, sh = self._doc()
        a5 = self._aree(doc)["_Lib_5"]
        voci_sal5 = [b for b in _blocchi_voce(sh) if a5.StartRow <= b[0] <= a5.EndRow]
        self.assertGreater(len(voci_sal5), 0)
        self.ns["_rimuovi_libretto"](doc, "5")
        self.assertFalse(doc.NamedRanges.hasByName("_Lib_5"))
        intervalli = self.ns["intervalli_registrati"](sh, doc)
        self.assertEqual(sorted(i[0] for i in intervalli), [1, 2, 3, 4])
        fine_sal4 = max(a for _n, _d, a in intervalli)
        voci_dopo = [b for b in _blocchi_voce(sh) if b[0] > fine_sal4]
        self.assertEqual(len(voci_dopo), len(voci_sal5))
        for da, a in voci_dopo:
            for r in range(da, a + 1):
                self.assertFalse(self.ns["is_voce_registrata"](sh, r, intervalli=intervalli), "riga %d" % r)
        # le voci dei SAL 1-4 restano protette
        self.assertTrue(self.ns["is_voce_registrata"](sh, fine_sal4, intervalli=intervalli))

    def test_foglio_diverso_da_contabilita(self):
        doc, _sh = self._doc()
        computo = doc.Sheets.getByName("COMPUTO")
        self.assertFalse(self.ns["is_voce_registrata"](computo, 10, oDoc=doc))


if __name__ == "__main__":
    unittest.main()
