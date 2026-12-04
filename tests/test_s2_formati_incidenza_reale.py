# Copyright (C) Giuseppe Vizziello - supporto@leeno.org. Licenza LGPL 2.1 (vedi LICENSE nella radice del repository).
# -*- coding: utf-8 -*-
"""
Correzione del formato delle celle percentuali dell'anagrafica S2 su documento reale
(opzionale, LEENO_TEST_UNO=1). Verifica che correggi_formati_incidenza_S2 cambi il
formato delle tre celle "Incidenza ..." da "0" a "0,00%" (solo se ancora "0"),
conservi il valore, sia idempotente, non tocchi S1 e avvisi solo quando in quella
esecuzione il formato dell'incidenza anticipazione passa da "0" a "0,00%", con
incidenza > 0 e SAL emessi (intervalli "_Lib_<n>") con recupero pari a 0.

    LEENO_TEST_UNO=1 python3 -m unittest tests.test_s2_formati_incidenza_reale -v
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


@unittest.skipUnless(uno_harness.uno_disponibile(ESEMPIO),
                     "richiede LEENO_TEST_UNO=1, uno, soffice e LeenO_Esempio.ods")
class TestFormatiIncidenzaS2Reale(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.sessione = uno_harness.SessioneUno()
        cls.addClassCleanup(cls.sessione.chiudi)
        cls.sessione.avvia()

        # Funzioni reali di SheetUtils e LeenoContab, compilate dal sorgente.
        ns_su = {}
        carica(PYTHONPATH_DIR / "SheetUtils.py", ("uFindString", "uFindStringCol"), ns=ns_su)
        cls.sheet_utils = SimpleNamespace(
            uFindString=ns_su["uFindString"],
            uFindStringCol=ns_su["uFindStringCol"],
        )

        ns_contab = {}
        carica(PYTHONPATH_DIR / "LeenoContab.py", ("_cerca_riga_S2",), ns=ns_contab)
        cls.cerca_riga_S2 = ns_contab["_cerca_riga_S2"]

        # Holder del documento corrente per LeenoUtils.getDocument (usato da getNumFormat).
        cls.doc_attuale = [None]
        cls.leeno_utils = SimpleNamespace(
            getDocument=lambda: cls.doc_attuale[0],
            log_errore=MagicMock(),
        )

        # getNumFormat reale da LeenoFormat.py.
        ns_fmt = {"uno": cls.sessione.uno, "LeenoUtils": cls.leeno_utils}
        carica(PYTHONPATH_DIR / "LeenoFormat.py", ("getNumFormat",), ns=ns_fmt)
        cls.get_num_format = staticmethod(ns_fmt["getNumFormat"])

        # La funzione sotto test, da pyleeno.py.
        ns = {
            "LeenoUtils": cls.leeno_utils,
            "SheetUtils": cls.sheet_utils,
            "LeenoFormat": SimpleNamespace(getNumFormat=cls.get_num_format),
            "LeenoContab": SimpleNamespace(_cerca_riga_S2=cls.cerca_riga_S2),
        }
        carica(PYTHONPATH_DIR / "pyleeno.py",
               ("correggi_formati_incidenza_S2", "_sal_con_recupero_zero"), ns=ns)
        cls.correggi = staticmethod(ns["correggi_formati_incidenza_S2"])

    def _apri(self, tag):
        doc = self.sessione.apri_copia(ESEMPIO, tag)
        self.doc_attuale[0] = doc
        return doc

    def _cella(self, s2, etichetta):
        riga = self.sheet_utils.uFindStringCol(etichetta, 1, s2, start=0, equal=1)
        if riga is None:
            riga = self.sheet_utils.uFindStringCol(etichetta, 0, s2, start=0, equal=1)
        self.assertIsNotNone(riga, "etichetta %r non trovata in S2" % etichetta)
        return s2.getCellByPosition(2, riga)

    def _formato(self, doc, cella):
        return doc.NumberFormats.getByKey(cella.NumberFormat).FormatString

    def _snapshot(self, sheet):
        """Snapshot (String, NumberFormat) dell'area usata del foglio."""
        cell = sheet.getCellByPosition(0, 0)
        cur = sheet.createCursorByRange(cell)
        cur.gotoEndOfUsedArea(True)
        er, ec = cur.RangeAddress.EndRow, cur.RangeAddress.EndColumn
        snap = {}
        for r in range(er + 1):
            for c in range(ec + 1):
                cc = sheet.getCellByPosition(c, r)
                snap[(c, r)] = (cc.String, cc.NumberFormat)
        return snap

    def test_corregge_formato_e_conserva_valore(self):
        doc = self._apri("corregge")
        s2 = doc.Sheets.getByName("S2")
        cella = self._cella(s2, "Incidenza Anticipazione:")
        self.assertEqual(self._formato(doc, cella), "0")  # precondizione
        self.assertAlmostEqual(cella.Value, 0.2, places=6)
        self.correggi(doc)
        self.assertEqual(self._formato(doc, cella), "0,00%")
        self.assertAlmostEqual(cella.Value, 0.2, places=6)  # valore conservato pieno

    def test_idempotente(self):
        doc = self._apri("idem")
        s2 = doc.Sheets.getByName("S2")
        cella = self._cella(s2, "Incidenza Anticipazione:")
        prima = self.correggi(doc)
        # l'esempio ha incidenza 0.2 e 5 SAL con recupero 0: avviso alla prima correzione
        self.assertNotEqual(prima, [])
        self.assertEqual(self._formato(doc, cella), "0,00%")
        # seconda esecuzione: nessuna correzione, nessun avviso
        seconda = self.correggi(doc)
        self.assertEqual(seconda, [])
        self.assertEqual(self._formato(doc, cella), "0,00%")

    def test_formato_custom_intatto(self):
        doc = self._apri("custom")
        s2 = doc.Sheets.getByName("S2")
        cella = self._cella(s2, "Incidenza Anticipazione:")
        cella.NumberFormat = self.get_num_format("0,000%")  # formato custom, non "0"
        self.correggi(doc)
        self.assertEqual(self._formato(doc, cella), "0,000%")  # non toccata
        for lab in ("Incidenza sicurezza:", "Incidenza manodopera:"):
            c = self._cella(s2, lab)
            self.assertEqual(self._formato(doc, c), "0,00%")

    def test_avviso_presente(self):
        # Usa gli intervalli reali dell'esempio ("_Lib_1".."_Lib_5"), non nomi del test:
        # se l'implementazione cercasse un prefisso diverso, restituirebbe [] e il test fallirebbe.
        doc = self._apri("avviso_pres")
        s2 = doc.Sheets.getByName("S2")
        cella = self._cella(s2, "Incidenza Anticipazione:")
        self.assertAlmostEqual(cella.Value, 0.2, places=6)
        self.assertEqual(self._formato(doc, cella), "0")
        sali = self.correggi(doc)
        self.assertEqual(sali, [1, 2, 3, 4, 5])

    def test_avviso_assente(self):
        doc = self._apri("avviso_ass")
        s2 = doc.Sheets.getByName("S2")
        cella = self._cella(s2, "Incidenza Anticipazione:")
        cella.Value = 0.0  # nessuna incidenza -> nessun avviso
        self.assertEqual(self._formato(doc, cella), "0")
        sali = self.correggi(doc)
        self.assertEqual(sali, [])
        self.assertEqual(self._formato(doc, cella), "0,00%")  # formato comunque corretto

    def test_S1_invariato(self):
        doc = self._apri("s1_inv")
        s1 = doc.Sheets.getByName("S1")
        prima = self._snapshot(s1)
        self.correggi(doc)
        dopo = self._snapshot(s1)
        self.assertEqual(prima, dopo)

    def test_nessun_errore_loggato(self):
        self.leeno_utils.log_errore.reset_mock()
        doc = self._apri("noerr")
        self.correggi(doc)
        self.leeno_utils.log_errore.assert_not_called()


if __name__ == "__main__":
    unittest.main()
