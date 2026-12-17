# -*- coding: utf-8 -*-
"""
dettaglio_misure in CONTABILITA con SAL registrati, su documento reale (opzionale, LEENO_TEST_UNO=1).

Regola: il dettaglio delle misure (' ►...' nella descrizione) si inserisce e si cancella solo nelle
righe fuori dalle aree _Lib_n; le voci di un SAL registrato restano come emesse.

    LEENO_TEST_UNO=1 python3 -m unittest tests.test_dettaglio_misure_sal_reale -v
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
SEP = " ►"


def _descrizioni(foglio):
    cursore = foglio.createCursor()
    cursore.gotoEndOfUsedArea(False)
    fine = cursore.RangeAddress.EndRow
    dati = foglio.getCellRangeByPosition(2, 0, 2, fine).getDataArray()
    return [str(r[0]) for r in dati]


@unittest.skipUnless(uno_harness.uno_disponibile(ESEMPIO), "serve LEENO_TEST_UNO=1 con LibreOffice e uno")
class TestDettaglioMisureSalReale(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.sessione = uno_harness.SessioneUno()
        cls.addClassCleanup(cls.sessione.chiudi)
        cls.sessione.avvia()
        cls.n = 0

    def _carica(self, doc, con_registrazione=True):
        """Compila dettaglio_misure con i collaboratori minimi: intervalli reali o vuoti (baseline)."""
        ns_contab = {"LeenoUtils": MagicMock(), "LeenoGlobals": MagicMock(), "re": __import__("re")}
        carica(PYTHONPATH_DIR / "LeenoContab.py",
               ("_ultima_riga_voce", "_sal_sbloccati", "intervalli_registrati"),
               ("_STILI_FINE_VOCE", "_RE_NOME_LIB"), ns_contab)
        contab = SimpleNamespace(
            intervalli_registrati=ns_contab["intervalli_registrati"] if con_registrazione
            else (lambda *a, **k: []))

        def _usata(foglio):
            c = foglio.createCursor()
            c.gotoEndOfUsedArea(False)
            return c.RangeAddress

        ns = {
            "LeenoUtils": SimpleNamespace(no_refresh=lambda f: f, getDocument=lambda: doc),
            "SheetUtils": SimpleNamespace(getUsedArea=_usata),
            "LeenoSheetUtils": SimpleNamespace(cercaUltimaVoce=lambda sh: _usata(sh).EndRow),
            "LeenoContab": contab,
        }
        carica(PYTHONPATH_DIR / "pyleeno.py", ("dettaglio_misure",), (), ns)
        return ns["dettaglio_misure"]

    def _doc(self):
        type(self).n += 1
        doc = self.sessione.apri_copia(ESEMPIO, "dettaglio%d" % self.n)
        doc.CurrentController.setActiveSheet(doc.Sheets.getByName("CONTABILITA"))
        return doc

    def _aree(self, doc):
        out = {}
        for nome in doc.NamedRanges.getElementNames():
            if nome.startswith("_Lib_"):
                a = doc.NamedRanges.getByName(nome).ReferredCells.RangeAddress
                out[int(nome[5:])] = (a.StartRow, a.EndRow)
        return out

    @staticmethod
    def _in(aree, r):
        return any(da <= r <= a for da, a in aree.values())

    def test_baseline_senza_vincolo_il_dettaglio_modifica_le_righe_registrate(self):
        """Riproduce il difetto: senza il vincolo le righe dei SAL registrati verrebbero modificate."""
        doc = self._doc()
        sh = doc.Sheets.getByName("CONTABILITA")
        aree = self._aree(doc)
        prima = _descrizioni(sh)
        self._carica(doc, con_registrazione=False)(1)
        dopo = _descrizioni(sh)
        modificate = [r for r in range(len(prima)) if prima[r] != dopo[r]]
        self.assertTrue(any(self._in(aree, r) for r in modificate),
                        "il documento di prova non ha misure a formula nei SAL registrati")

    def test_con_tutti_i_sal_registrati_nulla_cambia(self):
        doc = self._doc()
        sh = doc.Sheets.getByName("CONTABILITA")
        prima = _descrizioni(sh)
        fn = self._carica(doc)
        fn(1)
        self.assertEqual(prima, _descrizioni(sh))
        fn(0)
        self.assertEqual(prima, _descrizioni(sh))

    def test_cancellazione_non_tocca_i_dettagli_dei_sal_registrati(self):
        doc = self._doc()
        sh = doc.Sheets.getByName("CONTABILITA")
        aree = self._aree(doc)
        riga = next(r for r, t in enumerate(_descrizioni(sh))
                    if "comp 1-a" in sh.getCellByPosition(2, r).CellStyle and self._in(aree, r)
                    and "*** VOCE AZZERATA ***" not in t)
        cella = sh.getCellByPosition(2, riga)
        cella.String = cella.String + SEP + "(1+1)*2"
        self._carica(doc)(0)
        self.assertIn(SEP, sh.getCellByPosition(2, riga).String)

    def test_dopo_annullo_ultimo_sal_agisce_solo_sulle_sue_misure(self):
        doc = self._doc()
        sh = doc.Sheets.getByName("CONTABILITA")
        aree = self._aree(doc)
        ultimo = max(aree)
        da, a = aree[ultimo]
        doc.NamedRanges.removeByName("_Lib_%d" % ultimo)  # le misure del SAL non risultano piu' registrate
        prima = _descrizioni(sh)
        self._carica(doc)(1)
        dopo = _descrizioni(sh)
        modificate = [r for r in range(len(prima)) if prima[r] != dopo[r]]
        self.assertTrue(modificate, "nessun dettaglio inserito nelle misure non registrate")
        self.assertTrue(all(da <= r <= a for r in modificate),
                        "modificate righe fuori dall'area del SAL annullato: %s" % modificate[:10])
        self._carica(doc)(0)
        self.assertEqual(prima, _descrizioni(sh))


if __name__ == "__main__":
    unittest.main()
