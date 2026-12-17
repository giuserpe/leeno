# -*- coding: utf-8 -*-
"""
dettaglio_misure in CONTABILITA con SAL registrati, su documento reale (opzionale, LEENO_TEST_UNO=1).

Regola: il dettaglio delle misure (" ►..." nella descrizione) si inserisce e si cancella solo nelle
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

    def _modificate(self, prima, dopo):
        return [r for r in range(min(len(prima), len(dopo))) if prima[r] != dopo[r]]

    def test_baseline_senza_vincolo_le_righe_registrate_verrebbero_modificate(self):
        """Riproduce il difetto: senza il vincolo la cancellazione toccherebbe i SAL registrati."""
        doc = self._doc()
        sh = doc.Sheets.getByName("CONTABILITA")
        aree = self._aree(doc)
        prima = _descrizioni(sh)
        self._carica(doc, con_registrazione=False)(0)
        mod = self._modificate(prima, _descrizioni(sh))
        self.assertTrue(any(self._in(aree, r) for r in mod),
                        "il documento di prova non ha dettagli nei SAL registrati")

    def test_le_righe_registrate_restano_intatte(self):
        doc = self._doc()
        sh = doc.Sheets.getByName("CONTABILITA")
        aree = self._aree(doc)
        fn = self._carica(doc)
        prima = _descrizioni(sh)
        fn(0)
        fn(1)
        dopo = _descrizioni(sh)
        mod = self._modificate(prima, dopo)
        self.assertFalse([r for r in mod if self._in(aree, r)], "modificate righe di SAL registrati")
        self.assertTrue(any(SEP in dopo[r] for r in range(len(dopo)) if not self._in(aree, r)),
                        "nessun dettaglio inserito nelle misure non registrate")

    def test_dopo_annullo_ultimo_sal_agisce_solo_sulle_sue_misure(self):
        doc = self._doc()
        sh = doc.Sheets.getByName("CONTABILITA")
        aree = self._aree(doc)
        ultimo = max(aree)
        da, a = aree[ultimo]
        doc.NamedRanges.removeByName("_Lib_%d" % ultimo)  # le misure del SAL non risultano piu' registrate
        prima = _descrizioni(sh)
        self._carica(doc)(0)
        mod = self._modificate(prima, _descrizioni(sh))
        self.assertTrue([r for r in mod if da <= r <= a], "dettagli del SAL annullato non cancellati")
        self.assertFalse([r for r in mod if self._in({k: v for k, v in aree.items() if k != ultimo}, r)],
                         "modificate righe dei SAL ancora registrati")

    def test_intervallo_limita_l_azione_alle_misure_coinvolte(self):
        """Con riga_da/riga_a le altre misure non registrate restano intatte."""
        doc = self._doc()
        sh = doc.Sheets.getByName("CONTABILITA")
        aree = self._aree(doc)
        ultimo = max(aree)
        da, a = aree[ultimo]
        doc.NamedRanges.removeByName("_Lib_%d" % ultimo)
        meta = da + (a - da) // 2
        prima = _descrizioni(sh)
        self._carica(doc)(0, da, meta)
        mod = self._modificate(prima, _descrizioni(sh))
        self.assertTrue(mod, "nessun dettaglio cancellato nelle misure coinvolte")
        self.assertTrue(all(da <= r <= meta for r in mod),
                        "modificate righe fuori dall'intervallo: %s" % mod[:10])


if __name__ == "__main__":
    unittest.main()
