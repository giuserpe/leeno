# -*- coding: utf-8 -*-
"""
Copia di stampa su documento reale (opzionale, LEENO_TEST_UNO=1): la copia che SheetUtils.pdfExport
produce dal foglio vivo deve coincidere con il foglio vivo per stile, valori e altezze righe. Ognuno
di questi difetti e' gia' arrivato nei PDF (numeri a sinistra, testi di altra dimensione, #RIF!,
testi sovrapposti) e con oggetti finti non si vede: serve LibreOffice.

    LEENO_TEST_UNO=1 python3 -m unittest tests.test_copia_stampa_reale -v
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
FOGLIO = "COMPUTO"
PROPRIETA_STILE = ("HoriJustify", "VertJustify", "CharHeight", "CharFontName", "CharWeight", "CharPosture",
                   "ParaIndent", "IsTextWrapped")


@unittest.skipUnless(uno_harness.uno_disponibile(ESEMPIO), "serve LEENO_TEST_UNO=1 con LibreOffice e uno")
class TestCopiaStampaReale(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        import uno
        cls.sessione = uno_harness.SessioneUno()
        cls.addClassCleanup(cls.sessione.chiudi)
        cls.sessione.avvia()
        cls.uno = uno
        cls.doc = cls.sessione.apri_copia(ESEMPIO, "copia_stampa")
        ns = {"LeenoUtils": MagicMock(), "uno": uno}
        carica(PYTHONPATH_DIR / "SheetUtils.py", ("copiaStiliCella", "copiaValoriFormule"),
               ("_ATTRIBUTO_SOLA_LETTURA", "_PROPRIETA_NON_COPIATE"), ns)
        cls.copiaStili = staticmethod(ns["copiaStiliCella"])
        cls.copiaValori = staticmethod(ns["copiaValoriFormule"])
        cls.live = cls.doc.Sheets.getByName(FOGLIO)
        cursore = cls.live.createCursor()
        cursore.gotoEndOfUsedArea(False)
        cls.ultima = cursore.RangeAddress.EndRow

    def _nuova_copia(self):
        """Documento nuovo con il foglio importato come fa pdfExport: stili, importSheet, valori."""
        props = (self.uno.createUnoStruct("com.sun.star.beans.PropertyValue", "Hidden", 0, True, 0),)
        nuovo = self.sessione.desktop.loadComponentFromURL("private:factory/scalc", "_blank", 0, props)
        self.sessione.docs.append(nuovo)
        self.copiaStili(self.doc, nuovo)
        nuovo.Sheets.importSheet(self.doc, FOGLIO, nuovo.Sheets.Count)
        copia = nuovo.Sheets.getByName(FOGLIO)
        self.copiaValori(self.live, copia)
        return nuovo, copia

    def test_stile_delle_celle_in_fondo_uguale_al_foglio_vivo(self):
        _, copia = self._nuova_copia()
        diverse = []
        for y in range(max(0, self.ultima - 80), self.ultima + 1):
            for x in range(10):
                a, b = self.live.getCellByPosition(x, y), copia.getCellByPosition(x, y)
                for nome in PROPRIETA_STILE:
                    if str(getattr(a, nome)) != str(getattr(b, nome)):
                        diverse.append((x, y, a.CellStyle, nome, str(getattr(a, nome)), str(getattr(b, nome))))
        self.assertEqual(diverse[:5], [], "%d proprieta' diverse" % len(diverse))

    def test_i_numeri_restano_allineati_a_destra(self):
        # ParaAdjust e ParaLastLineAdjust sono alias di HoriJustify: scriverli forza la sinistra
        _, copia = self._nuova_copia()
        for y in range(max(0, self.ultima - 80), self.ultima + 1):
            for x in range(10):
                if self.live.getCellByPosition(x, y).Type.value == "VALUE":
                    self.assertEqual(str(copia.getCellByPosition(x, y).HoriJustify),
                                     str(self.live.getCellByPosition(x, y).HoriJustify), (x, y))

    def test_la_copia_non_ha_formule_e_i_valori_coincidono(self):
        _, copia = self._nuova_copia()
        self.assertEqual(len(copia.queryContentCells(16).getRangeAddresses()), 0)
        formule = self.live.queryContentCells(16).getRangeAddresses()
        self.assertTrue(formule)
        for area in formule[:30]:
            y, x = area.StartRow, area.StartColumn
            a, b = self.live.getCellByPosition(x, y), copia.getCellByPosition(x, y)
            self.assertEqual(b.String.replace("#RIF!", "ERRORE"), a.String.replace("#RIF!", "ERRORE"), (x, y))
            self.assertNotIn("#REF", b.String.upper())
            self.assertNotIn("#RIF", b.String.upper())

    def test_il_fondo_bianco_non_cambia_le_altezze_delle_righe(self):
        nuovo, copia = self._nuova_copia()
        area = self.uno.createUnoStruct("com.sun.star.table.CellRangeAddress")
        area.Sheet = copia.RangeAddress.Sheet
        area.StartColumn, area.StartRow, area.EndColumn, area.EndRow = 0, 2, 41, self.ultima
        copia.setPrintAreas((area,))
        ns = {"LeenoUtils": MagicMock(), "COLORE_BIANCO_SFONDO": 0xFFFFFF,
              "LeenoGlobals": SimpleNamespace(getGlobalVar=lambda n: ["Livello-0-scritta"])}
        carica(PYTHONPATH_DIR / "LeenoSheetUtils.py", ("SbiancaCellePrintArea",), ns=ns)
        prima = [copia.Rows.getByIndex(y).Height for y in range(self.ultima + 1)]
        ns["SbiancaCellePrintArea"](copia, conservaAltezze=True)
        dopo = [copia.Rows.getByIndex(y).Height for y in range(self.ultima + 1)]
        self.assertEqual([(y, a, b) for y, (a, b) in enumerate(zip(prima, dopo)) if a != b][:5], [])


if __name__ == "__main__":
    unittest.main()
