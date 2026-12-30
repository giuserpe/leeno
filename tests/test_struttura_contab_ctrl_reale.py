# -*- coding: utf-8 -*-
"""
struttura_CONTAB con CTRL su documento reale (opzionale, LEENO_TEST_UNO=1): restano visibili
i titoli di Super Categoria e le righe di stile 'uuuuu', le misure sono nascoste.

    LEENO_TEST_UNO=1 python3 -m unittest tests.test_struttura_contab_ctrl_reale -v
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


@unittest.skipUnless(uno_harness.uno_disponibile(ESEMPIO), "serve LEENO_TEST_UNO=1 con LibreOffice e uno")
class TestStrutturaContabCtrlReale(unittest.TestCase):
    def test_ctrl_lascia_visibili_super_categorie_e_righe_uuuuu(self):
        import uno
        sessione = uno_harness.SessioneUno()
        self.addCleanup(sessione.chiudi)
        sessione.avvia()
        doc = sessione.apri_copia(ESEMPIO, "struttura_ctrl")
        sh = doc.Sheets.getByName("CONTABILITA")
        doc.CurrentController.setActiveSheet(sh)

        utils = MagicMock()
        utils.getDocument.return_value = doc
        cfg = MagicMock()
        cfg.read.return_value = "Super Categoria"
        conf = MagicMock()
        conf.PASTEL_COLORS = [0xFFEEEE, 0xEEFFEE]
        ns = {"uno": uno, "LeenoUtils": utils, "cfg": cfg, "LeenoConfig": conf}
        carica(PYTHONPATH_DIR / "pyleeno.py", ("applica_livelli",), (), ns)
        pl = MagicMock()
        pl.GetModifiers.return_value = (True, False)
        pl.applica_livelli = ns["applica_livelli"]
        pl.struttura_off = sh.clearOutline
        ns_contab = {"LeenoUtils": utils, "PL": pl, "LeenoSheetUtils": MagicMock()}
        carica(PYTHONPATH_DIR / "LeenoContab.py", ("struttura_CONTAB",), (), ns_contab)

        ns_contab["struttura_CONTAB"]()

        ultima = doc.NamedRanges.getByName("_Lib_4").ReferredCells.RangeAddress.EndRow
        for r in range(ultima + 1):
            stile = sh.getCellByPosition(0, r).CellStyle
            visibile = sh.Rows.getByIndex(r).IsVisible
            if stile in ("uuuuu", "Livello-0-scritta"):
                self.assertTrue(visibile, "riga %d (%s) nascosta" % (r + 1, stile))
            elif stile == "comp 10 s_R":
                self.assertFalse(visibile, "misura visibile alla riga %d" % (r + 1))


if __name__ == "__main__":
    unittest.main()
