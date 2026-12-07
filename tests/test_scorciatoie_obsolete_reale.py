# -*- coding: utf-8 -*-
# Copyright (C) Giuseppe Vizziello - supporto@leeno.org. Licenza LGPL 2.1 (vedi LICENSE nella radice del repository).
"""
Scorciatoie obsolete nei documenti esistenti (opzionale, LEENO_TEST_UNO=1): i documenti creati con i
vecchi template portano nell'accelerator del documento Ctrl+Maiusc+Canc verso la macro Basic
UltimusFree2.Varie.elimina_riga, che non esiste piu': l'accelerator del documento batte quello
globale e compare l'errore "script not found". LeenoEvents.rimuoviScorciatoieObsolete deve toglierla,
lasciare le altre e far persistere la modifica al salvataggio.

    LEENO_TEST_UNO=1 python3 -m unittest tests.test_scorciatoie_obsolete_reale -v
"""
import os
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
OBSOLETO = "vnd.sun.star.script:UltimusFree2.Varie.elimina_riga?language=Basic&location=application"
# Ctrl+Maiusc+Canc come nel vecchio template (KeyCode DELETE, Modifiers SHIFT|MOD1)
KEY_DELETE, MOD_SHIFT_MOD1 = 1286, 3


def comandi(doc):
    mgr = doc.getUIConfigurationManager().getShortCutManager()
    return [mgr.getCommandByKeyEvent(e) for e in mgr.getAllKeyEvents()]


@unittest.skipUnless(uno_harness.uno_disponibile(ESEMPIO), "serve LEENO_TEST_UNO=1 con LibreOffice e uno")
class TestScorciatoieObsoleteReale(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        import uno
        cls.uno = uno
        cls.sessione = uno_harness.SessioneUno()
        cls.addClassCleanup(cls.sessione.chiudi)
        cls.sessione.avvia()
        ns = {"LeenoUtils": MagicMock()}
        carica(PYTHONPATH_DIR / "LeenoEvents.py", ("rimuoviScorciatoieObsolete",),
               ("SCORCIATOIE_OBSOLETE",), ns)
        cls.rimuovi = staticmethod(ns["rimuoviScorciatoieObsolete"])

    def _apri(self, url):
        doc = self.sessione.desktop.loadComponentFromURL(
            url, "_blank", 0,
            (self.uno.createUnoStruct("com.sun.star.beans.PropertyValue", "Hidden", 0, True, 0),))
        self.sessione.docs.append(doc)
        return doc

    def _doc_vecchio(self, tag):
        """
        Documento gia' in giro: l'esempio salvato con la vecchia scorciatoia e riaperto, cosi' la voce
        arriva dal file (iniettarla in memoria darebbe un test che passa anche senza store()).
        """
        doc = self.sessione.apri_copia(ESEMPIO, tag + "_src")
        mgr = doc.getUIConfigurationManager().getShortCutManager()
        ev = self.uno.createUnoStruct("com.sun.star.awt.KeyEvent")
        ev.KeyCode, ev.Modifiers = KEY_DELETE, MOD_SHIFT_MOD1
        mgr.setKeyEvent(ev, OBSOLETO)
        mgr.store()
        url = self.uno.systemPathToFileUrl(os.path.join(self.sessione.tmp, tag + "_vecchio.ods"))
        doc.storeToURL(url, ())
        vecchio = self._apri(url)
        self.assertIn(OBSOLETO, comandi(vecchio), "difetto non riprodotto: scorciatoia obsoleta assente")
        return vecchio

    def test_rimuove_solo_la_obsoleta(self):
        doc = self._doc_vecchio("obsoleta")
        prima = [c for c in comandi(doc) if c != OBSOLETO]
        self.assertEqual(self.rimuovi(doc), 1)
        self.assertEqual(comandi(doc), prima)

    def test_seconda_chiamata_non_fa_nulla(self):
        doc = self._doc_vecchio("idempotente")
        self.rimuovi(doc)
        self.assertEqual(self.rimuovi(doc), 0)

    def test_persiste_dopo_salvataggio(self):
        doc = self._doc_vecchio("persistenza")
        self.rimuovi(doc)
        url = self.uno.systemPathToFileUrl(os.path.join(self.sessione.tmp, "salvato.ods"))
        doc.storeToURL(url, ())
        riaperto = self._apri(url)
        self.assertNotIn(OBSOLETO, comandi(riaperto))


if __name__ == "__main__":
    unittest.main()
