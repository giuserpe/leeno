# Copyright (C) Giuseppe Vizziello - supporto@leeno.org. Licenza LGPL 2.1 (vedi LICENSE nella radice del repository).
# -*- coding: utf-8 -*-
"""
adegua_tmpl procede per fasi: un errore in una fase viene registrato, le altre proseguono,
la versione del template torna a quella di partenza e l'utente riceve un solo avviso.

Il primo test non richiede UNO. Gli altri girano su documento reale (copia temporanea di
LeenO_Esempio.ods) solo con LEENO_TEST_UNO=1:

    LEENO_TEST_UNO=1 python3 -m unittest tests.test_adegua_tmpl_fasi -v
"""
import unittest
from contextlib import contextmanager
from pathlib import Path
from types import SimpleNamespace

try:
    from tests import uno_harness
    from tests.estrai_sorgente import carica
except ImportError:  # esecuzione con la cartella tests nel percorso di ricerca
    import uno_harness
    from estrai_sorgente import carica

ROOT = Path(__file__).resolve().parent.parent
PYLEENO = ROOT / "src/Ultimus.oxt/python/pythonpath/pyleeno.py"
ESEMPIO = ROOT / "tests/data/LeenO_Esempio.ods"
FUNZIONI = ("adegua_tmpl", "_crea_stili_adeguamento", "_sposta_vedivoce_colonna_E",
            "_riapplica_stili_voci", "_fase_adeguamento")


class TestFaseAdeguamento(unittest.TestCase):
    def test_errore_registrato_e_fase_segnalata_senza_interrompere(self):
        log = []
        ns = {"contextmanager": contextmanager,
              "LeenoUtils": SimpleNamespace(log_errore=lambda ctx, exc=None: log.append((ctx, exc)))}
        carica(PYLEENO, ("_fase_adeguamento",), ns=ns)
        fase, fallite, eseguite = ns["_fase_adeguamento"], [], []

        with fase("prima", fallite):
            raise ValueError("guasto")
        with fase("seconda", fallite):
            eseguite.append("seconda")

        self.assertEqual(fallite, ["prima"])
        self.assertEqual(eseguite, ["seconda"])
        self.assertEqual(len(log), 1)
        self.assertEqual(log[0][0], "adegua_tmpl: fase prima")
        self.assertIsInstance(log[0][1], ValueError)


@unittest.skipUnless(uno_harness.uno_disponibile(ESEMPIO),
                     "richiede LEENO_TEST_UNO=1, uno, soffice e LeenO_Esempio.ods")
class TestAdeguaTmplReale(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.sessione = uno_harness.SessioneUno()
        cls.addClassCleanup(cls.sessione.chiudi)
        cls.sessione.avvia()

    def _esegui(self, tag, prepara=None):
        """Esegue la vera adegua_tmpl su una copia con template 218; ritorna (doc, log, dialoghi)."""
        uno = self.sessione.uno
        doc = self.sessione.apri_copia(ESEMPIO, tag)
        doc.getDocumentProperties().getUserDefinedProperties().Versione = 218.0
        doc.Sheets.getByName("S1").getCellRangeByName("H291").Value = 218
        if prepara:
            prepara(doc)

        log, dialoghi = [], []

        def area_usata(foglio):
            cur = foglio.createCursor()
            cur.gotoEndOfUsedArea(False)
            return cur.RangeAddress

        costanti = {n: uno.getConstantByName("com.sun.star.sheet.CellFlags." + n)
                    for n in ("VALUE", "DATETIME", "STRING", "ANNOTATION", "FORMULA",
                              "OBJECTS", "EDITATTR", "HARDATTR", "FORMATTED")}
        costanti.update({n: uno.getConstantByName("com.sun.star.beans.PropertyAttribute." + n)
                         for n in ("MAYBEVOID", "REMOVEABLE", "MAYBEDEFAULT")})
        nulla = lambda *a, **k: None
        ns = dict(
            costanti, uno=uno, contextmanager=contextmanager,
            LeenoUtils=SimpleNamespace(getDocument=lambda: doc, DocumentRefresh=nulla,
                                       log_errore=lambda ctx, exc=None: log.append(ctx)),
            Dialogs=SimpleNamespace(YesNoDialog=lambda **k: 1,
                                    Info=lambda **k: dialoghi.append("Info"),
                                    Exclamation=lambda **k: dialoghi.append("Exclamation")),
            LeenoSheetUtils=SimpleNamespace(cercaUltimaVoce=lambda s: 10,
                                            prossimaVoce=lambda s, r, n=1: 10 ** 9,
                                            adattaAltezzaRiga=nulla),
            SheetUtils=SimpleNamespace(getUsedArea=area_usata),
            LeenoFormat=SimpleNamespace(getNumFormat=lambda f: 0),
            LeenoGlobals=SimpleNamespace(getGlobalVar=lambda n: 3),
            basic_LeenO=nulla, clean_basic_macro_s2=nulla, sproteggi_sheet_TUTTE=nulla,
            GotoSheet=nulla, sistema_stili=nulla, mostra_fogli_principali=nulla,
            rigenera_tutte=nulla, vedi_voce_xpwe=nulla, inverti_segno=nulla, _gotoCella=nulla,
        )
        carica(PYLEENO, FUNZIONI, ns=ns)
        ns["adegua_tmpl"]()
        return doc, log, dialoghi

    def test_adeguamento_completo(self):
        doc, log, dialoghi = self._esegui("completo")
        udp = doc.getDocumentProperties().getUserDefinedProperties()
        self.assertEqual(udp.Versione, 219)
        self.assertEqual(doc.Sheets.getByName("S1").getCellRangeByName("H291").Value, 219)
        self.assertEqual(doc.Sheets.getByName("S1").getCellRangeByName("H334").Value, 50)
        self.assertEqual(dialoghi, ["Info"])
        self.assertEqual([c for c in log if "fase" in c], [])

    def test_errore_in_una_fase_non_ferma_le_altre_e_riporta_la_versione(self):
        doc, log, dialoghi = self._esegui("errore_m1", lambda d: d.Sheets.removeByName("M1"))
        udp = doc.getDocumentProperties().getUserDefinedProperties()
        self.assertIn("adegua_tmpl: fase foglio M1", log)
        # le fasi successive a quella fallita sono state eseguite
        self.assertEqual(doc.Sheets.getByName("S1").getCellRangeByName("H334").Value, 50)
        # versione di partenza ripristinata: l'adeguamento viene riproposto all'apertura successiva
        self.assertEqual(udp.Versione, 218)
        self.assertEqual(doc.Sheets.getByName("S1").getCellRangeByName("H291").Value, 218)
        self.assertEqual(dialoghi, ["Exclamation"])


if __name__ == "__main__":
    unittest.main()
