# -*- coding: utf-8 -*-
"""
Copertine su documento reale (opzionale, LEENO_TEST_UNO=1): copia dal template solo quando serve,
copertina modificata dall'utente mai sovrascritta, compilazione dai dati di S2 nella copia di stampa.

    LEENO_TEST_UNO=1 python3 -m unittest tests.test_copertine_reale -v
"""
import unittest
from datetime import date
from pathlib import Path
from types import SimpleNamespace

try:
    from tests import uno_harness
    from tests.estrai_sorgente import carica
except ImportError:
    import uno_harness
    from estrai_sorgente import carica

ROOT = Path(__file__).resolve().parent.parent
PYTHONPATH_DIR = ROOT / "src/Ultimus.oxt/python/pythonpath"
ESEMPIO = ROOT / "tests/data/LeenO_Esempio.ods"
TEMPLATE = ROOT / "src/Ultimus.oxt/template/leeno/Computo_LeenO.ods"


@unittest.skipUnless(uno_harness.uno_disponibile(ESEMPIO, TEMPLATE), "serve LEENO_TEST_UNO=1 con LibreOffice e uno")
class TestCopertineReali(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        import uno
        cls.sessione = uno_harness.SessioneUno()
        cls.addClassCleanup(cls.sessione.chiudi)
        cls.sessione.avvia()
        cls.uno = uno
        cls.doc = cls.sessione.apri_copia(ESEMPIO, "copertine")
        desktop = cls.sessione.desktop

        leeno_utils = SimpleNamespace(
            date2String=lambda d, fmt=0: d.strftime("%d/%m/%Y"),
            log_errore=lambda *a, **k: True)
        ns_su = {"LeenoUtils": leeno_utils, "uno": uno, "date": date}
        carica(PYTHONPATH_DIR / "SheetUtils.py",
               ("replaceText", "copyPageStyle", "copiaValoriFormule", "leggi_dato_etichettato"), (), ns_su)
        sheet_utils = SimpleNamespace(**{k: ns_su[k] for k in
                                         ("replaceText", "copyPageStyle", "copiaValoriFormule",
                                          "leggi_dato_etichettato")})

        def carica_template(percorso):
            return desktop.loadComponentFromURL(
                uno.systemPathToFileUrl(percorso), "_blank", 0,
                (uno.createUnoStruct("com.sun.star.beans.PropertyValue", "Hidden", 0, True, 0),))

        impostazioni = SimpleNamespace(
            valori_segnaposto=lambda oDoc, nSal=None, nomefile="", **k: {
                "[PROGETTO]": sheet_utils.leggi_dato_etichettato(oDoc.Sheets.getByName("S2"), "OGGETTO")},
            nome_file_documento=lambda oDoc: "")
        ns = {"uno": uno, "LeenoUtils": leeno_utils, "SheetUtils": sheet_utils,
              "DocUtils": SimpleNamespace(loadDocument=carica_template),
              "LeenoSettings": impostazioni, "date": date}
        import re
        ns["re"] = re
        carica(PYTHONPATH_DIR / "LeenoCopertine.py",
               ("e_copertina", "nome_copertina", "avvisa", "preleva_avvisi", "_percorso_template",
                "assicura_copertine", "_importa_copertina", "_data_sal", "valori_copertina",
                "segnaposto_residui", "aggiungi_copertina"),
               ("FOGLI_COPERTINA", "_PREFISSI", "_PERCORSO_TEMPLATE", "_SEGNAPOSTI_PAGINA", "_SEGNAPOSTI_S2",
                "_avvisi"), ns)
        ns["_percorso_template"] = lambda: str(TEMPLATE)
        cls.m = ns

    def _nuovo(self):
        props = (self.uno.createUnoStruct("com.sun.star.beans.PropertyValue", "Hidden", 0, True, 0),)
        n = self.sessione.desktop.loadComponentFromURL("private:factory/scalc", "_blank", 0, props)
        self.sessione.docs.append(n)
        return n

    def test_1_la_copertina_arriva_nascosta_dal_template_solo_se_serve(self):
        self.assertFalse(self.doc.Sheets.hasByName("cP_Cop_Computo"))
        self.assertEqual(self.m["assicura_copertine"](self.doc, ("COMPUTO", "SAL")), [])
        for nome in ("cP_Cop_Computo", "cT_Cop_SAL"):
            foglio = self.doc.Sheets.getByName(nome)
            self.assertFalse(foglio.IsVisible)
            self.assertEqual(foglio.PageStyle, "Page_Style_COPERTINE")
        self.assertFalse(self.doc.Sheets.hasByName("cP_Cop_Elenco"))

    def test_2_la_copertina_modificata_dall_utente_non_si_sovrascrive(self):
        self.m["assicura_copertine"](self.doc, ("COMPUTO",))
        foglio = self.doc.Sheets.getByName("cP_Cop_Computo")
        foglio.getCellRangeByName("B1").String = "TESTO MIO"
        self.m["assicura_copertine"](self.doc, ("COMPUTO",))
        self.assertEqual(self.doc.Sheets.getByName("cP_Cop_Computo").getCellRangeByName("B1").String, "TESTO MIO")
        foglio.getCellRangeByName("B1").String = ""

    def test_3_la_copia_di_stampa_e_compilata_da_S2_e_visibile(self):
        copia = self.m["aggiungi_copertina"](self.doc, self._nuovo(), "COMPUTO", {"[DOCUMENTO]": "Computo di prova"})
        self.assertIsNotNone(copia)
        self.assertTrue(copia.IsVisible)
        testo = " ".join(copia.getCellByPosition(c, r).String for r in range(40) for c in range(4))
        oggetto = self.m["SheetUtils"].leggi_dato_etichettato(self.doc.Sheets.getByName("S2"), "OGGETTO")
        self.assertTrue(oggetto)
        self.assertIn(oggetto, testo)
        self.assertIn("Computo di prova", testo)
        self.assertIn(date.today().strftime("%d/%m/%Y"), testo)
        self.assertNotIn("[PROGETTO]", testo)
        # il foglio del file di lavoro conserva i segnaposto: segue S2 anche dopo le modifiche
        vivo = self.doc.Sheets.getByName("cP_Cop_Computo")
        self.assertIn("[PROGETTO]", " ".join(vivo.getCellByPosition(c, r).String for r in range(40) for c in range(4)))

    def test_4_pagine_resta_nella_copertina_e_i_residui_si_segnalano(self):
        self.m["preleva_avvisi"]()
        self.m["assicura_copertine"](self.doc, ("LIBRETTO",))
        vivo = self.doc.Sheets.getByName("cT_Cop_Libretto")
        vivo.getCellRangeByName("B1").String = "[NON_ESISTE]"
        copia = self.m["aggiungi_copertina"](self.doc, self._nuovo(), "LIBRETTO",
                                             {"[PAGINE]": "[PAGINE]", "[SAL]": "3"}, 3)
        testo = " ".join(copia.getCellByPosition(c, r).String for r in range(40) for c in range(4))
        self.assertIn("[PAGINE]", testo)
        self.assertIn("n. 3", testo)
        self.assertTrue(any("[NON_ESISTE]" in a for a in self.m["preleva_avvisi"]()))
        vivo.getCellRangeByName("B1").String = ""

    def test_5_il_cdp_non_ha_copertina(self):
        self.assertIsNone(self.m["aggiungi_copertina"](self.doc, self._nuovo(), "CDP"))


if __name__ == "__main__":
    unittest.main()
