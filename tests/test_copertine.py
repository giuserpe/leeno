# -*- coding: utf-8 -*-
"""
Copertine dei PDF (LeenoCopertine): scelta e nomi dei fogli, avvisi e presenza nel template di una
copertina per ogni elaborato. Senza LibreOffice: il modulo si compila dal sorgente con oggetti finti.
"""
import re
import unittest
import zipfile
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

try:
    from tests.estrai_sorgente import carica
except ImportError:
    from estrai_sorgente import carica

ROOT = Path(__file__).resolve().parent.parent
MODULO = ROOT / "src/Ultimus.oxt/python/pythonpath/LeenoCopertine.py"
TEMPLATE = ROOT / "src/Ultimus.oxt/template/leeno/Computo_LeenO.ods"

FUNZIONI = ("e_copertina", "nome_copertina", "avvisa", "preleva_avvisi", "assicura_copertine")
COSTANTI = ("FOGLI_COPERTINA", "_PREFISSI", "_PERCORSO_TEMPLATE", "_avvisi")


def _modulo(**extra):
    ns = {"LeenoUtils": MagicMock(), "SheetUtils": MagicMock(), "DocUtils": MagicMock(), "uno": MagicMock()}
    ns.update(extra)
    carica(MODULO, FUNZIONI + ("_percorso_template", "_importa_copertina"), COSTANTI, ns)
    return ns


class _Fogli:
    def __init__(self, nomi):
        self.nomi = set(nomi)

    def hasByName(self, nome):
        return nome in self.nomi


class TestScelta(unittest.TestCase):
    def test_il_cdp_non_ha_copertina(self):
        m = _modulo()
        self.assertIsNone(m["nome_copertina"]("CDP"))
        self.assertIsNone(m["nome_copertina"]("sconosciuto"))

    def test_ogni_elaborato_ha_un_foglio_distinto(self):
        m = _modulo()
        nomi = list(m["FOGLI_COPERTINA"].values())
        self.assertEqual(len(nomi), len(set(nomi)))
        self.assertEqual(m["nome_copertina"]("COMPUTO"), "cP_Cop_Computo")
        self.assertEqual(m["nome_copertina"]("LIBRETTO"), "cT_Cop_Libretto")

    def test_prefissi_dei_menu_mostra_copertine(self):
        # MENU_mostra_tabs_computo/contab nascondono per sottostringa 'cT_' e 'cP_'
        m = _modulo()
        for chiave in ("LIBRETTO", "REGISTRO", "SAL"):
            self.assertIn("cT_", m["nome_copertina"](chiave))
        for chiave in ("ANALISI", "ELENCO", "COMPUTO", "RICHIESTA", "VARIANTE", "MDO", "RAFFRONTO"):
            self.assertIn("cP_", m["nome_copertina"](chiave))

    def test_e_copertina_riconosce_anche_le_copertine_storiche(self):
        m = _modulo()
        for nome in ("cP_Cop", "cT_Cop", "cP_Cop_Computo", "cT_Cop_SAL"):
            self.assertTrue(m["e_copertina"](nome), nome)
        for nome in ("COMPUTO", "CdP", "cT_Doc_Ult", "Elenco Prezzi"):
            self.assertFalse(m["e_copertina"](nome), nome)


class TestAssicura(unittest.TestCase):
    def test_se_ci_sono_tutte_non_si_carica_il_template(self):
        doc_utils = MagicMock()
        m = _modulo(DocUtils=doc_utils)
        doc = SimpleNamespace(Sheets=_Fogli(m["FOGLI_COPERTINA"].values()))
        self.assertEqual(m["assicura_copertine"](doc, ("COMPUTO", "SAL")), [])
        doc_utils.loadDocument.assert_not_called()

    def test_template_non_caricabile_segnala_un_avviso(self):
        doc_utils = MagicMock()
        doc_utils.loadDocument.return_value = None
        m = _modulo(DocUtils=doc_utils)
        m["_percorso_template"] = lambda: "/inesistente.ods"
        doc = SimpleNamespace(Sheets=_Fogli(()))
        mancate = m["assicura_copertine"](doc, ("COMPUTO",))
        self.assertEqual(mancate, ["cP_Cop_Computo"])
        avvisi = m["preleva_avvisi"]()
        self.assertEqual(len(avvisi), 1)
        self.assertEqual(m["preleva_avvisi"](), [])  # gli avvisi si prelevano una volta sola

    def test_lo_stesso_avviso_non_si_ripete(self):
        m = _modulo()
        m["avvisa"]("a")
        m["avvisa"]("a")
        self.assertEqual(m["preleva_avvisi"](), ["a"])


class TestTemplate(unittest.TestCase):
    def test_il_template_ha_una_copertina_nascosta_per_elaborato(self):
        m = _modulo()
        contenuto = zipfile.ZipFile(TEMPLATE).read("content.xml").decode("utf-8")
        for nome in m["FOGLI_COPERTINA"].values():
            self.assertIn('table:name="%s"' % nome, contenuto, nome)

    def test_nessuna_copertina_ripete_la_scritta_del_piede_di_pagina(self):
        contenuto = zipfile.ZipFile(TEMPLATE).read("content.xml").decode("utf-8")
        for m in re.finditer(r'<table:table table:name="(c[PT]_Cop_[^"]+)".*?</table:table>', contenuto, re.S):
            self.assertNotIn("realizzato con", m.group(0), m.group(1))

    def test_i_segnaposto_delle_copertine_sono_noti(self):
        # ogni [SEGNAPOSTO] scritto nelle copertine del template deve avere un valore
        sorgente = MODULO.read_text(encoding="utf-8")
        noti = set(re.findall(r"\(\s*'(\[[A-Z_]+\])'", sorgente))
        noti |= {"[LOCALITA]", "[DATA_SAL]", "[DATA_ODIERNA]", "[PAGINE]", "[PAGINA]"}
        settings = (ROOT / "src/Ultimus.oxt/python/pythonpath/LeenoSettings.py").read_text(encoding="utf-8")
        noti |= set(re.findall(r"'(\[[A-Z_]+\])'", settings))
        contenuto = zipfile.ZipFile(TEMPLATE).read("content.xml").decode("utf-8")
        for m in re.finditer(r'<table:table table:name="(c[PT]_Cop_[^"]+)".*?</table:table>', contenuto, re.S):
            usati = set(re.findall(r"\[[A-Z_]+\]", m.group(0)))
            self.assertFalse(usati - noti, "%s: segnaposto senza valore %s" % (m.group(1), sorted(usati - noti)))


if __name__ == "__main__":
    unittest.main()
