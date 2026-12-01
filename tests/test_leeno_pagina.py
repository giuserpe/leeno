# -*- coding: utf-8 -*-
"""
Test del motore di impaginazione (LeenoPagina), senza UNO: stili di pagina e LeenoSettings finti.
Verificano quali operazioni riceve ogni tipo di stile e che la testata di un documento sia
calcolata una volta sola.
"""
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

try:
    from tests.estrai_sorgente import carica
except ImportError:  # esecuzione con la cartella tests nel percorso di ricerca
    from estrai_sorgente import carica

ROOT = Path(__file__).resolve().parent.parent
PAGINA = ROOT / "src/Ultimus.oxt/python/pythonpath/LeenoPagina.py"

CDP = "PageStyle_CdP_A4"
COMPUTO = "PageStyle_COMPUTO_A4"
SAL = "PageStyle_SAL_A4"


def _motore():
    ls = MagicMock()
    ls.STILE_PAGINA_CDP = CDP
    ls.STILI_TESTATA = frozenset((COMPUTO, "PageStyle_Elenco Prezzi", "PageStyle_Analisi di Prezzo"))
    ls.STILI_ATTI_CONTABILI = frozenset((SAL, "PageStyle_REGISTRO_A4", "Page_Style_Libretto_Misure2"))
    ls.loadPrintSettings.return_value = ({"x": 1}, None)
    ls.nome_file_documento.return_value = "prova.ods"
    ls.documento_dello_stile.side_effect = lambda nome, foglio: (
        "VARIANTE" if nome == COMPUTO and foglio == "VARIANTE" else
        "COMPUTO" if nome == COMPUTO else "SAL")
    ls.titolo_a_schermo.side_effect = lambda chiave, oDoc: "Titolo " + chiave
    ls.testata_a_schermo.side_effect = lambda testi, valori, chiave: {"chiave": chiave}
    ls.dimensione_testata.return_value = 8.0
    ls.ha_firme.return_value = False
    ns = carica(PAGINA, ("contesto_stampa", "applica_stile_pagina"), ("_STILE_COPERTINA",), {"LS": ls})
    return ns, ls


def _stile(nome):
    return SimpleNamespace(DisplayName=nome, HeaderIsOn=None, FooterIsOn=None)


class TestContestoStampa(unittest.TestCase):
    def test_raccoglie_i_dati_una_volta(self):
        ns, ls = _motore()
        ctx = ns["contesto_stampa"]("doc", "3")
        self.assertEqual(ctx["printSettings"], {"x": 1})
        self.assertEqual(ctx["nomefile"], "prova.ods")
        self.assertEqual(ctx["n_sal"], "3")
        self.assertEqual(ctx["testate"], {})

    def test_n_sal_predefinito_assente(self):
        ns, ls = _motore()
        self.assertIsNone(ns["contesto_stampa"]("doc")["n_sal"])


class TestApplicaStilePagina(unittest.TestCase):
    def setUp(self):
        self.ns, self.ls = _motore()
        self.ctx = self.ns["contesto_stampa"]("doc", "2")

    def _applica(self, nome, foglio="COMPUTO"):
        stile = _stile(nome)
        self.ns["applica_stile_pagina"]("doc", stile, foglio, self.ctx)
        return stile

    def test_copertina_e_cdp_senza_intestazione_ne_testata(self):
        for nome in ("Page_Style_COPERTINE", CDP):
            self.ls.reset_mock()
            stile = self._applica(nome)
            self.assertFalse(stile.HeaderIsOn)
            self.assertFalse(stile.FooterIsOn)
            self.ls.set_page_margins.assert_called_once_with(stile)
            self.ls.scrivi_testata_stile.assert_not_called()

    def test_stile_estraneo_solo_geometria(self):
        stile = self._applica("Default")
        self.assertTrue(stile.HeaderIsOn)
        self.assertTrue(stile.FooterIsOn)
        self.ls.set_page_margins.assert_called_once_with(stile)
        self.ls.scrivi_testata_stile.assert_not_called()
        self.ls.set_page_borders.assert_not_called()

    def test_stile_del_computo_scrive_testata_e_bordi(self):
        stile = self._applica(COMPUTO)
        self.ls.set_page_borders.assert_called_once_with(stile)
        self.ls.scrivi_testata_stile.assert_called_once_with(
            "doc", stile, {"chiave": "COMPUTO"}, 8.0, False)

    def test_atto_contabile_senza_bordi(self):
        stile = self._applica(SAL)
        self.ls.set_page_borders.assert_not_called()
        self.ls.scrivi_testata_stile.assert_called_once_with(
            "doc", stile, {"chiave": "SAL"}, 8.0, False)

    def test_il_libretto_ha_la_linea_sopra_il_piede_come_il_computo(self):
        self.ls.STILI_CON_LINEA_PIEDE = frozenset(("Page_Style_Libretto_Misure2",))
        doc = SimpleNamespace(StyleFamilies=SimpleNamespace(
            getByName=lambda n: "stili-di-pagina" if n == "PageStyles" else None))
        stile = _stile("Page_Style_Libretto_Misure2")
        self.ns["applica_stile_pagina"](doc, stile, "CONTABILITA", self.ctx)
        self.ls.set_linea_piede.assert_called_once_with(stile, "stili-di-pagina")

    def test_gli_altri_stili_non_ricevono_la_linea(self):
        self.ls.STILI_CON_LINEA_PIEDE = frozenset(("Page_Style_Libretto_Misure2",))
        for nome in (COMPUTO, SAL, "PageStyle_REGISTRO_A4"):
            self._applica(nome)
        self.ls.set_linea_piede.assert_not_called()

    def test_foglio_attivo_sceglie_il_documento_dello_stile_condiviso(self):
        self._applica(COMPUTO, foglio="VARIANTE")
        args = self.ls.scrivi_testata_stile.call_args[0]
        self.assertEqual(args[2], {"chiave": "VARIANTE"})

    def test_testata_calcolata_una_volta_per_documento(self):
        self._applica(COMPUTO)
        self._applica(COMPUTO)
        self.assertEqual(self.ls.testata_a_schermo.call_count, 1)
        self.assertEqual(self.ls.scrivi_testata_stile.call_count, 2)

    def test_valori_segnaposto_con_titolo_sal_e_nomefile(self):
        self._applica(SAL)
        self.ls.valori_segnaposto.assert_called_once_with(
            "doc", documento="Titolo SAL", nSal="2", nomefile="prova.ods", extra=None)

    def test_segnaposto_extra_arrivano_ai_valori(self):
        ctx = self.ns["contesto_stampa"]("doc", "2", {"[NUMERO_DOCUMENTO]": "7"})
        self.ns["applica_stile_pagina"]("doc", _stile(SAL), "SAL", ctx)
        self.assertEqual(self.ls.valori_segnaposto.call_args[1]["extra"], {"[NUMERO_DOCUMENTO]": "7"})

    def test_titolo_fisso_del_contesto_prevale_su_quello_a_schermo(self):
        ctx = self.ns["contesto_stampa"]("doc", None, None, "Elenco Prezzi")
        self.ns["applica_stile_pagina"]("doc", _stile(COMPUTO), "COMPUTO", ctx)
        self.assertEqual(self.ls.valori_segnaposto.call_args[1]["documento"], "Elenco Prezzi")
        self.ls.titolo_a_schermo.assert_not_called()

    def test_copia_per_il_pdf_dati_dal_documento_vivo_campi_nella_copia(self):
        stile = _stile(COMPUTO)
        self.ns["applica_stile_pagina"]("vivo", stile, "COMPUTO", self.ctx, "copia")
        self.assertEqual(self.ls.valori_segnaposto.call_args[0][0], "vivo")
        self.assertEqual(self.ls.titolo_a_schermo.call_args[0][1], "vivo")
        self.assertEqual(self.ls.scrivi_testata_stile.call_args[0][0], "copia")


if __name__ == "__main__":
    unittest.main()


class TestUnicoMotore(unittest.TestCase):
    """Intestazione, piè di pagina e PDF passano tutti da LeenoPagina: niente percorsi paralleli."""
    PYTHONPATH = ROOT / "src/Ultimus.oxt/python/pythonpath"

    def _sorgenti(self):
        return {p.name: p.read_text(encoding="utf-8") for p in self.PYTHONPATH.glob("*.py")}

    def test_funzioni_legacy_di_stampa_eliminate(self):
        for nome in ("ods2pdf", "stampa_PDF", "DlgPDF", "impostazioni_pagina", "set_header", "set_footer", "npagina"):
            for file, testo in self._sorgenti().items():
                self.assertNotIn("def " + nome + "(", testo, file)
                self.assertNotIn("def " + nome + " (", testo, file)

    def test_registro_e_richiesta_offerta_usano_il_motore(self):
        sorgenti = self._sorgenti()
        for nome in ("LeenoContab.py", "pyleeno.py"):
            self.assertIn("LeenoPagina.applica_stile_pagina(", sorgenti[nome], nome)
        for nome, testo in sorgenti.items():
            for scrittura in ("RightPageHeaderContent", "RightPageFooterContent"):
                if nome not in ("LeenoSettings.py", "LeenoPagina.py"):
                    self.assertNotIn(scrittura + " =", testo, nome)
