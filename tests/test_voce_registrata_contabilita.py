import ast
import re
import unittest
import zlib
from datetime import date
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

try:
    from tests.estrai_sorgente import carica
except ImportError:  # esecuzione con la cartella tests nel percorso di ricerca
    from estrai_sorgente import carica

SRC_CONTAB = Path(__file__).resolve().parent.parent / "src/Ultimus.oxt/python/pythonpath/LeenoContab.py"
SRC_PYLEENO = Path(__file__).resolve().parent.parent / "src/Ultimus.oxt/python/pythonpath/pyleeno.py"
SRC_SHEETUTILS = Path(__file__).resolve().parent.parent / "src/Ultimus.oxt/python/pythonpath/LeenoSheetUtils.py"
FOGLIO_CONTAB = 5


def _estrai_funzione(file_path, nome):
    tree = ast.parse(file_path.read_text(encoding="utf-8"))
    for n in tree.body:
        if isinstance(n, ast.FunctionDef) and n.name == nome:
            mod = ast.Module(body=[n], type_ignores=[])
            return compile(mod, filename=str(file_path), mode="exec")
    raise AssertionError(f"Funzione {nome} non trovata in {file_path}")


class _DocUtilsFinto:
    """Proprieta' utente del documento in memoria (stessa interfaccia di DocUtils)."""

    def __init__(self):
        self.proprieta = {}

    def setDocUserDefinedAttribute(self, oDoc, nome, valore):
        self.proprieta[nome] = valore

    def getDocUserDefinedAttribute(self, oDoc, nome):
        return self.proprieta.get(nome)

    def removeDocUserDefinedAttribute(self, oDoc, nome):
        self.proprieta.pop(nome, None)


def _scenario(aree, righe_fine_voce, nome_foglio="CONTABILITA", foglio=FOGLIO_CONTAB, contenuti=None, importi=None):
    """
    Foglio e documento finti. aree: {nome area: (indice foglio, riga inizio, riga fine)};
    righe_fine_voce: righe con lo stile di fine voce (le altre hanno uno stile qualsiasi).
    """
    def cella(_col, riga):
        stile = "Comp End Attributo_R" if riga in righe_fine_voce else "comp 10 s_R"
        return SimpleNamespace(CellStyle=stile)

    def area(nome):
        if aree[nome] is None:
            raise RuntimeError("area non risolvibile")
        sh, da, a = aree[nome]
        return SimpleNamespace(ReferredCells=SimpleNamespace(
            RangeAddress=SimpleNamespace(Sheet=sh, StartRow=da, EndRow=a)))

    nomi = SimpleNamespace(getElementNames=lambda: tuple(aree), getByName=area)
    range_creati = []

    contenuti = {} if contenuti is None else contenuti
    importi = {} if importi is None else importi

    def intervallo(c0, r0, c1, r1):
        r = SimpleNamespace(Validation=MagicMock(), coord=(c0, r0, c1, r1),
                            getFormulaArray=lambda: tuple(contenuti.get(i, ("",) * 7) for i in range(r0, r1 + 1)),
                            getDataArray=lambda: tuple((importi.get(i, ""),) for i in range(r0, r1 + 1)))
        range_creati.append(r)
        return r

    oSheet = SimpleNamespace(Name=nome_foglio, RangeAddress=SimpleNamespace(Sheet=foglio),
                             getCellByPosition=cella, getCellRangeByPosition=intervallo,
                             range_creati=range_creati)
    return oSheet, SimpleNamespace(NamedRanges=nomi)


class TestVoceRegistrataContabilita(unittest.TestCase):

    def setUp(self):
        self.mock_dialogs = MagicMock()
        self.mock_sheet_utils = MagicMock()
        self.mock_computo = MagicMock()
        self.mock_globals = MagicMock()
        self.mock_utils = MagicMock()
        self.mock_utils.no_refresh = lambda fn: fn
        self.mock_pl = MagicMock()

        self.ns_contab = {
            "Dialogs": self.mock_dialogs,
            "LeenoSheetUtils": self.mock_sheet_utils,
            "LeenoComputo": self.mock_computo,
            "LeenoGlobals": self.mock_globals,
            "LeenoUtils": self.mock_utils,
            "PL": self.mock_pl,
        }

        # Carica il criterio "voce registrata" (nomi area _Lib_n), sbloccaContabilita, partita
        self.ns_contab["re"] = re
        self.ns_contab["uno"] = MagicMock()
        self.ns_contab["zlib"] = zlib
        self.ns_contab["date"] = date
        globali = {}
        self.ns_contab["LeenoGlobals"] = SimpleNamespace(getGlobalVar=globali.get, setGlobalVar=globali.__setitem__)
        self.docutils = _DocUtilsFinto()
        self.ns_contab["DocUtils"] = self.docutils
        carica(SRC_CONTAB, ("_ultima_riga_voce", "intervalli_registrati", "sal_della_riga", "is_voce_registrata",
                            "proteggi_misure_sal", "_impronte_righe", "_fmt2", "_importi_voci", "_importo_sal", "_voci_con_importo_variato", "_formatta_importo",
                "_sal_sbloccati", "_registra_correzione", "sblocca_misure_sal", "sblocca_sal", "blocca_sal", "_righe_sal_alterati", "registra_impronta_sal",
                            "verifica_impronte_sal", "controlla_sal_registrati", "sal_registrati_integri"),
               ("_RE_NOME_LIB", "_STILI_FINE_VOCE", "_COL_MISURE", "_TITOLO_PROTEZIONE", "_PREFISSO_IMPRONTA",
                "_PREFISSO_IMPORTO", "_PREFISSO_IMPORTI_VOCI", "_MAX_VOCI_ELENCATE", "_COL_IMPORTO",
                "_PREFISSO_CORREZIONI", "_MAX_CORREZIONI"),
               self.ns_contab)
        self.proteggi_misure_sal = self.ns_contab["proteggi_misure_sal"]
        self.is_voce_registrata = self.ns_contab["is_voce_registrata"]
        self.intervalli_registrati = self.ns_contab["intervalli_registrati"]
        self.sal_della_riga = self.ns_contab["sal_della_riga"]

        code_sblocca = _estrai_funzione(SRC_CONTAB, "sbloccaContabilita")
        exec(code_sblocca, self.ns_contab)
        self.sbloccaContabilita = self.ns_contab["sbloccaContabilita"]

        code_partita = _estrai_funzione(SRC_CONTAB, "partita")
        exec(code_partita, self.ns_contab)
        self.partita = self.ns_contab["partita"]

    def _doc(self, doc):
        self.mock_utils.getDocument.return_value = doc

    def test_riga_dentro_un_sal_registrato(self):
        # libretto 1: righe 4-30, ultima voce a riga 20; firme e chiusura 21-30
        oSheet, doc = _scenario({"_Lib_1": (FOGLIO_CONTAB, 4, 30)}, {10, 20})
        self._doc(doc)
        for riga in (4, 10, 20):
            self.assertTrue(self.is_voce_registrata(oSheet, riga), riga)
            self.assertEqual(self.sal_della_riga(oSheet, riga), 1)

    def test_firme_e_righe_fuori_dal_libretto_non_sono_registrate(self):
        oSheet, doc = _scenario({"_Lib_1": (FOGLIO_CONTAB, 4, 30)}, {10, 20})
        self._doc(doc)
        # 21-30: firme e chiusura, dove si inseriscono le nuove voci; 0-3 e 31: fuori
        for riga in (0, 3, 21, 30, 31, 100):
            self.assertFalse(self.is_voce_registrata(oSheet, riga), riga)

    def test_piu_sal_e_riga_di_separazione(self):
        aree = {"_Lib_1": (FOGLIO_CONTAB, 4, 30), "_Lib_2": (FOGLIO_CONTAB, 32, 60)}
        oSheet, doc = _scenario(aree, {20, 50})
        self._doc(doc)
        self.assertEqual(self.sal_della_riga(oSheet, 15), 1)
        self.assertEqual(self.sal_della_riga(oSheet, 40), 2)
        self.assertEqual(self.sal_della_riga(oSheet, 31), 0)
        self.assertEqual(self.sal_della_riga(oSheet, 55), 0)

    def test_nomi_diversi_da_lib_n_e_altri_fogli_si_ignorano(self):
        aree = {"_Lib_x": (FOGLIO_CONTAB, 0, 99), "_Lib_1_bis": (FOGLIO_CONTAB, 0, 99),
                "_CdP_1": (FOGLIO_CONTAB, 0, 99), "_Lib_3": (FOGLIO_CONTAB + 1, 0, 99)}
        oSheet, doc = _scenario(aree, {10})
        self._doc(doc)
        self.assertEqual(self.intervalli_registrati(oSheet), [])
        self.assertFalse(self.is_voce_registrata(oSheet, 10))

    def test_area_senza_voci_o_non_risolvibile_non_blocca_e_non_solleva(self):
        aree = {"_Lib_1": (FOGLIO_CONTAB, 4, 30), "_Lib_2": None}
        oSheet, doc = _scenario(aree, set())
        self._doc(doc)
        self.assertEqual(self.intervalli_registrati(oSheet), [])
        self.assertFalse(self.is_voce_registrata(oSheet, 10))
        self.assertEqual(self.mock_utils.log_errore.call_args[0][0], 'intervalli_registrati: _Lib_2')

    def test_intervalli_passati_non_rileggono_il_documento(self):
        oSheet, doc = _scenario({"_Lib_1": (FOGLIO_CONTAB, 4, 30)}, {20})
        self._doc(doc)
        intervalli = self.intervalli_registrati(oSheet)
        self.assertEqual(intervalli, [(1, 4, 20)])
        self.mock_utils.getDocument.return_value = None  # una nuova lettura fallirebbe
        self.assertTrue(self.is_voce_registrata(oSheet, 10, intervalli=intervalli))
        self.assertFalse(self.is_voce_registrata(oSheet, 25, intervalli=intervalli))

    def test_is_voce_registrata_foglio_non_contabilita(self):
        oSheet, doc = _scenario({"_Lib_1": (FOGLIO_CONTAB, 0, 99)}, {10}, nome_foglio="COMPUTO")
        self._doc(doc)
        self.assertFalse(self.is_voce_registrata(oSheet, 10))
        self.assertEqual(self.intervalli_registrati(oSheet), [])

    def test_proteggi_misure_applica_convalida_stop_su_c_i_fino_all_ultima_voce(self):
        aree = {"_Lib_1": (FOGLIO_CONTAB, 4, 30), "_Lib_2": (FOGLIO_CONTAB, 32, 60)}
        oSheet, doc = _scenario(aree, {20, 50})
        self.assertEqual(self.proteggi_misure_sal(oSheet, doc), 2)
        self.assertEqual([r.coord for r in oSheet.range_creati], [(2, 4, 8, 20), (2, 32, 8, 50)])
        val = oSheet.range_creati[0].Validation
        val.setFormula1.assert_called_once_with("FALSE()")
        self.assertEqual(val.ErrorTitle, "Voce registrata")
        self.assertTrue(val.ShowErrorMessage)
        self.assertFalse(val.IgnoreBlankCells)
        self.assertIs(oSheet.range_creati[0].Validation, val)

    def test_proteggi_misure_su_un_solo_sal(self):
        aree = {"_Lib_1": (FOGLIO_CONTAB, 4, 30), "_Lib_2": (FOGLIO_CONTAB, 32, 60)}
        oSheet, doc = _scenario(aree, {20, 50})
        self.assertEqual(self.proteggi_misure_sal(oSheet, doc, 2), 1)
        self.assertEqual([r.coord for r in oSheet.range_creati], [(2, 32, 8, 50)])

    def test_proteggi_misure_senza_sal_o_su_altro_foglio_non_fa_nulla(self):
        oSheet, doc = _scenario({}, set())
        self.assertEqual(self.proteggi_misure_sal(oSheet, doc), 0)
        oSheet, doc = _scenario({"_Lib_1": (FOGLIO_CONTAB, 0, 99)}, {10}, nome_foglio="COMPUTO")
        self.assertEqual(self.proteggi_misure_sal(oSheet, doc), 0)
        self.assertEqual(oSheet.range_creati, [])

    def _sal_con_misure(self):
        contenuti = {r: ("desc %d" % r, "", "", "1", "2", "3", "") for r in range(5, 21)}
        oSheet, doc = _scenario({"_Lib_1": (FOGLIO_CONTAB, 4, 30)}, {20}, contenuti=contenuti)
        self._doc(doc)
        return oSheet, doc, contenuti

    def test_impronta_invariata_se_le_misure_non_cambiano(self):
        oSheet, doc, _c = self._sal_con_misure()
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        self.assertIn("Impronta_Lib_1", self.docutils.proprieta)
        self.assertEqual(self.ns_contab["verifica_impronte_sal"](oSheet, doc), ({}, []))

    def test_impronta_rileva_la_riga_modificata(self):
        oSheet, doc, contenuti = self._sal_con_misure()
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        contenuti[12] = ("desc 12", "", "", "1", "9999", "3", "")
        self.assertEqual(self.ns_contab["verifica_impronte_sal"](oSheet, doc), ({1: [13]}, []))

    def test_impronta_rileva_celle_svuotate(self):
        oSheet, doc, contenuti = self._sal_con_misure()
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        contenuti[7] = ("", "", "", "", "", "", "")
        contenuti[8] = ("", "", "", "", "", "", "")
        self.assertEqual(self.ns_contab["verifica_impronte_sal"](oSheet, doc)[0], {1: [8, 9]})

    def test_impronta_righe_aggiunte_o_eliminate(self):
        oSheet, doc, _c = self._sal_con_misure()
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        self.docutils.proprieta["Impronta_Lib_1"] = "00000000,11111111"
        self.assertEqual(self.ns_contab["verifica_impronte_sal"](oSheet, doc), ({1: None}, []))

    def test_impronta_assente_viene_creata_senza_allarmi(self):
        oSheet, doc, _c = self._sal_con_misure()
        self.assertEqual(self.ns_contab["verifica_impronte_sal"](oSheet, doc), ({}, [1]))
        self.assertEqual(self.ns_contab["verifica_impronte_sal"](oSheet, doc), ({}, []))

    def _sal_con_importi(self):
        # voci a righe 10 e 20 (fine voce); la riga 5 e' un subtotale di categoria, non va sommata
        importi = {5: 300.5, 10: 100.25, 20: 200.25}
        # inizio voce finto: due righe sopra la riga di fine voce
        self.mock_computo.circoscriveVoceComputo.side_effect = lambda sh, r: SimpleNamespace(
            RangeAddress=SimpleNamespace(StartRow=r - 2, EndRow=r))
        oSheet, doc = _scenario({"_Lib_1": (FOGLIO_CONTAB, 4, 30)}, {10, 20}, importi=importi)
        self._doc(doc)
        return oSheet, doc, importi

    def test_importo_sal_somma_solo_le_righe_di_fine_voce(self):
        oSheet, _doc, _i = self._sal_con_importi()
        self.assertEqual(self.ns_contab["_importo_sal"](oSheet, 4, 20), "300.50")

    def test_impronta_registra_e_rileva_variazione_dell_importo_totale(self):
        oSheet, doc, importi = self._sal_con_importi()
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        self.assertEqual(self.docutils.proprieta["Importo_Lib_1"], "300.50")
        self.assertEqual(self.docutils.proprieta["ImportiVoci_Lib_1"], "100.25,200.25")
        self.assertEqual(self.ns_contab["verifica_impronte_sal"](oSheet, doc), ({}, []))
        importi[20] = 210.25  # stesse misure, importo diverso (es. prezzo)
        self.assertEqual(self.ns_contab["verifica_impronte_sal"](oSheet, doc), ({1: []}, []))

    def test_sblocca_sal_toglie_la_protezione_e_la_voce_non_e_piu_registrata(self):
        oSheet, doc, _importi = self._sal_con_importi()
        self.assertTrue(self.is_voce_registrata(oSheet, 10, oDoc=doc))
        self.assertTrue(self.ns_contab["sblocca_sal"](oSheet, doc, 1))
        self.assertFalse(self.is_voce_registrata(oSheet, 10, oDoc=doc))
        self.assertEqual(self.intervalli_registrati(oSheet, doc), [])
        self.assertEqual(self.intervalli_registrati(oSheet, doc, tutti=True), [(1, 4, 20)])
        self.ns_contab["uno"].Enum.assert_called_with("com.sun.star.sheet.ValidationType", "ANY")

    def test_sblocca_sal_inesistente_non_fa_nulla(self):
        oSheet, doc, _importi = self._sal_con_importi()
        self.assertFalse(self.ns_contab["sblocca_sal"](oSheet, doc, 7))
        self.assertTrue(self.is_voce_registrata(oSheet, 10, oDoc=doc))

    def test_i_controlli_ignorano_il_sal_sbloccato_salvo_richiesta(self):
        oSheet, doc, importi = self._sal_con_importi()
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        self.ns_contab["sblocca_sal"](oSheet, doc, 1)
        importi[10] = 1.0
        self.assertEqual(self.ns_contab["verifica_impronte_sal"](oSheet, doc), ({}, []))
        self.assertEqual(self.ns_contab["verifica_impronte_sal"](oSheet, doc, solo={1}), ({1: []}, []))

    def test_blocca_sal_accettando_registra_la_correzione_e_riprotegge(self):
        oSheet, doc, importi = self._sal_con_importi()
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        self.ns_contab["sblocca_sal"](oSheet, doc, 1)
        importi[10] = 1.0
        self.mock_dialogs.YesNoDialog.return_value = 1
        self.assertTrue(self.ns_contab["blocca_sal"](oSheet, doc))
        self.assertTrue(self.is_voce_registrata(oSheet, 10, oDoc=doc))
        self.assertEqual(self.ns_contab["verifica_impronte_sal"](oSheet, doc), ({}, []))
        self.assertRegex(self.docutils.proprieta["Correzioni_Lib_1"],
                         r"^\d{4}-\d{2}-\d{2} 300,50 -> 201,25$")
        self.ns_contab["uno"].Enum.assert_any_call("com.sun.star.sheet.ValidationType", "CUSTOM")

    def test_blocca_sal_senza_modifiche_riblocca_senza_dialoghi(self):
        oSheet, doc, _importi = self._sal_con_importi()
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        self.ns_contab["sblocca_sal"](oSheet, doc, 1)
        self.assertTrue(self.ns_contab["blocca_sal"](oSheet, doc))
        self.mock_dialogs.YesNoDialog.assert_not_called()
        self.assertTrue(self.is_voce_registrata(oSheet, 10, oDoc=doc))
        self.assertNotIn("Correzioni_Lib_1", self.docutils.proprieta)

    def test_blocca_sal_rifiutando_lascia_il_sal_sbloccato(self):
        oSheet, doc, importi = self._sal_con_importi()
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        self.ns_contab["sblocca_sal"](oSheet, doc, 1)
        importi[10] = 1.0
        self.mock_dialogs.YesNoDialog.return_value = 0
        self.assertFalse(self.ns_contab["blocca_sal"](oSheet, doc))
        self.assertFalse(self.is_voce_registrata(oSheet, 10, oDoc=doc))
        self.assertNotIn("Correzioni_Lib_1", self.docutils.proprieta)

    def test_sal_registrati_integri_riblocca_i_sal_sbloccati_prima_di_emettere(self):
        oSheet, doc, importi = self._sal_con_importi()
        doc.Sheets = SimpleNamespace(hasByName=lambda n: True, getByName=lambda n: oSheet)
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        self.ns_contab["sblocca_sal"](oSheet, doc, 1)
        importi[10] = 1.0
        self.mock_dialogs.YesNoDialog.return_value = 1
        self.assertTrue(self.ns_contab["sal_registrati_integri"](doc))
        self.assertTrue(self.is_voce_registrata(oSheet, 10, oDoc=doc))
        self.mock_dialogs.YesNoDialog.return_value = 0
        self.ns_contab["sblocca_sal"](oSheet, doc, 1)
        importi[10] = 2.0
        self.assertFalse(self.ns_contab["sal_registrati_integri"](doc))
        self.mock_dialogs.Exclamation.assert_called()

    def test_correzioni_conservano_le_ultime_dieci(self):
        oSheet, doc, _importi = self._sal_con_importi()
        for i in range(12):
            self.ns_contab["_registra_correzione"](doc, 1, "1,00", "%d,00" % i)
        voci = self.docutils.proprieta["Correzioni_Lib_1"].split(" | ")
        self.assertEqual(len(voci), 10)
        self.assertTrue(voci[0].endswith("-> 2,00") and voci[-1].endswith("-> 11,00"))

    def test_blocchi_sal_importo_originario_sopra_e_attuale_sotto(self):
        righe = self.ns_contab["_righe_sal_alterati"]([
            ("2", "161.475,75", "161.585,75", "righe 390", [("385", "1.000,00", "1.010,00")]),
            ("10", "1.234.567,00", "-", "importi variati", [])])
        self.assertEqual(righe, [
            "SAL 2: righe 390",
            "  Originario    161.475,75",
            "  Attuale       161.585,75",
            "  Voce a riga 385",
            "    Originario    1.000,00",
            "    Attuale       1.010,00",
            "",
            "SAL 10: importi variati",
            "  Originario  1.234.567,00",
            "  Attuale                -"])

    def test_blocchi_sal_elenca_al_massimo_cinque_voci(self):
        variate = [(str(r), "1,00", "2,00") for r in range(1, 8)]
        righe = self.ns_contab["_righe_sal_alterati"]([("1", "10,00", "20,00", "importi variati", variate)])
        self.assertEqual(sum(r.startswith("  Voce a riga") for r in righe), 5)
        self.assertEqual(righe[-1], "  ... e altre 2 voci")

    def test_formatta_importo_in_formato_italiano(self):
        f = self.ns_contab["_formatta_importo"]
        self.assertEqual((f("161475.75"), f("0.00"), f("-1234.5")), ("161.475,75", "0,00", "-1.234,50"))

    def test_importo_assente_in_documento_precedente_non_da_allarme(self):
        oSheet, doc, importi = self._sal_con_importi()
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        del self.docutils.proprieta["Importo_Lib_1"]
        del self.docutils.proprieta["ImportiVoci_Lib_1"]
        importi[20] = 999.0
        self.assertEqual(self.ns_contab["verifica_impronte_sal"](oSheet, doc), ({}, []))
        self.assertEqual(self.docutils.proprieta["Importo_Lib_1"], "1099.25")
        self.assertEqual(self.docutils.proprieta["ImportiVoci_Lib_1"], "100.25,999.00")

    def test_importi_compensati_tra_due_voci_sono_rilevati(self):
        # totale invariato, voci diverse: solo l'importo per voce lo rivela
        oSheet, doc, importi = self._sal_con_importi()
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        importi[10] += 5
        importi[20] -= 5
        self.assertEqual(self.ns_contab["_importo_sal"](oSheet, 4, 30), "300.50")
        self.assertEqual(self.ns_contab["verifica_impronte_sal"](oSheet, doc), ({1: []}, []))
        self.assertEqual(self.ns_contab["_voci_con_importo_variato"](oSheet, doc, 1, 4, 30),
                         [(9, "100.25", "105.25"), (19, "200.25", "195.25")])

    def test_importi_voci_includono_le_voci_a_importo_zero(self):
        oSheet, _doc, importi = self._sal_con_importi()
        importi[20] = 0.0
        self.assertEqual(self.ns_contab["_importi_voci"](oSheet, 4, 30), [(10, 100.25), (20, 0.0)])

    def test_voci_variate_none_se_cambia_il_numero_di_voci(self):
        oSheet, doc, _importi = self._sal_con_importi()
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        self.docutils.proprieta["ImportiVoci_Lib_1"] = "100.25"
        self.assertIsNone(self.ns_contab["_voci_con_importo_variato"](oSheet, doc, 1, 4, 30))

    def test_controlla_importo_variato_segnala_e_accettando_aggiorna(self):
        oSheet, doc, importi = self._sal_con_importi()
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        importi[10] = 1.0
        self.mock_dialogs.YesNoDialog.return_value = 1
        self.assertEqual(self.ns_contab["controlla_sal_registrati"](oSheet, doc), {1: []})
        chiamata = self.mock_dialogs.YesNoDialog.call_args[1]
        self.assertEqual(chiamata["FontName"], "Liberation Mono")
        self.assertIn("SAL 1: importi variati\n  Originario    300,50\n  Attuale       201,25\n"
                      "  Voce a riga 9\n    Originario  100,25\n    Attuale       1,00", chiamata["Text"])
        self.assertEqual(self.ns_contab["verifica_impronte_sal"](oSheet, doc), ({}, []))

    def test_controlla_senza_alterazioni_non_mostra_dialoghi(self):
        oSheet, doc, _c = self._sal_con_misure()
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        self.assertEqual(self.ns_contab["controlla_sal_registrati"](oSheet, doc), {})
        self.mock_dialogs.YesNoDialog.assert_not_called()

    def test_controlla_accetta_aggiorna_l_impronta(self):
        oSheet, doc, contenuti = self._sal_con_misure()
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        contenuti[10] = ("modificata", "", "", "", "", "", "")
        self.mock_dialogs.YesNoDialog.return_value = 1
        self.assertEqual(self.ns_contab["controlla_sal_registrati"](oSheet, doc), {1: [11]})
        self.assertIn("SAL 1: righe 11\n  Originario  0,00\n  Attuale     0,00",
                      self.mock_dialogs.YesNoDialog.call_args[1]["Text"])
        self.assertEqual(self.ns_contab["verifica_impronte_sal"](oSheet, doc), ({}, []))

    def test_controlla_rifiuta_mantiene_l_allarme(self):
        oSheet, doc, contenuti = self._sal_con_misure()
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        contenuti[10] = ("modificata", "", "", "", "", "", "")
        self.mock_dialogs.YesNoDialog.return_value = 0
        self.ns_contab["controlla_sal_registrati"](oSheet, doc)
        self.assertEqual(self.ns_contab["verifica_impronte_sal"](oSheet, doc)[0], {1: [11]})

    def _doc_con_foglio(self, oSheet, doc, con_foglio=True):
        doc.Sheets = SimpleNamespace(hasByName=lambda nome: con_foglio and nome == "CONTABILITA",
                                     getByName=lambda nome: oSheet)

    def test_emissione_procede_se_misure_integre(self):
        oSheet, doc, _c = self._sal_con_misure()
        self._doc_con_foglio(oSheet, doc)
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        self.assertTrue(self.ns_contab["sal_registrati_integri"](doc))
        self.mock_dialogs.YesNoDialog.assert_not_called()
        self.mock_dialogs.Exclamation.assert_not_called()

    def test_emissione_procede_senza_foglio_contabilita(self):
        oSheet, doc, _c = self._sal_con_misure()
        self._doc_con_foglio(oSheet, doc, con_foglio=False)
        self.assertTrue(self.ns_contab["sal_registrati_integri"](doc))

    def test_emissione_procede_se_le_modifiche_sono_accettate(self):
        oSheet, doc, contenuti = self._sal_con_misure()
        self._doc_con_foglio(oSheet, doc)
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        contenuti[10] = ("modificata", "", "", "", "", "", "")
        self.mock_dialogs.YesNoDialog.return_value = 1
        self.assertTrue(self.ns_contab["sal_registrati_integri"](doc))
        self.mock_dialogs.Exclamation.assert_not_called()

    def test_emissione_annullata_se_le_modifiche_non_sono_accettate(self):
        oSheet, doc, contenuti = self._sal_con_misure()
        self._doc_con_foglio(oSheet, doc)
        self.ns_contab["registra_impronta_sal"](oSheet, doc, 1)
        contenuti[10] = ("modificata", "", "", "", "", "", "")
        self.mock_dialogs.YesNoDialog.return_value = 0
        self.assertFalse(self.ns_contab["sal_registrati_integri"](doc))
        self.mock_dialogs.Exclamation.assert_called_once()
        self.assertIn("annullata", self.mock_dialogs.Exclamation.call_args[1]["Title"].lower())

    def test_sblocca_contabilita_blocca_con_alert(self):
        oSheet, doc = _scenario({"_Lib_1": (FOGLIO_CONTAB, 4, 30)}, {20})
        self._doc(doc)

        res = self.sbloccaContabilita(oSheet, 10)
        self.assertFalse(res)
        self.mock_dialogs.Exclamation.assert_called_once()
        self.assertIn("registrata", self.mock_dialogs.Exclamation.call_args[1]["Text"])

    def test_sblocca_contabilita_consente_se_non_registrata(self):
        oSheet, doc = _scenario({"_Lib_1": (FOGLIO_CONTAB, 4, 30)}, {20})
        self._doc(doc)

        res = self.sbloccaContabilita(oSheet, 25)
        self.assertTrue(res)
        self.mock_dialogs.Exclamation.assert_not_called()

    def test_partita_blocca_se_voce_registrata(self):
        oSheet, doc = _scenario({"_Lib_1": (FOGLIO_CONTAB, 4, 30)}, {20})
        doc.CurrentController = SimpleNamespace(ActiveSheet=oSheet)
        self._doc(doc)
        self.mock_pl.LeggiPosizioneCorrente.return_value = (0, 10)

        self.partita("PARTITA PROVVISORIA")
        self.mock_dialogs.Exclamation.assert_called_once()
        self.mock_pl.Copia_riga_Ent.assert_not_called()

    def test_sblocca_contabilita_usa_il_documento_passato(self):
        oSheet, doc = _scenario({"_Lib_1": (FOGLIO_CONTAB, 4, 30)}, {20})
        self.mock_utils.getDocument.return_value = None  # come subito dopo un dialogo modale

        res = self.sbloccaContabilita(oSheet, 10, oDoc=doc)
        self.assertFalse(res)
        self.mock_dialogs.Exclamation.assert_called_once()

    def test_pesca_cod_blocca_voce_registrata_e_azzera_sblocca_computo(self):
        """pesca_cod in CONTABILITA su voce registrata: alert, 'sblocca_computo' a 0, nessuna navigazione."""
        oSheet, doc = _scenario({"_Lib_1": (FOGLIO_CONTAB, 4, 30)}, {20})
        oSheet.isProtected = lambda: False
        doc.CurrentController = SimpleNamespace(ActiveSheet=oSheet)
        globali = {"sblocca_computo": 1, "stili_computo": [], "stili_analisi": [], "stili_elenco": [],
                   "stili_contab": ["comp 10 s_R"]}
        contab = SimpleNamespace(is_voce_registrata=self.is_voce_registrata,
                                 sbloccaContabilita=self.sbloccaContabilita)
        goto = MagicMock()
        ns_pyleeno = {
            "Dialogs": self.mock_dialogs,
            "LeenoGlobals": SimpleNamespace(getGlobalVar=globali.get, setGlobalVar=globali.__setitem__),
            "LeenoUtils": self.mock_utils,
            "LeenoContab": contab,
            "cerca_partenza": lambda: ("CONTABILITA", 10, ""),
            "LeggiPosizioneCorrente": lambda: (0, 10),
            "GotoSheet": goto,
        }
        exec(_estrai_funzione(SRC_PYLEENO, "pesca_cod"), ns_pyleeno)
        self.mock_utils.getDocument.return_value = doc

        ns_pyleeno["pesca_cod"]()
        self.mock_dialogs.Exclamation.assert_called_once()
        self.assertEqual(globali["sblocca_computo"], 0)
        goto.assert_not_called()

    def _pesca_da_elenco(self, esistente, risposta=1, foglio="COMPUTO", conferma=True, codice="NUOVO.01"):
        """Esegue pesca_cod partendo da Elenco Prezzi; ritorna (dialogo, celle del foglio di destinazione, goto)."""
        class Cella:
            def __init__(self, testo="", stile="x"):
                self.String, self.CellStyle = testo, stile

        col = 0 if foglio == "Analisi di Prezzo" else 1
        dest = {(col, 12): Cella(esistente)}
        elenco = {(0, 7): Cella(codice, "EP-aS")}
        sh_dest = SimpleNamespace(Name=foglio, isProtected=lambda: False,
                                  getCellByPosition=lambda c, r: dest.setdefault((c, r), Cella()))
        sh_elenco = SimpleNamespace(Name="Elenco Prezzi", isProtected=lambda: False,
                                    getCellByPosition=lambda c, r: elenco.setdefault((c, r), Cella("", "EP-aS")))
        fogli = {foglio: sh_dest, "Elenco Prezzi": sh_elenco}
        doc = SimpleNamespace(CurrentController=SimpleNamespace(ActiveSheet=sh_elenco),
                              getSheets=lambda: SimpleNamespace(getByName=fogli.__getitem__))

        def goto(nome):
            doc.CurrentController.ActiveSheet = fogli[nome]

        goto = MagicMock(side_effect=goto)
        globali = {"partenza": (foglio, 12, ""), "sblocca_computo": 0, "stili_computo": [],
                   "stili_contab": [], "stili_analisi": [], "stili_elenco": ["EP-aS"]}
        dlg = MagicMock()
        dlg.DLG_ask.return_value = risposta
        ns = {
            "Dialogs": dlg,
            "LeenoGlobals": SimpleNamespace(getGlobalVar=globali.get, setGlobalVar=globali.__setitem__),
            "LeenoUtils": SimpleNamespace(getDocument=lambda: doc),
            "LeenoContab": MagicMock(),
            "cerca_partenza": lambda: globali["partenza"],
            "cerca_in_elenco": MagicMock(),
            "LeggiPosizioneCorrente": lambda: (0, 7),
            "GotoSheet": goto,
            "_gotoCella": MagicMock(),
        }
        exec(_estrai_funzione(SRC_PYLEENO, "pesca_cod"), ns)
        if conferma:
            ns["pesca_cod"](conferma_sovrascrittura=True)
        else:
            ns["pesca_cod"]()
        return dlg, dest[(col, 12)], goto

    def test_pesca_cod_da_elenco_chiede_conferma_se_codice_gia_presente(self):
        for foglio in ("COMPUTO", "VARIANTE", "CONTABILITA", "Analisi di Prezzo"):
            with self.subTest(foglio=foglio):
                dlg, cella, _ = self._pesca_da_elenco("VECCHIO.99", foglio=foglio)
                dlg.DLG_ask.assert_called_once()
                testo = dlg.DLG_ask.call_args[1]["Text"]
                self.assertIn("VECCHIO.99", testo)
                self.assertIn("NUOVO.01", testo)
                self.assertEqual(cella.String, "NUOVO.01")

    def test_pesca_cod_da_elenco_risposta_no_non_sovrascrive_ne_naviga(self):
        dlg, cella, goto = self._pesca_da_elenco("VECCHIO.99", risposta=0)
        dlg.DLG_ask.assert_called_once()
        self.assertEqual(cella.String, "VECCHIO.99")
        self.assertNotIn("COMPUTO", [c[0][0] for c in goto.call_args_list])

    def test_pesca_cod_da_elenco_senza_avviso_se_destinazione_vuota_o_segnaposto_o_uguale(self):
        for esistente in ("", "Cod. Art.?", "NUOVO.01"):
            with self.subTest(esistente=esistente):
                dlg, cella, _ = self._pesca_da_elenco(esistente)
                dlg.DLG_ask.assert_not_called()
                self.assertEqual(cella.String, "NUOVO.01")

    def test_pesca_cod_chiamata_programmatica_non_chiede_conferma(self):
        """MENU_prefisso_VDS_ e l'inserimento automatico sostituiscono il codice di proposito."""
        dlg, cella, _ = self._pesca_da_elenco("VECCHIO.99", conferma=False)
        dlg.DLG_ask.assert_not_called()
        self.assertEqual(cella.String, "NUOVO.01")

    def test_menu_pesca_cod_abilita_la_conferma(self):
        ns = {"pesca_cod": MagicMock(), "no_undo": lambda f: f}
        exec(_estrai_funzione(SRC_PYLEENO, "MENU_pesca_cod"), ns)
        ns["MENU_pesca_cod"]()
        ns["pesca_cod"].assert_called_once_with(conferma_sovrascrittura=True)

    def test_sblocca_cont_non_esiste_piu(self):
        """sblocca_cont e' stata eliminata: il suo compito e' di LeenoContab.sbloccaContabilita."""
        self.assertNotIn("def sblocca_cont(", SRC_PYLEENO.read_text(encoding="utf-8"))

    def test_seleziona_voce_non_bloccata_da_voce_registrata(self):
        """Verifica che seleziona_voce() restituisca inizio/fine voce anche se registrata (#reg) senza bloccare."""
        ns_pyleeno = {
            "Dialogs": self.mock_dialogs,
            "LeenoComputo": self.mock_computo,
            "LeenoUtils": self.mock_utils,
            "LeggiPosizioneCorrente": lambda: (0, 10),
        }
        code_seleziona_voce = _estrai_funzione(SRC_PYLEENO, "seleziona_voce")
        exec(code_seleziona_voce, ns_pyleeno)
        seleziona_voce = ns_pyleeno["seleziona_voce"]

        oSheet = MagicMock()
        oSheet.Name = "CONTABILITA"
        self.mock_utils.getDocument.return_value.CurrentController.ActiveSheet = oSheet

        sStRange = MagicMock()
        sStRange.RangeAddress.StartRow = 10
        sStRange.RangeAddress.EndRow = 14
        self.mock_computo.circoscriveVoceComputo.return_value = sStRange

        res = seleziona_voce(row=10)
        self.assertEqual(res, (10, 14))
        self.mock_dialogs.Exclamation.assert_not_called()

    def test_riepilogo_quantita_non_bloccata_da_voci_registrate(self):
        """Verifica che riepilogo_quantita operi su CONTABILITA anche in presenza di voci registrate."""
        ns_sheetutils = {
            "PL": self.mock_pl,
            "LeenoUtils": self.mock_utils,
            "SheetUtils": self.mock_sheet_utils,
            "with_undo": lambda fn: fn,
            "prossimaVoce": MagicMock(),
            "cercaUltimaVoce": MagicMock(),
            "cancella_riepilogo_quantita": MagicMock(),
            "_riepilogo_quantita_attivo": MagicMock(return_value=False),
            "VALUE": 1,
            "DATETIME": 2,
            "STRING": 4,
            "FORMULA": 16,
        }
        # Mock release_ram e no_refresh
        self.mock_utils.release_ram = lambda fn: fn
        self.mock_utils.no_refresh = lambda fn: fn

        code_riepilogo = _estrai_funzione(SRC_SHEETUTILS, "riepilogo_quantita")
        exec(code_riepilogo, ns_sheetutils)
        riepilogo_quantita = ns_sheetutils["riepilogo_quantita"]

        self.mock_pl.GetModifiers.return_value = (False, False)
        oSheet = MagicMock()
        oSheet.Name = "CONTABILITA"
        self.mock_utils.getDocument.return_value.CurrentController.ActiveSheet = oSheet

        # Simula una voce che ha seleziona_voce = (10, 14) e last = 20
        ns_sheetutils["cercaUltimaVoce"].return_value = 20
        ns_sheetutils["prossimaVoce"].side_effect = [10, 25]  # prima voce 10, poi esce dal loop (> 20)
        self.mock_pl.seleziona_voce.return_value = (10, 14)

        cell_mock = MagicMock()
        cell_mock.CellStyle = 'Comp End Attributo_R'
        oSheet.getCellByPosition.return_value = cell_mock

        riepilogo_quantita()

        # Verifica che siano state scritte le intestazioni su AM3:AO3
        oSheet.getCellRangeByName.assert_any_call("AM3")
        oSheet.getCellRangeByName.assert_any_call("AN3")
        oSheet.getCellRangeByName.assert_any_call("AO3")
        # Nessun dialogo di allerta deve essere stato invocato
        self.mock_dialogs.Exclamation.assert_not_called()
        # Le celle di colonna AM (38), AN (39), AO (40) per ER=14 sono state valorizzate
        oSheet.getCellByPosition.assert_any_call(38, 14)
        oSheet.getCellByPosition.assert_any_call(39, 14)
        oSheet.getCellByPosition.assert_any_call(40, 14)




def _chiamate_in_ordine(file_path, nome_funzione):
    """[(riga, testo della chiamata)] nell'ordine di sorgente, dentro la funzione indicata."""
    src = file_path.read_text(encoding="utf-8")
    tree = ast.parse(src)
    for n in tree.body:
        if isinstance(n, ast.FunctionDef) and n.name == nome_funzione:
            chiamate = [(c.lineno, ast.unparse(c.func)) for c in ast.walk(n) if isinstance(c, ast.Call)]
            return sorted(chiamate)
    raise AssertionError(nome_funzione)


class TestAgganciControlloImpronta(unittest.TestCase):
    """I controlli devono precedere la registrazione del SAL e l'esportazione dei PDF."""

    def _prima(self, chiamate, controllo, altre):
        righe_controllo = [r for r, nome in chiamate if nome.endswith(controllo)]
        self.assertTrue(righe_controllo, "chiamata a %s mancante" % controllo)
        for altra in altre:
            righe_altra = [r for r, nome in chiamate if nome.endswith(altra)]
            self.assertTrue(righe_altra, "chiamata a %s non trovata" % altra)
            self.assertLess(min(righe_controllo), min(righe_altra), "%s deve precedere %s" % (controllo, altra))

    def test_emissione_atti_controlla_prima_di_registrare(self):
        ch = _chiamate_in_ordine(SRC_CONTAB, "EseguiContabilita")
        self._prima(ch, "sal_registrati_integri", ("GeneraLibretto", "GeneraSALFinale", "lockControllers"))

    def test_pdf_atti_controlla_prima_di_esportare(self):
        ch = _chiamate_in_ordine(SRC_CONTAB.parent / "LeenoPdf.py", "MENU_Pdf")
        self._prima(ch, "sal_registrati_integri", ("lavori.append", "_eseguiConAttesa"))


if __name__ == "__main__":
    unittest.main()
