# -*- coding: utf-8 -*-
"""
Criterio "voce registrata" su documento reale (opzionale, LEENO_TEST_UNO=1).

Le voci dei SAL registrati si riconoscono dai nomi area '_Lib_n' (vedi
LeenoContab.intervalli_registrati). Con oggetti finti non si vede cosa succede
con i libretti veri, le firme in fondo, le celle sovrascritte o un SAL annullato.

    LEENO_TEST_UNO=1 python3 -m unittest tests.test_voce_registrata_reale -v
"""
import os
import re
import unittest
import zlib
from datetime import date
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

import uno

try:
    from tests import uno_harness
    from tests.estrai_sorgente import carica
except ImportError:  # esecuzione con la cartella tests nel percorso di ricerca
    import uno_harness
    from estrai_sorgente import carica

class _DocUtilsFinto:
    """Proprieta' utente in memoria, per documento."""

    def __init__(self):
        self.proprieta = {}

    def setDocUserDefinedAttribute(self, oDoc, nome, valore):
        self.proprieta[(id(oDoc), nome)] = valore

    def getDocUserDefinedAttribute(self, oDoc, nome):
        return self.proprieta.get((id(oDoc), nome))

    def removeDocUserDefinedAttribute(self, oDoc, nome):
        self.proprieta.pop((id(oDoc), nome), None)


ROOT = Path(__file__).resolve().parent.parent
PYTHONPATH_DIR = ROOT / "src/Ultimus.oxt/python/pythonpath"
ESEMPIO = ROOT / "tests/data/LeenO_Esempio.ods"
INIZIO_VOCE = ("Comp Start Attributo", "Comp Start Attributo_R")
FINE_VOCE = ("Comp End Attributo", "Comp End Attributo_R")
COL_REG = 22  # colonna W: '#reg'


def _blocchi_voce(foglio):
    """[(riga_inizio, riga_fine)] di tutte le voci di CONTABILITA, dagli stili di colonna A."""
    cursore = foglio.createCursor()
    cursore.gotoEndOfUsedArea(False)
    ultima = cursore.RangeAddress.EndRow
    blocchi, inizio = [], None
    for r in range(ultima + 1):
        stile = foglio.getCellByPosition(0, r).CellStyle
        if stile in INIZIO_VOCE:
            inizio = r
        elif stile in FINE_VOCE and inizio is not None:
            blocchi.append((inizio, r))
            inizio = None
    return blocchi


@unittest.skipUnless(uno_harness.uno_disponibile(ESEMPIO), "serve LEENO_TEST_UNO=1 con LibreOffice e uno")
class TestVoceRegistrataReale(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.sessione = uno_harness.SessioneUno()
        cls.addClassCleanup(cls.sessione.chiudi)
        cls.sessione.avvia()
        cls.leeno_utils = MagicMock()
        cls.docutils = _DocUtilsFinto()
        cls.dialogs = MagicMock()
        cls.globali = {}
        cls.ns = cls._nuovo_ns()
        cls.n = 0

    @classmethod
    def _nuovo_ns(cls):
        '''Namespace con le funzioni compilate dal sorgente; richiamarlo di nuovo equivale al
        reloadLeenoModules() che il dispatcher esegue a ogni comando.'''
        ns = {"re": re, "uno": uno, "zlib": zlib, "date": date, "VALUE": 1, "STRING": 4, "FORMULA": 16, "HARDATTR": 32,
              "LeenoUtils": cls.leeno_utils, "DocUtils": cls.docutils, "Dialogs": cls.dialogs,
              "LeenoGlobals": SimpleNamespace(getGlobalVar=cls.globali.get, setGlobalVar=cls.globali.__setitem__)}
        carica(PYTHONPATH_DIR / "LeenoContab.py",
               ("_ultima_riga_voce", "intervalli_registrati", "sal_della_riga", "is_voce_registrata",
                "proteggi_misure_sal", "_impronte_righe", "_fmt2", "_importi_voci", "_importo_sal", "_voci_con_importo_variato", "_formatta_importo",
                "_sal_sbloccati", "_registra_correzione", "sblocca_misure_sal", "sblocca_sal", "blocca_sal",
                "_righe_sal_alterati", "registra_impronta_sal", "verifica_impronte_sal",
                "controlla_sal_registrati", "_rimuovi_libretto"),
               ("_RE_NOME_LIB", "_STILI_FINE_VOCE", "_COL_MISURE", "_TITOLO_PROTEZIONE", "_PREFISSO_IMPRONTA",
                "_PREFISSO_IMPORTO", "_PREFISSO_IMPORTI_VOCI", "_MAX_VOCI_ELENCATE", "_COL_IMPORTO",
                "_PREFISSO_CORREZIONI", "_MAX_CORREZIONI"), ns)
        ns_computo = {}
        carica(PYTHONPATH_DIR / "LeenoComputo.py", ("circoscriveVoceComputo",), (), ns_computo)
        ns["LeenoComputo"] = SimpleNamespace(circoscriveVoceComputo=ns_computo["circoscriveVoceComputo"])
        return ns

    def _doc(self):
        type(self).n += 1
        self.globali.clear()
        doc = self.sessione.apri_copia(ESEMPIO, "voce_reg%d" % self.n)
        return doc, doc.Sheets.getByName("CONTABILITA")

    def _aree(self, doc):
        nr = doc.NamedRanges
        return {n: nr.getByName(n).ReferredCells.RangeAddress
                for n in nr.ElementNames if re.fullmatch(r"_Lib_\d+", n)}

    def test_cinque_sal_con_intervalli_che_escludono_le_firme(self):
        doc, sh = self._doc()
        aree = self._aree(doc)
        intervalli = self.ns["intervalli_registrati"](sh, doc)
        self.assertEqual(sorted(i[0] for i in intervalli), [1, 2, 3, 4, 5])
        for nSal, da, a in intervalli:
            area = aree["_Lib_%d" % nSal]
            self.assertEqual(da, area.StartRow)
            self.assertLess(a, area.EndRow, "SAL %d: firme e chiusura devono restare fuori" % nSal)
            self.assertIn(sh.getCellByPosition(0, a).CellStyle, FINE_VOCE)
            # sotto l'ultima voce non ce ne sono altre fino a fine area
            self.assertFalse(any(sh.getCellByPosition(0, r).CellStyle in FINE_VOCE
                                 for r in range(a + 1, area.EndRow + 1)))

    def test_ogni_riga_di_ogni_voce_con_reg_e_registrata(self):
        """Nessuna regressione rispetto al vecchio criterio (#reg): tutte le righe delle voci."""
        doc, sh = self._doc()
        intervalli = self.ns["intervalli_registrati"](sh, doc)
        is_reg = self.ns["is_voce_registrata"]
        blocchi = _blocchi_voce(sh)
        con_reg = [b for b in blocchi if any(sh.getCellByPosition(COL_REG, r).String == "#reg"
                                              for r in range(b[0], b[1] + 1))]
        self.assertEqual(len(con_reg), len(blocchi), "nel documento di esempio tutte le voci sono registrate")
        self.assertGreater(len(con_reg), 200)
        for da, a in con_reg:
            for r in range(da, a + 1):
                self.assertTrue(is_reg(sh, r, intervalli=intervalli), "riga %d" % r)

    def test_righe_fuori_dai_libretti_e_firme_non_sono_registrate(self):
        doc, sh = self._doc()
        aree = self._aree(doc)
        intervalli = self.ns["intervalli_registrati"](sh, doc)
        is_reg = self.ns["is_voce_registrata"]
        primo = min(a.StartRow for a in aree.values())
        for r in range(0, primo):
            self.assertFalse(is_reg(sh, r, intervalli=intervalli), "prima dei libretti, riga %d" % r)
        ordinate = sorted(aree.values(), key=lambda a: a.StartRow)
        for prec, succ in zip(ordinate, ordinate[1:]):
            for r in range(prec.EndRow + 1, succ.StartRow):
                self.assertFalse(is_reg(sh, r, intervalli=intervalli), "tra due libretti, riga %d" % r)
        for nSal, _da, a in intervalli:
            fine_area = aree["_Lib_%d" % nSal].EndRow
            for r in range(a + 1, fine_area + 1):
                self.assertFalse(is_reg(sh, r, intervalli=intervalli),
                                 "firme/chiusura SAL %d, riga %d: li' si inseriscono le nuove voci" % (nSal, r))
        ultima = max(a.EndRow for a in aree.values())
        self.assertFalse(is_reg(sh, ultima + 1, intervalli=intervalli))

    def test_sovrascrivere_la_colonna_w_non_toglie_la_protezione(self):
        """Con il vecchio criterio, incollando sopra la voce il '#reg' spariva e la voce si sbloccava."""
        doc, sh = self._doc()
        blocchi = _blocchi_voce(sh)
        da, a = blocchi[10]
        sh.getCellRangeByPosition(COL_REG, da, COL_REG, a).clearContents(1 + 4 + 16)
        self.assertFalse(any(sh.getCellByPosition(COL_REG, r).String == "#reg" for r in range(da, a + 1)))
        for r in range(da, a + 1):
            self.assertTrue(self.ns["is_voce_registrata"](sh, r, oDoc=doc), "riga %d" % r)

    def test_la_protezione_segue_le_righe_se_se_ne_inseriscono_sopra(self):
        doc, sh = self._doc()
        da, a = _blocchi_voce(sh)[10]
        sh.Rows.insertByIndex(1, 3)  # tre righe sopra il primo libretto
        self.assertTrue(self.ns["is_voce_registrata"](sh, da + 3, oDoc=doc))
        self.assertTrue(self.ns["is_voce_registrata"](sh, a + 3, oDoc=doc))
        self.assertFalse(self.ns["is_voce_registrata"](sh, 1, oDoc=doc))

    def test_dopo_annulla_sal_5_le_sue_voci_tornano_modificabili(self):
        doc, sh = self._doc()
        a5 = self._aree(doc)["_Lib_5"]
        voci_sal5 = [b for b in _blocchi_voce(sh) if a5.StartRow <= b[0] <= a5.EndRow]
        self.assertGreater(len(voci_sal5), 0)
        self.ns["_rimuovi_libretto"](doc, "5")
        self.assertFalse(doc.NamedRanges.hasByName("_Lib_5"))
        intervalli = self.ns["intervalli_registrati"](sh, doc)
        self.assertEqual(sorted(i[0] for i in intervalli), [1, 2, 3, 4])
        fine_sal4 = max(a for _n, _d, a in intervalli)
        voci_dopo = [b for b in _blocchi_voce(sh) if b[0] > fine_sal4]
        self.assertEqual(len(voci_dopo), len(voci_sal5))
        for da, a in voci_dopo:
            for r in range(da, a + 1):
                self.assertFalse(self.ns["is_voce_registrata"](sh, r, intervalli=intervalli), "riga %d" % r)
        # le voci dei SAL 1-4 restano protette
        self.assertTrue(self.ns["is_voce_registrata"](sh, fine_sal4, intervalli=intervalli))

    @staticmethod
    def _tipo(sh, col, riga):
        v = sh.getCellByPosition(col, riga).Validation
        return v.Type.value, v.ErrorTitle

    def test_protezione_misure_celle_e_righe_coinvolte(self):
        doc, sh = self._doc()
        self.assertEqual(self.ns["proteggi_misure_sal"](sh, doc), 5)
        for nSal, da, a in self.ns["intervalli_registrati"](sh, doc):
            for r in (da, (da + a) // 2, a):
                for col in range(2, 9):
                    self.assertEqual(self._tipo(sh, col, r), ("CUSTOM", "Voce registrata"), (nSal, r, col))
                for col in (0, 1, 9, 11):  # numero, articolo/data, quantita': non toccate
                    self.assertNotEqual(self._tipo(sh, col, r)[0], "CUSTOM", (nSal, r, col))
            fine_area = self._aree(doc)["_Lib_%d" % nSal].EndRow
            for r in range(a + 1, fine_area + 1):  # firme e chiusura: restano libere
                self.assertNotEqual(self._tipo(sh, 5, r)[0], "CUSTOM", (nSal, r))

    def test_protezione_idempotente_e_ripristinabile_dopo_la_convalida_decimale(self):
        doc, sh = self._doc()
        proteggi = self.ns["proteggi_misure_sal"]
        proteggi(sh, doc)
        proteggi(sh, doc)
        _n, da, a = self.ns["intervalli_registrati"](sh, doc)[0]
        # la manutenzione decimale sostituisce la convalida sulle colonne E:I...
        rng = sh.getCellRangeByPosition(5, da, 8, a)
        val = rng.Validation
        val.Type = uno.Enum("com.sun.star.sheet.ValidationType", "DECIMAL")
        rng.Validation = val
        self.assertEqual(self._tipo(sh, 6, (da + a) // 2)[0], "DECIMAL")
        # ...e il nuovo passaggio di protezione la ripristina
        proteggi(sh, doc)
        self.assertEqual(self._tipo(sh, 6, (da + a) // 2), ("CUSTOM", "Voce registrata"))

    def test_protezione_non_blocca_le_scritture_da_macro(self):
        doc, sh = self._doc()
        self.ns["proteggi_misure_sal"](sh, doc)
        _n, da, a = self.ns["intervalli_registrati"](sh, doc)[0]
        cella = sh.getCellByPosition(6, (da + a) // 2)
        vecchio = cella.Formula
        cella.Value = 12345
        self.assertEqual(cella.Value, 12345)
        cella.Formula = vecchio

    def test_annulla_sal_5_toglie_la_protezione_alle_sue_voci(self):
        doc, sh = self._doc()
        self.ns["proteggi_misure_sal"](sh, doc)
        a5 = self._aree(doc)["_Lib_5"]
        voci = [b for b in _blocchi_voce(sh) if a5.StartRow <= b[0] <= a5.EndRow]
        self.ns["_rimuovi_libretto"](doc, "5")
        intervalli = self.ns["intervalli_registrati"](sh, doc)
        fine_sal4 = max(a for _n, _d, a in intervalli)
        for da, a in [b for b in _blocchi_voce(sh) if b[0] > fine_sal4]:
            for r in range(da, a + 1):
                for col in range(2, 9):
                    self.assertNotEqual(self._tipo(sh, col, r)[0], "CUSTOM", (r, col))
        self.assertEqual(self._tipo(sh, 6, fine_sal4 - 1)[0], "CUSTOM")
        self.assertGreater(len(voci), 0)

    def _registra_tutti(self, doc, sh):
        for nSal, _d, _a in self.ns["intervalli_registrati"](sh, doc):
            self.ns["registra_impronta_sal"](sh, doc, nSal)

    def test_impronta_documento_integro(self):
        doc, sh = self._doc()
        self._registra_tutti(doc, sh)
        self.assertEqual(self.ns["verifica_impronte_sal"](sh, doc), ({}, []))

    def test_impronta_rileva_modifica_incolla_e_cancellazione(self):
        doc, sh = self._doc()
        self._registra_tutti(doc, sh)
        intervalli = {n: (d, a) for n, d, a in self.ns["intervalli_registrati"](sh, doc)}
        da, a = intervalli[2]
        # riga di misura con valore in Lung. (colonna G), nel SAL 2
        riga = next(r for r in range(da, a + 1) if sh.getCellByPosition(6, r).Type.value == "VALUE")
        cella = sh.getCellByPosition(6, riga)
        vecchio = cella.Value
        cella.Value = vecchio + 1          # digitazione / incolla
        alterati, _ = self.ns["verifica_impronte_sal"](sh, doc)
        # le righe alterate sono solo del SAL 2; i SAL successivi possono variare solo nell'importo totale
        self.assertEqual({n: v for n, v in alterati.items() if v}, {2: [riga + 1]})
        self.assertTrue(all(v == [] for n, v in alterati.items() if n != 2))
        cella.Value = vecchio              # ripristino: torna integro
        self.assertEqual(self.ns["verifica_impronte_sal"](sh, doc), ({}, []))
        cella.clearContents(1 + 4 + 16)    # Canc
        alterati, _ = self.ns["verifica_impronte_sal"](sh, doc)
        self.assertEqual({n: v for n, v in alterati.items() if v}, {2: [riga + 1]})

    def test_importo_sal_coincide_con_il_totale_del_libretto(self):
        doc, sh = self._doc()
        for nSal, da, a in self.ns["intervalli_registrati"](sh, doc):
            area = self._aree(doc)["_Lib_%d" % nSal]
            totale = next(sh.getCellByPosition(15, r).Value for r in range(area.StartRow, area.EndRow + 1)
                          if sh.getCellByPosition(0, r).CellStyle == "Livello-0-scritta")
            self.assertEqual(self.ns["_importo_sal"](sh, da, a), "%.2f" % totale, "SAL %d" % nSal)

    def test_impronta_rileva_variazione_dell_importo_con_misure_invariate(self):
        doc, sh = self._doc()
        self._registra_tutti(doc, sh)
        da, a = [(d, a) for n, d, a in self.ns["intervalli_registrati"](sh, doc) if n == 2][0]
        fine = next(r for r in range(a, da - 1, -1) if sh.getCellByPosition(0, r).CellStyle in FINE_VOCE)
        cella = sh.getCellByPosition(15, fine)
        formula = cella.Formula
        cella.Value = cella.Value + 100       # sovrascrive l'importo con un valore
        self.assertEqual(self.ns["verifica_impronte_sal"](sh, doc), ({2: []}, []))
        variate = self.ns["_voci_con_importo_variato"](sh, doc, 2, da, a)
        self.assertEqual(len(variate), 1)
        inizio, originario, attuale = variate[0]
        self.assertIn(sh.getCellByPosition(0, inizio - 1).CellStyle, INIZIO_VOCE)
        self.assertEqual(round(float(attuale) - float(originario), 2), 100.0)
        cella.Formula = formula
        self.assertEqual(self.ns["verifica_impronte_sal"](sh, doc), ({}, []))

    def test_stato_di_sblocco_sopravvive_al_ricaricamento_dei_moduli(self):
        # il dispatcher ricarica i moduli a ogni comando: lo stato non puo' stare in una variabile di modulo
        doc, sh = self._doc()
        self._registra_tutti(doc, sh)
        da = [d for n, d, a in self.ns["intervalli_registrati"](sh, doc) if n == 2][0]
        self.assertTrue(self.ns["sblocca_sal"](sh, doc, 2))
        ns2 = self._nuovo_ns()                       # secondo comando, moduli ricaricati
        self.assertFalse(ns2["is_voce_registrata"](sh, da, oDoc=doc))
        self.dialogs.YesNoDialog.reset_mock()
        self.assertTrue(ns2["blocca_sal"](sh, doc))
        self.assertTrue(self._nuovo_ns()["is_voce_registrata"](sh, da, oDoc=doc))

    def test_sblocca_correggi_riblocca_su_documento_reale(self):
        doc, sh = self._doc()
        self._registra_tutti(doc, sh)
        da, a = [(d, a) for n, d, a in self.ns["intervalli_registrati"](sh, doc) if n == 2][0]
        misure = sh.getCellRangeByPosition(2, da, 8, a)
        self.assertEqual(misure.Validation.Type.value, "CUSTOM")
        self.assertTrue(self.ns["is_voce_registrata"](sh, da, oDoc=doc))
        self.assertTrue(self.ns["sblocca_sal"](sh, doc, 2))
        self.assertEqual(misure.Validation.Type.value, "ANY")
        self.assertFalse(self.ns["is_voce_registrata"](sh, da, oDoc=doc))
        fine = next(r for r in range(a, da - 1, -1) if sh.getCellByPosition(0, r).CellStyle in FINE_VOCE)
        cella = sh.getCellByPosition(15, fine)
        cella.Value = cella.Value + 100
        self.assertEqual(self.ns["verifica_impronte_sal"](sh, doc)[0].get(2), None)  # sbloccato: non controllato
        self.dialogs.YesNoDialog.reset_mock()
        self.dialogs.YesNoDialog.return_value = 0
        self.assertFalse(self.ns["blocca_sal"](sh, doc))          # rifiutato: resta sbloccato
        self.assertEqual(misure.Validation.Type.value, "ANY")
        self.dialogs.YesNoDialog.return_value = 1
        self.assertTrue(self.ns["blocca_sal"](sh, doc))           # accettato: riprotetto
        self.assertEqual(misure.Validation.Type.value, "CUSTOM")
        self.assertTrue(self.ns["is_voce_registrata"](sh, da, oDoc=doc))
        self.assertNotIn(2, self.ns["verifica_impronte_sal"](sh, doc, solo={2})[0])
        self.assertRegex(self.docutils.getDocUserDefinedAttribute(doc, "Correzioni_Lib_2"),
                         r"^\d{4}-\d{2}-\d{2} [\d.,]+ -> [\d.,]+$")

    def test_avviso_mostra_importi_originario_e_attuale_della_voce_variata(self):
        doc, sh = self._doc()
        self._registra_tutti(doc, sh)
        da, a = [(d, a) for n, d, a in self.ns["intervalli_registrati"](sh, doc) if n == 2][0]
        fine = next(r for r in range(a, da - 1, -1) if sh.getCellByPosition(0, r).CellStyle in FINE_VOCE)
        cella = sh.getCellByPosition(15, fine)
        cella.Value = cella.Value + 100
        self.dialogs.YesNoDialog.reset_mock()
        self.dialogs.YesNoDialog.return_value = 0
        self.ns["controlla_sal_registrati"](sh, doc)
        chiamata = self.dialogs.YesNoDialog.call_args[1]
        self.assertEqual(chiamata["FontName"], "Liberation Mono")
        testo = chiamata["Text"]
        self.assertIn("SAL 2: importi variati\n  Originario ", testo)
        self.assertIn("  Voce a riga ", testo)
        self.assertEqual(testo.count("Originario"), 2)

    def test_prezzo_elenco_prezzi_varia_solo_l_importo_non_le_misure(self):
        doc, sh = self._doc()
        self._registra_tutti(doc, sh)
        ep = doc.Sheets.getByName("Elenco Prezzi")
        riga_ep = next(r for r in range(3, 200) if ep.getCellByPosition(0, r).String
                       and ep.getCellByPosition(4, r).Type.value == "VALUE")
        ep.getCellByPosition(4, riga_ep).Value = ep.getCellByPosition(4, riga_ep).Value + 10
        alterati, _ = self.ns["verifica_impronte_sal"](sh, doc)
        self.assertTrue(all(v == [] for v in alterati.values()), alterati)

    def test_impronta_ignora_celle_fuori_da_c_i(self):
        doc, sh = self._doc()
        self._registra_tutti(doc, sh)
        da, a = [(d, a) for n, d, a in self.ns["intervalli_registrati"](sh, doc) if n == 1][0]
        sh.getCellByPosition(9, da + 3).String = "fuori da C:I"      # colonna J
        sh.getCellByPosition(1, da + 3).String = "fuori da C:I"      # colonna B
        self.assertEqual(self.ns["verifica_impronte_sal"](sh, doc), ({}, []))

    def test_impronta_stabile_dopo_salvataggio_e_riapertura(self):
        doc, sh = self._doc()
        prima = {n: self.ns["_impronte_righe"](sh, d, a) for n, d, a in self.ns["intervalli_registrati"](sh, doc)}
        percorso = os.path.join(self.sessione.tmp, "riaperto%d.ods" % self.n)
        url = uno.systemPathToFileUrl(percorso)
        doc.storeToURL(url, (uno.createUnoStruct("com.sun.star.beans.PropertyValue", "FilterName", 0, "calc8", 0),))
        doc2 = self.sessione.desktop.loadComponentFromURL(
            url, "_blank", 0, (uno.createUnoStruct("com.sun.star.beans.PropertyValue", "Hidden", 0, True, 0),))
        self.sessione.docs.append(doc2)
        sh2 = doc2.Sheets.getByName("CONTABILITA")
        dopo = {n: self.ns["_impronte_righe"](sh2, d, a) for n, d, a in self.ns["intervalli_registrati"](sh2, doc2)}
        self.assertEqual(prima, dopo)

    def test_annulla_sal_5_rimuove_la_sua_impronta(self):
        doc, sh = self._doc()
        self._registra_tutti(doc, sh)
        self.assertIsNotNone(self.docutils.getDocUserDefinedAttribute(doc, "Impronta_Lib_5"))
        self.assertIsNotNone(self.docutils.getDocUserDefinedAttribute(doc, "Importo_Lib_5"))
        self.assertIsNotNone(self.docutils.getDocUserDefinedAttribute(doc, "ImportiVoci_Lib_5"))
        self.ns["_rimuovi_libretto"](doc, "5")
        self.assertIsNone(self.docutils.getDocUserDefinedAttribute(doc, "Impronta_Lib_5"))
        self.assertIsNone(self.docutils.getDocUserDefinedAttribute(doc, "Importo_Lib_5"))
        self.assertIsNone(self.docutils.getDocUserDefinedAttribute(doc, "ImportiVoci_Lib_5"))
        self.assertIsNotNone(self.docutils.getDocUserDefinedAttribute(doc, "Impronta_Lib_4"))
        self.assertEqual(self.ns["verifica_impronte_sal"](sh, doc), ({}, []))

    def _carica_convalida(self, doc):
        """Funzioni di convalida decimale e inserimento righe, agganciate al documento di prova."""
        lu = MagicMock()
        lu.getDocument.return_value = doc
        su = MagicMock()

        def ultima_riga(foglio):
            cur = foglio.createCursor()
            cur.gotoEndOfUsedArea(False)
            return cur.RangeAddress.EndRow
        su.getLastUsedRow.side_effect = ultima_riga
        ns = {"uno": uno, "LeenoUtils": lu, "Dialogs": MagicMock(), "SheetUtils": su,
              "UndoContext": MagicMock(), "_gotoCella": MagicMock()}
        carica(PYTHONPATH_DIR / "LeenoValidation.py",
               ("applica_validazione_decimale", "valida_numeri_decimale",
                "_imposta_validazione_decimale_su_intervallo", "_try_unprotect_leeno_sheet",
                "_raccolta_celle_validazione_esplicita", "_uno_condition_operator_greater_equal",
                "_uno_validation_type_decimal", "_uno_validation_alert_stop"), (), ns)
        carica(PYTHONPATH_DIR / "pyleeno.py", ("copia_riga_computo",), (), ns)
        return ns, ultima_riga

    def test_nuove_voci_ricevono_la_convalida_decimale_anche_con_i_sal_protetti(self):
        """Nessuna interferenza tra protezione dei SAL e convalida decimale delle nuove voci."""
        doc, sh_cont = self._doc()
        conv, ultima_riga = self._carica_convalida(doc)
        s5 = doc.Sheets.getByName("S5")
        proteggi = self.ns["proteggi_misure_sal"]
        proteggi(sh_cont, doc)
        for nome in ("COMPUTO", "CONTABILITA"):
            sh = doc.Sheets.getByName(nome)
            riga = ultima_riga(sh) + 3
            sh.copyRange(sh.getCellByPosition(0, riga).CellAddress,
                         s5.getCellRangeByPosition(0, 22, 34, 26).RangeAddress)
            doc.CurrentController.setActiveSheet(sh)
            conv["applica_validazione_decimale"]()
            proteggi(sh_cont, doc)  # stesso ordine di autoexec_run
            for r in (riga + 2, riga + 3, riga + 4):
                for col in range(5, 9):
                    self.assertEqual(self._tipo(sh, col, r)[0], "DECIMAL", (nome, r, col))
        # i SAL registrati restano protetti
        _n, da, a = self.ns["intervalli_registrati"](sh_cont, doc)[0]
        self.assertEqual(self._tipo(sh_cont, 6, (da + a) // 2)[0], "CUSTOM")

    def test_nuove_righe_di_misura_ricevono_la_convalida_decimale(self):
        doc, sh_cont = self._doc()
        conv, _ultima = self._carica_convalida(doc)
        self.ns["proteggi_misure_sal"](sh_cont, doc)
        comp = doc.Sheets.getByName("COMPUTO")
        doc.CurrentController.setActiveSheet(comp)
        riga = next(r for r in range(5, 400) if comp.getCellByPosition(1, r).CellStyle in ("comp Art-EP", "comp Art-EP_R"))
        conv["copia_riga_computo"](riga, 2)
        for r in (riga + 1, riga + 2):
            for col in range(5, 9):
                self.assertEqual(self._tipo(comp, col, r)[0], "DECIMAL", (r, col))

    def test_nuove_righe_di_misura_in_variante(self):
        doc, sh_cont = self._doc()
        conv, _ultima = self._carica_convalida(doc)
        self.ns["proteggi_misure_sal"](sh_cont, doc)
        doc.Sheets.copyByName("COMPUTO", "VARIANTE", doc.Sheets.getCount())
        var = doc.Sheets.getByName("VARIANTE")
        doc.CurrentController.setActiveSheet(var)
        riga = next(r for r in range(5, 400) if var.getCellByPosition(1, r).CellStyle in ("comp Art-EP", "comp Art-EP_R"))
        conv["copia_riga_computo"](riga, 2)
        for r in (riga + 1, riga + 2):
            for col in range(5, 9):
                self.assertEqual(self._tipo(var, col, r)[0], "DECIMAL", (r, col))

    def test_righe_inserite_sotto_l_ultima_voce_registrata(self):
        """
        Calc fa ereditare alle righe inserite gli attributi (convalida compresa) della riga sopra.
        La copia dal template S5, con cui si crea una nuova voce, li azzera: la nuova voce non
        resta bloccata dalla protezione del SAL precedente.
        """
        doc, sh = self._doc()
        self.ns["proteggi_misure_sal"](sh, doc)
        a = max(a for _n, _d, a in self.ns["intervalli_registrati"](sh, doc))
        sh.Rows.insertByIndex(a + 1, 5)
        self.assertEqual(self._tipo(sh, 6, a + 1)[0], "CUSTOM")  # ereditata
        s5 = doc.Sheets.getByName("S5")
        sh.copyRange(sh.getCellByPosition(0, a + 1).CellAddress, s5.getCellRangeByPosition(0, 22, 34, 26).RangeAddress)
        for r in range(a + 1, a + 6):
            for col in range(2, 9):
                self.assertNotEqual(self._tipo(sh, col, r)[0], "CUSTOM", (r, col))

    def test_foglio_diverso_da_contabilita(self):
        doc, _sh = self._doc()
        computo = doc.Sheets.getByName("COMPUTO")
        self.assertFalse(self.ns["is_voce_registrata"](computo, 10, oDoc=doc))


if __name__ == "__main__":
    unittest.main()
