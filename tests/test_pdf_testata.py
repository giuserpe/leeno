# -*- coding: utf-8 -*-
"""
Test di intestazione, piè di pagina e copertina nell'esportazione PDF (LeenoPdf):
testi per documento, firme del Libretto, numero del SAL, aree dei SAL e chiamate a pdfExport.
Senza UNO: LibreOffice e i moduli di LeenO sono sostituiti da oggetti finti; il lettore di S2
e le funzioni dei segnaposto sono quelli veri, compilati dai sorgenti.
"""
import json
import os
import re
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

try:
    from tests.estrai_sorgente import FoglioFinto, carica
except ImportError:  # esecuzione con la cartella tests nel percorso di ricerca
    from estrai_sorgente import FoglioFinto, carica

ROOT = Path(__file__).resolve().parent.parent
PYTHONPATH_DIR = ROOT / "src/Ultimus.oxt/python/pythonpath"
FIRME = "L'IMPRESA\t\t\t\t\t\tIL DIRETTORE DEI LAVORI    "

S2 = {
    (1, 2): "OGGETTO:", (2, 2): "Lavori di prova",
    (1, 5): "Stazione Appaltante \u2013 Committente:", (2, 5): "Comune di Matera",
}


def _impostazioni(ps):
    """LeenoSettings finto: funzioni vere dei segnaposto e dei documenti, loadPrintSettings fisso."""
    lettore = {"LeenoUtils": SimpleNamespace(log_errore=MagicMock())}
    carica(PYTHONPATH_DIR / "SheetUtils.py", ("leggi_dato_etichettato",), ns=lettore)
    ns = carica(
        PYTHONPATH_DIR / "LeenoSettings.py",
        ("nome_file_documento", "valori_segnaposto", "sostituisci_segnaposto", "testi_predefiniti",
         "_migra_segnaposti", "_personalizzazioni", "impostazioni_documento", "senza_firme", "ha_firme", "piede_con_firme",
         "titolo_documento", "titolo_a_schermo", "testata_a_schermo"),
        ("_SEGNAPOSTI_S2", "_SEGNAPOSTI_LAVORO", "_FIRME_TESTO", "_SEGNAPOSTO_FIRME", "_PARTI_PIEDE",
         "_DOCUMENTI_STAMPA", "_DOCUMENTI_SENZA_TESTATA", "_DOCUMENTI_CON_FIRME", "_TESTI_STAMPA",
         "_TESTI_PRECEDENTI", "_ATTI_CONTABILI", "_FOGLIO_DEL_DOCUMENTO",
         "STILE_PAGINA_RAFFRONTO"),
        {"os": os, "re": re, "json": json,
         "SheetUtils": SimpleNamespace(leggi_dato_etichettato=lettore["leggi_dato_etichettato"]),
         "loadJobSettings": lambda _doc: {}})
    ns["loadPrintSettings"] = lambda _doc: dict(ps)
    ns["assegna_stile_cdp"] = MagicMock()
    ns["MARGINE_CDP"] = 1500
    return SimpleNamespace(**{k: v for k, v in ns.items() if not k.startswith("__")})


def _documento():
    s2 = FoglioFinto(S2)
    return SimpleNamespace(
        Sheets=SimpleNamespace(getByName=lambda nome: s2 if nome == "S2" else MagicMock(name=nome),
                               hasByName=lambda nome: nome == "S2"),
        getURL=lambda: "file:///W:/lavori/Prova%20Esempio.ods")


def _carica_pdf(ps=None, **extra):
    aree = carica(PYTHONPATH_DIR / "LeenoContab.py", costanti=("AREE_SAL",))["AREE_SAL"]
    ns = {
        "os": os,
        "LeenoSettings": _impostazioni(ps or {}),
        "LeenoContab": SimpleNamespace(AREE_SAL=aree),
        "LeenoUtils": SimpleNamespace(getDocument=MagicMock(), log_errore=MagicMock()),
        "LeenoPagina": MagicMock(),
        "DLG": MagicMock(),
        "LeenoSheetUtils": MagicMock(),
        "SheetUtils": MagicMock(),
        "DocUtils": MagicMock(),
        # senza copertina: la numerazione non va toccata
        "LeenoCopertine": SimpleNamespace(nome_copertina=lambda chiave: None, aggiungi_copertina=MagicMock(),
                                          preleva_avvisi=lambda: []),
        "LeenoTimbro": SimpleNamespace(preleva_avvisi=lambda: []),
    }
    ns.update(extra)
    return carica(
        PYTHONPATH_DIR / "LeenoPdf.py",
        ("prepareCover", "_tavola", "_pagineFoglio", "_pagineStampa", "_numeraSenzaCopertina", "_esportaPdfFoglio", "_indirizzoArea", "_areaElenco", "_areaAnalisi", "_areaRichiesta", "_ultimaRigaStampata", "PdfRichiestaOfferta",
         "PdfElencoPrezzi", "PdfQuadroRaffronto", "PdfComputoMetrico", "PdfVariante",
         "PdfAnalisiPrezzo", "PdfCostiManodopera", "PdfAttoSal", "_eseguiConAttesa", "_apriCartella", "MENU_Pdf"),
        ("_DOCUMENTI_SAL", "_RIGHE_VUOTE_RICHIESTA", "_MESSAGGIO_ATTESA", "_SAL_FINALE", "_NUMERI_TAVOLA"), ns)


def _area(colonna_iniziale, riga_iniziale, colonna_finale, riga_finale):
    return SimpleNamespace(StartColumn=colonna_iniziale, StartRow=riga_iniziale,
                           EndColumn=colonna_finale, EndRow=riga_finale)


class TestTestata(unittest.TestCase):
    """Le stringhe che il motore (LeenoPagina) scrive negli stili, con le funzioni vere di LeenoSettings."""

    def _testata(self, chiave, docSubst, ps=None):
        ls = _impostazioni(ps or {})
        doc = _documento()
        valori = ls.valori_segnaposto(
            doc, documento=docSubst.get("[DOCUMENTO]", ""), nSal=docSubst.get("[SAL]") or None,
            nomefile=ls.nome_file_documento(doc),
            extra={k: v for k, v in docSubst.items() if k == "[NUMERO_DOCUMENTO]"})
        testi = ls.impostazioni_documento(ls.loadPrintSettings(doc), chiave)
        return ls.testata_a_schermo(testi, valori, chiave)

    def test_computo_come_la_stampa_a_schermo(self):
        t = self._testata("COMPUTO", {"[DOCUMENTO]": "Computo Metrico", "[NUMERO_DOCUMENTO]": "1"})
        self.assertEqual(t, {
            "intSx": "\n\nCommittente: Comune di Matera", "intCenter": "Lavori di prova\n\n",
            "intDx": "\n\nComputo Metrico",
            "ppSx": "\nrealizzato con LeenO: Prova Esempio.ods", "ppCenter": "",
            "ppDx": "Pagina [PAGINA] di [PAGINE]"})

    def test_libretto_ha_le_firme_da_sole_in_fondo_e_il_numero_del_sal(self):
        t = self._testata("LIBRETTO", {"[DOCUMENTO]": "Libretto delle Misure", "[SAL]": "2"})
        self.assertEqual(t["ppCenter"], "\n" + FIRME)
        self.assertEqual(t["intDx"], "Libretto delle Misure n. 2")

    def test_le_firme_non_si_sovrappongono_a_realizzato_con_e_alle_pagine(self):
        t = self._testata("LIBRETTO", {"[DOCUMENTO]": "Libretto delle Misure", "[SAL]": "2"})
        # tutte e tre le parti hanno due righe: testo sulla prima, firme sulla seconda del centro
        self.assertEqual(t["ppSx"], "realizzato con LeenO: Prova Esempio.ods\n")
        self.assertEqual(t["ppDx"], "Pagina [PAGINA] di [PAGINE]\n")
        self.assertEqual(t["ppCenter"].split("\n"), ["", FIRME])

    def test_registro_senza_firme_salvo_scelta(self):
        docSubst = {"[DOCUMENTO]": "Registro di Contabilità", "[SAL]": "3"}
        self.assertEqual(self._testata("REGISTRO", docSubst)["ppCenter"], "")
        ps = {"documenti": json.dumps({"REGISTRO": {"ppCenter": "[FIRME]"}})}
        t = self._testata("REGISTRO", docSubst, ps)
        self.assertEqual((t["ppCenter"], t["intDx"]), ("\n" + FIRME, "Registro di Contabilità n. 3"))

    def test_libretto_senza_firme_se_l_utente_le_toglie(self):
        ps = {"documenti": json.dumps({"LIBRETTO": {"ppCenter": ""}})}
        t = self._testata("LIBRETTO", {"[DOCUMENTO]": "Libretto delle Misure"}, ps)
        self.assertEqual(t["ppCenter"], "")

    def test_firme_sotto_un_piede_su_piu_righe(self):
        ps = {"documenti": json.dumps({"LIBRETTO": {"ppSx": "riga 1\nriga 2 [FILE]", "ppCenter": "Centro [FIRME]"}})}
        t = self._testata("LIBRETTO", {"[DOCUMENTO]": "Libretto delle Misure"}, ps)
        self.assertEqual(t["ppCenter"], "Centro\n\n" + FIRME)
        self.assertEqual(t["ppCenter"].split("\n")[-1], FIRME)
        self.assertEqual(len(t["ppSx"].split("\n")), 3)
        self.assertEqual(len(t["ppDx"].split("\n")), 3)

    def test_firme_da_sole_se_il_piede_e_vuoto(self):
        ps = {"documenti": json.dumps({"LIBRETTO": {"ppSx": "", "ppDx": ""}})}  # centro: [FIRME]
        t = self._testata("LIBRETTO", {"[DOCUMENTO]": "Libretto delle Misure"}, ps)
        self.assertEqual((t["ppSx"], t["ppCenter"], t["ppDx"]), ("", FIRME, ""))

    def test_certificato_di_pagamento_senza_testata(self):
        t = self._testata("CDP", {"[DOCUMENTO]": "Certificato di Pagamento"}, {"intSx": "Mio ente"})
        self.assertEqual(set(t.values()), {""})
        self.assertEqual(len(t), 6)

    def test_personalizzazione_del_documento(self):
        ps = {"documenti": json.dumps({"ELENCO": {"ppSx": "Tavola [NUMERO_DOCUMENTO] - [DOCUMENTO]"}})}
        t = self._testata("ELENCO", {"[DOCUMENTO]": "Elenco Prezzi", "[NUMERO_DOCUMENTO]": "2"}, ps)
        self.assertEqual(t["ppSx"], "\nTavola 2 - Elenco Prezzi")

    def test_stringhe_comuni_della_versione_precedente_restano_valide(self):
        ps = {"intSx": "Ente: [COMMITTENTE]", "ppDx": "Pag. [PAGINA]"}
        t = self._testata("COMPUTO", {"[DOCUMENTO]": "Computo Metrico"}, ps)
        self.assertEqual((t["intSx"], t["ppDx"]), ("\n\nEnte: Comune di Matera", "Pag. [PAGINA]"))

    def test_firme_scritte_in_un_documento_senza_firme_predefinite(self):
        ps = {"documenti": json.dumps({"COMPUTO": {"ppSx": "realizzato con LeenO: [FILE] [FIRME]"}})}
        t = self._testata("COMPUTO", {"[DOCUMENTO]": "Computo Metrico"}, ps)
        self.assertEqual(t["ppSx"], "\nrealizzato con LeenO: Prova Esempio.ods\n")
        # tre righe a sinistra (la prima vuota dell'impaginazione): le firme sulla terza del centro
        self.assertEqual(t["ppCenter"], "\n\n" + FIRME)

    def test_titoli_degli_altri_atti_contabili(self):
        for chiave, oggetto, atteso in (
                ("REGISTRO", "Registro di Contabilità", "Registro di Contabilità n. 4"),
                ("SAL", "Stato di Avanzamento Lavori", "Stato di Avanzamento Lavori n. 4")):
            with self.subTest(chiave=chiave):
                t = self._testata(chiave, {"[DOCUMENTO]": oggetto, "[SAL]": "4"})
                self.assertEqual(t["intDx"], atteso)

    def test_il_segnaposto_firme_non_resta_nel_testo(self):
        for chiave in ("COMPUTO", "VARIANTE", "ELENCO", "ANALISI", "LIBRETTO", "REGISTRO", "SAL", "CDP"):
            with self.subTest(chiave=chiave):
                t = self._testata(chiave, {"[DOCUMENTO]": "x"})
                self.assertNotIn("[FIRME]", "".join(t.values()))

    def test_pagina_e_pagine_restano_per_i_campi_numerici(self):
        t = self._testata("COMPUTO", {"[DOCUMENTO]": "x", "[PAGINE]": "9"})
        self.assertIn("[PAGINA]", t["ppDx"])
        self.assertEqual(t["ppDx"], "Pagina [PAGINA] di [PAGINE]")


class TestEsportazione(unittest.TestCase):
    def setUp(self):
        self.doc = _documento()
        self.range_chiesti = []
        self.foglio = SimpleNamespace(
            RowPageBreaks=[SimpleNamespace(Position=p) for p in (2, 50, 100, 150, 200)],
            getCellRangeByPosition=lambda *a: (self.range_chiesti.append(a)
                                               or SimpleNamespace(RangeAddress=_area(*a))))
        def foglio(nome):
            if nome == "S2":
                return FoglioFinto(S2)
            self.foglio.Name = nome  # un solo foglio finto: porta il nome dell'ultimo richiesto
            return self.foglio
        self.doc.Sheets = SimpleNamespace(getByName=foglio, hasByName=lambda nome: nome == "S2")
        self.prepareCover = MagicMock()
        self.sheet_utils = MagicMock()
        self.sheet_utils.getLastUsedRow.return_value = 120
        self.ns = _carica_pdf(SheetUtils=self.sheet_utils)
        self.ns["prepareCover"] = self.prepareCover  # sostituisce la funzione vera compilata dal sorgente
        self.ns["LeenoUtils"].getDocument.return_value = self.doc
        self.pagina = self.ns["LeenoPagina"]
        # le aree di stampa sono quelle vere di LeenoPagina (le stesse di MENU_sistema_pagine)
        vero = carica(PYTHONPATH_DIR / "LeenoPagina.py", ("area_stampa",), ("_FOGLI_CON_TITOLI", "_RIGA_TITOLI"),
                      {"SheetUtils": self.sheet_utils, "LeenoUtils": MagicMock(), "LS": MagicMock(), "uno": MagicMock()})
        self.pagina.area_stampa.side_effect = vero["area_stampa"]
        self.sbianca = self.ns["LeenoSheetUtils"].SbiancaCellePrintArea

    def _argomenti_pdfexport(self):
        (args, _kw), = self.sheet_utils.pdfExport.call_args_list
        return args

    def _applica_stili(self, nome_stile, foglio):
        """Esegue la funzione degli stili passata a pdfExport su una copia finta e ritorna (stile, copia)."""
        applicaStili = self._argomenti_pdfexport()[3]
        stile = SimpleNamespace(DisplayName=nome_stile)
        copia = MagicMock()
        copia.StyleFamilies.getByName.return_value.getByName.return_value = stile
        applicaStili(copia, [nome_stile])
        (args, _), = self.pagina.applica_stile_pagina.call_args_list
        self.assertEqual(args[0], self.doc)
        self.assertIs(args[1], stile)
        self.assertEqual(args[2], foglio)
        self.assertIs(args[4], copia)
        return args[3]

    def test_elenco_prezzi(self):
        self.ns["PdfElencoPrezzi"](os.path.join("cartella", ""), 3)
        oDoc, fogli, dest, applicaStili, cover, aree = self._argomenti_pdfexport()
        self.assertEqual(dest, os.path.join("cartella", "03-ElencoPrezzi.pdf"))
        self.assertEqual(fogli, [self.foglio])
        # colonne fino alla G e righe da 2 a ultima - 1, come set_area_stampa (MENU_sistema_pagine)
        self.assertEqual(aree, {"Elenco Prezzi": _area(0, 2, 6, 119)})
        self.pagina.contesto_stampa.assert_called_once_with(
            self.doc, None, {"[NUMERO_DOCUMENTO]": "03"}, "Elenco Prezzi")
        self._applica_stili("PageStyle_Elenco Prezzi", "Elenco Prezzi")

    def test_computo_metrico(self):
        self.ns["PdfComputoMetrico"]("c", 1)
        self.pagina.contesto_stampa.assert_called_once_with(self.doc, None, {"[NUMERO_DOCUMENTO]": "01"}, None)
        ctx = self._applica_stili("PageStyle_COMPUTO_A4", "COMPUTO")
        self.assertIs(ctx, self.pagina.contesto_stampa.return_value)

    def _prepara_copia(self):
        preparaCopia = self._argomenti_pdfexport()[3]
        copia = MagicMock()
        preparaCopia(copia, ["PageStyle_COMPUTO_A4"])
        return copia

    def test_fondo_bianco_sulla_copia_per_il_foglio_esportato(self):
        self.ns["PdfComputoMetrico"]("c", 1)
        copia = self._prepara_copia()
        copia.Sheets.getByName.assert_called_once_with("COMPUTO")
        self.sbianca.assert_called_once_with(copia.Sheets.getByName.return_value, conservaAltezze=True)

    def test_fondo_bianco_predefinito_attivo_e_disattivabile(self):
        self.ns["PdfElencoPrezzi"]("c", 1, False)
        self._prepara_copia()
        self.sbianca.assert_not_called()
        self.sheet_utils.pdfExport.reset_mock()
        self.ns["PdfElencoPrezzi"]("c", 1)
        self._prepara_copia()
        self.sbianca.assert_called_once()

    def test_fondo_bianco_negli_atti_contabili(self):
        self._atto("SAL", 3, ["_SAL_3"])
        self.ns["PdfAttoSal"]("c", 5, "SAL", 3, self.doc, False)
        self.sbianca.assert_not_called()

    def test_quadro_di_raffronto_a4_orizzontale_fino_alla_colonna_z(self):
        self.ns["PdfQuadroRaffronto"](os.path.join("cartella", ""), 4)
        oDoc, fogli, dest, preparaCopia, cover, aree = self._argomenti_pdfexport()
        self.assertEqual(dest, os.path.join("cartella", "04-QuadroRaffronto.pdf"))
        self.assertEqual(aree, {"Elenco Prezzi": _area(0, 2, 25, 120)})
        self.pagina.contesto_stampa.assert_called_once_with(
            self.doc, None, {"[NUMERO_DOCUMENTO]": "04"}, "Quadro di Raffronto")
        copia = MagicMock()
        foglio_copia = copia.Sheets.getByName.return_value
        foglio_copia.PageStyle = "PageStyle_Elenco Prezzi"
        preparaCopia(copia, ["PageStyle_Elenco Prezzi"])
        # nuovo stile orizzontale ricavato da quello dell'Elenco e assegnato al foglio della copia
        self.sheet_utils.copiaStilePaginaOrizzontale.assert_called_once_with(
            copia, "PageStyle_Elenco Prezzi", "PageStyle_Raffronto_A4")
        self.assertEqual(foglio_copia.PageStyle, "PageStyle_Raffronto_A4")
        # il motore lavora solo sullo stile orizzontale, con il foglio Elenco Prezzi
        (args, _), = self.pagina.applica_stile_pagina.call_args_list
        self.assertEqual(args[2], "Elenco Prezzi")
        self.assertIs(args[4], copia)

    # --- formato, impaginazione e altezza righe sulla copia

    def _copia_preparata(self, stili=("PageStyle_COMPUTO_A4",)):
        preparaCopia = self._argomenti_pdfexport()[3]
        copia = MagicMock()
        stile = copia.StyleFamilies.getByName.return_value.getByName.return_value
        preparaCopia(copia, list(stili))
        return copia, copia.Sheets.getByName.return_value, stile

    def test_ogni_elaborato_e_a4_verticale(self):
        for nome, fn in (("COMPUTO", "PdfComputoMetrico"), ("ELENCO", "PdfElencoPrezzi"), ("VARIANTE", "PdfVariante"),
                         ("ANALISI", "PdfAnalisiPrezzo"), ("COSTI", "PdfCostiManodopera")):
            with self.subTest(nome):
                self.sheet_utils.pdfExport.reset_mock()
                self.pagina.imposta_a4.reset_mock()
                self.ns[fn]("c", 1)
                copia, nSheet, stile = self._copia_preparata()
                self.pagina.imposta_a4.assert_called_once_with(stile, False)

    def test_solo_il_quadro_di_raffronto_e_a4_orizzontale(self):
        self.ns["PdfQuadroRaffronto"]("c", 7)
        copia, nSheet, stile = self._copia_preparata(("PageStyle_Elenco Prezzi",))
        self.pagina.imposta_a4.assert_called_once_with(stile, True)

    def test_aree_e_salti_pagina_come_menu_sistema_pagine(self):
        casi = (("PdfComputoMetrico", None, False), ("PdfVariante", None, False), ("PdfCostiManodopera", None, False),
                ("PdfElencoPrezzi", False, False), ("PdfQuadroRaffronto", True, False), ("PdfAnalisiPrezzo", None, True))
        for fn, raffronto, analisi in casi:
            with self.subTest(fn):
                self.sheet_utils.pdfExport.reset_mock()
                self.pagina.configura_area_stampa.reset_mock()
                self.pagina.imposta_interruzioni_analisi.reset_mock()
                self.ns[fn]("c", 1)
                copia, nSheet, _ = self._copia_preparata(("PageStyle_Elenco Prezzi",))
                self.pagina.configura_area_stampa.assert_called_once_with(nSheet, raffronto, self.doc)
                self.assertEqual(self.pagina.imposta_interruzioni_analisi.called, analisi)

    def test_lista_delle_lavorazioni_e_atti_contabili_non_riconfigurano_l_area(self):
        self.ns["PdfRichiestaOfferta"]("c", 4)
        self._copia_preparata()
        self.pagina.configura_area_stampa.assert_not_called()
        self.sheet_utils.pdfExport.reset_mock()
        self._atto("SAL", 3, ["_SAL_3"])
        self._copia_preparata()
        self.pagina.configura_area_stampa.assert_not_called()  # le pagine degli atti emessi non si toccano

    def test_altezza_righe_adattata_sulla_copia_dopo_l_impaginazione_e_prima_del_fondo_bianco(self):
        ordine = []
        self.pagina.configura_area_stampa.side_effect = lambda *a: ordine.append("area")
        self.ns["LeenoSheetUtils"].adattaAltezzaRiga.side_effect = lambda *a, **k: ordine.append("altezza")
        self.sbianca.side_effect = lambda *a, **k: ordine.append("sfondo")
        self.ns["PdfComputoMetrico"]("c", 1)
        copia, nSheet, _ = self._copia_preparata()
        self.ns["LeenoSheetUtils"].adattaAltezzaRiga.assert_called_once_with(nSheet, all=True)
        self.assertEqual(ordine, ["area", "altezza", "sfondo"])

    def test_gli_atti_contabili_conservano_altezze_e_salti_pagina_dell_emissione(self):
        for tipo in ("Libretto", "Registro", "SAL", "CdP"):
            with self.subTest(tipo):
                self.sheet_utils.pdfExport.reset_mock()
                self.ns["LeenoSheetUtils"].adattaAltezzaRiga.reset_mock()
                self._atto(tipo, 3, [self.ns["LeenoContab"].AREE_SAL[tipo][1] + "3"])
                self._copia_preparata()
                self.ns["LeenoSheetUtils"].adattaAltezzaRiga.assert_not_called()

    def test_il_cdp_non_ripete_la_riga_segue_cdp_in_ogni_pagina(self):
        self._atto("CdP", 3, [self.ns["LeenoContab"].AREE_SAL["CdP"][1] + "3"])
        preparaCopia = self._argomenti_pdfexport()[3]
        copia = MagicMock()
        nSheet = copia.Sheets.getByName.return_value
        nSheet.getPrintTitleRows.return_value = True
        preparaCopia(copia, ["PageStyle_COMPUTO_A4"])
        nSheet.setPrintTitleRows.assert_called_once_with(False)

    def test_gli_altri_atti_mantengono_le_righe_da_ripetere(self):
        self._atto("Libretto", 3, [self.ns["LeenoContab"].AREE_SAL["Libretto"][1] + "3"])
        copia, nSheet, _ = self._copia_preparata()
        nSheet.setPrintTitleRows.assert_not_called()

    def _copia_con_copertina(self, ordine=None):
        """Copia di stampa con copertina e foglio da 17 pagine di stampa (area dichiarata)."""
        ordine = [] if ordine is None else ordine
        self.ns["LeenoCopertine"] = SimpleNamespace(nome_copertina=lambda chiave: "cP_Cop_Computo",
                                                    aggiungi_copertina=MagicMock(), preleva_avvisi=lambda: [])
        self.ns["LeenoSheetUtils"].adattaAltezzaRiga.side_effect = lambda *a, **k: ordine.append("altezza")
        self.ns["PdfComputoMetrico"]("c", 1)
        preparaCopia = self._argomenti_pdfexport()[3]
        copia = MagicMock()
        cover = MagicMock()
        nSheet = MagicMock()
        nSheet.Name = "COMPUTO"
        nSheet.getPrintAreas.return_value = (_area(0, 2, 41, 119),)
        copia.Sheets.getByName.side_effect = lambda n: cover if n == "cP_Cop_Computo" else nSheet
        copia.Sheets.__iter__ = lambda self: iter([cover, nSheet])
        copia.getRendererCount.side_effect = lambda zona, opz: 17
        preparaCopia(copia, ["PageStyle_COMPUTO_A4"])
        return copia, cover, nSheet

    def test_con_la_copertina_il_totale_pagine_e_quello_del_foglio_dal_motore_di_stampa(self):
        ordine = []
        self.sheet_utils.replaceText.side_effect = lambda *a: ordine.append("pagine")
        copia, cover, nSheet = self._copia_con_copertina(ordine)
        self.sheet_utils.replaceText.assert_called_once_with(cover, {"[PAGINE]": "17"})
        self.assertEqual(ordine, ["altezza", "pagine"])  # a layout definitivo
        # il totale e' un testo e la numerazione riparte da 1: la copertina non conta
        ctx2 = self.pagina.applica_stile_pagina.call_args_list[-1][0][3]
        self.assertEqual(ctx2["extra"]["[PAGINE]"], "17")
        stile = copia.StyleFamilies.getByName.return_value.getByName.return_value
        self.assertEqual(stile.FirstPageNumber, 1)

    def test_senza_copertina_la_numerazione_resta_automatica(self):
        self.ns["PdfComputoMetrico"]("c", 1)
        copia, nSheet, stile = self._copia_preparata()
        copia.getRendererCount.assert_not_called()

    def test_la_copertina_riceve_il_segnaposto_pagine_intatto(self):
        self.ns["PdfComputoMetrico"]("c", 1)
        coverBuilder = self._argomenti_pdfexport()[4]
        self.ns["prepareCover"] = MagicMock(return_value=True)
        coverBuilder(self.doc, MagicMock())
        self.assertEqual(self.ns["prepareCover"].call_args[0][2]["[PAGINE]"], "[PAGINE]")

    def test_un_errore_nell_altezza_righe_non_ferma_il_pdf(self):
        self.ns["LeenoSheetUtils"].adattaAltezzaRiga.side_effect = RuntimeError("x")
        self.ns["PdfComputoMetrico"]("c", 1)
        copia, nSheet, _ = self._copia_preparata()
        self.sbianca.assert_called_once_with(nSheet, conservaAltezze=True)
        self.ns["LeenoUtils"].log_errore.assert_called()

    def test_solo_l_elenco_prezzi_riempie_la_larghezza_della_pagina(self):
        for fn, atteso in (("PdfElencoPrezzi", True), ("PdfQuadroRaffronto", False), ("PdfComputoMetrico", False),
                           ("PdfVariante", False), ("PdfAnalisiPrezzo", False)):
            with self.subTest(fn):
                self.sheet_utils.pdfExport.reset_mock()
                self.pagina.riempi_larghezza.reset_mock()
                self.ns[fn]("c", 1)
                copia, nSheet, stile = self._copia_preparata(("PageStyle_Elenco Prezzi",))
                if atteso:
                    self.pagina.riempi_larghezza.assert_called_once_with(nSheet, stile)
                else:
                    self.pagina.riempi_larghezza.assert_not_called()

    def test_la_larghezza_si_adatta_prima_dell_altezza_righe(self):
        ordine = []
        self.pagina.riempi_larghezza.side_effect = lambda *a: ordine.append("larghezza")
        self.ns["LeenoSheetUtils"].adattaAltezzaRiga.side_effect = lambda *a, **k: ordine.append("altezza")
        self.ns["PdfElencoPrezzi"]("c", 2)
        self._copia_preparata(("PageStyle_Elenco Prezzi",))
        self.assertEqual(ordine, ["larghezza", "altezza"])  # una descrizione piu' larga va a capo meno

    def test_i_numeri_di_tavola_vengono_dalla_costante_fissa(self):
        sorgente = (PYTHONPATH_DIR / "LeenoPdf.py").read_text(encoding="utf-8")
        self.assertNotIn("es['np", sorgente)
        self.assertNotIn("_EXPORTNPDEFAULT", sorgente)

    def test_variante_segue_le_colonne_visibili(self):
        self.ns["PdfVariante"](os.path.join("c", ""), 9)
        oDoc, fogli, dest, preparaCopia, cover, aree = self._argomenti_pdfexport()
        self.assertEqual(dest, os.path.join("c", "09-Variante.pdf"))
        self.assertIsNone(aree)
        self.pagina.contesto_stampa.assert_called_once_with(self.doc, None, {"[NUMERO_DOCUMENTO]": "09"}, None)
        self._applica_stili("PageStyle_COMPUTO_A4", "VARIANTE")

    def test_analisi_di_prezzo_area_a_g(self):
        self.ns["PdfAnalisiPrezzo"](os.path.join("c", ""), 10)
        oDoc, fogli, dest, preparaCopia, cover, aree = self._argomenti_pdfexport()
        self.assertEqual(dest, os.path.join("c", "10-AnalisiPrezzo.pdf"))
        self.assertEqual(aree, {"Analisi di Prezzo": _area(0, 1, 6, 119)})
        self._applica_stili("PageStyle_Analisi di Prezzo", "Analisi di Prezzo")

    def _prepara_copia_mdo(self, chiamata):
        chiamata()
        copia = MagicMock()
        self.sheet_utils.getLastUsedRow.return_value = 77
        self._argomenti_pdfexport()[3](copia, ["PageStyle_COMPUTO_A4"])
        return copia

    def test_costi_manodopera_applica_la_vista_alla_copia(self):
        copia = self._prepara_copia_mdo(lambda: self.ns["PdfCostiManodopera"]("c", 3))
        copia.Sheets.getByName.assert_any_call("COMPUTO")
        self.ns["LeenoSheetUtils"].vista_manodopera.assert_called_once_with(
            copia.Sheets.getByName.return_value, 77)
        self.pagina.contesto_stampa.assert_called_once_with(
            self.doc, None, {"[NUMERO_DOCUMENTO]": "03"}, "Incidenza MdO")
        self.assertTrue(self._argomenti_pdfexport()[2].endswith("03-CostiManodopera.pdf"))

    def test_costi_manodopera_della_variante(self):
        copia = self._prepara_copia_mdo(lambda: self.ns["PdfCostiManodopera"]("c", 11, True, "VARIANTE"))
        copia.Sheets.getByName.assert_any_call("VARIANTE")
        self.ns["LeenoSheetUtils"].vista_manodopera.assert_called_once()
        self.pagina.contesto_stampa.assert_called_once_with(
            self.doc, None, {"[NUMERO_DOCUMENTO]": "11"}, "Incidenza MdO (Variante)")
        self.assertTrue(self._argomenti_pdfexport()[2].endswith("11-CostiManodopera_Variante.pdf"))

    def test_computo_e_variante_non_applicano_la_vista_manodopera(self):
        for chiamata in (lambda: self.ns["PdfComputoMetrico"]("c", 1), lambda: self.ns["PdfVariante"]("c", 9)):
            self.sheet_utils.pdfExport.reset_mock()
            self._prepara_copia_mdo(chiamata)
        self.ns["LeenoSheetUtils"].vista_manodopera.assert_not_called()

    def _copia_con_interruzioni(self, interruzioni):
        copia = MagicMock()
        foglio = copia.Sheets.getByName.return_value
        foglio.RowPageBreaks = [SimpleNamespace(Position=p) for p in interruzioni]
        foglio.getCellRangeByPosition.side_effect = lambda *a: SimpleNamespace(RangeAddress=_area(*a))
        self._argomenti_pdfexport()[3](copia, ["PageStyle_COMPUTO_A4"])
        return copia, foglio

    def test_richiesta_offerta_colonne_a_h_e_dieci_righe_vuote(self):
        self.ns["PdfRichiestaOfferta"](os.path.join("c", ""), 12)
        oDoc, fogli, dest, preparaCopia, cover, aree = self._argomenti_pdfexport()
        self.assertEqual(dest, os.path.join("c", "12-RichiestaOfferta.pdf"))
        self.assertEqual(aree, {"Richiesta offerta": _area(0, 0, 7, 130)})
        self.pagina.contesto_stampa.assert_called_once_with(
            self.doc, None, {"[NUMERO_DOCUMENTO]": "12"}, "Lista delle Lavorazioni e Forniture")
        self._copia_con_interruzioni([50, 100])
        (args, _), = self.pagina.applica_stile_pagina.call_args_list
        self.assertEqual(args[2], "Richiesta offerta")

    def test_richiesta_offerta_toglie_l_ultima_pagina_di_sole_righe_vuote(self):
        self.ns["PdfRichiestaOfferta"]("c", 12)
        copia, foglio = self._copia_con_interruzioni([50, 100, 125])
        self.assertEqual(foglio.PrintAreas, (_area(0, 0, 7, 124),))

    def test_richiesta_offerta_mantiene_l_area_se_l_ultima_pagina_ha_contenuto(self):
        self.ns["PdfRichiestaOfferta"]("c", 12)
        for interruzioni in ([50, 100], []):
            self.sheet_utils.pdfExport.reset_mock()
            self.ns["PdfRichiestaOfferta"]("c", 12)
            copia, foglio = self._copia_con_interruzioni(interruzioni)
            self.assertIsInstance(foglio.PrintAreas, MagicMock)  # non assegnata

    def test_altri_documenti_non_tagliano_l_area(self):
        self.ns["PdfAnalisiPrezzo"]("c", 10)
        copia, foglio = self._copia_con_interruzioni([50, 500])
        self.assertIsInstance(foglio.PrintAreas, MagicMock)

    def test_elenco_prezzi_resta_verticale(self):
        self.ns["PdfElencoPrezzi"]("c", 1)
        self._argomenti_pdfexport()[3](MagicMock(), ["PageStyle_Elenco Prezzi"])
        self.sheet_utils.copiaStilePaginaOrizzontale.assert_not_called()

    def test_pagine_nella_copertina_dopo_la_testata(self):
        self.ns["PdfComputoMetrico"]("c", 1)
        cover = self._argomenti_pdfexport()[4]
        cover("documento", "nuovo")
        (args, _), = self.prepareCover.call_args_list
        self.assertEqual(args[:2], ("documento", "nuovo"))
        self.assertEqual(args[2]["[PAGINE]"], "[PAGINE]")  # il numero reale si legge dalla copia, a layout definitivo
        self.assertEqual(args[2]["[DOCUMENTO]"], "Computo Metrico")
        self.assertEqual(args[2]["[NUMERO_DOCUMENTO]"], "01")

    def _atto(self, tipo, nSal, aree_presenti):
        area = SimpleNamespace(StartRow=10, EndRow=149, StartColumn=0, EndColumn=3)
        nomi = {n: SimpleNamespace(ReferredCells=SimpleNamespace(RangeAddress=area)) for n in aree_presenti}
        self.doc.NamedRanges = SimpleNamespace(hasByName=lambda n: n in nomi, getByName=lambda n: nomi[n])
        return self.ns["PdfAttoSal"]("c", 5, tipo, nSal, self.doc), area

    def test_libretto_del_sal(self):
        esito, area = self._atto("Libretto", 2, ["_Lib_2"])
        self.assertTrue(esito)
        oDoc, fogli, dest, applicaStili, cover, aree = self._argomenti_pdfexport()
        self.assertEqual(dest, os.path.join("c", "05-LibrettoMisure_SAL2.pdf"))
        self.assertEqual(aree, {"CONTABILITA": area})
        self.assertEqual(area.EndColumn, 11)
        self.pagina.contesto_stampa.assert_called_once_with(self.doc, 2, {"[NUMERO_DOCUMENTO]": "05"}, None)
        self._applica_stili("Page_Style_Libretto_Misure2", "CONTABILITA")

    def test_altri_atti_contabili(self):
        for tipo, prefisso, file, colonna in (
                ("Registro", "_Reg_", "RegistroContabilita_SAL4.pdf", 9),
                ("SAL", "_SAL_", "SAL_SAL4.pdf", 5),
                ("CdP", "_CdP_", "CertificatoPagamento_SAL4.pdf", 5)):
            with self.subTest(tipo=tipo):
                self.sheet_utils.pdfExport.reset_mock()
                self.pagina.contesto_stampa.reset_mock()
                esito, area = self._atto(tipo, 4, [prefisso + "4"])
                self.assertTrue(esito)
                args = self._argomenti_pdfexport()
                self.assertEqual(args[2], os.path.join("c", "05-" + file))
                self.assertEqual(self.pagina.contesto_stampa.call_args[0][1], 4)
                self.assertEqual(area.EndColumn, colonna)

    def test_area_del_sal_mancante(self):
        esito, _ = self._atto("Libretto", 9, ["_Lib_1"])
        self.assertFalse(esito)
        self.sheet_utils.pdfExport.assert_not_called()


class TestUltimaRigaStampata(unittest.TestCase):
    def test_ultima_pagina_solo_vuota_si_toglie(self):
        # contenuto fino alla riga 120, area fino alla 130, nuova pagina alla 125: righe 125-130 vuote
        self.assertEqual(_ultima_riga(120, 130, [50, 100, 125]), 124)

    def test_ultima_pagina_con_contenuto_si_tiene(self):
        self.assertEqual(_ultima_riga(120, 130, [50, 100]), 130)

    def test_nessuna_interruzione(self):
        self.assertEqual(_ultima_riga(120, 130, []), 130)

    def test_interruzioni_oltre_l_area_ignorate(self):
        self.assertEqual(_ultima_riga(120, 130, [50, 100, 140]), 130)

    def test_interruzione_sull_ultima_riga_occupata_tiene_la_pagina(self):
        self.assertEqual(_ultima_riga(120, 130, [50, 120]), 130)

    def test_pagina_che_inizia_subito_dopo_l_ultima_occupata_si_toglie(self):
        self.assertEqual(_ultima_riga(120, 130, [50, 121]), 120)


def _ultima_riga(ultimaOccupata, ultimaArea, interruzioni):
    return _carica_pdf()["_ultimaRigaStampata"](ultimaOccupata, ultimaArea, interruzioni)


class TestTavolaADueCifre(unittest.TestCase):
    def test_numeri_a_una_cifra_diventano_a_due(self):
        tavola = _carica_pdf()["_tavola"]
        self.assertEqual([tavola(n) for n in (1, "3", " 7 ", 10, "11", "012")], ["01", "03", "07", "10", "11", "012"])

    def test_testo_non_numerico_resta_com_e(self):
        self.assertEqual(_carica_pdf()["_tavola"]("A1"), "A1")


class TestSalFinale(unittest.TestCase):
    def setUp(self):
        self.doc = _documento()
        area = SimpleNamespace(StartRow=300, EndRow=340, StartColumn=0, EndColumn=3)
        self.area = area
        self.doc.NamedRanges = SimpleNamespace(
            hasByName=lambda n: n == "_SAL_FINALE",
            getByName=lambda n: SimpleNamespace(ReferredCells=SimpleNamespace(RangeAddress=area)))
        self.sheet_utils = MagicMock()
        self.ns = _carica_pdf(SheetUtils=self.sheet_utils)
        self.ns["LeenoContab"].ultimo_sal = MagicMock(return_value=["1", "2", "3"])
        self.ns["LeenoContab"].AREE_SAL = {"SAL": ("SAL", "_SAL_", 5), "Libretto": ("CONTABILITA", "_Lib_", 11)}
        self.ns["LeenoUtils"].getDocument.return_value = self.doc
        self.doc.Sheets = SimpleNamespace(getByName=lambda n: SimpleNamespace(RowPageBreaks=[]),
                                          hasByName=lambda n: n == "S2")

    def test_stato_finale_dall_area_sal_finale_numerato_come_ultimo_sal_piu_uno(self):
        self.assertTrue(self.ns["PdfAttoSal"]("c", 10, "SAL", self.ns["_SAL_FINALE"], self.doc))
        (args, _), = self.sheet_utils.pdfExport.call_args_list
        self.assertEqual(args[2], os.path.join("c", "10-SAL_FINALE.pdf"))
        self.assertEqual(args[5], {"SAL": self.area})
        self.assertEqual(self.area.EndColumn, 5)
        self.ns["LeenoPagina"].contesto_stampa.assert_called_once_with(
            self.doc, 4, {"[NUMERO_DOCUMENTO]": "10"}, None)

    def test_gli_altri_atti_non_hanno_la_versione_finale(self):
        self.assertFalse(self.ns["PdfAttoSal"]("c", 8, "Libretto", self.ns["_SAL_FINALE"], self.doc))
        self.sheet_utils.pdfExport.assert_not_called()

    def test_stato_finale_non_emesso(self):
        self.doc.NamedRanges = SimpleNamespace(hasByName=lambda n: False)
        self.assertFalse(self.ns["PdfAttoSal"]("c", 10, "SAL", self.ns["_SAL_FINALE"], self.doc))


class TestAttesa(unittest.TestCase):
    """Avanzamento della produzione dei PDF nella barra di stato: sempre chiuso alla fine."""

    def setUp(self):
        self.ns = _carica_pdf()
        self.leeno_utils = self.ns["LeenoUtils"]
        self.indicator = self.leeno_utils.getDocument.return_value.getCurrentController.return_value.getStatusIndicator.return_value

    def test_indicatore_aperto_con_il_numero_di_lavori_e_chiuso_alla_fine(self):
        eseguiti = []
        fallite = self.ns["_eseguiConAttesa"]([("A", lambda: eseguiti.append("A")), ("B", lambda: eseguiti.append("B"))])
        self.assertEqual((eseguiti, fallite), (["A", "B"], []))
        self.indicator.start.assert_called_once_with(
            "L'operazione potrebbe richiedere qualche minuto. Elaborati in fase di generazione...", 2)
        self.indicator.end.assert_called_once_with()

    def test_testo_e_avanzamento_per_ogni_elaborato(self):
        testi = []
        valori = []

        def lavoro():
            testi.append(self.indicator.Text)
            valori.append(self.indicator.Value)
        self.ns["_eseguiConAttesa"]([("Elenco Prezzi", lavoro), ("Variante", lavoro)])
        self.assertEqual(testi, ["Esportazione PDF 1 di 2: Elenco Prezzi...", "Esportazione PDF 2 di 2: Variante..."])
        self.assertEqual(valori, [0, 1])
        self.assertEqual(self.indicator.Value, 2)  # finito

    def test_nessuna_finestra_modale_ne_thread(self):
        self.ns["_eseguiConAttesa"]([("A", lambda: None)])
        self.ns["DLG"].assert_not_called()
        self.assertEqual(self.ns["DLG"].mock_calls, [])

    def test_errore_o_esito_falso_segnalati_e_indicatore_chiuso(self):
        def guasto():
            raise RuntimeError("x")
        fallite = self.ns["_eseguiConAttesa"]([("A", guasto), ("B", lambda: False), ("C", lambda: True)])
        self.assertEqual(fallite, ["A", "B"])
        self.indicator.end.assert_called_once_with()
        self.leeno_utils.log_errore.assert_called_once()

    def test_indicatore_chiuso_anche_se_il_lavoro_solleva_un_errore_non_gestito(self):
        class Fatale(BaseException):
            pass

        def fatale():
            raise Fatale()
        with self.assertRaises(Fatale):
            self.ns["_eseguiConAttesa"]([("A", fatale)])
        self.indicator.end.assert_called_once_with()

    def test_senza_indicatore_i_lavori_si_eseguono_lo_stesso(self):
        self.leeno_utils.getDocument.return_value.getCurrentController.return_value.getStatusIndicator.return_value = None
        eseguiti = []
        fallite = self.ns["_eseguiConAttesa"]([("A", lambda: eseguiti.append(1))])
        self.assertEqual((eseguiti, fallite), ([1], []))


class TestAvvisiEsportazione(unittest.TestCase):
    """MENU_Pdf avvisa all'avvio che ci vorra' tempo e a conclusione, con Dialogs.Info."""

    def _menu(self, lavori, fallite=(), avvisi_timbro=()):
        import collections
        ordine = []
        dialogs = MagicMock()
        dialogs.Info.side_effect = lambda **k: ordine.append(("Info", k["Text"]))
        dialogs.Exclamation.side_effect = lambda **k: ordine.append(("Exclamation", k["Text"]))
        oDlg = MagicMock()
        oDlg.execute.return_value = 1
        oDlg.getModel.return_value.getByName.return_value.Text = "W:/pdf"
        oDlg.getControl.return_value.getSelectedItem.return_value = 0
        es = collections.defaultdict(bool, lavori)
        contab = SimpleNamespace(AREE_SAL={}, ultimo_sal=lambda: 5, sal_finale_emesso=lambda d: False)
        ns = _carica_pdf(Dialogs=dialogs, loadExportSettings=lambda d: es, storeExportSettings=lambda d, e: None,
                         PdfDialog=lambda *a: (oDlg, MagicMock()), _leggiImpostazioniExport=lambda *a: es,
                         LeenoContab=contab, LeenoTimbro=SimpleNamespace(preleva_avvisi=lambda: list(avvisi_timbro)))
        ns["_apriCartella"] = lambda cartella: ordine.append(("apre", cartella))
        ns["_eseguiConAttesa"] = lambda l: ordine.append(("lavori", [n for n, _ in l])) or list(fallite)
        ns["MENU_Pdf"]()
        return ordine

    def test_avviso_all_avvio_prima_dei_lavori_e_a_conclusione_dopo(self):
        ordine = self._menu({"cbAnalisi": True, "cbElencoPrezzi": True})
        self.assertEqual([o[0] for o in ordine], ["Info", "lavori", "Info", "apre"])
        self.assertEqual(ordine[3][1], "W:/pdf")
        self.assertIn("2 elaborati", ordine[0][1])
        self.assertIn("qualche minuto", ordine[0][1])
        self.assertIn("completata", ordine[2][1])
        self.assertIn("W:/pdf", ordine[2][1])

    def test_con_elaborati_non_esportati_il_messaggio_finale_e_di_avvertimento(self):
        ordine = self._menu({"cbAnalisi": True}, fallite=("Analisi di Prezzo",))
        self.assertEqual([o[0] for o in ordine], ["Info", "lavori", "Exclamation"])  # niente cartella aperta
        self.assertIn("Analisi di Prezzo", ordine[2][1])

    def test_con_avvisi_la_cartella_si_apre_lo_stesso(self):
        ordine = self._menu({"cbAnalisi": True}, avvisi_timbro=("Computo.pdf: timbro non applicato.",))
        self.assertEqual([o[0] for o in ordine], ["Info", "lavori", "Exclamation", "apre"])
        self.assertIn("Timbro:", ordine[2][1])

    def test_nessun_elaborato_nessun_avviso(self):
        self.assertEqual(self._menu({}), [])


class TestCopertina(unittest.TestCase):
    def test_prepare_cover_delega_a_leenocopertine(self):
        copertine = SimpleNamespace(aggiungi_copertina=MagicMock(return_value=object()))
        ns = _carica_pdf(LeenoCopertine=copertine)
        docSubst = {"[DOCUMENTO]": "Libretto delle Misure"}
        self.assertTrue(ns["prepareCover"]("doc", "nDoc", docSubst, "LIBRETTO", 2))
        copertine.aggiungi_copertina.assert_called_once_with("doc", "nDoc", "LIBRETTO", docSubst, 2)

    def test_senza_copertina_prepare_cover_ritorna_falso(self):
        ns = _carica_pdf(LeenoCopertine=SimpleNamespace(aggiungi_copertina=MagicMock(return_value=None)))
        self.assertFalse(ns["prepareCover"]("doc", "nDoc", {}, "CDP"))

    def test_senza_la_spunta_non_si_aggiunge_la_copertina(self):
        ns = _carica_pdf()
        ns["PdfComputoMetrico"]("c", 1, True, conCopertina=False)
        self.assertIsNone(ns["SheetUtils"].pdfExport.call_args[0][4])
        ns["PdfComputoMetrico"]("c", 1, True)
        self.assertIsNotNone(ns["SheetUtils"].pdfExport.call_args[0][4])

    def test_il_cdp_non_ha_copertina_gli_altri_atti_si(self):
        sorgente = (PYTHONPATH_DIR / "LeenoPdf.py").read_text(encoding="utf-8")
        self.assertIn("copertina=chiave if conCopertina and tipo != 'CdP' else None", sorgente)


if __name__ == "__main__":
    unittest.main()
