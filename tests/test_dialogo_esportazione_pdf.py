# -*- coding: utf-8 -*-
"""
Test del dialogo di esportazione PDF e dell'aspetto delle celle nel PDF, senza UNO:
- DlgEsportazionePdf.xdl e impostazioni di LeenoPdf coerenti;
- SbiancaCellePrintArea su un foglio finto.
"""
import os
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

try:
    from tests.estrai_sorgente import carica
except ImportError:  # esecuzione con la cartella tests nel percorso di ricerca
    from estrai_sorgente import carica

ROOT = Path(__file__).resolve().parent.parent
PYTHONPATH_DIR = ROOT / "src/Ultimus.oxt/python/pythonpath"
XDL = ROOT / "src/Ultimus.oxt/UltimusFree2/DlgEsportazionePdf.xdl"
DLG = "{http://openoffice.org/2000/dialog}"


def _controlli():
    radice = ET.parse(XDL).getroot()
    return [(e.get(DLG + "id"), int(e.get(DLG + "tab-index")), e) for e in radice.iter()
            if e.get(DLG + "tab-index") is not None]


def _geom(e):
    return {k: int(e.get(DLG + k)) for k in ("left", "top", "width", "height")}


class TestDialogoEsportazione(unittest.TestCase):
    ORDINE = ("Analisi", "ElencoPrezzi", "ComputoMetrico", "Richiesta", "Variante", "CostiManodopera",
              "QuadroRaffronto", "Libretto", "Registro", "SAL", "CdP")
    ELABORATI = ORDINE[:7]
    ATTI = ORDINE[7:]

    def setUp(self):
        self.pdf = carica(PYTHONPATH_DIR / "LeenoPdf.py", (),
                          ("_EXPORTSETTINGSITEMS", "_EXPORTCBDEFAULT", "_NUMERI_TAVOLA"))
        self.c = {i: e for i, _, e in _controlli()}

    def test_ogni_impostazione_ha_il_suo_controllo(self):
        ids = {i for i, _, _ in _controlli()}
        self.assertFalse(set(self.pdf["_EXPORTSETTINGSITEMS"]) - ids)

    def test_ordine_di_tabulazione_senza_duplicati(self):
        indici = [t for _, t, _ in _controlli()]
        self.assertEqual(sorted(indici), list(range(len(indici))))

    def test_fondo_bianco_attivo_per_impostazione_predefinita(self):
        self.assertIn("cbFondoBianco", self.pdf["_EXPORTSETTINGSITEMS"])
        self.assertTrue(self.pdf["_EXPORTCBDEFAULT"]["cbFondoBianco"])
        self.assertEqual(self.c["cbFondoBianco"].get(DLG + "checked"), "true")

    def test_ordine_degli_elaborati_nel_dialogo(self):
        tab = {i: t for i, t, _ in _controlli()}
        self.assertEqual(tuple(sorted(self.ORDINE, key=lambda k: tab["cb" + k])), self.ORDINE)
        tops = [_geom(self.c["cb" + k])["top"] for k in self.ELABORATI]
        self.assertEqual(tops, sorted(tops))
        tops = [_geom(self.c["cb" + k])["top"] for k in self.ATTI]
        self.assertEqual(tops, sorted(tops))

    def test_le_due_colonne_hanno_la_stessa_larghezza(self):
        box_e, box_a = _geom(self.c["boxElaborati"]), _geom(self.c["boxAtti"])
        self.assertEqual(box_e["width"], box_a["width"])
        for k_e, k_a in zip(self.ELABORATI, self.ATTI):
            cb_e, cb_a = _geom(self.c["cb" + k_e]), _geom(self.c["cb" + k_a])
            np_e, np_a = _geom(self.c["np" + k_e]), _geom(self.c["np" + k_a])
            self.assertEqual((cb_e["width"], np_e["width"]), (cb_a["width"], np_a["width"]))
            # stessa posizione rispetto al bordo della propria colonna
            self.assertEqual(cb_e["left"] - box_e["left"], cb_a["left"] - box_a["left"])
            self.assertEqual(np_e["left"] - box_e["left"], np_a["left"] - box_a["left"])

    def test_numero_di_tavola_e_casella_sulla_stessa_riga(self):
        for k in self.ORDINE:
            n, c = _geom(self.c["np" + k]), _geom(self.c["cb" + k])
            self.assertGreaterEqual(n["top"], c["top"], k)
            self.assertLessEqual(n["top"] + n["height"], c["top"] + c["height"], k)

    def test_righe_dentro_il_proprio_riquadro_e_senza_sovrapposizioni(self):
        for chiavi, box in ((self.ELABORATI, "boxElaborati"), (self.ATTI, "boxAtti")):
            b = _geom(self.c[box])
            tops = []
            for k in chiavi:
                for sigla in ("cb", "np"):
                    g = _geom(self.c[sigla + k])
                    self.assertGreaterEqual(g["left"], b["left"])
                    self.assertLessEqual(g["left"] + g["width"], b["left"] + b["width"])
                    self.assertGreaterEqual(g["top"], b["top"])
                    self.assertLessEqual(g["top"] + g["height"], b["top"] + b["height"])
                tops.append(_geom(self.c["cb" + k])["top"])
            self.assertTrue(all(b2 - a2 >= 14 for a2, b2 in zip(tops, tops[1:])))

    def test_la_nota_dello_stato_finale_sta_nel_riquadro_degli_atti(self):
        b, n = _geom(self.c["boxAtti"]), _geom(self.c["lblNotaFinale"])
        self.assertLessEqual(n["top"] + n["height"], b["top"] + b["height"])
        ultimo = _geom(self.c["cbCdP"])
        self.assertGreater(n["top"], ultimo["top"] + ultimo["height"])

    def test_opzioni_sotto_gli_atti_e_dentro_la_finestra(self):
        atti, opz = _geom(self.c["boxAtti"]), _geom(self.c["boxOpzioni"])
        self.assertGreaterEqual(opz["top"], atti["top"] + atti["height"])
        for nome in ("cbTimbro", "cbCopertine", "cbFondoBianco"):
            cb = _geom(self.c[nome])
            self.assertGreaterEqual(cb["top"], opz["top"], nome)
            self.assertLessEqual(cb["top"] + cb["height"], opz["top"] + opz["height"], nome)
            self.assertLessEqual(cb["left"] + cb["width"], opz["left"] + opz["width"], nome)
        self.assertEqual(opz["left"], atti["left"])

    def test_nessuna_riga_di_intestazione_n_tavola(self):
        self.assertFalse([i for i in self.c if i.startswith("lblNTavola")])
        for k in self.ORDINE:
            self.assertTrue(self.c["np" + k].get(DLG + "help-text"), k)

    def test_tutto_dentro_la_finestra_e_pulsanti_in_basso(self):
        finestra = ET.parse(XDL).getroot()
        w, h = int(finestra.get(DLG + "width")), int(finestra.get(DLG + "height"))
        for i, e in self.c.items():
            g = _geom(e)
            self.assertLessEqual(g["left"] + g["width"], w, i)
            self.assertLessEqual(g["top"] + g["height"], h, i)
        ok, annulla = _geom(self.c["btnOk"]), _geom(self.c["btnAnnulla"])
        self.assertEqual(ok["top"], annulla["top"])
        self.assertGreater(ok["top"], _geom(self.c["pathEdit"])["top"] + _geom(self.c["pathEdit"])["height"])
        self.assertEqual(self.c["btnOk"].get(DLG + "button-type"), "ok")
        self.assertEqual(self.c["btnAnnulla"].get(DLG + "button-type"), "cancel")

    def test_pulsanti_tutti_nessuno_e_conteggio_presenti(self):
        for i in ("btnElaboratiTutti", "btnElaboratiNessuno", "lblConteggio", "btnCartella", "listSal", "pathEdit"):
            self.assertIn(i, self.c)

    def test_pulsante_impostazioni_stampa_sulla_riga_dei_pulsanti(self):
        self.assertIn("btnImpostazioniStampa", self.c)
        b, ok = self.c["btnImpostazioniStampa"], _geom(self.c["btnOk"])
        g = _geom(b)
        self.assertEqual(g["top"], ok["top"])
        # non e' un pulsante di chiusura: il dialogo di esportazione resta aperto
        self.assertIsNone(b.get(DLG + "button-type"))
        c = _geom(self.c["lblConteggio"])
        self.assertLessEqual(g["left"] + g["width"], c["left"])
        self.assertLessEqual(c["left"] + c["width"], ok["left"])

    def test_numeri_di_tavola_fissi_a_due_cifre_in_ordine(self):
        previsti = {k: "%02d" % (i + 1) for i, k in enumerate(self.ORDINE)}
        self.assertEqual(self.pdf["_NUMERI_TAVOLA"], previsti)

    def test_il_numero_di_tavola_e_un_testo_fisso_non_modificabile(self):
        for k, numero in self.pdf["_NUMERI_TAVOLA"].items():
            e = self.c["np" + k]
            self.assertEqual(e.tag, DLG + "text", k)  # etichetta, non campo di testo
            self.assertEqual(e.get(DLG + "value"), numero, k)
        self.assertFalse([i for i in self.c if i.startswith("np") and self.c[i].tag != DLG + "text"])

    def test_i_numeri_di_tavola_non_sono_tra_le_impostazioni_salvate(self):
        self.assertFalse([k for k in self.pdf["_EXPORTSETTINGSITEMS"] if k.startswith("np")])
        sorgente = (PYTHONPATH_DIR / "LeenoConfig.py").read_text(encoding="utf-8")
        self.assertNotIn("'ImpostazioniExport', 'np", sorgente)

    def test_configurazione_predefinita(self):
        sorgente = (PYTHONPATH_DIR / "LeenoConfig.py").read_text(encoding="utf-8")
        self.assertIn("('ImpostazioniExport', 'cbFondoBianco', '(bool)True')", sorgente)


class _Ctl:
    def __init__(self, **kw):
        self.Enabled, self.State, self.Text, self.Label = True, 0, "", ""
        self.__dict__.update(kw)


class _ModelloFinto:
    def __init__(self, chiavi):
        self.c = {}
        for k in chiavi:
            self.c["cb" + k] = _Ctl()
            self.c["np" + k] = _Ctl(Text="01")
        self.c["lblConteggio"] = _Ctl()
        self.c["btnOk"] = _Ctl()
        self.c["pathEdit"] = _Ctl()

    def hasByName(self, nome):
        return nome in self.c

    def getByName(self, nome):
        return self.c[nome]


class TestAzioniDialogo(unittest.TestCase):
    CHIAVI = TestDialogoEsportazione.ORDINE

    def _azioni(self, assenti=(), con_sal=True, voce="3"):
        self.model = _ModelloFinto(self.CHIAVI)
        self.voce = [voce]
        lista = SimpleNamespace(getSelectedItem=lambda: self.voce[0])
        self.dlg = SimpleNamespace(getModel=lambda: self.model, getControl=lambda nome: lista)
        base = type("Base", (), {})
        ns = {"unohelper": SimpleNamespace(Base=base), "XActionListener": type("XA", (), {}),
              "XItemListener": type("XI", (), {}), "os": __import__("os"), "Dialogs": MagicMock(),
              "LeenoUtils": MagicMock(), "LeenoSettings": MagicMock()}
        carica(PYTHONPATH_DIR / "LeenoPdf.py", (),
               ("_ELABORATI", "_ATTI_SENZA_FINALE", "_DOCUMENTI_SAL", "_SAL_FINALE"), ns,
               classi=("_AzioniDialogo",))
        self.ns = ns
        self.azioni = ns["_AzioniDialogo"](self.dlg, assenti, con_sal)
        return self.azioni

    def _spunta(self, *chiavi):
        for k in chiavi:
            self.model.c["cb" + k].State = 1

    def _azione(self, comando):
        self.azioni.actionPerformed(SimpleNamespace(ActionCommand=comando))

    def test_conteggio_e_pulsante_esporta(self):
        az = self._azioni()
        az.aggiorna()
        self.assertEqual(self.model.c["lblConteggio"].Label, "Nessun elaborato selezionato")
        self.assertFalse(self.model.c["btnOk"].Enabled)
        self._spunta("Analisi")
        az.aggiorna()
        self.assertEqual(self.model.c["lblConteggio"].Label, "1 elaborato selezionato")
        self.assertTrue(self.model.c["btnOk"].Enabled)
        self._spunta("ElencoPrezzi", "SAL")
        az.aggiorna()
        self.assertEqual(self.model.c["lblConteggio"].Label, "3 elaborati selezionati")

    def test_numero_di_tavola_attivo_solo_se_spuntato(self):
        az = self._azioni()
        self._spunta("Analisi")
        az.aggiorna()
        self.assertTrue(self.model.c["npAnalisi"].Enabled)
        self.assertFalse(self.model.c["npElencoPrezzi"].Enabled)
        self.model.c["cbAnalisi"].State = 0
        az.aggiorna()
        self.assertFalse(self.model.c["npAnalisi"].Enabled)

    def test_tutti_e_nessuno_toccano_solo_gli_elaborati_disponibili(self):
        az = self._azioni(assenti=("Variante",))
        self._azione("tutti")
        stati = {k: self.model.c["cb" + k].State for k in self.CHIAVI}
        self.assertTrue(all(stati[k] == 1 for k in TestDialogoEsportazione.ELABORATI if k != "Variante"))
        self.assertEqual(stati["Variante"], 0)
        self.assertTrue(all(stati[k] == 0 for k in TestDialogoEsportazione.ATTI))
        self.assertEqual(self.model.c["lblConteggio"].Label, "6 elaborati selezionati")
        self._azione("nessuno")
        self.assertTrue(all(self.model.c["cb" + k].State == 0 for k in self.CHIAVI))

    def test_foglio_assente_riga_disattivata(self):
        az = self._azioni(assenti=("Richiesta",))
        self._spunta("Richiesta")
        az.aggiorna()
        self.assertFalse(self.model.c["cbRichiesta"].Enabled)
        self.assertEqual(self.model.c["cbRichiesta"].State, 0)
        self.assertFalse(self.model.c["npRichiesta"].Enabled)
        self.assertIn("cbRichiesta", az.escluse())

    def test_stato_finale_lascia_solo_il_sal(self):
        az = self._azioni(voce="Finale")
        self._spunta("Libretto", "SAL", "CdP")
        az.aggiorna()
        for k in ("Libretto", "Registro", "CdP"):
            self.assertFalse(self.model.c["cb" + k].Enabled, k)
            self.assertEqual(self.model.c["cb" + k].State, 0)
        self.assertTrue(self.model.c["cbSAL"].Enabled)
        self.assertEqual(az.escluse(), {"cbLibretto", "cbRegistro", "cbCdP"})
        self.assertEqual(self.model.c["lblConteggio"].Label, "1 elaborato selezionato")

    def test_tornando_a_un_sal_numerato_si_ripristinano_le_scelte(self):
        az = self._azioni(voce="Finale")
        self.voce[0] = "3"
        self._spunta("Libretto", "CdP")
        az.aggiorna()
        self.voce[0] = "Finale"
        az.aggiorna()
        self.voce[0] = "3"
        az.aggiorna()
        self.assertEqual((self.model.c["cbLibretto"].State, self.model.c["cbCdP"].State), (1, 1))
        self.assertTrue(self.model.c["cbLibretto"].Enabled)
        self.assertEqual(az.escluse(), set())

    def test_senza_sal_gli_atti_sono_disattivati(self):
        az = self._azioni(con_sal=False)
        az.aggiorna()
        for k in TestDialogoEsportazione.ATTI:
            self.assertFalse(self.model.c["cb" + k].Enabled, k)

    def test_cambio_di_stato_aggiorna(self):
        az = self._azioni()
        self._spunta("Analisi")
        az.itemStateChanged(SimpleNamespace())
        self.assertEqual(self.model.c["lblConteggio"].Label, "1 elaborato selezionato")

    def test_sfoglia_cartella(self):
        az = self._azioni()
        self.ns["Dialogs"].FolderSelect.return_value = "C:/pdf"
        self._azione("cartella")
        self.assertEqual(self.model.c["pathEdit"].Text, os.path.join("C:/pdf", ""))
        self.ns["Dialogs"].FolderSelect.return_value = None
        self._azione("cartella")  # annullata: il percorso non cambia
        self.assertEqual(self.model.c["pathEdit"].Text, os.path.join("C:/pdf", ""))

    def test_impostazioni_stampa_apre_il_dialogo_delle_impostazioni(self):
        self._azioni()
        self._azione("impostazioni")
        self.ns["LeenoSettings"].MENU_PrintSettings.assert_called_once_with()

    def test_impostazioni_stampa_spunta_cbTimbro_se_percorso_impostato(self):
        self._azioni()
        self.model.c["cbTimbro"] = _Ctl(State=0)
        self.ns["LeenoSettings"].loadPrintSettings.return_value = {"timbroImmagine": "/dati/timbro.png"}
        self.ns["LeenoSettings"].timbro_da_impostazioni.return_value = ("/dati/timbro.png", ["Il Direttore"])
        self._azione("impostazioni")
        self.assertEqual(self.model.c["cbTimbro"].State, 1)

    def test_errore_nelle_impostazioni_stampa_non_blocca_il_dialogo(self):
        self._azioni()
        self.ns["LeenoSettings"].MENU_PrintSettings.side_effect = RuntimeError("x")
        self._azione("impostazioni")  # non solleva
        self.ns["LeenoUtils"].log_errore.assert_called_once()

    def test_un_errore_nel_listener_non_blocca_il_dialogo(self):
        az = self._azioni()
        self.model.getByName = MagicMock(side_effect=RuntimeError("x"))
        az.itemStateChanged(SimpleNamespace())  # non solleva
        self.ns["LeenoUtils"].log_errore.assert_called_once()


class TestDialogoPiuVecchioDelCodice(unittest.TestCase):
    """Dialogo installato senza la casella del fondo bianco: niente errore, valore predefinito."""

    def setUp(self):
        base = type("Base", (), {})
        self.ns = {"LeenoUtils": MagicMock(), "Dialogs": MagicMock(), "os": __import__("os"),
                   "LeenoSettings": SimpleNamespace(
                       loadPrintSettings=lambda doc: {},
                       timbro_da_impostazioni=lambda ps: ("", [])),
                   "unohelper": SimpleNamespace(Base=base), "XActionListener": type("XA", (), {}),
                   "XItemListener": type("XI", (), {})}
        carica(PYTHONPATH_DIR / "LeenoPdf.py", ("PdfDialog", "_leggiImpostazioniExport"),
               ("_EXPORTSETTINGSITEMS", "_EXPORTSETTINGSCHECKS", "_EXPORTCBDEFAULT", "_NUMERI_TAVOLA",
                "_DLG_ESPORTAZIONE_PDF", "_DOCUMENTI_SAL", "_SAL_FINALE", "_ELABORATI", "_ATTI_SENZA_FINALE"),
               self.ns, classi=("_AzioniDialogo",))

    def _dialogo(self):
        oDlg = MagicMock()
        oModel = oDlg.getModel.return_value
        oModel.hasByName.side_effect = lambda nome: nome != "cbFondoBianco"
        self.ns["LeenoUtils"].getComponentContext.return_value.ServiceManager.createInstance \
            .return_value.createDialog.return_value = oDlg
        return oDlg, oModel

    def test_apertura_senza_la_casella(self):
        oDlg, oModel = self._dialogo()
        self.ns["PdfDialog"]({}, ())
        richiesti = [c.args[0] for c in oModel.getByName.call_args_list]
        self.assertNotIn("cbFondoBianco", richiesti)

    def test_cbTimbro_spuntato_quando_percorso_e_valorizzato(self):
        self.ns["LeenoSettings"] = SimpleNamespace(
            loadPrintSettings=lambda doc: {"timbroImmagine": "/dati/timbro.png"},
            timbro_da_impostazioni=lambda ps: (ps.get("timbroImmagine", ""), ["Il Direttore"]),
        )
        for es in ({}, {"cbTimbro": False}):
            oDlg = MagicMock()
            controlli = {}
            oModel = oDlg.getModel.return_value
            oModel.hasByName.return_value = True
            oModel.getByName.side_effect = lambda nome, c=controlli: c.setdefault(nome, _Ctl())
            self.ns["LeenoUtils"].getComponentContext.return_value.ServiceManager.createInstance \
                .return_value.createDialog.return_value = oDlg
            self.ns["PdfDialog"](es, ())
            self.assertEqual(controlli["cbTimbro"].State, 1)

    def test_cbTimbro_non_spuntato_quando_percorso_e_vuoto(self):
        oDlg = MagicMock()
        controlli = {}
        oModel = oDlg.getModel.return_value
        oModel.hasByName.return_value = True
        oModel.getByName.side_effect = lambda nome, c=controlli: c.setdefault(nome, _Ctl())
        self.ns["LeenoUtils"].getComponentContext.return_value.ServiceManager.createInstance \
            .return_value.createDialog.return_value = oDlg
        self.ns["PdfDialog"]({}, ())
        self.assertEqual(controlli["cbTimbro"].State, 0)

    def test_apertura_restituisce_il_dialogo_e_le_azioni(self):
        oDlg, oModel = self._dialogo()
        dlg, azioni = self.ns["PdfDialog"]({}, ("1",))
        self.assertIs(dlg, oDlg)
        self.assertTrue(hasattr(azioni, "escluse"))

    def test_elenco_dei_sal_con_lo_stato_finale(self):
        oDlg, oModel = self._dialogo()
        lista = oDlg.getControl.return_value
        self.ns["PdfDialog"]({}, ("1", "2", "3"), True)
        lista.addItems.assert_called_once_with(("1", "2", "3", "Finale"), 0)
        lista.selectItem.assert_called_once_with("3", True)  # propone l'ultimo SAL numerato

    def test_elenco_dei_sal_senza_stato_finale(self):
        oDlg, oModel = self._dialogo()
        lista = oDlg.getControl.return_value
        self.ns["PdfDialog"]({}, ("1", "2"))
        lista.addItems.assert_called_once_with(("1", "2"), 0)

    def test_pulsanti_con_il_loro_comando_e_ascoltatori(self):
        oDlg, oModel = self._dialogo()
        self.ns["PdfDialog"]({}, ("1",))
        comandi = [c.args[0] for c in oDlg.getControl.return_value.setActionCommand.call_args_list]
        self.assertEqual(comandi, ["cartella", "tutti", "nessuno", "impostazioni"])

    def test_lettura_senza_la_casella_usa_il_predefinito(self):
        oDlg, oModel = self._dialogo()
        res = self.ns["_leggiImpostazioniExport"](oDlg, {})
        self.assertIs(res["cbFondoBianco"], True)
        res = self.ns["_leggiImpostazioniExport"](oDlg, {"cbFondoBianco": False})
        self.assertIs(res["cbFondoBianco"], False)


class TestLetturaImpostazioni(unittest.TestCase):
    def setUp(self):
        self.ns = {}
        carica(PYTHONPATH_DIR / "LeenoPdf.py", ("_leggiImpostazioniExport",),
               ("_EXPORTSETTINGSITEMS", "_EXPORTSETTINGSCHECKS", "_EXPORTCBDEFAULT", "_NUMERI_TAVOLA"), self.ns)
        self.model = _ModelloFinto(TestDialogoEsportazione.ORDINE)
        self.model.c["cbFondoBianco"] = _Ctl(State=1)
        self.dlg = SimpleNamespace(getModel=lambda: self.model)

    def _leggi(self, es=None, escluse=()):
        return self.ns["_leggiImpostazioniExport"](self.dlg, es or {}, escluse)

    def test_valori_dal_dialogo(self):
        self.model.c["cbAnalisi"].State = 1
        res = self._leggi()
        self.assertTrue(res["cbAnalisi"])
        self.assertFalse(res["cbElencoPrezzi"])
        self.assertTrue(res["cbFondoBianco"])

    def test_il_numero_di_tavola_non_si_legge_dal_dialogo(self):
        self.model.c["npAnalisi"].Text = "09"
        self.assertNotIn("npAnalisi", self._leggi({"npAnalisi": "01"}))

    def test_casella_disattivata_conserva_il_valore_salvato(self):
        self.model.c["cbLibretto"].Enabled = False
        self.assertTrue(self._leggi({"cbLibretto": True})["cbLibretto"])

    def test_caselle_escluse_sono_spente(self):
        self.model.c["cbVariante"].State = 1
        res = self._leggi({"cbVariante": True}, {"cbVariante"})
        self.assertFalse(res["cbVariante"])


class TestCopiaDiStampa(unittest.TestCase):
    def test_il_documento_copia_non_viene_mostrato(self):
        sorgente = (PYTHONPATH_DIR / "SheetUtils.py").read_text(encoding="utf-8")
        inizio = sorgente.index("def pdfExport")
        corpo = sorgente[inizio:sorgente.index("\ndef ", inizio + 10)]
        self.assertIn("createSheetDocument(Hidden=True)", corpo)
        self.assertNotIn("Hidden=False", corpo)


class _StileFinto:
    """Stile di pagina con proprieta' in un dizionario; alcune di sola lettura."""
    _SOLA_LETTURA = ("DisplayName",)

    def __init__(self, props):
        object.__setattr__(self, "p", dict(props))
        object.__setattr__(self, "PropertySetInfo",
                           SimpleNamespace(Properties=[SimpleNamespace(Name=k) for k in props]))

    def getPropertyValue(self, nome):
        return self.p[nome]

    def setPropertyValue(self, nome, valore):
        if nome in self._SOLA_LETTURA:
            raise RuntimeError(nome)
        self.p[nome] = valore

    def __getattr__(self, nome):
        return self.p[nome]

    def __setattr__(self, nome, valore):
        self.p[nome] = valore


class _FamigliaFinta:
    def __init__(self, stili):
        self.stili = dict(stili)

    def getByName(self, nome):
        return self.stili[nome]

    def hasByName(self, nome):
        return nome in self.stili

    def insertByName(self, nome, stile):
        self.stili[nome] = stile


class TestStileOrizzontale(unittest.TestCase):
    def _doc(self):
        origine = _StileFinto({"DisplayName": "Elenco", "Width": 21000, "Height": 29700, "IsLandscape": False,
                               "LeftMargin": 1000, "PageScale": 100})
        famiglia = _FamigliaFinta({"PageStyle_Elenco Prezzi": origine})
        doc = MagicMock()
        doc.StyleFamilies.getByName.return_value = famiglia
        doc.createInstance.side_effect = lambda servizio: _StileFinto({})
        return doc, famiglia, origine

    def _copia(self, doc, nome="PageStyle_Raffronto_A4"):
        ns = carica(PYTHONPATH_DIR / "SheetUtils.py", ("copiaStilePaginaOrizzontale",))
        return ns["copiaStilePaginaOrizzontale"](doc, "PageStyle_Elenco Prezzi", nome)

    def test_copia_in_orizzontale_scambiando_larghezza_e_altezza(self):
        doc, famiglia, origine = self._doc()
        nuovo = self._copia(doc)
        self.assertIs(famiglia.getByName("PageStyle_Raffronto_A4"), nuovo)
        self.assertEqual((nuovo.Width, nuovo.Height, nuovo.IsLandscape), (29700, 21000, True))
        self.assertEqual((nuovo.LeftMargin, nuovo.PageScale), (1000, 100))

    def test_lo_stile_di_origine_non_cambia(self):
        doc, famiglia, origine = self._doc()
        self._copia(doc)
        self.assertEqual((origine.Width, origine.Height, origine.IsLandscape), (21000, 29700, False))

    def test_proprieta_di_sola_lettura_non_bloccano(self):
        doc, _, _ = self._doc()
        self.assertNotIn("DisplayName", self._copia(doc).p)

    def test_secondo_passaggio_aggiorna_lo_stile_esistente(self):
        doc, famiglia, _ = self._doc()
        primo = self._copia(doc)
        secondo = self._copia(doc)
        self.assertIs(primo, secondo)
        self.assertEqual(doc.createInstance.call_count, 1)


class _Intervallo:
    def __init__(self):
        self.CellBackColor = None


class _FoglioFinto:
    def __init__(self, aree, stili):
        self._aree, self._stili, self.intervalli = aree, stili, {}

    def getPrintAreas(self):
        return self._aree

    def getCellRangeByPosition(self, c1, r1, c2, r2):
        return self.intervalli.setdefault((c1, r1, c2, r2), _Intervallo())

    def getCellByPosition(self, col, riga):
        return SimpleNamespace(CellStyle=self._stili.get(riga, "Normale"))


class _Riga:
    """Riga con un'altezza: assegnarla non e' un'operazione gratuita, la si conta."""

    def __init__(self, altezza):
        self._h = altezza
        self.scritture = 0

    @property
    def Height(self):
        return self._h

    @Height.setter
    def Height(self, v):
        self._h = v
        self.scritture += 1


class _FoglioConAltezze(_FoglioFinto):
    """Come LibreOffice: cambiare lo sfondo ricalcola le righe ad altezza ottimale (qui +22)."""

    def __init__(self, aree, stili, altezze):
        super().__init__(aree, stili)
        self.righe = [_Riga(h) for h in altezze]
        self.ricalcolate = set(range(len(altezze)))

    def getRows(self):
        return SimpleNamespace(getByIndex=lambda i: self.righe[i])

    def getCellRangeByPosition(self, c1, r1, c2, r2):
        intervallo = super().getCellRangeByPosition(c1, r1, c2, r2)
        for y in range(r1, r2 + 1):
            if y in self.ricalcolate:
                self.righe[y]._h += 22
        return intervallo


class TestSbiancaCelleAltezze(unittest.TestCase):
    """Il fondo bianco non deve cambiare le altezze delle righe della copia (testi sovrapposti nel CdP)."""

    def _sbianca(self):
        ns = {"LeenoUtils": MagicMock(), "LeenoGlobals": MagicMock(), "COLORE_BIANCO_SFONDO": 0xFFFFFF}
        ns["LeenoGlobals"].getGlobalVar.return_value = ["Cat"]
        carica(PYTHONPATH_DIR / "LeenoSheetUtils.py", ("SbiancaCellePrintArea",), ns=ns)
        return ns["SbiancaCellePrintArea"]

    def _foglio(self):
        area = SimpleNamespace(StartColumn=0, StartRow=1, EndColumn=5, EndRow=4)
        return _FoglioConAltezze([area], {3: "Cat"}, [452, 452, 570, 684, 452, 452])

    def test_senza_la_cautela_le_altezze_cambiano(self):
        foglio = self._foglio()
        self._sbianca()(foglio)
        self.assertNotEqual([r.Height for r in foglio.righe[:5]], [452, 452, 570, 684, 452])

    def test_con_conservaAltezze_tornano_quelle_di_prima(self):
        foglio = self._foglio()
        self._sbianca()(foglio, conservaAltezze=True)
        self.assertEqual([r.Height for r in foglio.righe[:5]], [452, 452, 570, 684, 452])

    def test_colore_applicato_anche_con_conservaAltezze(self):
        foglio = self._foglio()
        self._sbianca()(foglio, conservaAltezze=True)
        self.assertEqual(foglio.intervalli[(0, 1, 5, 4)].CellBackColor, 0xFFFFFF)
        self.assertEqual(foglio.intervalli[(0, 3, 40, 3)].CellBackColor, int("eeeeee", 16))

    def test_le_righe_oltre_l_area_non_si_toccano(self):
        foglio = self._foglio()
        self._sbianca()(foglio, conservaAltezze=True)
        self.assertEqual(foglio.righe[5].scritture, 0)

    def test_di_default_non_rilegge_le_altezze(self):
        foglio = self._foglio()
        foglio.getRows = MagicMock()
        self._sbianca()(foglio)
        foglio.getRows.assert_not_called()  # il foglio vivo non cambia comportamento


class TestSbiancaCelle(unittest.TestCase):
    def _funzione(self):
        utils = MagicMock()
        ns = {"LeenoUtils": utils, "LeenoGlobals": MagicMock(), "COLORE_BIANCO_SFONDO": 0xFFFFFF}
        ns["LeenoGlobals"].getGlobalVar.return_value = ["Cat"]
        carica(PYTHONPATH_DIR / "LeenoSheetUtils.py", ("SbiancaCellePrintArea",), ns=ns)
        return ns["SbiancaCellePrintArea"], utils

    def test_foglio_dato_bianco_e_grigio_sulle_categorie(self):
        sbianca, utils = self._funzione()
        area = SimpleNamespace(StartColumn=0, StartRow=2, EndColumn=5, EndRow=6)
        foglio = _FoglioFinto([area], {4: "Cat"})
        sbianca(foglio)
        utils.getDocument.assert_not_called()
        self.assertEqual(foglio.intervalli[(0, 2, 5, 6)].CellBackColor, 0xFFFFFF)
        self.assertEqual(foglio.intervalli[(0, 4, 40, 4)].CellBackColor, int("eeeeee", 16))
        self.assertNotIn((0, 3, 40, 3), foglio.intervalli)

    def test_senza_area_di_stampa_non_fa_nulla(self):
        sbianca, _ = self._funzione()
        foglio = _FoglioFinto([], {})
        sbianca(foglio)
        self.assertEqual(foglio.intervalli, {})

    def test_senza_foglio_usa_quello_attivo(self):
        sbianca, utils = self._funzione()
        area = SimpleNamespace(StartColumn=0, StartRow=0, EndColumn=1, EndRow=1)
        attivo = _FoglioFinto([area], {})
        utils.getDocument.return_value.CurrentController.ActiveSheet = attivo
        sbianca()
        self.assertEqual(attivo.intervalli[(0, 0, 1, 1)].CellBackColor, 0xFFFFFF)


if __name__ == "__main__":
    unittest.main()
