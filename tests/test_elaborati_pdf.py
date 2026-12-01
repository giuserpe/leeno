# -*- coding: utf-8 -*-
"""
Test degli elaborati PDF e della stampa: formato A4, area di stampa e salti pagina come
MENU_sistema_pagine (LeenoPagina), "realizzato con LeenO:" a 5 pt, migrazione di [OGGETTO].
"""
import json
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

try:
    from tests.estrai_sorgente import carica
except ImportError:
    from estrai_sorgente import carica

ROOT = Path(__file__).resolve().parent.parent
PAGINA = ROOT / "src/Ultimus.oxt/python/pythonpath/LeenoPagina.py"
SETTINGS = ROOT / "src/Ultimus.oxt/python/pythonpath/LeenoSettings.py"


class Cella:
    def __init__(self, testo="", stile=""):
        self.String, self.CellStyle = testo, stile
        self.Rows = SimpleNamespace(Height=0, IsStartOfNewPage=False)


class FoglioFinto:
    def __init__(self, nome, ultima=100, nascoste=(), celle=None):
        self.Name, self.ultima, self.nascoste = nome, ultima, nascoste
        self.RangeAddress = SimpleNamespace(Sheet=3)
        self.celle = celle or {}
        self.rotture = 0
        self.stampa = []
        self.titoli = None
        self.titoli_attivi = False

    def removeAllManualPageBreaks(self):
        self.rotture += 1
        for c in self.celle.values():
            c.Rows.IsStartOfNewPage = False

    def getCellByPosition(self, col, riga):
        return self.celle.setdefault((col, riga), Cella())

    def getColumns(self):
        return SimpleNamespace(getByIndex=lambda i: SimpleNamespace(IsVisible=i not in self.nascoste))

    def getPrintTitleRows(self):
        return self.titoli_attivi

    def getTitleRows(self):
        return self.titoli

    def setTitleRows(self, a):
        self.titoli = a

    def setPrintTitleRows(self, v):
        self.titoli_attivi = v

    def getPrintAreas(self):
        return tuple(self.stampa)

    def setPrintAreas(self, aree):
        self.stampa = list(aree)


def _pagina(ultima=100):
    sheet_utils = MagicMock()
    sheet_utils.getLastUsedRow.return_value = ultima
    sheet_utils.getLastUsedColumn.return_value = 9
    uno = MagicMock()
    uno.createUnoStruct.side_effect = lambda _n: SimpleNamespace()
    return carica(PAGINA, ("imposta_a4", "area_stampa", "configura_area_stampa", "imposta_interruzioni_analisi",
                   "riempi_larghezza"),
                  ("_A4", "_FOGLI_CON_TITOLI", "_FOGLI_SENZA_TITOLI", "_RIGA_TITOLI", "_ALTEZZA_RIGA_TITOLI",
                   "_COLONNA_DESCRIZIONE", "_TOLLERANZA_LARGHEZZA"),
                  {"SheetUtils": sheet_utils, "LeenoUtils": MagicMock(), "LS": MagicMock(), "uno": uno})


class TestFormatoA4(unittest.TestCase):
    def setUp(self):
        self.imposta = _pagina()["imposta_a4"]

    def test_verticale(self):
        s = SimpleNamespace(IsLandscape=True, Width=1, Height=2)
        self.imposta(s)
        self.assertEqual((s.IsLandscape, s.Width, s.Height), (False, 21000, 29700))

    def test_orizzontale(self):
        s = SimpleNamespace(IsLandscape=False, Width=1, Height=2)
        self.imposta(s, True)
        self.assertEqual((s.IsLandscape, s.Width, s.Height), (True, 29700, 21000))


class TestAreaStampa(unittest.TestCase):
    def setUp(self):
        self.ns = _pagina(100)
        self.area = self.ns["area_stampa"]

    def test_computo_e_variante(self):
        for nome in ("COMPUTO", "VARIANTE"):
            self.assertEqual(self.area(FoglioFinto(nome)), (2, 41, 100), nome)

    def test_elenco_prezzi_fino_alla_g(self):
        self.assertEqual(self.area(FoglioFinto("Elenco Prezzi"), False), (2, 6, 99))

    def test_quadro_di_raffronto_fino_alla_z(self):
        self.assertEqual(self.area(FoglioFinto("Elenco Prezzi"), True), (2, 25, 100))

    def test_elenco_o_raffronto_dalle_colonne_nascoste_se_non_indicato(self):
        # regola di set_area_stampa: con L, M o N nascoste il foglio e' il Quadro di Raffronto
        self.assertEqual(self.area(FoglioFinto("Elenco Prezzi")), (2, 6, 99))
        self.assertEqual(self.area(FoglioFinto("Elenco Prezzi", nascoste=(12,))), (2, 25, 100))

    def test_analisi_di_prezzo(self):
        self.assertEqual(self.area(FoglioFinto("Analisi di Prezzo")), (1, 6, 99))

    def test_altro_foglio_tutta_l_area_usata(self):
        self.assertEqual(self.area(FoglioFinto("Richiesta Offerta")), (0, 9, 100))

    def test_contabilita_con_i_libretti_emessi_non_si_tocca(self):
        oDoc = SimpleNamespace(NamedRanges=SimpleNamespace(hasByName=lambda n: n == "_Lib_1"))
        self.assertIsNone(self.area(FoglioFinto("CONTABILITA"), None, oDoc))
        self.assertEqual(self.area(FoglioFinto("CONTABILITA")), (2, 15, 100))

    def test_non_modifica_il_foglio(self):
        f = FoglioFinto("COMPUTO")
        self.area(f)
        self.assertEqual((f.rotture, f.stampa, f.titoli_attivi), (0, [], False))


class TestConfiguraAreaStampa(unittest.TestCase):
    def setUp(self):
        self.configura = _pagina(100)["configura_area_stampa"]

    def test_area_riga_da_ripetere_e_salti_pagina(self):
        f = FoglioFinto("COMPUTO")
        self.assertTrue(self.configura(f))
        self.assertEqual(f.rotture, 1)  # salti pagina manuali cancellati: restano gli automatici
        (a,) = f.stampa
        self.assertEqual((a.Sheet, a.StartColumn, a.StartRow, a.EndColumn, a.EndRow), (3, 0, 2, 41, 100))
        self.assertTrue(f.titoli_attivi)
        self.assertEqual((f.titoli.StartRow, f.titoli.EndRow), (2, 2))
        self.assertEqual(f.getCellByPosition(0, 2).Rows.Height, 800)

    def test_senza_righe_da_ripetere_per_l_analisi(self):
        f = FoglioFinto("Analisi di Prezzo")
        f.titoli_attivi = True
        self.configura(f)
        self.assertFalse(f.titoli_attivi)

    def test_raffronto_forzato(self):
        f = FoglioFinto("Elenco Prezzi")
        self.configura(f, True)
        self.assertEqual(f.stampa[0].EndColumn, 25)
        g = FoglioFinto("Elenco Prezzi")
        self.configura(g, False)
        self.assertEqual(g.stampa[0].EndColumn, 6)

    def test_contabilita_con_libretti_ritorna_falso_e_non_imposta_l_area(self):
        oDoc = SimpleNamespace(NamedRanges=SimpleNamespace(hasByName=lambda n: n == "_Lib_1"))
        f = FoglioFinto("CONTABILITA")
        self.assertFalse(self.configura(f, None, oDoc))
        self.assertEqual(f.stampa, [])


class Colonna:
    def __init__(self, larghezza, visibile=True):
        self.Width, self.IsVisible = larghezza, visibile


class FoglioColonne:
    def __init__(self, colonne, area=(0, 6)):
        self.colonne = colonne
        self.aree = [SimpleNamespace(StartColumn=area[0], EndColumn=area[1])] if area else []

    def getPrintAreas(self):
        return tuple(self.aree)

    def getColumns(self):
        return SimpleNamespace(getByIndex=lambda i: self.colonne[i])


class TestRiempiLarghezza(unittest.TestCase):
    """Elenco Prezzi: la colonna della descrizione si allarga fino a riempire la larghezza utile."""

    def setUp(self):
        self.riempi = _pagina()["riempi_larghezza"]
        self.stile = SimpleNamespace(Width=21000, LeftMargin=1000, RightMargin=1000)  # utile 19000

    def _elenco(self):
        # A 1.6 cm, B 10 cm (descrizione), C 1.5 cm, D-G: una visibile da 1.6 cm e le altre nascoste
        return FoglioColonne([Colonna(1600), Colonna(9999), Colonna(1499), Colonna(1499, False),
                              Colonna(1600), Colonna(1499, False), Colonna(1499, False)])

    def test_la_descrizione_si_allarga_della_larghezza_che_manca(self):
        f = self._elenco()
        extra = self.riempi(f, self.stile)
        visibili = 1600 + 9999 + 1499 + 1600  # = 14698
        self.assertEqual(extra, 19000 - visibili - 20)
        self.assertEqual(f.colonne[1].Width, 9999 + extra)

    def test_le_colonne_nascoste_non_contano(self):
        f = self._elenco()
        self.riempi(f, self.stile)
        somma = sum(c.Width for c in f.colonne if c.IsVisible)
        self.assertEqual(somma, 19000 - 20)
        self.assertTrue(all(c.Width == 1499 for c in (f.colonne[3], f.colonne[5], f.colonne[6])))

    def test_non_restringe_mai(self):
        f = FoglioColonne([Colonna(1600), Colonna(20000), Colonna(1499)], area=(0, 2))
        self.assertEqual(self.riempi(f, self.stile), 0)
        self.assertEqual(f.colonne[1].Width, 20000)

    def test_senza_area_di_stampa_non_fa_nulla(self):
        f = FoglioColonne([Colonna(1600), Colonna(5000)], area=None)
        self.assertEqual(self.riempi(f, self.stile), 0)
        self.assertEqual(f.colonne[1].Width, 5000)

    def test_conta_solo_le_colonne_dell_area(self):
        f = FoglioColonne([Colonna(1600), Colonna(5000), Colonna(3000), Colonna(9999)], area=(0, 2))
        self.riempi(f, self.stile)
        self.assertEqual(f.colonne[3].Width, 9999)  # fuori area: invariata
        self.assertEqual(1600 + f.colonne[1].Width + 3000, 19000 - 20)


class TestLineaPiede(unittest.TestCase):
    def setUp(self):
        self.uno = MagicMock()
        self.uno.createUnoStruct.side_effect = lambda _n: SimpleNamespace()
        self.leeno_utils = MagicMock()
        self.ns = carica(SETTINGS, ("set_linea_piede", "_imposta_proprieta"), ("_STILE_MODELLO_LINEA_PIEDE",),
                         {"uno": self.uno, "LeenoUtils": self.leeno_utils})
        self.stile = MagicMock()

    def _scritta(self):
        nomi, valori = self.stile.setPropertyValues.call_args[0]
        return dict(zip(nomi, valori))["FooterTopBorder"]

    def test_copia_la_linea_dello_stile_del_computo(self):
        linea = SimpleNamespace(LineWidth=3, OuterLineWidth=3, Color=0)
        stili = SimpleNamespace(getByName=lambda n: SimpleNamespace(FooterTopBorder=linea)
                                if n == "PageStyle_COMPUTO_A4" else None)
        self.ns["set_linea_piede"](self.stile, stili)
        self.assertIs(self._scritta(), linea)

    def test_senza_stile_del_computo_una_linea_nera_sottile(self):
        stili = SimpleNamespace(getByName=lambda n: (_ for _ in ()).throw(KeyError(n)))
        self.ns["set_linea_piede"](self.stile, stili)
        linea = self._scritta()
        self.assertEqual((linea.Color, linea.LineWidth, linea.OuterLineWidth), (0, 2, 2))
        self.leeno_utils.log_errore.assert_called_once()

    def test_linea_nulla_nel_computo_ripiega_sulla_predefinita(self):
        stili = SimpleNamespace(getByName=lambda n: SimpleNamespace(
            FooterTopBorder=SimpleNamespace(LineWidth=0, OuterLineWidth=0)))
        self.ns["set_linea_piede"](self.stile, stili)
        self.assertEqual(self._scritta().LineWidth, 2)


class TestInterruzioniAnalisi(unittest.TestCase):
    def test_nuova_pagina_dopo_ogni_scheda_salvo_l_ultima_riga_di_stile_centro(self):
        celle = {(0, 5): Cella("----"), (0, 7): Cella("", "Ultimus_testo"),
                 (0, 20): Cella("----"), (0, 22): Cella("", "Ultimus_centro")}
        f = FoglioFinto("Analisi di Prezzo", celle=celle)
        _pagina(30)["imposta_interruzioni_analisi"](f)
        self.assertTrue(celle[(0, 7)].Rows.IsStartOfNewPage)
        self.assertFalse(celle[(0, 22)].Rows.IsStartOfNewPage)
        self.assertEqual(f.rotture, 1)


class TestMigrazioneSegnaposto(unittest.TestCase):
    def setUp(self):
        from test_impostazioni_documenti import _carica
        self.ns = _carica()
        self.imp = self.ns["impostazioni_documento"]

    def test_il_vecchio_predefinito_non_conta_come_personalizzazione(self):
        ps = {"ppSx": "[OGGETTO]"}
        self.assertEqual(self.imp(ps, "COMPUTO")["ppSx"], self.ns["testi_predefiniti"]("COMPUTO")["ppSx"])

    def test_testo_personalizzato_con_il_vecchio_segnaposto_viene_migrato(self):
        r = self.imp({"intDx": "Doc: [OGGETTO]"}, "COMPUTO")
        self.assertEqual(r["intDx"], "Doc: [DOCUMENTO]")

    def test_personalizzazioni_per_documento_migrate(self):
        ps = {"documenti": json.dumps({"VARIANTE": {"intCenter": "[OGGETTO] n. 1"}})}
        self.assertEqual(self.imp(ps, "VARIANTE")["intCenter"], "[DOCUMENTO] n. 1")

    def test_il_predefinito_usa_documento(self):
        t = self.ns["testi_predefiniti"]("COMPUTO")
        self.assertEqual(t["intDx"], "[DOCUMENTO]")
        self.assertNotIn("[OGGETTO]", "".join(t.values()))


class Testo:
    """Una parte della testata: il testo e' diviso in paragrafi, ognuno con la propria altezza."""

    def __init__(self):
        self.CharHeight = None
        self.CharFontName = None
        self._s = ""
        self.paragrafi = []

    @property
    def Text(self):
        return self

    @property
    def String(self):
        return self._s

    @String.setter
    def String(self, v):
        self._s = v
        self.paragrafi = [SimpleNamespace(String=r, CharHeight=None) for r in v.split("\n")]

    def createEnumeration(self):
        it = iter(self.paragrafi)
        nxt = [next(it, None)]

        def has():
            return nxt[0] is not None

        def next_el():
            v, nxt[0] = nxt[0], next(it, None)
            return v
        return SimpleNamespace(hasMoreElements=has, nextElement=next_el)


class TestRealizzatoConLeenO(unittest.TestCase):
    def setUp(self):
        self.ns = carica(SETTINGS, ("scrivi_testata_stile", "_altezza_paragrafi"),
                         ("_HTXT_REALIZZATO", "_FONT_TESTATA"), {"SheetUtils": MagicMock()})
        self.pagina = SimpleNamespace(
            RightPageHeaderContent=SimpleNamespace(LeftText=Testo(), CenterText=Testo(), RightText=Testo()),
            RightPageFooterContent=SimpleNamespace(LeftText=Testo(), CenterText=Testo(), RightText=Testo()))

    def _scrivi(self, testo_sx, htxt, con_firme):
        t = {"intSx": "a", "intCenter": "b", "intDx": "c", "ppSx": testo_sx, "ppCenter": "", "ppDx": "Pagina"}
        self.ns["scrivi_testata_stile"](MagicMock(), self.pagina, t, htxt, con_firme)
        return self.pagina.RightPageFooterContent

    def test_realizzato_e_di_5_pt_senza_firme(self):
        for htxt in (8.0, 9.0):
            f = self._scrivi("\nrealizzato con LeenO: x.ods", htxt, False)
            self.assertEqual(f.LeftText.CharHeight, 5.0, htxt)
            self.assertEqual(f.RightText.CharHeight, htxt)

    def test_realizzato_e_di_5_pt_anche_con_le_firme(self):
        f = self._scrivi("realizzato con LeenO: x.ods\n\n", 8.0, True)
        self.assertEqual(f.LeftText.CharHeight, 5.0)
        self.assertEqual(f.CenterText.CharHeight, 8.0)
        self.assertEqual([p.CharHeight for p in f.LeftText.paragrafi], [5.0, 8.0, 8.0])  # righe vuote come le altre parti

    def test_senza_firme_non_serve_scorrere_i_paragrafi(self):
        f = self._scrivi("realizzato con LeenO: x.ods", 8.0, False)
        self.assertTrue(all(p.CharHeight is None for p in f.LeftText.paragrafi))


if __name__ == "__main__":
    unittest.main()
