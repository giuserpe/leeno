# -*- coding: utf-8 -*-
"""
Copia di stampa (SheetUtils.pdfExport): stili di cella allineati al documento vivo e valori al posto
delle formule. Senza, il documento copia ha gli stili predefiniti di un documento nuovo (testi di
altra dimensione e carattere) e le formule danno #RIF! o risultati diversi.
"""
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

try:
    from tests.estrai_sorgente import carica
except ImportError:
    from estrai_sorgente import carica

ROOT = Path(__file__).resolve().parent.parent
SHEETUTILS = ROOT / "src/Ultimus.oxt/python/pythonpath/SheetUtils.py"


class Stile:
    """Stile di cella: proprieta' in un dizionario, alcune di sola lettura o che si rifiutano."""

    def __init__(self, props, sola_lettura=(), rifiuta=(), ereditate=()):
        self.p = dict(props)
        self.sola_lettura = set(sola_lettura)
        self.rifiuta = set(rifiuta)
        self.ereditate = set(ereditate)  # non impostate nello stile: ereditano dal genitore
        self.scritte = []
        self.azzerate = []

    def getPropertyState(self, nome):
        return SimpleNamespace(value="DEFAULT_VALUE" if nome in self.ereditate else "DIRECT_VALUE")

    def setPropertyToDefault(self, nome):
        self.ereditate.add(nome)
        self.azzerate.append(nome)

    def getPropertySetInfo(self):
        return SimpleNamespace(getProperties=lambda: [
            SimpleNamespace(Name=k, Attributes=16 if k in self.sola_lettura else 0) for k in self.p])

    def getPropertyValue(self, nome):
        return self.p[nome]

    def setPropertyValue(self, nome, valore):
        if nome in self.rifiuta:
            raise RuntimeError(nome)
        self.p[nome] = valore
        self.ereditate.discard(nome)
        self.scritte.append(nome)


class Famiglia:
    def __init__(self, stili):
        self.stili = stili
        self.ElementNames = list(stili)

    def hasByName(self, n):
        return n in self.stili

    def getByName(self, n):
        return self.stili[n]


class Formati:
    """NumberFormats di un documento: le chiavi valgono solo li'."""

    def __init__(self, formati):
        self.f = dict(formati)  # chiave -> codice
        self.aggiunti = []

    def getByKey(self, k):
        return SimpleNamespace(FormatString=self.f[k], Locale="it")

    def queryKey(self, codice, locale, _create):
        for k, c in self.f.items():
            if c == codice:
                return k
        return -1

    def addNew(self, codice, locale):
        k = max(self.f, default=0) + 100
        self.f[k] = codice
        self.aggiunti.append(codice)
        return k


def _doc(stili, formati=None):
    return SimpleNamespace(
        StyleFamilies=SimpleNamespace(getByName=lambda n: Famiglia(stili)),
        NumberFormats=Formati(formati or {}))


def _carica():
    ns = {"LeenoUtils": MagicMock(), "uno": MagicMock(), "DocUtils": MagicMock()}
    carica(SHEETUTILS, ("copiaStiliCella", "copiaValoriFormule"), ("_ATTRIBUTO_SOLA_LETTURA", "_PROPRIETA_NON_COPIATE"), ns)
    return ns


class TestCopiaStiliCella(unittest.TestCase):
    def setUp(self):
        self.ns = _carica()

    def test_gli_stili_predefiniti_prendono_la_definizione_del_documento_vivo(self):
        src = {"Default": Stile({"CharHeight": 8.0, "CharFontName": "Liberation Serif"})}
        dst = {"Default": Stile({"CharHeight": 10.0, "CharFontName": "Liberation Sans"})}
        self.ns["copiaStiliCella"](_doc(src), _doc(dst))
        self.assertEqual(dst["Default"].p, {"CharHeight": 8.0, "CharFontName": "Liberation Serif"})

    def test_gli_stili_assenti_nel_sorgente_non_si_toccano(self):
        dst = {"Solo copia": Stile({"CharHeight": 10.0})}
        self.ns["copiaStiliCella"](_doc({"Default": Stile({"CharHeight": 8.0})}), _doc(dst))
        self.assertEqual(dst["Solo copia"].scritte, [])

    def test_le_proprieta_di_sola_lettura_non_si_scrivono(self):
        src = {"Default": Stile({"CharHeight": 8.0, "IsPhysical": True}, sola_lettura=("IsPhysical",))}
        dst = {"Default": Stile({"CharHeight": 10.0, "IsPhysical": False}, sola_lettura=("IsPhysical",))}
        self.ns["copiaStiliCella"](_doc(src), _doc(dst))
        self.assertEqual(dst["Default"].scritte, ["CharHeight"])

    def test_una_proprieta_che_si_rifiuta_non_ferma_le_altre_e_si_segnala_una_volta(self):
        src = {"A": Stile({"X": 1, "CharHeight": 8.0}), "B": Stile({"X": 2, "CharHeight": 9.0})}
        dst = {"A": Stile({"X": 0, "CharHeight": 10.0}, rifiuta=("X",)),
               "B": Stile({"X": 0, "CharHeight": 10.0}, rifiuta=("X",))}
        self.ns["copiaStiliCella"](_doc(src), _doc(dst))
        self.assertEqual((dst["A"].p["CharHeight"], dst["B"].p["CharHeight"]), (8.0, 9.0))
        self.ns["LeenoUtils"].log_errore.assert_called_once()

    def test_si_copiano_solo_le_proprieta_impostate_nello_stile_sorgente(self):
        src = {"Default": Stile({"CharHeight": 8.0, "CharWeight": 100.0}, ereditate=("CharWeight",))}
        dst = {"Default": Stile({"CharHeight": 10.0, "CharWeight": 150.0})}
        self.ns["copiaStiliCella"](_doc(src), _doc(dst))
        self.assertEqual(dst["Default"].scritte, ["CharHeight"])

    def test_una_proprieta_impostata_solo_nella_copia_torna_al_valore_predefinito(self):
        src = {"Default": Stile({"CharFontName": "X"}, ereditate=("CharFontName",))}
        dst = {"Default": Stile({"CharFontName": "Liberation Sans"})}
        self.ns["copiaStiliCella"](_doc(src), _doc(dst))
        self.assertEqual(dst["Default"].azzerate, ["CharFontName"])
        self.assertEqual(dst["Default"].scritte, [])

    def test_gli_alias_dell_allineamento_non_si_copiano(self):
        # scrivere ParaAdjust o ParaLastLineAdjust forza HoriJustify a sinistra: i numeri non sarebbero a destra
        props = {"HoriJustify": "STANDARD", "ParaAdjust": 0, "ParaLastLineAdjust": 0, "CharHeight": 8.0}
        src = {"Default": Stile(props)}
        dst = {"Default": Stile({"HoriJustify": "LEFT", "ParaAdjust": 0, "ParaLastLineAdjust": 0, "CharHeight": 10.0})}
        self.ns["copiaStiliCella"](_doc(src), _doc(dst))
        self.assertNotIn("ParaAdjust", dst["Default"].scritte)
        self.assertNotIn("ParaLastLineAdjust", dst["Default"].scritte)

    def test_l_allineamento_si_scrive_per_ultimo(self):
        src = {"Default": Stile({"HoriJustify": "STANDARD", "CharHeight": 8.0, "CharWeight": 100.0})}
        dst = {"Default": Stile({"HoriJustify": "LEFT", "CharHeight": 10.0, "CharWeight": 150.0})}
        self.ns["copiaStiliCella"](_doc(src), _doc(dst))
        self.assertEqual(dst["Default"].scritte[-1], "HoriJustify")

    def test_il_formato_numerico_si_ricrea_nel_documento_copia(self):
        src = _doc({"Default": Stile({"NumberFormat": 7})}, {7: "#.##0,00"})
        dst = _doc({"Default": Stile({"NumberFormat": 0})}, {0: "General"})
        self.ns["copiaStiliCella"](src, dst)
        chiave = dst.StyleFamilies.getByName("CellStyles").getByName("Default").p["NumberFormat"]
        self.assertEqual(dst.NumberFormats.f[chiave], "#.##0,00")
        self.assertEqual(dst.NumberFormats.aggiunti, ["#.##0,00"])

    def test_un_formato_gia_presente_si_riusa(self):
        src = _doc({"Default": Stile({"NumberFormat": 7})}, {7: "0,00"})
        dst = _doc({"Default": Stile({"NumberFormat": 0})}, {0: "General", 42: "0,00"})
        self.ns["copiaStiliCella"](src, dst)
        self.assertEqual(dst.StyleFamilies.getByName("CellStyles").getByName("Default").p["NumberFormat"], 42)
        self.assertEqual(dst.NumberFormats.aggiunti, [])


class Intervallo:
    def __init__(self, dati=None):
        self.dati = dati
        self.scritto = None

    def getDataArray(self):
        return self.dati

    def setDataArray(self, d):
        self.scritto = d


class FoglioFormule:
    """Foglio con alcune aree di formule; gli intervalli si ricordano per posizione."""

    def __init__(self, aree, dati=None, errori=(), testi=None):
        self.aree = aree
        self.dati = dati or {}
        self.errori = list(errori)
        self.testi = testi or {}  # (colonna, riga) -> testo mostrato (anche degli errori)
        self.celle = {}
        self.intervalli = {}

    def queryFormulaCells(self, flag):
        self.flag_errori = flag
        return SimpleNamespace(getRangeAddresses=lambda: self.errori)

    def getCellByPosition(self, x, y):
        return self.celle.setdefault((x, y), SimpleNamespace(String=self.testi.get((x, y), "")))

    def queryContentCells(self, flag):
        self.flag = flag
        return SimpleNamespace(getRangeAddresses=lambda: self.aree)

    def getCellRangeByPosition(self, c1, r1, c2, r2):
        k = (c1, r1, c2, r2)
        return self.intervalli.setdefault(k, Intervallo(self.dati.get(k)))


def _area(c1, r1, c2, r2):
    return SimpleNamespace(StartColumn=c1, StartRow=r1, EndColumn=c2, EndRow=r2)


class TestCopiaValoriFormule(unittest.TestCase):
    def setUp(self):
        self.copia = _carica()["copiaValoriFormule"]

    def test_le_celle_formula_diventano_i_valori_del_foglio_vivo(self):
        src = FoglioFormule([_area(8, 3, 8, 5), _area(2, 9, 4, 9)],
                            {(8, 3, 8, 5): ((1.5,), (2.5,), ("x",)), (2, 9, 4, 9): ((1.0, 2.0, "t"),)})
        dst = FoglioFormule([])
        self.copia(src, dst)
        self.assertEqual(dst.intervalli[(8, 3, 8, 5)].scritto, ((1.5,), (2.5,), ("x",)))
        self.assertEqual(dst.intervalli[(2, 9, 4, 9)].scritto, ((1.0, 2.0, "t"),))

    def test_cerca_solo_le_formule(self):
        src = FoglioFormule([])
        self.copia(src, FoglioFormule([]))
        self.assertEqual(src.flag, 16)  # CellFlags.FORMULA

    def test_le_formule_in_errore_diventano_il_testo_dell_errore(self):
        # setDataArray non le converte: restano formule (con #N/D invece di #DIV/0!)
        src = FoglioFormule([], errori=[_area(1, 5, 2, 6)],
                            testi={(1, 5): "#DIV/0!", (2, 5): "#DIV/0!", (1, 6): "#DIV/0!", (2, 6): "#DIV/0!"})
        dst = FoglioFormule([])
        self.copia(src, dst)
        self.assertEqual(src.flag_errori, 4)  # FormulaResult.ERROR
        self.assertEqual(sorted(k for k, c in dst.celle.items() if c.String == "#DIV/0!"),
                         [(1, 5), (1, 6), (2, 5), (2, 6)])

    def test_senza_formule_non_scrive_niente(self):
        dst = FoglioFormule([])
        self.copia(FoglioFormule([]), dst)
        self.assertEqual(dst.intervalli, {})


class TestPdfExportUsaLaCopiaFedele(unittest.TestCase):
    def setUp(self):
        sorgente = SHEETUTILS.read_text(encoding="utf-8")
        i = sorgente.index("def pdfExport")
        self.corpo = sorgente[i:sorgente.index("\ndef ", i + 10)]

    def test_gli_stili_si_allineano_subito_dopo_la_creazione_e_prima_delle_copertine(self):
        c = self.corpo
        self.assertLess(c.index("createSheetDocument"), c.index("copiaStiliCella(oDoc, nDoc)"))
        self.assertLess(c.index("copiaStiliCella(oDoc, nDoc)"), c.index("        coverBuilder(oDoc, nDoc)"))

    def test_i_valori_si_copiano_dopo_l_importazione_di_ogni_foglio(self):
        c = self.corpo
        self.assertLess(c.index("importSheet(oDoc, sheet.Name, pos)"),
                        c.index("copiaValoriFormule(sheet, nDoc.Sheets[pos])"))
        self.assertLess(c.index("copiaValoriFormule(sheet, nDoc.Sheets[pos])"), c.index("        preparaCopia(nDoc, sorted(styleSet))"))


if __name__ == "__main__":
    unittest.main()
