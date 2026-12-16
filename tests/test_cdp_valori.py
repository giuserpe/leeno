# -*- coding: utf-8 -*-
"""
Il CdP emesso contiene valori, non formule (LeenoContab._congela_formule_cdp).
Documento reale: gira solo con LEENO_TEST_UNO=1 e LibreOffice; usa una copia di
tests/data/LeenO_Esempio.ods.
"""
import ast
import unittest
from pathlib import Path

try:
    from tests import uno_harness
except ImportError:
    import uno_harness

RADICE = Path(__file__).resolve().parent.parent
ESEMPIO = RADICE / "tests" / "data" / "LeenO_Esempio.ods"
CONTAB = RADICE / "src" / "Ultimus.oxt" / "python" / "pythonpath" / "LeenoContab.py"


def _carica():
    tree = ast.parse(CONTAB.read_text(encoding="utf-8"))
    nodi = [n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == "_congela_formule_cdp"]
    ns = {}
    exec(compile(ast.Module(body=nodi, type_ignores=[]), "LeenoContab.py", "exec"), ns)
    return ns["_congela_formule_cdp"]


class TestEtichettaTotaleGenerale(unittest.TestCase):
    """r_totgen: l'etichetta del template ha le lettere spaziate e va cercata cosi'."""

    def test_etichetta_del_template_e_cercata_da_generacdp(self):
        import re
        import zipfile
        modello = RADICE / "src" / "Ultimus.oxt" / "template" / "leeno" / "Computo_LeenO.ods"
        contenuto = zipfile.ZipFile(modello).read("content.xml").decode("utf-8")
        inizio = contenuto.index('table:name="CdP"')
        foglio = contenuto[inizio:contenuto.index("</table:table>", inizio)]
        def _testo(t):
            t = re.sub(r'<text:s text:c="(\d+)"/>', lambda m: " " * int(m.group(1)), t)
            return re.sub(r"<[^>]+>", "", t.replace("<text:s/>", " "))

        testi = [_testo(t) for t in re.findall(r"<text:p[^>]*>.*?</text:p>", foglio, re.S)]
        self.assertIn("T O T A L E   G E N E R A L E", testi)
        self.assertGreaterEqual(CONTAB.read_text(encoding="utf-8").count("R('T O T A L E   G E N E R A L E')"), 2)


class TestTutteVociRegistrate(unittest.TestCase):
    """Il menu propone lo Stato Finale anche se lo stile della riga di chiusura non e' quello atteso."""

    def _ns(self, stile, intervalli, fine_ultima_voce):
        from unittest.mock import MagicMock
        tree = ast.parse(CONTAB.read_text(encoding="utf-8"))
        nodi = [n for n in tree.body if isinstance(n, ast.FunctionDef)
                and n.name in ("tutte_voci_registrate", "_ultima_voce_in_sal_registrato")]
        sheet_utils = MagicMock()
        sheet_utils.uFindStringCol.side_effect = lambda testo, col, foglio, equal=0: (
            50 if testo == "T O T A L E" else 40)
        comp = MagicMock()
        comp.circoscriveVoceComputo.return_value.RangeAddress.EndRow = fine_ultima_voce
        ns = {
            "SheetUtils": sheet_utils, "LeenoComputo": comp, "LeenoUtils": MagicMock(),
            "LeenoSheetUtils": MagicMock(cercaUltimaVoce=lambda f: 45),
            "intervalli_registrati": lambda foglio, tutti=False: intervalli,
        }
        exec(compile(ast.Module(body=nodi, type_ignores=[]), "LeenoContab.py", "exec"), ns)
        foglio = MagicMock()
        foglio.getCellByPosition.return_value.CellStyle = stile
        foglio.getCellByPosition.return_value.String = "263"
        return ns["tutte_voci_registrate"], foglio

    def test_stile_di_chiusura(self):
        f, foglio = self._ns("Ultimus_centro_bordi_lati", [], 0)
        self.assertTrue(f(foglio))

    def test_ultima_voce_dentro_ultimo_sal(self):
        f, foglio = self._ns("Ultimus_", [(5, 10, 44)], 44)
        self.assertTrue(f(foglio))

    def test_voci_oltre_l_ultimo_sal(self):
        f, foglio = self._ns("Ultimus_", [(5, 10, 44)], 48)
        self.assertFalse(f(foglio))

    def test_nessun_sal_registrato(self):
        f, foglio = self._ns("Ultimus_", [], 44)
        self.assertFalse(f(foglio))


class TestTestiCdp(unittest.TestCase):
    def _testi(self, importo, articolo="", n_cert="5"):
        tree = ast.parse(CONTAB.read_text(encoding="utf-8"))
        nodi = [n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == "_testi_cdp"]
        ns = {"numero_in_lettere_euro": lambda x: "lettere"}
        exec(compile(ast.Module(body=nodi, type_ignores=[]), "LeenoContab.py", "exec"), ns)
        return ns["_testi_cdp"](importo, articolo, n_cert)

    def test_titolo_e_certifica_riportano_lo_stesso_importo(self):
        certifica, titolo = self._testi(134771.32)
        self.assertIn("DI euro 134.771,32", titolo)
        self.assertIn("rata di euro 134.771,32 oltre IVA", certifica)
        self.assertTrue(titolo.startswith("CERTIFICATO DI PAGAMENTO N. 5\nPER IL PAGAMENTO DELLA RATA N. 5"))

    def test_articolo_mancante_resta_segnaposto(self):
        certifica, _ = self._testi(10.0)
        self.assertIn("articolo ____", certifica)


@unittest.skipUnless(uno_harness.uno_disponibile(ESEMPIO),
                     "richiede LEENO_TEST_UNO=1, uno, soffice e LeenO_Esempio.ods")
class TestCdpValori(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.sessione = uno_harness.SessioneUno()
        cls.addClassCleanup(cls.sessione.chiudi)
        cls.sessione.avvia()

    def test_nessuna_formula_e_stessi_valori(self):
        doc = self.sessione.apri_copia(ESEMPIO, "cdp_valori")
        foglio = doc.Sheets.getByName("CdP")
        a = foglio.getPrintAreas()[0]
        da, fino, col = a.StartRow, a.EndRow, a.EndColumn
        area = foglio.getCellRangeByPosition(0, da, col, fino)
        doc.calculateAll()
        prima = [[(c.String, c.Value) for c in (foglio.getCellByPosition(x, y) for x in range(col + 1))]
                 for y in range(da, fino + 1)]
        self.assertTrue(area.queryContentCells(16).getRangeAddresses(), "il CdP di prova non ha formule")
        _carica()(doc, foglio, da, fino, col)
        self.assertFalse(area.queryContentCells(16).getRangeAddresses())
        dopo = [[(c.String, c.Value) for c in (foglio.getCellByPosition(x, y) for x in range(col + 1))]
                for y in range(da, fino + 1)]
        self.assertEqual(prima, dopo)


if __name__ == "__main__":
    unittest.main()
