# -*- coding: utf-8 -*-
"""
Convalida decimale delle nuove voci nei file gia' esistenti (opzionale, LEENO_TEST_UNO=1).

Le nuove voci si copiano dal foglio S5 del documento. Nei file creati con template
precedenti S5 non ha convalide: applica_validazione_decimale_s5 le allinea al template
corrente. Il test usa come riferimento il template in src/Ultimus.oxt/template/leeno.

    LEENO_TEST_UNO=1 python3 -m unittest tests.test_validazione_s5_reale -v
"""
import ast
import unittest
from pathlib import Path
from unittest.mock import MagicMock

import uno

try:
    from tests import uno_harness
    from tests.estrai_sorgente import carica
except ImportError:  # esecuzione con la cartella tests nel percorso di ricerca
    import uno_harness
    from estrai_sorgente import carica

ROOT = Path(__file__).resolve().parent.parent
PYTHONPATH_DIR = ROOT / "src/Ultimus.oxt/python/pythonpath"
ESEMPIO = ROOT / "tests/data/LeenO_Esempio.ods"
TEMPLATE = ROOT / "src/Ultimus.oxt/template/leeno/Computo_LeenO.ods"
STILE_MISURA = "comp 1-a PU"
STILE_ANALISI = "An-lavoraz-input"


def _convalida(sh, col, riga):
    v = sh.getCellByPosition(col, riga).Validation
    return (v.Type.value, v.getFormula1(), v.Operator.value if v.Type.value == "DECIMAL" else "",
            v.ShowErrorMessage, v.ErrorAlertStyle.value, v.IgnoreBlankCells)


def _righe_con_stile(sh, col, stile):
    cur = sh.createCursor()
    cur.gotoEndOfUsedArea(False)
    return [r for r in range(cur.RangeAddress.EndRow + 1) if sh.getCellByPosition(col, r).CellStyle == stile]


@unittest.skipUnless(uno_harness.uno_disponibile(ESEMPIO, TEMPLATE), "serve LEENO_TEST_UNO=1 con LibreOffice e uno")
class TestValidazioneS5(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.sessione = uno_harness.SessioneUno()
        cls.addClassCleanup(cls.sessione.chiudi)
        cls.sessione.avvia()
        cls.n = 0

    def _doc(self):
        type(self).n += 1
        doc = self.sessione.apri_copia(ESEMPIO, "s5_%d" % self.n)
        lu = MagicMock()
        lu.getDocument.return_value = doc
        su = MagicMock()

        def ultima_riga(foglio):
            cur = foglio.createCursor()
            cur.gotoEndOfUsedArea(False)
            return cur.RangeAddress.EndRow
        su.getLastUsedRow.side_effect = ultima_riga
        ns = {"uno": uno, "LeenoUtils": lu, "Dialogs": MagicMock(), "SheetUtils": su,
              "UndoContext": MagicMock()}
        carica(PYTHONPATH_DIR / "LeenoValidation.py",
               ("applica_validazione_decimale", "applica_validazione_decimale_s5",
                "_imposta_validazione_decimale_su_intervallo", "_uno_condition_operator_greater_equal",
                "_uno_validation_type_decimal", "_uno_validation_alert_stop"), (), ns)
        return doc, ns, ultima_riga

    def test_s5_esistente_come_il_template(self):
        doc, ns, _u = self._doc()
        s5 = doc.Sheets.getByName("S5")
        # i file esistenti partono senza convalide in S5
        self.assertEqual(_convalida(s5, 6, 10)[0], "ANY")
        ns["applica_validazione_decimale_s5"](doc)
        riferimento = self.sessione.apri_copia(TEMPLATE, "template_s5_%d" % self.n).Sheets.getByName("S5")
        righe_misura = _righe_con_stile(s5, 5, STILE_MISURA)
        self.assertEqual(righe_misura, _righe_con_stile(riferimento, 5, STILE_MISURA))
        self.assertEqual(righe_misura, [10, 24])
        for r in righe_misura:
            for col in range(5, 9):
                self.assertEqual(_convalida(s5, col, r), _convalida(riferimento, col, r), (r, col))

    def test_s5_solo_celle_di_input_e_idempotente(self):
        doc, ns, _u = self._doc()
        s5 = doc.Sheets.getByName("S5")
        attese = {(r, c) for r in (10, 24) for c in range(5, 9)}
        attese |= {(r, 4) for r in _righe_con_stile(s5, 4, STILE_ANALISI)}
        self.assertGreater(len(attese), 8, "l'analisi di prezzo ha celle di input in S5")
        for _giro in range(2):
            ns["applica_validazione_decimale_s5"](doc)
            cur = s5.createCursor()
            cur.gotoEndOfUsedArea(False)
            con_convalida = {(r, c) for r in range(cur.RangeAddress.EndRow + 1)
                             for c in range(cur.RangeAddress.EndColumn + 1)
                             if _convalida(s5, c, r)[0] != "ANY"}
            self.assertEqual(con_convalida, attese)

    def test_s5_celle_di_analisi_restano_vuote(self):
        """I template precedenti mettevano 0 nelle celle d'input dell'analisi: devono essere vuote."""
        doc, ns, _u = self._doc()
        s5 = doc.Sheets.getByName("S5")
        righe = _righe_con_stile(s5, 4, STILE_ANALISI)
        self.assertTrue(righe)
        for r in righe:
            self.assertEqual(s5.getCellByPosition(4, r).Type.value, "VALUE")  # file esistente: 0
        s5.getCellByPosition(4, righe[0]).Value = 5  # un valore diverso da 0 non si tocca
        for _giro in range(2):
            ns["applica_validazione_decimale_s5"](doc)
            self.assertEqual(s5.getCellByPosition(4, righe[0]).Value, 5)
            for r in righe[1:]:
                self.assertEqual(s5.getCellByPosition(4, r).Type.value, "EMPTY", r)
                self.assertEqual(_convalida(s5, 4, r)[0], "DECIMAL", r)
        riferimento = self.sessione.apri_copia(TEMPLATE, "template_vuote_%d" % self.n).Sheets.getByName("S5")
        for r in righe[1:]:
            self.assertEqual(riferimento.getCellByPosition(4, r).Type.value, "EMPTY", r)

    def test_nuove_analisi_copiate_da_s5_hanno_le_celle_di_input_vuote(self):
        doc, ns, ultima = self._doc()
        ns["applica_validazione_decimale_s5"](doc)
        s5 = doc.Sheets.getByName("S5")
        an = doc.Sheets.getByName("Analisi di Prezzo")
        riga = ultima(an) + 3
        an.copyRange(an.getCellByPosition(0, riga).CellAddress,
                     s5.getCellRangeByPosition(1, 108, 15, 130).RangeAddress)
        nuove = [r for r in _righe_con_stile(an, 3, STILE_ANALISI) if r >= riga]
        self.assertTrue(nuove)
        for r in nuove:
            self.assertEqual(an.getCellByPosition(3, r).Type.value, "EMPTY", r)

    def test_nuove_voci_copiate_da_s5_hanno_la_convalida(self):
        doc, ns, ultima = self._doc()
        ns["applica_validazione_decimale_s5"](doc)
        s5 = doc.Sheets.getByName("S5")
        casi = (("COMPUTO", 8, 11, 34), ("CONTABILITA", 22, 26, 34))
        for nome, da, a, ncol in casi:
            sh = doc.Sheets.getByName(nome)
            riga = ultima(sh) + 3
            sh.copyRange(sh.getCellByPosition(0, riga).CellAddress,
                         s5.getCellRangeByPosition(0, da, ncol, a).RangeAddress)
            riga_misura = next(riga + (r - da) for r in (10, 24) if da <= r <= a)
            for col in range(5, 9):
                self.assertEqual(_convalida(sh, col, riga_misura)[0], "DECIMAL", (nome, col))
        # analisi di prezzo: blocco di S5 copiato in coda al foglio
        an = doc.Sheets.getByName("Analisi di Prezzo")
        riga = ultima(an) + 3
        an.copyRange(an.getCellByPosition(0, riga).CellAddress,
                     s5.getCellRangeByPosition(1, 108, 15, 130).RangeAddress)
        righe_input = _righe_con_stile(an, 3, STILE_ANALISI)
        nuove = [r for r in righe_input if r >= riga]
        self.assertTrue(nuove)
        for r in nuove:
            self.assertEqual(_convalida(an, 3, r)[0], "DECIMAL", r)

    def test_applica_validazione_decimale_elabora_il_foglio_indicato(self):
        doc, ns, ultima = self._doc()
        s5 = doc.Sheets.getByName("S5")  # S5 ancora senza convalide: copia "vecchia"
        nuove = {}
        for nome, da, a in (("COMPUTO", 8, 11), ("CONTABILITA", 22, 26)):
            sh = doc.Sheets.getByName(nome)
            riga = ultima(sh) + 3
            sh.copyRange(sh.getCellByPosition(0, riga).CellAddress,
                         s5.getCellRangeByPosition(0, da, 34, a).RangeAddress)
            nuove[nome] = riga + (10 - da if nome == "COMPUTO" else 24 - da)
        comp = doc.Sheets.getByName("COMPUTO")
        cont = doc.Sheets.getByName("CONTABILITA")
        doc.CurrentController.setActiveSheet(comp)
        ns["applica_validazione_decimale"](cont)
        self.assertEqual(_convalida(cont, 6, nuove["CONTABILITA"])[0], "DECIMAL")
        self.assertEqual(_convalida(comp, 6, nuove["COMPUTO"])[0], "ANY")
        ns["applica_validazione_decimale"]()  # senza argomenti: foglio attivo
        self.assertEqual(_convalida(comp, 6, nuove["COMPUTO"])[0], "DECIMAL")


class TestAgganciApertura(unittest.TestCase):
    """autoexec_run: S5 allineato subito dopo adegua_tmpl e ogni foglio elaborato davvero."""

    @classmethod
    def setUpClass(cls):
        tree = ast.parse((PYTHONPATH_DIR / "pyleeno.py").read_text(encoding="utf-8"))
        funz = next(n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == "autoexec_run")
        cls.chiamate = sorted((c.lineno, ast.unparse(c.func), len(c.args))
                              for c in ast.walk(funz) if isinstance(c, ast.Call))

    def _righe(self, nome):
        return [r for r, f, _n in self.chiamate if f == nome]

    def test_s5_dopo_adegua_tmpl_e_prima_del_ciclo_sui_fogli(self):
        s5 = self._righe("applica_validazione_decimale_s5")
        self.assertEqual(len(s5), 1)
        self.assertLess(self._righe("adegua_tmpl")[0], s5[0])
        self.assertLess(s5[0], self._righe("applica_validazione_decimale")[0])

    def test_il_ciclo_passa_il_foglio_a_applica_validazione_decimale(self):
        chiamate = [(r, n) for r, f, n in self.chiamate if f == "applica_validazione_decimale"]
        self.assertTrue(chiamate)
        for riga, n_arg in chiamate:
            self.assertEqual(n_arg, 1, "riga %d: senza il foglio elabora sempre quello attivo" % riga)


if __name__ == "__main__":
    unittest.main()
