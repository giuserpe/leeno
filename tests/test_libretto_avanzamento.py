"""La scansione delle voci del libretto deve avanzare anche su righe non riconosciute."""
import ast
import unittest
from pathlib import Path
from unittest.mock import MagicMock

SRC = Path(__file__).resolve().parent.parent / "src/Ultimus.oxt/python/pythonpath/LeenoContab.py"


def _carica(prossima):
    nodo = next(n for n in ast.parse(SRC.read_text(encoding="utf-8")).body
                if isinstance(n, ast.FunctionDef) and n.name == "_voce_successiva")
    ns = {"LeenoSheetUtils": MagicMock(), "LeenoUtils": MagicMock()}
    ns["LeenoSheetUtils"].prossimaVoce.side_effect = prossima
    exec(compile(ast.Module(body=[nodo], type_ignores=[]), str(SRC), "exec"), ns)
    return ns


class TestVoceSuccessiva(unittest.TestCase):
    def test_avanzamento_normale(self):
        ns = _carica(lambda foglio, riga, saltaCat: riga + 4)
        self.assertEqual(ns["_voce_successiva"](None, 10), 14)
        ns["LeenoUtils"].log_errore.assert_not_called()

    def test_riga_non_riconosciuta_avanza_e_registra(self):
        ns = _carica(lambda foglio, riga, saltaCat: riga)
        self.assertEqual(ns["_voce_successiva"](None, 32), 33)
        ns["LeenoUtils"].log_errore.assert_called_once()


if __name__ == "__main__":
    unittest.main()
