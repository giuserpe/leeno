# -*- coding: utf-8 -*-
"""Integrazione del timbro in LeenoPdf (senza UNO): inoltro, avvisi, percorso dell'immagine."""
import os
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

try:
    from tests.estrai_sorgente import carica
except ImportError:  # esecuzione con la cartella tests nel percorso di ricerca
    from estrai_sorgente import carica

ROOT = Path(__file__).resolve().parent.parent
PYTHONPATH_DIR = ROOT / "src/Ultimus.oxt/python/pythonpath"


def _ns(**extra):
    timbro = SimpleNamespace(carica_grafica=MagicMock(return_value="grafica"), avvisi=[])
    timbro.avvisa = timbro.avvisi.append
    ns = {"os": os, "LeenoTimbro": timbro,
          "LeenoUtils": SimpleNamespace(log_errore=MagicMock(), getComponentContext=lambda: "ctx"),
          "LeenoSettings": SimpleNamespace(
              loadPrintSettings=lambda doc: {}, titolo_documento=lambda k: k,
              timbro_da_impostazioni=lambda ps: (ps.get("timbroImmagine", ""), ps.get("testi", ["Il Direttore"]))),
          "LeenoConfig": SimpleNamespace(Config=lambda: SimpleNamespace(readBlock=lambda *a: {})),
          "_esportaPdfFoglio": MagicMock()}
    ns.update(extra)
    return carica(PYTHONPATH_DIR / "LeenoPdf.py", ("_timbraPdf", "_preparaTimbro", "PdfComputoMetrico"), (), ns)


class TestTimbraPdf(unittest.TestCase):
    def test_i_pdf_inoltrano_il_timbro(self):
        ns = _ns()
        ns["PdfComputoMetrico"]("c", 1, True, timbro="T")
        self.assertEqual(ns["_esportaPdfFoglio"].call_args.kwargs["timbro"], "T")

    def test_timbra_il_pdf_esportato(self):
        ns = _ns()
        ns["LeenoTimbro"].timbra_pdf = MagicMock(return_value=3)
        ns["_timbraPdf"]("/x/L.pdf", "L.pdf", {"grafica": "g", "testi": ["a"]})
        ns["LeenoTimbro"].timbra_pdf.assert_called_once_with("ctx", "/x/L.pdf", "g", ["a"])
        self.assertEqual(ns["LeenoTimbro"].avvisi, [])

    def test_nessuna_dicitura_trovata_avvisa(self):
        ns = _ns()
        ns["LeenoTimbro"].timbra_pdf = MagicMock(return_value=0)
        ns["_timbraPdf"]("/x/L.pdf", "L.pdf", {"grafica": "g", "testi": ["a"]})
        self.assertIn("L.pdf", ns["LeenoTimbro"].avvisi[0])

    def test_errore_non_ferma_l_esportazione(self):
        ns = _ns()
        ns["LeenoTimbro"].timbra_pdf = MagicMock(side_effect=RuntimeError("x"))
        ns["_timbraPdf"]("/x/L.pdf", "L.pdf", {"grafica": "g", "testi": ["a"]})
        ns["LeenoUtils"].log_errore.assert_called_once()
        self.assertIn("L.pdf", ns["LeenoTimbro"].avvisi[0])

    def test_modulo_pypdf2_mancante_non_ferma_l_esportazione(self):
        ns = _ns()
        ns["LeenoTimbro"].timbra_pdf = MagicMock(side_effect=ImportError("No module named 'PyPDF2.pdf'"))
        ns["_timbraPdf"]("/x/L.pdf", "L.pdf", {"grafica": "g", "testi": ["a"]})
        self.assertIn("L.pdf", ns["LeenoTimbro"].avvisi[0])


class TestPreparaTimbro(unittest.TestCase):
    def test_senza_testi_nessun_timbro_e_avviso(self):
        ns = _ns()
        ns["LeenoSettings"].timbro_da_impostazioni = lambda ps: ("", [])
        self.assertIsNone(ns["_preparaTimbro"]("doc"))
        self.assertEqual(len(ns["LeenoTimbro"].avvisi), 1)

    def test_immagine_non_impostata_o_mancante(self):
        ns = _ns()
        self.assertIsNone(ns["_preparaTimbro"]("doc"))
        self.assertIn("non impostato", ns["LeenoTimbro"].avvisi[-1])
        ns = _ns(LeenoSettings=SimpleNamespace(
            loadPrintSettings=lambda d: {"timbroImmagine": "/non/esiste.png"},
            timbro_da_impostazioni=lambda ps: (ps.get("timbroImmagine", ""), ["Il Direttore"])))
        self.assertIsNone(ns["_preparaTimbro"]("doc"))
        self.assertIn("/non/esiste.png", ns["LeenoTimbro"].avvisi[-1])

    def test_immagine_valida(self):
        with tempfile.TemporaryDirectory() as d:
            png = os.path.join(d, "t.png")
            Path(png).write_bytes(b"x")
            ns = _ns(LeenoSettings=SimpleNamespace(
                loadPrintSettings=lambda doc: {"timbroImmagine": png},
                timbro_da_impostazioni=lambda ps: (ps.get("timbroImmagine", ""), ["Il Direttore"])))
            self.assertEqual(ns["_preparaTimbro"]("doc"), {"grafica": "grafica", "testi": ["Il Direttore"]})
            ns["LeenoTimbro"].carica_grafica.assert_called_once_with("ctx", png)

    def test_percorso_del_documento_assente_ripiega_su_quello_della_configurazione(self):
        with tempfile.TemporaryDirectory() as d:
            locale = os.path.join(d, "locale.png")
            Path(locale).write_bytes(b"x")
            ns = _ns(
                LeenoSettings=SimpleNamespace(
                    loadPrintSettings=lambda doc: {"timbroImmagine": "W:/altro_pc/t.png"},
                    timbro_da_impostazioni=lambda ps: (ps.get("timbroImmagine", ""), ["Il Direttore"])),
                LeenoConfig=SimpleNamespace(Config=lambda: SimpleNamespace(
                    readBlock=lambda *a: {"timbroImmagine": locale})))
            self.assertIsNotNone(ns["_preparaTimbro"]("doc"))
            ns["LeenoTimbro"].carica_grafica.assert_called_once_with("ctx", locale)
            self.assertEqual(ns["LeenoTimbro"].avvisi, [])

    def test_immagine_illeggibile_avvisa(self):
        with tempfile.TemporaryDirectory() as d:
            png = os.path.join(d, "t.png")
            Path(png).write_bytes(b"x")
            ns = _ns(LeenoSettings=SimpleNamespace(
                loadPrintSettings=lambda doc: {"timbroImmagine": png},
                timbro_da_impostazioni=lambda ps: (ps.get("timbroImmagine", ""), ["Il Direttore"])))
            ns["LeenoTimbro"].carica_grafica.return_value = None
            self.assertIsNone(ns["_preparaTimbro"]("doc"))
            self.assertIn("non è valida", ns["LeenoTimbro"].avvisi[0])


if __name__ == "__main__":
    unittest.main()
