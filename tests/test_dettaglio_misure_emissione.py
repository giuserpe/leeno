# -*- coding: utf-8 -*-
"""Scelta sul dettaglio delle misure all'emissione dei SAL: primo SAL con alert, successivi ereditano
(la scelta restituita va poi applicata alle sole misure coinvolte, vedi test reale)."""
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

try:
    from tests.estrai_sorgente import carica
except ImportError:
    from estrai_sorgente import carica

PYTHONPATH_DIR = Path(__file__).resolve().parent.parent / "src/Ultimus.oxt/python/pythonpath"


class _Cfg:
    def __init__(self, v):
        self.v = v

    def read(self, _g, _k):
        return self.v

    def write(self, _g, _k, v):
        self.v = v


class TestDettaglioEmissione(unittest.TestCase):
    def _ambiente(self, cfg, risposta=None, attr=None, deduzione=None):
        attrs = {} if attr is None else {"Dettaglio_Misure_SAL": attr}
        applicato = []
        docutils = SimpleNamespace(
            getDocUserDefinedAttribute=lambda d, n: attrs.get(n),
            setDocUserDefinedAttribute=lambda d, n, v: attrs.__setitem__(n, v))
        dialoghi = MagicMock()
        dialoghi.YesNoCancelDialog.return_value = risposta
        pl = SimpleNamespace(cfg=_Cfg(cfg), dettaglio_misure=applicato.append)
        ns = {"DocUtils": docutils, "Dialogs": dialoghi, "PL": pl, "LeenoUtils": MagicMock()}
        carica(PYTHONPATH_DIR / "LeenoContab.py",
               ("_dettaglio_scelto_sal", "_dettaglio_scelta_emissione"), ("_ATTR_DETTAGLIO_SAL",), ns)
        ns["intervalli_registrati"] = lambda *a, **k: deduzione or []
        return ns, attrs, applicato, pl, dialoghi

    def test_primo_sal_si_salva_e_scrive_cfg(self):
        ns, attrs, ap, pl, dlg = self._ambiente("0", risposta=1)
        self.assertEqual(ns["_dettaglio_scelta_emissione"](MagicMock(), 1), "1")
        self.assertEqual((attrs["Dettaglio_Misure_SAL"], pl.cfg.v, ap), ("1", "1", []))
        self.assertEqual(dlg.YesNoCancelDialog.call_args.kwargs["Default"], "no")

    def test_primo_sal_predefinito_segue_cfg(self):
        ns, _a, _ap, _pl, dlg = self._ambiente("1", risposta=0)
        ns["_dettaglio_scelta_emissione"](MagicMock(), 1)
        self.assertEqual(dlg.YesNoCancelDialog.call_args.kwargs["Default"], "yes")

    def test_annulla_restituisce_none_senza_toccare_nulla(self):
        ns, attrs, ap, pl, _d = self._ambiente("1", risposta=2)
        self.assertIsNone(ns["_dettaglio_scelta_emissione"](MagicMock(), 1))
        self.assertEqual((attrs, pl.cfg.v, ap), ({}, "1", []))

    def test_sal_successivo_eredita_senza_toccare_cfg(self):
        ns, attrs, ap, pl, dlg = self._ambiente("1", attr="0")
        self.assertEqual(ns["_dettaglio_scelta_emissione"](MagicMock(), 2), "0")
        dlg.YesNoCancelDialog.assert_not_called()
        self.assertEqual(pl.cfg.v, "1")  # le altre misure seguono il proprio cfg

    def test_documento_senza_scelta_dedotta_dai_separatori(self):
        ns = self._ambiente("0")[0]
        doc = MagicMock()
        doc.Sheets.getByName.return_value.getCellRangeByPosition.return_value.getDataArray.return_value = (
            ("voce",), ("voce \u25ba(1+1)",))
        ns["intervalli_registrati"] = lambda *a, **k: [(1, 5, 9)]
        self.assertEqual(ns["_dettaglio_scelto_sal"](doc), "1")


if __name__ == "__main__":
    unittest.main()
