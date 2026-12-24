# -*- coding: utf-8 -*-
"""
Un decoratore scritto senza '@' resta una chiamata isolata a livello di modulo: non da' errori
ma la funzione che segue non e' decorata. Caso trovato in pyleeno.py (preserva_posizione).
"""
import ast
from pathlib import Path

PYTHONPATH_DIR = Path(__file__).resolve().parent.parent / "src/Ultimus.oxt/python/pythonpath"
DECORATORI = {"preserva_posizione", "no_refresh", "release_ram", "with_undo", "no_undo"}


def test_nessun_decoratore_senza_chiocciola():
    trovati = []
    for percorso in sorted(PYTHONPATH_DIR.glob("*.py")):
        for nodo in ast.parse(percorso.read_text(encoding="utf-8-sig")).body:
            if isinstance(nodo, ast.Expr) and isinstance(nodo.value, ast.Call):
                nome = ast.unparse(nodo.value.func).split(".")[-1]
                if nome in DECORATORI:
                    trovati.append("%s:%d %s" % (percorso.name, nodo.lineno, nome))
    assert not trovati, trovati
