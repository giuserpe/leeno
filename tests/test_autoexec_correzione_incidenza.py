# Copyright (C) Giuseppe Vizziello - supporto@leeno.org. Licenza LGPL 2.1 (vedi LICENSE nella radice del repository).
# -*- coding: utf-8 -*-
"""
Vincoli strutturali su autoexec_run (senza UNO): la correzione del formato
delle celle percentuali di S2 deve essere chiamata all'apertura, dopo adegua_tmpl,
e dentro un try/except, così che un errore nella correzione o nell'avviso non
interrompa il resto dell'apertura del documento.
"""
import ast
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PYLEENO = ROOT / "src/Ultimus.oxt/python/pythonpath/pyleeno.py"


def _albero():
    return ast.parse(PYLEENO.read_text(encoding="utf-8"))


def _funzioni(albero):
    return {n.name: n for n in ast.walk(albero) if isinstance(n, ast.FunctionDef)}


def _parent_map(albero):
    mappa = {}
    for padre in ast.walk(albero):
        for figlio in ast.iter_child_nodes(padre):
            mappa[figlio] = padre
    return mappa


def _nel_corpo_di_try(albero, nodo):
    """True se `nodo` è, risalendo i padri, nel body di un ast.Try (non negli handler)."""
    mappa = _parent_map(albero)
    cur = nodo
    while cur is not None:
        padre = mappa.get(cur)
        if isinstance(padre, ast.Try) and cur in padre.body:
            return True
        cur = padre
    return False


def _chiamate(albero, nome):
    return [n for n in ast.walk(albero)
            if isinstance(n, ast.Call) and isinstance(n.func, ast.Name) and n.func.id == nome]


def test_autoexec_chiama_la_correzione_dopo_adegua_tmpl():
    albero = _albero()
    funzioni = _funzioni(albero)
    assert "correggi_formati_incidenza_S2" in funzioni, \
        "correggi_formati_incidenza_S2 non definita in pyleeno.py"
    assert "autoexec_run" in funzioni

    autoexec = funzioni["autoexec_run"]
    chiamata = _chiamate(autoexec, "correggi_formati_incidenza_S2")
    assert chiamata, "autoexec_run non chiama correggi_formati_incidenza_S2"

    adegua = _chiamate(autoexec, "adegua_tmpl")
    assert adegua, "autoexec_run non chiama adegua_tmpl"
    assert chiamata[0].lineno > adegua[0].lineno, \
        "correggi_formati_incidenza_S2 va chiamata dopo adegua_tmpl"


def test_autoexec_correzione_protetta_da_try():
    """Un errore nella correzione o nell'avviso non deve interrompere l'apertura."""
    albero = _albero()
    autoexec = _funzioni(albero)["autoexec_run"]
    chiamata = _chiamate(autoexec, "correggi_formati_incidenza_S2")
    assert chiamata
    assert _nel_corpo_di_try(autoexec, chiamata[0]), \
        "la chiamata a correggi_formati_incidenza_S2 non è dentro un try/except"
