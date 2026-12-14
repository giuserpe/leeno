# Copyright (C) Giuseppe Vizziello - supporto@leeno.org. Licenza LGPL 2.1 (vedi LICENSE nella radice del repository).
"""La versione di Brogliaccio deve coincidere in core.js, index.html e sw.js: se divergono l'app mostra una pagina vuota (cache mista)."""

import os
import re

RADICE = os.path.normpath(os.path.join(os.path.dirname(__file__), '..'))
APP = os.path.join(RADICE, 'tools', 'appunti-cantiere')


def _leggi(nome):
    with open(os.path.join(APP, nome), encoding='utf-8') as f:
        return f.read()


def test_versione_coerente():
    core = re.search(r"var VERSIONE = '([^']+)'", _leggi('core.js')).group(1)
    meta = re.search(r'<meta name="brogliaccio-versione" content="([^"]+)"', _leggi('index.html')).group(1)
    cache = re.search(r"CACHE = 'appunti-cantiere-([^']+)'", _leggi('sw.js')).group(1)
    assert core == meta == cache, 'core.js=%s, index.html=%s, sw.js=%s' % (core, meta, cache)
