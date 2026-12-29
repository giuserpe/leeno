"""Riepilogo ore di Rapportino: distinta per qualifica."""
import os
import sys

import pytest

pytest.importorskip('uno')
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', 'src', 'Ultimus.oxt',
                                'python', 'pythonpath'))
import LeenoRapportinoImport as imp  # noqa: E402

RAPPORTO = {'id': 'a1', 'data': '2026-12-28', 'foglio': 1, 'cantiere': 'Prova', 'personale': [
    ['Rossi', 'Alfa', 'Muratore', '8', 'Specializzato'],
    ['Bianchi', 'Alfa', '', '7,5', 'comune'],
    ['Verdi', 'Alfa', 'Manovale', '8', 'Comune'],
    ['Neri', 'Alfa', '', '4', '']]}


def test_ore_per_qualifica():
    ore = imp.ore_per_qualifica(imp.righe_rapporto(RAPPORTO))
    assert ore == {'Specializzato': 8.0, 'Comune': 15.5, 'Non indicata': 4.0}


def test_registro_precedente_senza_um():
    righe = imp.righe_rapporto(RAPPORTO)
    for x in righe:
        x[7] = ''
    assert imp.ore_per_qualifica(righe)['Specializzato'] == 8.0


def test_ore_di_presenza_diverse_dalle_lavorazioni():
    righe = imp.righe_rapporto(dict(RAPPORTO, categorie=[['Scavo', '1', '6', [['Rossi', '6']]]]))
    assert 'Rossi: 8,00 ore di presenza, 6,00 nelle lavorazioni.' in imp.controlli(righe)


def test_quantita_prodotta():
    righe = imp.righe_rapporto(dict(RAPPORTO, categorie=[
        ['Scavo', '1', '6', [], '12,5', 'm³'], ['Getto', '1', '2'],
        ['Posa', '1', '2', None, '3', None]]))
    assert imp.quantita_prodotte(righe) == ['12,50 m³', '', '3,00']
    assert 'Posa: indicare quantità prodotta e unità di misura.' in imp.controlli(righe)
