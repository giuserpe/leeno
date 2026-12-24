"""I campi di Brogliaccio, dell'import e dello schema coincidono con il template."""
import json
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

RADICE = Path(__file__).resolve().parents[1]
TABLE = '{urn:oasis:names:tc:opendocument:xmlns:table:1.0}'
TEXT = '{urn:oasis:names:tc:opendocument:xmlns:text:1.0}'


def _etichette_template():
    ods = RADICE / 'src/Ultimus.oxt/template/leeno/Giornale_Lavori.ods'
    with zipfile.ZipFile(ods) as z:
        radice = ET.fromstring(z.read('content.xml'))
    foglio = next(t for t in radice.iter(TABLE + 'table')
                  if t.get(TABLE + 'name') == 'GIORNALE_BIANCO')
    testi = [''.join(p.itertext()) for p in foglio.iter(TEXT + 'p')]
    # salta l'intestazione del foglio e la riga 'Data: ...'
    inizio = next(i for i, s in enumerate(testi) if s.startswith('Data:')) + 1
    return [s for s in testi[inizio:] if s]


def test_brogliaccio_segue_il_template():
    core = (RADICE / 'tools/appunti-cantiere/core.js').read_text(encoding='utf-8')
    blocco = core.split('var CAMPI = [')[1].split('];')[0]
    campi = re.findall(r"\['(\w+)', '([^']+)'\]", blocco)
    assert [e + ':' for _, e in campi] == _etichette_template()

    schema = json.loads((RADICE / 'documentazione/schemi/giornale_appunti.schema.json')
                        .read_text(encoding='utf-8'))
    proprieta = schema['$defs']['giornata']['properties']['campi']['properties']
    assert [(k, v['x-leeno-etichetta']) for k, v in proprieta.items()] == \
        [(k, e + ':') for k, e in campi]

    sorgente = (RADICE / 'src/Ultimus.oxt/python/pythonpath/LeenoGiornaleImport.py'
                ).read_text(encoding='utf-8')
    importati = sorgente.split('ETICHETTE = {')[1].split('}')[0]
    assert re.findall(r"'(\w+)': '([^']+)'", importati) == [(k, e + ':') for k, e in campi]
