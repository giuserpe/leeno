# Copyright (C) Giuseppe Vizziello - supporto@leeno.org. Licenza LGPL 2.1 (vedi LICENSE nella radice del repository).
"""Promemoria di export in evidenza quando la memoria del browser non e' protetta (Brogliaccio)."""

import json
import os
import subprocess
import sys
import time

import pytest
from playwright.sync_api import sync_playwright

RADICE = os.path.normpath(os.path.join(os.path.dirname(__file__), '..'))
APP = os.path.join(RADICE, 'tools', 'appunti-cantiere')
CHIAVE = 'appunti-cantiere-v1'
PORTA = '8768'


def _stato(ultimo_export):
    return {
        'cantieri': {'c1': {
            'nome': 'Cantiere Promemoria', 'ultimo_export': ultimo_export,
            'giornate': {'2026-10-10': {'campi': {'meteo': 'Sereno'}, 'modificato_il': '2026-10-10T09:00:00Z'}}}},
        'attivo': 'c1', 'rev': 1}


def _init_script(persisted, persist):
    return ("Object.defineProperty(navigator, 'storage', { configurable: true, value: {"
            " persisted: () => Promise.resolve(%s), persist: () => Promise.resolve(%s) } });"
            % (str(persisted).lower(), str(persist).lower()))


@pytest.fixture(scope='module')
def server_app():
    srv = subprocess.Popen([sys.executable, '-m', 'http.server', PORTA, '-d', APP],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    time.sleep(0.5)
    yield 'http://localhost:%s/index.html' % PORTA
    srv.terminate()


def _apri(url, stato, persisted, persist, sync_pw):
    browser = sync_pw.chromium.launch()
    ctx = browser.new_context(viewport={'width': 390, 'height': 780}, locale='it-IT')
    ctx.add_init_script(_init_script(persisted, persist))
    page = ctx.new_page()
    page.goto(url)
    page.evaluate('([k,v])=>localStorage.setItem(k,v)', [CHIAVE, json.dumps(stato)])
    page.reload()
    page.wait_for_selector('text=Esporta per LeenO')
    return browser, page


def test_memoria_non_protetta_con_giornate_da_esportare_mostra_il_promemoria(server_app):
    with sync_playwright() as p:
        browser, page = _apri(server_app, _stato(None), False, False, p)
        page.wait_for_function("document.getElementById('stato-memoria').textContent.includes('non protetta')")
        testo = page.text_content('#avviso-export')
        assert 'Memoria non protetta' in testo and '1 giornata non ancora esportata' in testo and 'Esporta ora' in testo
        assert page.is_visible('#avviso-export')
        assert 'cta-grande' in page.get_attribute('#btn-esporta', 'class')
        browser.close()


def test_memoria_protetta_non_mostra_il_promemoria(server_app):
    with sync_playwright() as p:
        browser, page = _apri(server_app, _stato(None), True, True, p)
        page.wait_for_function("document.getElementById('stato-memoria').textContent.includes('protetta.')")
        assert 'Memoria non protetta' not in page.text_content('#avviso-export')
        assert 'promemoria' not in page.get_attribute('#avviso-export', 'class')
        assert 'cta-grande' not in page.get_attribute('#btn-esporta', 'class')
        browser.close()


def test_memoria_non_protetta_ma_tutto_esportato_non_mostra_il_promemoria(server_app):
    with sync_playwright() as p:
        browser, page = _apri(server_app, _stato('2026-10-11T09:00:00Z'), False, False, p)
        page.wait_for_function("document.getElementById('stato-memoria').textContent.includes('non protetta')")
        assert 'Memoria non protetta' not in page.text_content('#avviso-export')
        assert 'promemoria' not in page.get_attribute('#avviso-export', 'class')
        browser.close()


def test_memoria_non_verificabile_mostra_il_promemoria(server_app):
    with sync_playwright() as p:
        browser = p.chromium.launch()
        ctx = browser.new_context(viewport={'width': 390, 'height': 780}, locale='it-IT')
        ctx.add_init_script("Object.defineProperty(navigator, 'storage', { configurable: true, value: undefined });")
        page = ctx.new_page()
        page.goto(server_app)
        page.evaluate('([k,v])=>localStorage.setItem(k,v)', [CHIAVE, json.dumps(_stato(None))])
        page.reload()
        page.wait_for_function("document.getElementById('stato-memoria') && document.getElementById('stato-memoria').textContent.includes('non verificabile')")
        assert 'Memoria non protetta' in page.text_content('#avviso-export')
        browser.close()
