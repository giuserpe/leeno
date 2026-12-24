# Copyright (C) Giuseppe Vizziello - supporto@leeno.org. Licenza LGPL 2.1 (vedi LICENSE nella radice del repository).
"""Orientamento delle foto scattate con la fotocamera integrata di Brogliaccio (Chromium, fotocamera simulata)."""

import os
import subprocess
import sys
import time
import pytest

sync_api = pytest.importorskip('playwright.sync_api')

APP = os.path.join(os.path.dirname(__file__), '..', 'tools', 'appunti-cantiere')
PORTA = '8769'

# Anteprima verticale 300x400; takePhoto restituisce cio' che indica window.__foto, con il lato "alto" rosso.
SIMULA = """
(() => {
  function tela(w, h) {
    const c = document.createElement('canvas'); c.width = w; c.height = h;
    const x = c.getContext('2d');
    x.fillStyle = '#00f'; x.fillRect(0, 0, w, h);
    x.fillStyle = '#f00'; x.fillRect(0, 0, w, h / 4);
    return c;
  }
  window.__foto = [300, 400];
  navigator.mediaDevices.getUserMedia = async () => {
    const c = tela(300, 400), s = c.captureStream(10);
    setInterval(() => { const x = c.getContext('2d'); x.fillStyle = '#f00'; x.fillRect(0, 0, 300, 100); }, 50);
    return s;
  };
  window.ImageCapture = class {
    takePhoto() { return new Promise(ok => tela(...window.__foto).toBlob(ok, 'image/jpeg')); }
  };
  FotoStore.preparaImmagine = async blob => {
    const bm = await createImageBitmap(blob), c = document.createElement('canvas');
    c.width = bm.width; c.height = bm.height;
    const x = c.getContext('2d'); x.drawImage(bm, 0, 0);
    const rosso = (px, py) => x.getImageData(px, py, 1, 1).data[0] > 200;
    const w = bm.width, h = bm.height;
    const lati = { alto: [w / 2, 5], basso: [w / 2, h - 5], sinistra: [5, h / 2], destra: [w - 5, h / 2] };
    window.__esito = { w, h, rosso: Object.keys(lati).filter(k => rosso(...lati[k])) };
    return blob;
  };
})();
"""


@pytest.fixture(scope='module')
def pagina():
    server = subprocess.Popen([sys.executable, '-m', 'http.server', PORTA, '--bind', '127.0.0.1'],
                              cwd=APP, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    time.sleep(1)
    with sync_api.sync_playwright() as p:
        browser = p.chromium.launch()
        pag = browser.new_page(service_workers='block')
        pag.on('dialog', lambda d: d.accept('Prova'))
        pag.goto('http://127.0.0.1:%s/' % PORTA)
        pag.evaluate(SIMULA)
        pag.fill('#nuovo-cantiere', 'Prova')
        pag.get_by_role('button', name='Crea cantiere').click()
        pag.get_by_role('button', name='+ Giornata di oggi').click()
        yield pag
        browser.close()
    server.terminate()


def scatta(pag, foto, gravita):
    pag.evaluate('f => { window.__foto = f; window.__esito = null; }', foto)
    pag.get_by_role('button', name='Aggiungi foto').click()
    pag.wait_for_function('document.getElementById("cam-video").videoWidth > 0')
    pag.evaluate('g => window.dispatchEvent(new DeviceMotionEvent("devicemotion",'
                 ' { accelerationIncludingGravity: g }))', gravita)
    pag.click('#cam-scatta')
    pag.wait_for_function('window.__esito')
    return pag.evaluate('window.__esito')


@pytest.mark.parametrize('foto, gravita, attesa', [
    ([300, 400], {'x': 0, 'y': 9.8, 'z': 0}, (300, 400, ['alto'])),       # gia' corretta
    ([400, 300], {'x': 0, 'y': 9.8, 'z': 0}, (300, 400, ['destra'])),     # restituita coricata
    ([300, 400], {'x': 9.8, 'y': 0, 'z': 0}, (400, 300, ['sinistra'])),   # orizzontale, rotazione bloccata
    ([300, 400], {'x': -9.8, 'y': 0, 'z': 0}, (400, 300, ['destra'])),    # orizzontale dall'altro lato
    ([300, 400], {'x': 0, 'y': 0, 'z': 9.8}, (300, 400, ['alto'])),       # in piano: nessuna correzione
])
def test_orientamento(pagina, foto, gravita, attesa):
    e = scatta(pagina, foto, gravita)
    assert (e['w'], e['h'], e['rosso']) == attesa
