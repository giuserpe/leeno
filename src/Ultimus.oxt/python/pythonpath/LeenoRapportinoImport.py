#!/usr/bin/env python3
# -*- Mode: Python; coding: utf-8; indent-tabs-mode: nil; tab-width: 4 -*-
########################################################################
# LeenO - Computo Metrico
# Copyright (C) Giuseppe Vizziello - supporto@leeno.org
# Licenza LGPL http://www.gnu.org/licenses/lgpl.html
# Import dei file di Rapportino nel foglio REGISTRO RAPPORTI.
########################################################################
import datetime
import json
import os
import re
import zipfile

import uno

FOGLIO = 'REGISTRO RAPPORTI'
TITOLI = ('Data', 'Foglio n.', 'Impresa', 'Sezione', 'Descrizione', 'Dettaglio',
          'Quantità', 'U.M.', 'Ore', 'Foto', 'ID rapporto')
LARGHEZZE = (2500, 1800, 4000, 2800, 7000, 5000, 2200, 1800, 1800, 1800, 3000)
_RE_ID = re.compile(r'^[A-Za-z0-9]+$')


def _numero(v):
    try:
        return float(str(v).replace(',', '.'))
    except ValueError:
        return str(v or '')


def leggi_rapportino(percorso):
    '''Restituisce (rapporti, foto) con foto = {id: [(nome, bytes)]}.'''
    foto = {}
    try:
        if zipfile.is_zipfile(percorso):
            with zipfile.ZipFile(percorso) as z:
                testo = z.read('rapportino.json')
                for n in z.namelist():
                    m = re.match(r'^foto/([A-Za-z0-9]+)/([A-Za-z0-9]+\.jpg)$', n)
                    if m:
                        foto.setdefault(m.group(1), []).append((m.group(2), z.read(n)))
        else:
            with open(percorso, 'rb') as f:
                testo = f.read()
        dati = json.loads(testo.decode('utf-8-sig'))
        if dati.get('origine') != 'rapportino' or dati.get('schema_version') != '1':
            raise ValueError('Il file non è un export di Rapportino.')
        rapporti = dati['rapporti']
        for r in rapporti:
            datetime.date.fromisoformat(r['data'])
            if not _RE_ID.match(r['id']):
                raise ValueError('Identificativo del rapporto non valido.')
    except (OSError, KeyError, TypeError, AttributeError, zipfile.BadZipFile) as e:
        raise ValueError(f'File non leggibile: {e}')
    return rapporti, foto


def righe_rapporto(r, link=''):
    '''Righe del registro per un rapporto.'''
    data = (datetime.date.fromisoformat(r['data']) - datetime.date(1899, 12, 30)).days
    foglio = _numero(r.get('foglio'))
    righe = []

    def riga(sezione, descr, dett='', qta='', um='', ore='', impresa=''):
        righe.append([data, foglio, impresa or r.get('impresa') or '', sezione,
                      descr or '', dett or '', qta, um or '', ore, link, r['id']])

    def valori(chiave, n):
        for v in r.get(chiave) or []:
            v = [x or '' for x in v] + [''] * n
            if any(v[:n]):
                yield v[:n]

    for nome, impresa, mansione, ore in valori('personale', 4):
        riga('Personale', nome, mansione, ore=_numero(ore), impresa=impresa)
    for tipo, addetti, ore in valori('categorie', 3):
        riga('Categoria', tipo, qta=_numero(addetti), um='addetti', ore=_numero(ore))
    for mat, um, qta, forn, ddt in valori('materiali', 5):
        dett = ' - '.join(x for x in (forn, f'DDT {ddt}' if ddt else '') if x)
        riga('Materiale', mat, dett, _numero(qta), um)
    for mezzo, nolo, ore in valori('mezzi', 3):
        riga('Mezzo', mezzo, nolo, ore=_numero(ore))
    for sezione, chiave in (('Meteo', 'meteo'), ('Note', 'note')):
        if r.get(chiave):
            riga(sezione, r[chiave])
    if not righe:
        riga('Rapporto', 'Nessun dato compilato')
    return righe


def scrivi_registro(oDoc, rapporti, cartelle=None):
    '''Aggiorna il registro: i rapporti con lo stesso ID vengono sostituiti.'''
    cartelle = cartelle or {}
    fogli = oDoc.getSheets()
    nuovo = not fogli.hasByName(FOGLIO)
    if nuovo:
        fogli.insertNewByName(FOGLIO, fogli.getCount())
    s = fogli.getByName(FOGLIO)
    col = len(TITOLI)

    cursore = s.createCursor()
    cursore.gotoEndOfUsedArea(False)
    ultima = cursore.getRangeAddress().EndRow
    vecchie = []
    if ultima >= 2:
        area = s.getCellRangeByPosition(0, 2, col - 1, ultima)
        nuovi_id = {r['id'] for r in rapporti}
        vecchie = [list(x) for x in area.getFormulaArray() if x[-1] and x[-1] not in nuovi_id]
        area.clearContents(1 | 2 | 4 | 16)  # valori, date, testi, formule

    righe = []
    for x in vecchie:
        # getFormulaArray restituisce testo: si ripristinano i numeri
        for i in (0, 1, 6, 8):
            x[i] = _numero(x[i]) if x[i] != '' else ''
        righe.append(x)
    for r in rapporti:
        cartella = cartelle.get(r['id'])
        link = f'=HYPERLINK("{cartella}/";"Apri")' if cartella else ''
        righe += righe_rapporto(r, link)
    righe.sort(key=lambda x: (x[0], str(x[1])))

    s.getCellRangeByPosition(0, 1, col - 1, 1).setDataArray((TITOLI,))
    for i, x in enumerate(righe, 2):
        for j, v in enumerate(x):
            cella = s.getCellByPosition(j, i)
            if isinstance(v, (int, float)):
                cella.setValue(v)
            elif j == 9 and v.startswith('=HYPERLINK('):
                cella.setFormula(v)
            else:
                cella.setString(v)  # mai interpretato come formula

    s.getCellByPosition(7, 0).setString('Totale ore')
    s.getCellByPosition(8, 0).setFormula('=SUBTOTAL(9;I3:I100000)')

    lingua = uno.createUnoStruct('com.sun.star.lang.Locale')
    formati = oDoc.getNumberFormats()
    codice = 'DD/MM/YYYY'
    chiave = formati.queryKey(codice, lingua, False)
    if chiave == -1:
        chiave = formati.addNew(codice, lingua)
    s.getCellRangeByPosition(0, 2, 0, max(2, len(righe) + 1)).NumberFormat = chiave
    for j in (6, 8):  # decimali visibili anche se lo stile predefinito arrotonda
        s.getColumns().getByIndex(j).NumberFormat = 0

    if nuovo:
        testata = s.getCellRangeByPosition(0, 1, col - 1, 1)
        testata.CharWeight = 150
        testata.CellBackColor = 0xAAD400
        for i, w in enumerate(LARGHEZZE):
            s.getColumns().getByIndex(i).Width = w
    return len(righe)


def _estrai_foto(oDoc, foto):
    '''Copia le foto in FOTO/rapportino/<id>/ accanto al documento.'''
    if not foto:
        return {}
    if not oDoc.getURL():
        raise ValueError('Salva il documento prima di importare le foto.')
    base = os.path.dirname(uno.fileUrlToSystemPath(oDoc.getURL()))
    cartelle = {}
    for rid, elenco in foto.items():
        relativa = f'FOTO/rapportino/{rid}'
        os.makedirs(os.path.join(base, relativa), exist_ok=True)
        for nome, contenuto in elenco:
            with open(os.path.join(base, relativa, nome), 'wb') as f:
                f.write(contenuto)
        cartelle[rid] = relativa
    return cartelle


def MENU_importa_rapportino():
    '''Importa un file di Rapportino (JSON o ZIP) nel Giornale Lavori aperto.'''
    import Dialogs  # import locale: evita la catena circolare con pyleeno
    import LeenoUtils

    titolo = 'Importa rapportino'
    oDoc = LeenoUtils.getDocument()
    if oDoc is None or not oDoc.getSheets().hasByName('GIORNALE'):
        Dialogs.Exclamation(Title=titolo, Text='Apri un Giornale Lavori di LeenO e riprova.')
        return
    percorso = Dialogs.FileSelect('Importa rapportino...', '*.json;*.zip', 0)
    if not percorso:
        return
    try:
        rapporti, foto = leggi_rapportino(percorso)
        scrivi_registro(oDoc, rapporti, _estrai_foto(oDoc, foto))
    except (ValueError, OSError) as e:
        Dialogs.Exclamation(Title=titolo, Text=str(e))
        return
    Dialogs.Info(Title=titolo, Text=f'Rapporti importati: {len(rapporti)}\nFoglio: {FOGLIO}')
