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
          'Quantità', 'U.M.', 'Ore', 'Foto', 'Lavori di', 'ID rapporto')
LARGHEZZE = (2500, 1800, 4000, 2800, 7000, 5000, 2200, 1800, 1800, 1800, 5000, 3000)
_RE_ID = re.compile(r'^[A-Za-z0-9]+$')
QUALIFICHE = ('Specializzato', 'Qualificato', 'Comune')
NON_INDICATA = 'Non indicata'


def _numero(v):
    try:
        return round(float(str(v).replace(',', '.')), 2)
    except ValueError:
        return str(v or '')


def _due_decimali(oDoc):
    '''Formato numerico con due decimali, indipendente dalla lingua.'''
    # 2 = com.sun.star.i18n.NumberFormatIndex.NUMBER_DEC2
    return oDoc.getNumberFormats().getFormatIndex(2, uno.createUnoStruct('com.sun.star.lang.Locale'))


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
            r['cantiere'] = str(dati.get('cantiere') or '')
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
                      descr or '', dett or '', qta, um or '', ore, link, r.get('cantiere') or '', r['id']])

    def valori(chiave, n):
        for v in r.get(chiave) or []:
            v = [x or '' for x in v] + [''] * n
            if any(v[:n]):
                yield v[:n]

    qualifiche = {}
    for nome, impresa, mansione, ore, qual in valori('personale', 5):
        qualifiche[nome.strip()] = qual
        dett = ' - '.join(x for x in (mansione, qual) if x)
        riga('Personale', nome, dett, um=qual, ore=_numero(ore), impresa=impresa)
    # v[3] = ore per operaio; v[4], v[5] = quantità prodotta e unità di misura
    for v in r.get('categorie') or []:
        tipo, addetti, ore, qta, um = [(v[i] if i < len(v) else '') or '' for i in (0, 1, 2, 4, 5)]
        if not any((tipo, addetti, ore, qta, um)):
            continue
        riga('Categoria', tipo, qta=_numero(addetti), um='addetti', ore=_numero(ore))
        if qta or um:  # subito dopo la sua lavorazione: impagina() si basa sull'ordine
            riga('Produzione', tipo, qta=_numero(qta) if qta else '', um=um)
    # ore per operaio: Dettaglio = nome, U.M. = qualifica
    for v in r.get('categorie') or []:
        for nome, ore in (v[3] if len(v) > 3 and v[3] else []):
            riga('Manodopera', v[0], nome, um=qualifiche.get(nome, ''), ore=_numero(ore))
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
        s.getColumns().getByIndex(j).NumberFormat = _due_decimali(oDoc)
    for i, x in enumerate(righe, 2):
        if x[3] == 'Categoria':  # gli addetti sono un numero intero
            s.getCellByPosition(6, i).NumberFormat = 0

    if nuovo:
        testata = s.getCellRangeByPosition(0, 1, col - 1, 1)
        testata.CharWeight = 150
        testata.CellBackColor = 0xE2F0B6
        for i, w in enumerate(LARGHEZZE):
            s.getColumns().getByIndex(i).Width = w
    return len(righe)


def _foglio_pulito(oDoc, nome):
    fogli = oDoc.getSheets()
    if fogli.hasByName(nome):
        fogli.removeByName(nome)
    fogli.insertNewByName(nome, fogli.getCount())
    return fogli.getByName(nome)


def _pagina(oDoc, s, larghezze):
    stili = oDoc.getStyleFamilies().getByName('PageStyles')
    nome = 'RapportoGiornaliero'
    if not stili.hasByName(nome):
        stile = oDoc.createInstance('com.sun.star.style.PageStyle')
        stili.insertByName(nome, stile)
        stile.Width, stile.Height = 21000, 29700
        stile.LeftMargin = stile.RightMargin = 1200
        stile.TopMargin = stile.BottomMargin = 1200
        stile.HeaderIsOn = stile.FooterIsOn = False
        stile.ScaleToPagesX, stile.ScaleToPagesY = 1, 0
    s.PageStyle = nome
    for i, w in enumerate(larghezze):
        s.getColumns().getByIndex(i).Width = w


# larghezze in 1/100 mm delle sei colonne del foglio RAPPORTI GIORNALIERI
_COLONNE = (5500, 2000, 2500, 2700, 3700, 1800)
_ALTEZZA_PAGINA = 27000


def _due(v):
    return f'{v:.2f}'.replace('.', ',') if isinstance(v, float) else str(v)


class _Foglio:
    '''Scrive i rapporti riga per riga, con altezze e salti pagina espliciti.'''

    def __init__(self, oDoc, foglio):
        self.s = foglio
        self.n = 0
        self.usata = 0
        italiano = uno.createUnoStruct('com.sun.star.lang.Locale')
        italiano.Language, italiano.Country = 'it', 'IT'
        # 4 = com.sun.star.i18n.NumberFormatIndex.NUMBER_1000DEC2
        self.decimali = oDoc.getNumberFormats().getFormatIndex(4, italiano)

    def altezza(self, valori, larghi):
        '''Altezza stimata: OptimalHeight ignora le celle unite.'''
        righe, col = 1, 0
        for v, quante in zip(valori, larghi):
            per_riga = max(1, int(sum(_COLONNE[col:col + quante]) / 185))
            v = '' if str(v).startswith('=') else str(v)  # il totale sta in una riga
            righe = max(righe, sum(max(1, -(-len(x) // per_riga)) for x in v.split('\n')))
            col += quante
        return 120 + 420 * righe

    def nuova_pagina(self):
        self.s.getRows().getByIndex(self.n).IsStartOfNewPage = True
        self.usata = 0

    def spazio(self, serve):
        if self.usata and self.usata + serve > _ALTEZZA_PAGINA:
            self.nuova_pagina()

    def scrivi(self, valori, larghi, grassetto=False, sfondo=None, bordo=False, destra=(),
               centro=False, altezza=None):
        altezza = altezza or self.altezza(valori, larghi)
        self.spazio(altezza)
        area = self.s.getCellRangeByPosition(0, self.n, 5, self.n)
        area.CharFontName = 'Liberation Sans'
        area.CharHeight = 10
        area.ParaLeftMargin = area.ParaRightMargin = 120
        area.IsTextWrapped = True
        area.VertJustify = 1  # in alto
        linea = uno.createUnoStruct('com.sun.star.table.BorderLine2')
        linea.LineWidth = 18
        col = 0
        for i, (v, quante) in enumerate(zip(valori, larghi)):
            cella = self.s.getCellByPosition(col, self.n)
            if isinstance(v, str) and v.startswith('=SUM('):
                cella.setFormula(v)
                cella.NumberFormat = self.decimali
            elif isinstance(v, float):
                cella.setValue(v)
                cella.NumberFormat = self.decimali
            else:
                cella.setString(v)  # mai interpretato come formula
            unita = self.s.getCellRangeByPosition(col, self.n, col + quante - 1, self.n)
            if quante > 1:
                unita.merge(True)
            if bordo:
                unita.TableBorder2 = _bordo(linea)
            if centro:
                cella.HoriJustify = uno.Enum('com.sun.star.table.CellHoriJustify', 'CENTER')
            elif i in destra:
                cella.HoriJustify = uno.Enum('com.sun.star.table.CellHoriJustify', 'RIGHT')
            col += quante
        if grassetto:
            area.CharWeight = 150
        if sfondo is not None:
            area.CellBackColor = sfondo
            if sfondo == 0x121A23:
                area.CharColor = 0xFFFFFF
        self.s.getRows().getByIndex(self.n).Height = altezza
        self.n += 1
        self.usata += altezza

    def riga_dati(self, *coppie):
        '''Riga di intestazione "Etichetta: valore" con l'etichetta in grassetto.'''
        testi = [f'{e}: {v}' for e, v in coppie]
        larghi = (6,) if len(coppie) == 1 else (2, 4)
        riga = self.n
        self.scrivi(testi, larghi)
        col = 0
        for (etichetta, _v), quante in zip(coppie, larghi):
            cursore = self.s.getCellByPosition(col, riga).createTextCursor()
            cursore.gotoStart(False)
            cursore.goRight(len(etichetta) + 1, True)
            cursore.CharWeight = 150
            col += quante

    def sezione(self, titolo, prima_riga=540):
        self.spazio(400 + 540 + prima_riga)  # il titolo non resta a fondo pagina
        if self.usata:
            self.scrivi(('',), (6,), altezza=400)
        self.scrivi((titolo,), (6,), grassetto=True, sfondo=0xE2F0B6, bordo=True)

    def tabella(self, titolo, colonne, larghi, righe, destra=(), totale=None):
        if not righe:
            return
        self.sezione(titolo, 540 + self.altezza(righe[0], larghi))
        self.scrivi(colonne, larghi, grassetto=True, sfondo=0xF2F2F2, bordo=True, destra=destra)
        ultima = len(colonne) - 1
        lettera = 'ABCDEF'[sum(larghi[:ultima])]
        celle = []
        for valori in righe:
            self.scrivi(valori, larghi, bordo=True, destra=destra)
            celle.append(f'{lettera}{self.n}')
        if totale:
            self.scrivi((totale, f'=SUM({";".join(celle)})'), (sum(larghi[:ultima]), larghi[ultima]),
                        grassetto=True, bordo=True, destra=(1,))


def _bordo(linea):
    bordo = uno.createUnoStruct('com.sun.star.table.TableBorder2')
    for lato in ('TopLine', 'BottomLine', 'LeftLine', 'RightLine'):
        setattr(bordo, lato, linea)
        setattr(bordo, f'Is{lato}Valid', True)
    return bordo


def controlli(righe):
    '''Incongruenze di un rapporto, a partire dalle sue righe di registro.'''
    def num(v):
        return v if isinstance(v, float) else 0.0

    persone = [x for x in righe if x[3] == 'Personale']
    lavori = [x for x in righe if x[3] == 'Categoria']
    massime = sorted((num(x[8]) for x in persone), reverse=True)
    errori, visti = [], set()
    for x in persone:
        nome = str(x[4]).strip()
        if not nome:
            errori.append('Personale: manca un nome.')
        elif nome.lower() in visti:
            errori.append(f'{nome} compare più volte.')
        visti.add(nome.lower())
        if not 0 < num(x[8]) <= 24:
            errori.append(f'{nome or "Operaio senza nome"}: ore mancanti o non valide.')
    for x in lavori:
        t = x[4] or 'Lavorazione senza descrizione'
        a, h = num(x[6]), num(x[8])
        if not x[4]:
            errori.append('Manca la descrizione di una lavorazione.')
        if a < 1 or a % 1:
            errori.append(f'{t}: numero addetti mancante o non valido.')
        elif a > len(persone):
            errori.append(f'{t}: {a:g} addetti, ma il personale registrato è di {len(persone)}.')
        elif h > sum(massime[:int(a)]) + 0.001:
            errori.append(f'{t}: {_due(h)} ore sono troppe per {a:g} addetti.')
        if h <= 0:
            errori.append(f'{t}: mancano le ore.')
    for x in righe:
        if x[3] == 'Produzione' and (num(x[6]) <= 0 or not x[7]):
            errori.append(f'{x[4] or "Lavorazione senza descrizione"}: '
                          'indicare quantità prodotta e unità di misura.')
    quote = [x for x in righe if x[3] == 'Manodopera']
    if quote:
        for x in persone:
            nome = str(x[4]).strip()
            ore = sum((num(q[8]) for q in quote if str(q[5]).strip() == nome), 0.0)
            if nome and abs(ore - num(x[8])) > 0.001:
                errori.append(f'{nome}: {_due(num(x[8]))} ore di presenza, '
                              f'{_due(ore)} nelle lavorazioni.')
        nomi = {str(x[4]).strip() for x in persone}
        for nome in dict.fromkeys(str(q[5]).strip() for q in quote):
            if nome not in nomi:
                errori.append(f'{nome}: ore in una lavorazione ma assente dal personale.')
    op = sum(num(x[8]) for x in persone)
    ol = sum(num(x[8]) for x in lavori)
    if abs(op - ol) > 0.001:
        errori.append(f'Ore del personale ({_due(float(op))}) diverse '
                      f'dalle ore delle lavorazioni ({_due(float(ol))}).')
    for x in righe:
        if x[3] == 'Materiale' and (not x[4] or num(x[6]) <= 0):
            errori.append(f'{x[4] or "Materiale senza nome"}: indicare materiale e quantità.')
        if x[3] == 'Mezzo' and (not x[4] or not 0 < num(x[8]) <= 24):
            errori.append(f'{x[4] or "Mezzo senza nome"}: indicare mezzo e ore valide.')
    return errori


def ore_per_qualifica(righe):
    '''Ore del personale di un rapporto, raggruppate per qualifica.'''
    da_lavori = {str(x[5]).strip(): x[7] for x in righe if x[3] == 'Manodopera' and x[7]}
    standard = {q.lower(): q for q in QUALIFICHE}
    ore = {}
    for x in righe:
        if x[3] != 'Personale' or not isinstance(x[8], float):
            continue
        # i registri importati in precedenza non hanno la qualifica in U.M.
        coda = str(x[5]).rsplit(' - ', 1)[-1].strip().lower()
        qual = str(x[7] or da_lavori.get(str(x[4]).strip()) or standard.get(coda, '')).strip()
        qual = standard.get(qual.lower(), qual.capitalize()) or NON_INDICATA
        ore[qual] = ore.get(qual, 0.0) + x[8]
    return ore


def personale_per_lavorazione(righe):
    '''
    Unisce personale, lavorazioni e ore per operaio di un rapporto.
    Restituisce [(lavorazione, addetti, ore, operai)] con
    operai = [(nome, impresa, qualifica, ore)]. Il gruppo finale,
    con addetti None, raccoglie le ore non ripartite.
    '''
    def pulito(v):
        return str(v).strip()

    persone = [x for x in righe if x[3] == 'Personale']
    quote = [x for x in righe if x[3] == 'Manodopera']
    anagrafica = {}
    for x in persone:
        nome, dett, qual = pulito(x[4]), pulito(x[5]), pulito(x[7])
        if not qual:  # registri precedenti: qualifica solo nelle ore per operaio
            qual = next((pulito(q[7]) for q in quote if pulito(q[5]) == nome and q[7]), '')
        if qual and dett.endswith(qual):
            dett = dett[:-len(qual)].rstrip(' -')
        # la mansione compare solo se manca la qualifica
        anagrafica.setdefault(nome, (x[2], qual or dett))

    gruppi, assegnate = [], {}
    for x in righe:
        if x[3] == 'Categoria':
            gruppi.append((x[4], x[6], x[8], []))
    for x in quote:
        nome = pulito(x[5])
        operai = next((g[3] for g in gruppi
                       if g[0] == x[4] and nome not in (o[0] for o in g[3])), None)
        if operai is None:
            continue
        dett, qual = anagrafica.get(nome, ('', pulito(x[7])))
        operai.append((nome, dett, qual, x[8]))
        if isinstance(x[8], float):
            assegnate[nome] = assegnate.get(nome, 0.0) + x[8]

    residui, restanti = [], dict(assegnate)
    for x in persone:
        nome = pulito(x[4])
        ore = x[8]
        if isinstance(ore, float):
            usate = min(ore, restanti.get(nome, 0.0))
            restanti[nome] = restanti.get(nome, 0.0) - usate
            ore = round(ore - usate, 2)
        if nome not in assegnate or (isinstance(ore, float) and ore > 0):
            residui.append((nome, *anagrafica[nome], ore))
    if residui:
        gruppi.append(('Ore non ripartite', None, '', residui))
    return gruppi


def quantita_prodotte(righe):
    '''Testo della quantità prodotta per ogni riga Categoria, nello stesso ordine.'''
    testi = []
    for x in righe:
        if x[3] == 'Categoria':
            testi.append('')
        elif x[3] == 'Produzione' and testi:
            qta = _due(x[6]) if x[6] != '' else ''
            testi[-1] = ' '.join(v for v in (qta, str(x[7])) if v)
    return testi


def _cartella_doc(oDoc):
    url = oDoc.getURL()
    return os.path.dirname(uno.fileUrlToSystemPath(url)) if url else None


def _inserisci_foto(oDoc, s, cella, percorso, larghezza, altezza, x_off=0):
    '''Incorpora una foto nel foglio, in proporzione, a partire dalla cella.'''
    ctx = uno.getComponentContext()
    provider = ctx.ServiceManager.createInstanceWithContext(
        'com.sun.star.graphic.GraphicProvider', ctx)
    prop = uno.createUnoStruct('com.sun.star.beans.PropertyValue')
    # con 'URL' il provider puo' restituire None: si passa il flusso del file
    sfa = ctx.ServiceManager.createInstanceWithContext('com.sun.star.ucb.SimpleFileAccess', ctx)
    prop.Name = 'InputStream'
    prop.Value = sfa.openFileRead(uno.systemPathToFileUrl(percorso))
    grafica = provider.queryGraphic((prop,))
    if grafica is None:
        return
    dim = grafica.SizePixel
    if not dim.Width or not dim.Height:
        return
    scala = min(larghezza / dim.Width, altezza / dim.Height)
    forma = oDoc.createInstance('com.sun.star.drawing.GraphicObjectShape')
    s.getDrawPage().add(forma)
    forma.Graphic = grafica
    misura = uno.createUnoStruct('com.sun.star.awt.Size')
    misura.Width, misura.Height = int(dim.Width * scala), int(dim.Height * scala)
    forma.setSize(misura)
    punto = uno.createUnoStruct('com.sun.star.awt.Point')
    # x_off e' l'inizio della colonna: la foto si centra nei suoi 6066 (un terzo di 18200)
    punto.X = cella.Position.X + x_off + (6066 - misura.Width) // 2
    punto.Y = cella.Position.Y + 100
    forma.setPosition(punto)


def esporta_pdf(oDoc, percorso=None):
    '''PDF dei rapporti, accanto al documento. None se il documento non e' salvato.'''
    if not percorso:
        cartella = _cartella_doc(oDoc)
        if not cartella:
            return None
        percorso = os.path.join(cartella, 'Rapporti_giornalieri.pdf')

    def prop(nome, valore):
        p = uno.createUnoStruct('com.sun.star.beans.PropertyValue')
        p.Name, p.Value = nome, valore
        return p

    foglio = oDoc.getSheets().getByName('RAPPORTI GIORNALIERI')
    dati = uno.Any('[]com.sun.star.beans.PropertyValue', (prop('Selection', foglio),))
    oDoc.storeToURL(uno.systemPathToFileUrl(percorso),
                    (prop('FilterName', 'calc_pdf_Export'), prop('FilterData', dati)))
    return percorso


def impagina(oDoc):
    '''
    Ricrea dal registro i fogli leggibili: un rapporto per pagina e il
    riepilogo delle ore giorno per giorno.
    '''
    from collections import OrderedDict
    reg = oDoc.getSheets().getByName(FOGLIO)
    cursore = reg.createCursor()
    cursore.gotoEndOfUsedArea(False)
    ultima = cursore.getRangeAddress().EndRow
    dati = reg.getCellRangeByPosition(0, 2, len(TITOLI) - 1, max(2, ultima)).getDataArray()
    gruppi = OrderedDict()
    for x in dati:
        if x[-1]:
            gruppi.setdefault(x[-1], []).append(x)

    def giorno(n):
        return (datetime.date(1899, 12, 30) + datetime.timedelta(int(n))).strftime('%d/%m/%Y')

    def testo(v):
        return f'{v:g}'.replace('.', ',') if isinstance(v, float) else v

    s = _foglio_pulito(oDoc, 'RAPPORTI GIORNALIERI')
    # stesse sezioni, colonne e larghezze della stampa di Rapportino (tools/rapportino/app.js)
    _pagina(oDoc, s, _COLONNE)
    f = _Foglio(oDoc, s)
    base = _cartella_doc(oDoc)
    riepilogo = []
    anomalie = 0
    for righe in gruppi.values():
        data, foglio, impresa = righe[0][0], righe[0][1], righe[0][2]
        cantiere = righe[0][10]
        # l'impresa del rapporto puo' differire da quella delle singole persone
        impresa = next((x[2] for x in righe if x[3] != 'Personale'), impresa)
        meteo = ' '.join(x[4] for x in righe if x[3] == 'Meteo').rstrip('.')
        if f.n:
            f.nuova_pagina()
        f.scrivi(('RAPPORTO GIORNALIERO DI CANTIERE',), (6,), grassetto=True, sfondo=0x121A23,
                 centro=True)
        f.riga_dati(('Lavori di', cantiere))
        f.riga_dati(('Data', giorno(data)), ('Foglio n.', testo(foglio)))
        f.riga_dati(('Impresa', impresa))
        f.riga_dati(('Meteo', meteo))
        ore = {sez: sum(x[8] for x in righe if x[3] == sez and isinstance(x[8], float))
               for sez in ('Personale', 'Mezzo')}

        # qualifica o, se manca, mansione: la stessa regola della stampa dal telefono
        gruppi_lavoro = personale_per_lavorazione(righe)
        anagrafica = {}
        for x in (x for x in righe if x[3] == 'Personale'):
            qual, dett = str(x[7]).strip(), str(x[5]).strip()
            if not qual:
                qual = next((str(q[7]).strip() for q in righe if q[3] == 'Manodopera'
                             and str(q[5]).strip() == str(x[4]).strip() and q[7]), dett)
            anagrafica[len(anagrafica)] = (x[4], x[2] or impresa, qual, x[8])
        f.tabella('PERSONALE PRESENTE',
                  ('Cognome e nome', 'Impresa', 'Qualifica / Mansione', 'Ore'), (2, 2, 1, 1),
                  list(anagrafica.values()), destra=(3,), totale='Totale ore personale')

        ripartito = any(x[3] == 'Manodopera' for x in righe)
        lavori = []
        prodotte = iter(quantita_prodotte(righe))
        for lavoro, addetti, ore_lavoro, operai in gruppi_lavoro:
            chi = '\n'.join(f'{o[0]}: {_due(o[3])} ore' for o in operai)
            if addetti is None:
                if not ripartito:
                    continue
                lavori.append(('Ore non assegnate a una lavorazione', chi, '',
                               sum(o[3] for o in operai if isinstance(o[3], float))))
            else:
                prodotta = next(prodotte, '')
                if prodotta:
                    lavoro = f'{lavoro}\nQuantità prodotta: {prodotta}'
                lavori.append((lavoro, chi, testo(addetti), ore_lavoro))
        f.tabella('LAVORAZIONI ESEGUITE', ('Lavorazione', 'Chi ha lavorato', 'Addetti', 'Ore'),
                  (2, 2, 1, 1), lavori, destra=(2, 3), totale='Totale ore lavorazioni')

        materiali = []
        for x in (x for x in righe if x[3] == 'Materiale'):
            forn, ddt = str(x[5]), ''
            testa, sep, coda = forn.rpartition('DDT ')
            if sep and (not testa or testa.endswith(' - ')):
                forn, ddt = testa[:-3], coda
            materiali.append((x[4], x[6], x[7], forn, ddt))
        f.tabella('MATERIALI IMPIEGATI', ('Materiale', 'Quantità', 'U.M.', 'Fornitore', 'N. DDT'),
                  (1, 1, 1, 2, 1), materiali, destra=(1,))
        f.tabella('MEZZI E ATTREZZATURE',
                  ('Mezzo o utensile', 'Nolo da / proprietà', 'Ore'), (2, 3, 1),
                  [(x[4], x[5], x[8]) for x in righe if x[3] == 'Mezzo'], destra=(2,),
                  totale='Totale ore mezzi')
        note = '\n'.join(x[4] for x in righe if x[3] == 'Note')
        if note:
            f.sezione('NOTE', f.altezza((note,), (6,)))
            f.scrivi((note,), (6,), bordo=True)

        cartella = os.path.join(base, 'FOTO', 'rapportino', righe[0][-1]) if base else ''
        if cartella and os.path.isdir(cartella):
            foto = sorted(x for x in os.listdir(cartella) if x.lower().endswith('.jpg'))
            if foto:
                f.sezione('FOTO', 4700)
            for i in range(0, len(foto), 3):
                f.scrivi(('',), (6,), altezza=4700)
                for j, nome in enumerate(foto[i:i + 3]):
                    _inserisci_foto(oDoc, s, s.getCellByPosition(0, f.n - 1),
                                    os.path.join(cartella, nome), 5900, 4500, j * 6066)

        errori = controlli(righe)
        if errori:
            anomalie += 1
            f.sezione('DA VERIFICARE PRIMA DELLA FIRMA', sum(f.altezza((e,), (6,)) for e in errori))
            for e in errori:
                f.scrivi((e,), (6,), bordo=True)
        f.spazio(2500)  # le firme non si dividono tra due pagine
        f.scrivi(('',), (6,))
        f.scrivi(("Per l'esecutore", 'Per il committente'), (3, 3))
        f.scrivi(('', ''), (3, 3))
        f.scrivi(('______________________', '______________________'), (3, 3))
        lavorazioni = '; '.join(x[4] for x in righe if x[3] == 'Categoria')
        riepilogo.append((data, foglio, impresa, lavorazioni, ore['Personale'], ore['Mezzo'],
                          'Da verificare' if errori else 'Regolare',
                          ore_per_qualifica(righe)))

    r = _foglio_pulito(oDoc, 'RIEPILOGO ORE')
    presenti = {q for x in riepilogo for q in x[7]}
    altre = sorted(presenti - set(QUALIFICHE) - {NON_INDICATA})
    qualifiche = [q for q in (*QUALIFICHE, *altre, NON_INDICATA) if q in presenti]
    _pagina(oDoc, r, (2200, 1200, 2400, 3800, 1800, *[2000] * len(qualifiche), 1500, 2200))
    fine = len(riepilogo) + 1
    tabella = [('Data', 'Foglio n.', 'Impresa', 'Lavorazioni', 'Ore personale',
                *[f'Ore {q.lower()}' for q in qualifiche], 'Ore mezzi', 'Controlli')]
    for data, foglio, impresa, lavorazioni, personale, mezzi, esito, per_qual in riepilogo:
        tabella.append((giorno(data), testo(foglio), impresa, lavorazioni, personale,
                        *[per_qual.get(q, 0.0) for q in qualifiche], mezzi, esito))
    ultima_col = len(tabella[0]) - 1
    r.getCellRangeByPosition(0, 0, ultima_col, fine - 1).setDataArray(tuple(tabella))
    r.getCellByPosition(0, fine).setString('TOTALE')
    for col in range(4, ultima_col):
        lettera = r.getColumns().getByIndex(col).Name
        r.getCellByPosition(col, fine).setFormula(f'=SUM({lettera}2:{lettera}{fine})')
    area = r.getCellRangeByPosition(0, 0, ultima_col, fine)
    area.IsTextWrapped = True
    area.VertJustify = 1
    r.getCellRangeByPosition(4, 1, ultima_col - 1, fine).NumberFormat = _due_decimali(oDoc)
    r.getCellRangeByPosition(0, 0, ultima_col, 0).CellBackColor = 0xE2F0B6
    for riga in (0, fine):
        r.getCellRangeByPosition(0, riga, ultima_col, riga).CharWeight = 150
    r.getRows().OptimalHeight = True
    return anomalie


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
        anomalie = impagina(oDoc)
        oDoc.getCurrentController().setActiveSheet(
            oDoc.getSheets().getByName('RAPPORTI GIORNALIERI'))
    except (ValueError, OSError) as e:
        Dialogs.Exclamation(Title=titolo, Text=str(e))
        return
    try:
        pdf = esporta_pdf(oDoc)
        esito_pdf = f'PDF: {pdf}' if pdf else 'PDF non creato: salva il documento e reimporta.'
    except Exception as e:  # es. PDF precedente ancora aperto
        esito_pdf = f'PDF non creato (chiudi quello aperto e reimporta): {e}'
    Dialogs.Info(Title=titolo, Text=f'Rapporti importati: {len(rapporti)}\n'
                 'Fogli: RAPPORTI GIORNALIERI e RIEPILOGO ORE\n'
                 f'Rapporti del registro da verificare: {anomalie}\n\n{esito_pdf}')


def MENU_esporta_rapporti_pdf():
    '''Esporta in PDF il foglio dei rapporti giornalieri, dove vuole l'utente.'''
    import Dialogs  # import locale: evita la catena circolare con pyleeno
    import LeenoUtils

    titolo = 'Esporta PDF dei rapporti'
    oDoc = LeenoUtils.getDocument()
    if oDoc is None or not (oDoc.getSheets().hasByName('RAPPORTI GIORNALIERI')
                            or oDoc.getSheets().hasByName(FOGLIO)):
        Dialogs.Exclamation(Title=titolo, Text='Importa prima un file di Rapportino.')
        return
    percorso = Dialogs.FileSelect(titolo, '*.*', 1, defaultName='Rapporti_giornalieri.pdf')
    if not percorso:
        return
    if not percorso.lower().endswith('.pdf'):
        percorso += '.pdf'
    try:
        # il foglio esistente non viene rigenerato: restano le modifiche fatte a mano
        if not oDoc.getSheets().hasByName('RAPPORTI GIORNALIERI'):
            impagina(oDoc)
        esporta_pdf(oDoc, percorso)
    except Exception as e:  # es. PDF aperto in un altro programma
        Dialogs.Exclamation(Title=titolo, Text=f'PDF non creato: {e}')
        return
    Dialogs.Info(Title=titolo, Text=f'PDF creato:\n{percorso}')
