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
    for tipo, addetti, ore in valori('categorie', 3):
        riga('Categoria', tipo, qta=_numero(addetti), um='addetti', ore=_numero(ore))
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
            errori.append(f'{t}: {h:g} ore sono troppe per {a:g} addetti.')
        if h <= 0:
            errori.append(f'{t}: mancano le ore.')
    op = sum(num(x[8]) for x in persone)
    ol = sum(num(x[8]) for x in lavori)
    if abs(op - ol) > 0.001:
        errori.append(f'Ore del personale ({op:g}) diverse dalle ore delle lavorazioni ({ol:g}).')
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
    _pagina(oDoc, s, (7000, 5200, 2000, 2000, 2000))
    n = 0

    def scrivi(valori, unite=(), grassetto=False, sfondo=None, bordo=False):
        nonlocal n
        area = s.getCellRangeByPosition(0, n, 4, n)
        for j, v in enumerate(valori):
            cella = s.getCellByPosition(j, n)
            if isinstance(v, str) and v.startswith('=SUM('):
                cella.setFormula(v)
                cella.NumberFormat = _due_decimali(oDoc)
            elif isinstance(v, float):
                cella.setValue(v)
                cella.NumberFormat = _due_decimali(oDoc)
            else:
                cella.setString(v)
        for da, a in unite:
            s.getCellRangeByPosition(da, n, a, n).merge(True)
        area.IsTextWrapped = True
        area.VertJustify = 1  # in alto
        if grassetto:
            area.CharWeight = 150
        if sfondo is not None:
            area.CellBackColor = sfondo
        if bordo:
            linea = uno.createUnoStruct('com.sun.star.table.BorderLine2')
            linea.LineWidth = 18
            for i in range(5):
                c = s.getCellByPosition(i, n)
                c.TopBorder = c.BottomBorder = c.LeftBorder = c.RightBorder = linea
        s.getRows().getByIndex(n).OptimalHeight = True
        n += 1

    intestazioni = {
        'Materiale': ('MATERIALI', ('Materiale', 'Fornitore / DDT', 'Quantità', 'U.M.', '')),
        'Mezzo': ('MEZZI E ATTREZZATURE', ('Mezzo', 'Nolo da / proprietà', '', '', 'Ore')),
    }
    riepilogo = []
    anomalie = 0
    for righe in gruppi.values():
        data, foglio, impresa = righe[0][0], righe[0][1], righe[0][2]
        cantiere = righe[0][10]
        # l'impresa del rapporto puo' differire da quella delle singole persone
        impresa = next((x[2] for x in righe if x[3] != 'Personale'), impresa)
        meteo = ' '.join(x[4] for x in righe if x[3] == 'Meteo')
        if n:
            s.getRows().getByIndex(n).IsStartOfNewPage = True
        scrivi(('RAPPORTO GIORNALIERO DI CANTIERE',), ((0, 4),), True)
        scrivi((f'Lavori di: {cantiere}',), ((0, 4),))
        scrivi((f'Data: {giorno(data)}     Foglio n. {testo(foglio)}     Impresa: {impresa}     Meteo: {meteo}',), ((0, 4),))
        ore = {sez: sum(x[8] for x in righe if x[3] == sez and isinstance(x[8], float))
               for sez in ('Personale', 'Mezzo')}
        gruppi_lavoro = personale_per_lavorazione(righe)
        if gruppi_lavoro:
            scrivi(('',), ((0, 4),))
            scrivi(('PERSONALE E LAVORAZIONI',), ((0, 4),), True, 0xE2F0B6, True)
            scrivi(('Lavorazione / operaio', 'Impresa', 'Qualifica', '', 'Ore'),
                   ((2, 3),), True, None, True)
            celle = []
            for lavoro, addetti, ore_lavoro, operai in gruppi_lavoro:
                if addetti is None:
                    scrivi((lavoro,), ((0, 4),), True, 0xF2F2F2, True)
                else:
                    num = f'{testo(addetti)} addett{"o" if addetti == 1 else "i"}' if addetti != '' else ''
                    scrivi((lavoro, '', num, '', ore_lavoro), ((0, 1), (2, 3)),
                           True, 0xF2F2F2, True)
                for nome, dett, qual, h in operai:
                    scrivi((nome, dett, qual, '', h), ((2, 3),), bordo=True)
                    celle.append(f'E{n}')
            totale = f'=SUM({";".join(celle)})' if celle else ore['Personale']
            scrivi(('Totale ore personale', '', '', '', totale), ((0, 3),), True, None, True)
        for sezione, (titolo, colonne) in intestazioni.items():
            elenco = [x for x in righe if x[3] == sezione]
            if not elenco:
                continue
            scrivi(('',), ((0, 4),))
            scrivi((titolo,), ((0, 4),), True, 0xE2F0B6, True)
            scrivi(colonne, (), True, None, True)
            primo = n + 1
            for x in elenco:
                if sezione == 'Mezzo':
                    valori = (x[4], x[5], '', '', x[8])
                else:
                    valori = (x[4], x[5], x[6], x[7], x[8])
                scrivi(valori, bordo=True)
            if sezione == 'Mezzo':
                scrivi(('Totale ore', '', '', '', f'=SUM(E{primo}:E{n})'), ((0, 3),), True, None, True)
        note = '\n'.join(x[4] for x in righe if x[3] == 'Note')
        if note:
            scrivi(('',), ((0, 4),))
            scrivi(('NOTE',), ((0, 4),), True, 0xE2F0B6, True)
            scrivi((note,), ((0, 4),), bordo=True)
            s.getRows().getByIndex(n - 1).Height = 500 * (1 + len(note) // 90 + note.count('\n'))
        base = _cartella_doc(oDoc)
        cartella = os.path.join(base, 'FOTO', 'rapportino', righe[0][-1]) if base else ''
        if cartella and os.path.isdir(cartella):
            foto = sorted(f for f in os.listdir(cartella) if f.lower().endswith('.jpg'))
            if foto:
                scrivi(('',), ((0, 4),))
                scrivi(('FOTO',), ((0, 4),), True, 0xE2F0B6, True)
            for i in range(0, len(foto), 3):
                scrivi(('',), ((0, 4),))
                s.getRows().getByIndex(n - 1).Height = 4700
                for j, nome in enumerate(foto[i:i + 3]):
                    _inserisci_foto(oDoc, s, s.getCellByPosition(0, n - 1),
                                    os.path.join(cartella, nome), 5900, 4500, j * 6066)
        scrivi(('',), ((0, 4),))
        scrivi(("Per l'esecutore", '', 'Per il committente'), ((2, 4),))
        scrivi(('', '', ''), ((2, 4),))
        scrivi(('______________________', '', '______________________'), ((2, 4),))
        errori = controlli(righe)
        if errori:
            anomalie += 1
            scrivi(('',), ((0, 4),))
            scrivi(('DA VERIFICARE PRIMA DELLA FIRMA',), ((0, 4),), True, 0xFFDCD5, True)
            for e in errori:
                scrivi((e,), ((0, 4),), bordo=True)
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
