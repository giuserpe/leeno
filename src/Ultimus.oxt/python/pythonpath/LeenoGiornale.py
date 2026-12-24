#!/usr/bin/env python3
# -*- Mode: Python; coding: utf-8; indent-tabs-mode: nil; tab-width: 4 -*-
########################################################################
# LeenO - Computo Metrico
# Template assistito per la compilazione di Computi Metrici Estimativi
# Copyright (C) Giuseppe Vizziello - supporto@leeno.org
# Licenza LGPL http://www.gnu.org/licenses/lgpl.html
# Il codice contenuto in questo modulo è parte integrante dell'estensione LeenO
# Vi sarò grato se vorrete segnalarmi i malfunzionamenti (veri o presunti)
# Sono inoltre graditi suggerimenti in merito alle gestione della
# Contabilità Lavori e per l'ottimizzazione del codice.
########################################################################

#~ MsgBox('''Per segnalare questo problema,
#~ contatta il canale Telegram
#~ https://t.me/leeno_computometrico''', 'ERRORE!')

#~ documentazione ufficiale: https://api.libreoffice.org/
#~ import subprocess
#~ import psutil
import datetime
import os
import re
import struct
import tempfile

import uno
# cos'e' il namespace:
# http://www.html.it/articoli/il-misterioso-mondo-dei-namespaces-1/
from com.sun.star.awt import Point, Size
from com.sun.star.beans import PropertyValue
from com.sun.star.lang import Locale
from com.sun.star.table.CellHoriJustify import LEFT
from com.sun.star.table.CellVertJustify2 import BOTTOM
#~ from com.sun.star.table.CellContentType import TEXT, EMPTY, VALUE, FORMULA

import Dialogs
import LeenoPagina
import LeenoSettings
import LeenoTimbro
import LeenoUtils
import pyleeno as PL
import SheetUtils
########################################################################


def creaGiornale():
    '''Crea un nuovo documento Giornale dei Lavori a partire dal modello ODS.'''
    desktop = LeenoUtils.getDesktop()
    opz = PropertyValue()
    opz.Name = 'AsTemplate'
    opz.Value = True
    document = desktop.loadComponentFromURL(
        PL.LeenO_path() + '/template/leeno/Giornale_Lavori.ods', "_blank", 0,
        (opz, ))
    return document
    
    
########################################################################


_FORMATO_DATA = '"Data: "NN GG/MM/AAAA'
_FIRME = ('Il compilatore ______________________' + ' ' * 20 +
          'Il Direttore dei Lavori ______________________')
_ESTENSIONI_FOTO = ('.jpg', '.jpeg', '.png')
_FOTO_PER_RIGA = 3
_ALTEZZA_FOTO = 4500   # 1/100 mm
_ALTEZZA_FIRME = 1600
# orientamento EXIF -> RotateAngle (centesimi di grado, antiorario)
_ROTAZIONI = {3: 18000, 6: 27000, 8: 9000}


def data_da_etichetta(testo):
    """Data di una riga 'Data: ...' (anche i vecchi giornali, scritti come testo)."""
    m = re.search(r'^Data:.*?(\d{1,2})/(\d{1,2})/(\d{4}|\d{2})', testo or '')
    if not m:
        return None
    g, me, a = (int(x) for x in m.groups())
    try:
        return datetime.date(a + 2000 if a < 100 else a, me, g)
    except ValueError:
        return None


def testi_colonna_a(oSheet):
    """Testi visualizzati della colonna A: le celle data sono numeri formattati."""
    ultima = SheetUtils.getLastUsedRow(oSheet)
    dati = oSheet.getCellRangeByPosition(0, 0, 0, ultima).getDataArray()
    return [v if isinstance(v, str) else oSheet.getCellByPosition(0, i).String
            for i, (v,) in enumerate(dati)]


def _blocchi(testi):
    """[(riga della data, ultima riga)] di ogni giornata."""
    inizi = [i for i, t in enumerate(testi) if t.startswith('Data:')]
    return [(a, b - 1) for a, b in zip(inizi, inizi[1:] + [len(testi)])]


def _scrivi_data(oDoc, cella, data):
    lingua = Locale('it', 'IT', '')
    formati = oDoc.getNumberFormats()
    chiave = formati.queryKey(_FORMATO_DATA, lingua, False)
    if chiave == -1:
        chiave = formati.addNew(_FORMATO_DATA, lingua)
    cella.Value = (data - datetime.date(1899, 12, 30)).days
    cella.NumberFormat = chiave
    cella.HoriJustify = LEFT


def nuovo_giorno(data=None, oDoc=None):
    """
    Inserisce nel GIORNALE il blocco di GIORNALE_BIANCO per la data indicata
    (oggi se omessa), in ordine cronologico, e comprime le altre giornate.
    Se la data esiste gia' non duplica il blocco.
    Restituisce l'indice (da 0) della riga con la data.
    """
    oDoc = oDoc or LeenoUtils.getDocument()
    data = data or datetime.date.today()
    oSheet = oDoc.Sheets.getByName('GIORNALE')
    testi = testi_colonna_a(oSheet)
    blocchi = _blocchi(testi)
    date = [data_da_etichetta(testi[a]) for a, _ in blocchi]

    for a, b in blocchi:
        oSheet.ungroup(oSheet.getCellRangeByPosition(0, a, 0, b).RangeAddress, 1)
        oSheet.getCellRangeByPosition(0, a, 0, b).Rows.IsVisible = True

    if data in date:
        riga = blocchi[date.index(data)][0]
    else:
        riga = next((a for (a, _), d in zip(blocchi, date) if d and d > data),
                    len(testi))
        modello = oDoc.NamedRanges.giornale_bianco.ReferredCells.RangeAddress
        righe = modello.EndRow - modello.StartRow + 1
        if riga < len(testi):
            oSheet.Rows.insertByIndex(riga, righe)
        oSheet.copyRange(oSheet.getCellByPosition(0, riga).CellAddress, modello)
        _scrivi_data(oDoc, oSheet.getCellByPosition(0, riga), data)
        oSheet.getCellRangeByPosition(0, riga, 0, riga + righe - 1).Rows.OptimalHeight = True

    for a, b in _blocchi(testi_colonna_a(oSheet)):
        if a != riga and b > a:
            oRighe = oSheet.getCellRangeByPosition(0, a + 1, 0, b)
            oSheet.group(oRighe.RangeAddress, 1)
            oRighe.Rows.IsVisible = False
    return riga


def _foto_del_giorno(cartella, data):
    if not cartella or not data:
        return []
    percorso = os.path.join(cartella, 'FOTO', data.strftime('%Y%m%d'))
    if not os.path.isdir(percorso):
        return []
    return [os.path.join(percorso, n) for n in sorted(os.listdir(percorso))
            if n.lower().endswith(_ESTENSIONI_FOTO)]


def _nascondi_campi_vuoti(oSheet, inizio, fine, con_foto):
    """Nasconde titolo e contenuto dei campi non compilati."""
    campi = []
    for r in range(inizio + 1, fine + 1):
        cella = oSheet.getCellByPosition(0, r)
        if cella.CellStyle == 'titolo':
            campi.append([r])
        elif campi:
            campi[-1].append(r)
    for righe in campi:
        testi = {r: oSheet.getCellByPosition(0, r).String.strip() for r in righe[1:]}
        # il collegamento alla cartella e' inutile quando ci sono le miniature
        link = [r for r, t in testi.items() if con_foto and t.startswith('Apri')]
        pieno = any(t and r not in link for r, t in testi.items())
        for r in (link if pieno else righe):
            oSheet.Rows.getByIndex(r).IsVisible = False


def orientamento_exif(dati):
    """
    (orientamento, posizione del valore, ordine dei byte) del tag EXIF di un
    JPEG; (1, None, None) se il tag manca o il file non e' leggibile.
    """
    nessuno = (1, None, None)
    if dati[:2] != b'\xff\xd8':
        return nessuno
    i = 2
    try:
        while dati[i] == 0xFF and dati[i + 1] != 0xDA:
            lunghezza = struct.unpack('>H', dati[i + 2:i + 4])[0]
            if dati[i + 1] == 0xE1 and dati[i + 4:i + 10] == b'Exif\0\0':
                tiff = i + 10
                ordine = {b'II': '<', b'MM': '>'}[dati[tiff:tiff + 2]]
                ifd = tiff + struct.unpack(ordine + 'I', dati[tiff + 4:tiff + 8])[0]
                for n in range(struct.unpack(ordine + 'H', dati[ifd:ifd + 2])[0]):
                    voce = ifd + 2 + 12 * n
                    if struct.unpack(ordine + 'H', dati[voce:voce + 2])[0] == 0x0112:
                        valore = struct.unpack(ordine + 'H', dati[voce + 8:voce + 10])[0]
                        return valore, voce + 8, ordine
                return nessuno
            i += 2 + lunghezza
    except (IndexError, KeyError, struct.error):
        pass
    return nessuno


def _carica_foto(percorso):
    """
    (grafica, angolo di rotazione) di una foto. Il tag di orientamento viene
    azzerato su una copia temporanea: LibreOffice non puo' cosi' applicarlo
    una seconda volta e la rotazione e' la stessa in tutte le versioni.
    """
    ctx = LeenoUtils.getComponentContext()
    with open(percorso, 'rb') as f:
        dati = bytearray(f.read())
    orientamento, posizione, ordine = orientamento_exif(bytes(dati))
    if orientamento not in _ROTAZIONI:
        return LeenoTimbro.carica_grafica(ctx, percorso), 0
    dati[posizione:posizione + 2] = struct.pack(ordine + 'H', 1)
    with tempfile.TemporaryDirectory() as cartella:
        copia = os.path.join(cartella, 'foto.jpg')
        with open(copia, 'wb') as f:
            f.write(dati)
        grafica = LeenoTimbro.carica_grafica(ctx, copia)
        if grafica is not None:
            grafica.SizePixel  # forza la lettura prima di eliminare la copia
    return grafica, _ROTAZIONI[orientamento]


def _inserisci_foto(nDoc, oSheet, riga, files):
    larghezza = oSheet.Columns.getByIndex(0).Width // _FOTO_PER_RIGA
    for n, percorso in enumerate(files):
        grafica, angolo = _carica_foto(percorso)
        if grafica is None:
            continue
        px = grafica.SizePixel
        coricata = angolo in (9000, 27000)
        visti_w, visti_h = (px.Height, px.Width) if coricata else (px.Width, px.Height)
        scala = min((larghezza - 200) / visti_w, (_ALTEZZA_FOTO - 200) / visti_h)
        cella = oSheet.getCellByPosition(0, riga + n // _FOTO_PER_RIGA)
        forma = nDoc.createInstance('com.sun.star.drawing.GraphicObjectShape')
        oSheet.DrawPage.add(forma)
        forma.Graphic = grafica
        forma.setSize(Size(int(px.Width * scala), int(px.Height * scala)))
        forma.Anchor = cella
        forma.RotateAngle = angolo
        x = cella.Position.X + (n % _FOTO_PER_RIGA) * larghezza + 100
        y = cella.Position.Y + 100
        forma.setPosition(Point(x, y))
        # la rotazione sposta l'ingombro rispetto alla posizione: si compensa
        ingombro, posto = forma.BoundRect, forma.Position
        forma.setPosition(Point(posto.X + x - ingombro.X, posto.Y + y - ingombro.Y))


def _salti_pagina(oSheet, oStile):
    """Ogni giornata resta intera nella pagina, se ci sta. Restituisce le righe troppo alte."""
    utile = oStile.Height - oStile.TopMargin - oStile.BottomMargin
    if oStile.HeaderIsOn:
        utile -= oStile.HeaderHeight
    if oStile.FooterIsOn:
        utile -= oStile.FooterHeight
    utile = utile * 100 // (oStile.PageScale or 100) - 300

    def altezza(r):
        riga = oSheet.Rows.getByIndex(r)
        return riga.Height if riga.IsVisible else 0

    testi = testi_colonna_a(oSheet)
    # la riga di intestazione si ripete in testa a ogni pagina
    titolo = altezza(0)
    utile -= titolo
    usata = 0
    alte = []
    for a, b in _blocchi(testi):
        blocco = sum(altezza(r) for r in range(a, b + 1))
        if usata + blocco > utile and a > 1:
            oSheet.Rows.getByIndex(a).IsStartOfNewPage = True
            usata = 0
        for r in range(a, b + 1):
            h = altezza(r)
            if h > utile:
                alte.append(data_da_etichetta(testi[a]))
            if usata + h > utile:
                # nuova pagina: le firme si portano dietro la riga precedente
                if r == b and r > a:
                    oSheet.Rows.getByIndex(r - 1).IsStartOfNewPage = True
                    usata = altezza(r - 1) + h
                else:
                    usata = h
            else:
                usata += h
    return alte


def _testata_e_piede(nDoc, oStile, nomefile):
    """
    Intestazione e pie' di pagina della copia di stampa, scritti dal motore
    comune: i giornali gia' compilati conservano nello stile quelli vecchi
    (luogo fisso e firme a fondo pagina).
    """
    oStile.HeaderIsOn = True
    oStile.FooterIsOn = True
    testata = {'intSx': '', 'intCenter': '', 'intDx': 'Giornale dei Lavori',
               'ppSx': 'realizzato con LeenO: ' + nomefile, 'ppCenter': '',
               'ppDx': 'Pagina [PAGINA]/[PAGINE]'}
    LeenoSettings.scrivi_testata_stile(
        nDoc, oStile, testata, LeenoSettings.dimensione_testata('GIORNALE'), False)


def _altezza_titolo(oSheet):
    """La riga di intestazione deve contenere il logo per intero."""
    riga = oSheet.Rows.getByIndex(0)
    fondo = max((f.Position.Y + f.Size.Height for f in
                 (oSheet.DrawPage.getByIndex(i) for i in range(oSheet.DrawPage.Count))
                 if f.Position.Y < riga.Height), default=0)
    if fondo + 100 > riga.Height:
        riga.Height = fondo + 100


def prepara_stampa(nDoc, cartella, avvisi, nomefile=''):
    """
    Prepara la copia di stampa del GIORNALE: tutte le giornate aperte, campi
    vuoti nascosti, miniature delle foto, firme in coda a ogni giornata.
    Il documento di lavoro non viene toccato.
    """
    oSheet = nDoc.Sheets.getByName('GIORNALE')
    LeenoPagina.imposta_a4(nDoc.StyleFamilies.getByName('PageStyles').getByName(oSheet.PageStyle))
    _testata_e_piede(
        nDoc, nDoc.StyleFamilies.getByName('PageStyles').getByName(oSheet.PageStyle), nomefile)
    _altezza_titolo(oSheet)
    testi = testi_colonna_a(oSheet)
    tutto = oSheet.getCellRangeByPosition(0, 0, 0, len(testi) - 1)
    tutto.Rows.IsVisible = True
    for r in range(len(testi)):
        oSheet.Rows.getByIndex(r).IsStartOfNewPage = False

    aggiunte = 0
    miniature = []
    for a, b in _blocchi(testi):
        data = data_da_etichetta(testi[a])
        a, b = a + aggiunte, b + aggiunte
        files = _foto_del_giorno(cartella, data)
        _nascondi_campi_vuoti(oSheet, a, b, bool(files))
        righe_foto = -(-len(files) // _FOTO_PER_RIGA)
        nuove = righe_foto + 1
        oSheet.Rows.insertByIndex(b + 1, nuove)
        for k in range(nuove):
            riga = oSheet.Rows.getByIndex(b + 1 + k)
            riga.IsVisible = True
            riga.Height = _ALTEZZA_FOTO if k < righe_foto else _ALTEZZA_FIRME
            cella = oSheet.getCellByPosition(0, b + 1 + k)
            cella.CellStyle = 'contenuto'
            cella.String = '' if k < righe_foto else _FIRME
        cella.VertJustify = BOTTOM
        if files:
            miniature.append((b + 1, files))
        aggiunte += nuove

    for riga, files in miniature:
        _inserisci_foto(nDoc, oSheet, riga, files)
    stile = nDoc.StyleFamilies.getByName('PageStyles').getByName(oSheet.PageStyle)
    avvisi.extend(_salti_pagina(oSheet, stile))
    area = oSheet.getCellRangeByPosition(0, 0, 0, len(testi) - 1 + aggiunte).RangeAddress
    oSheet.setPrintAreas((area,))


def esporta_pdf(oDoc, destinazione):
    """PDF del GIORNALE. Restituisce le date con un testo piu' alto della pagina."""
    url = oDoc.getURL()
    cartella = os.path.dirname(uno.fileUrlToSystemPath(url)) if url else None
    avvisi = []
    SheetUtils.pdfExport(
        oDoc, [oDoc.Sheets.getByName('GIORNALE')], destinazione,
        preparaCopia=lambda nDoc, stili: prepara_stampa(
            nDoc, cartella, avvisi, os.path.basename(uno.fileUrlToSystemPath(url)) if url else ''))
    return avvisi


def MENU_pdf_giornale():
    """Esporta in PDF il Giornale dei Lavori."""
    oDoc = LeenoUtils.getDocument()
    if not oDoc.Sheets.hasByName('GIORNALE'):
        Dialogs.Exclamation(Title='Giornale dei Lavori',
                            Text='Il documento attivo non è un Giornale dei Lavori.')
        return
    if not any(t.startswith('Data:')
               for t in testi_colonna_a(oDoc.Sheets.getByName('GIORNALE'))):
        Dialogs.Exclamation(Title='Giornale dei Lavori', Text='Non ci sono giornate da stampare.')
        return
    # nome proposto e cartella di partenza: quelli del documento
    url = oDoc.getURL()
    percorso = uno.fileUrlToSystemPath(url) if url else ''
    nome = os.path.splitext(os.path.basename(percorso))[0] or 'Giornale_dei_Lavori'
    destinazione = Dialogs.FileSelect('Esporta il Giornale in PDF', '*.*', 1,
                                      startPath=os.path.dirname(percorso) or None,
                                      defaultName=nome + '.pdf')
    if not destinazione:
        return
    if not destinazione.lower().endswith('.pdf'):
        destinazione += '.pdf'
    alte = esporta_pdf(oDoc, destinazione)
    testo = 'PDF creato:\n' + destinazione
    if alte:
        testo += ('\n\nAttenzione: controllare le giornate con un campo più lungo di una pagina:\n' +
                  ', '.join(sorted({d.strftime('%d/%m/%Y') for d in alte if d})))
    Dialogs.Info(Title='Giornale dei Lavori', Text=testo)
    # importato qui: LeenoPdf carica mezza estensione e serve solo a questo
    import LeenoPdf
    LeenoPdf._apriCartella(os.path.dirname(destinazione))


def MENU_nuovo_giorno():
    '''
    Apre un nuovo giornale lavori o inserisce nuovo giorno
    '''
    oDoc = LeenoUtils.getDocument()
    if oDoc.getSheets().hasByName('GIORNALE_BIANCO'):
        PL.GotoSheet('GIORNALE')
    else:
        creaGiornale()
    oDoc = LeenoUtils.getDocument()
    riga = nuovo_giorno(oDoc=oDoc)
    PL._gotoCella(0, riga + 2)
    return
