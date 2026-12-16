# -*- coding: utf-8 -*-
########################################################################
# LeenO - Computo Metrico
# Copyright (C) Giuseppe Vizziello - supporto@leeno.org
# Licenza LGPL http://www.gnu.org/licenses/lgpl.html
########################################################################

'''
Motore unico di impaginazione: applica a uno stile di pagina geometria, intestazione,
piè di pagina e font. Lo usano MENU_sistema_pagine (documento vivo) e l'esportazione PDF
(copia del documento), cosi' schermo e PDF non possono divergere.
'''
import uno
import LeenoSettings as LS
import LeenoUtils
import SheetUtils

# Stili senza intestazione e piè di pagina comuni: la copertina e il CdP, che riporta nel
# corpo i propri dati.
_STILE_COPERTINA = 'Page_Style_COPERTINE'


def contesto_stampa(oDoc, n_sal=None, extra=None, titolo=None):
    '''
    Dati calcolati una sola volta per tutti gli stili di pagina da applicare.

    oDoc { UNO } : documento di LeenO da cui leggere dati (S2, impostazioni, colonne visibili)
    n_sal { str | None } : [SAL] degli atti contabili
    extra { dict | None } : altri segnaposto {'[NOME]': valore}, es. [NUMERO_DOCUMENTO] del PDF
    titolo { str | None } : [DOCUMENTO] fisso; se None segue le colonne visibili (titolo_a_schermo)
    '''
    printSettings = LS.loadPrintSettings(oDoc)
    return {
        'printSettings': printSettings,
        'nomefile': LS.nome_file_documento(oDoc),
        'n_sal': n_sal,
        'extra': extra,
        'titolo': titolo,
        'testate': {},  # documento -> (testata pronta, dimensione, con firme)
    }


def applica_stile_pagina(oDoc, oStile, foglio_attivo, ctx, oDocStili=None):
    '''
    Applica allo stile di pagina `oStile` geometria e, per gli stili di LeenO che la
    portano, intestazione e piè di pagina.

    oDoc { UNO } : documento di LeenO, sorgente dei dati
    oStile { UNO } : stile di pagina
    oDocStili { UNO | None } : documento a cui appartiene lo stile, se e' una copia di oDoc
        (esportazione PDF): i campi numerici di pagina vanno creati li'. Se None e' oDoc
    foglio_attivo { str } : nome del foglio attivo, che sceglie il documento degli stili condivisi
    ctx { dict } : risultato di contesto_stampa
    '''
    if oDocStili is None:
        oDocStili = oDoc
    nome = oStile.DisplayName
    senza_intestazione = nome in (_STILE_COPERTINA, LS.STILE_PAGINA_CDP)
    oStile.HeaderIsOn = not senza_intestazione
    oStile.FooterIsOn = not senza_intestazione

    # margini, scala e centratura: definizione unica in LeenoSettings
    LS.set_page_margins(oStile)
    if nome in LS.STILI_CON_LINEA_PIEDE:
        LS.set_linea_piede(oStile, oDocStili.StyleFamilies.getByName('PageStyles'))

    if nome not in LS.STILI_TESTATA and nome not in LS.STILI_ATTI_CONTABILI:
        return

    chiave = LS.documento_dello_stile(nome, foglio_attivo)
    testate = ctx['testate']
    if chiave not in testate:
        testi = LS.impostazioni_documento(ctx['printSettings'], chiave)
        valori = LS.valori_segnaposto(oDoc, documento=ctx['titolo'] or LS.titolo_a_schermo(chiave, oDoc),
                                      nSal=ctx['n_sal'], nomefile=ctx['nomefile'],
                                      extra=ctx['extra'])
        testate[chiave] = (LS.testata_a_schermo(testi, valori, chiave),
                           LS.dimensione_testata(chiave), LS.ha_firme(testi))
    testata, htxt, con_firme = testate[chiave]

    if nome in LS.STILI_TESTATA:
        LS.set_page_borders(oStile)
    LS.scrivi_testata_stile(oDocStili, oStile, testata, htxt, con_firme)


# Formato di stampa: A4 verticale per tutti gli elaborati, A4 orizzontale solo per il Quadro di Raffronto
# (1/100 di mm).
_A4 = (21000, 29700)


def imposta_a4(oStile, orizzontale=False):
    '''Porta lo stile di pagina al formato A4, verticale o orizzontale.'''
    larghezza, altezza = _A4 if not orizzontale else _A4[::-1]
    oStile.IsLandscape = orizzontale
    oStile.Width = larghezza
    oStile.Height = altezza


# Area di stampa, righe da ripetere e salti pagina di ogni elaborato: unica definizione, usata da
# set_area_stampa (MENU_sistema_pagine) e dalla copia da cui si produce il PDF.
_FOGLI_CON_TITOLI = ('VARIANTE', 'COMPUTO', 'COMPUTO_print', 'Elenco Prezzi', 'CONTABILITA')
_FOGLI_SENZA_TITOLI = ('Analisi di Prezzo', 'cP_Cop', 'CdP')
_RIGA_TITOLI = 2
_ALTEZZA_RIGA_TITOLI = 800


def area_stampa(oSheet, raffronto=None, oDoc=None):
    '''
    Area di stampa del foglio come (riga iniziale, colonna finale, riga finale), colonna iniziale 0.
    Non modifica nulla. None se il foglio non va toccato (CONTABILITA con i Libretti emessi).

    raffronto { bool | None } : solo per Elenco Prezzi, True per il Quadro di Raffronto (fino alla
        colonna Z); None segue le colonne L, M, N nascoste, come a schermo
    oDoc { UNO | None } : documento vivo, per le aree con nome dei Libretti e del CdP
    '''
    ultima = SheetUtils.getLastUsedRow(oSheet)
    nome = oSheet.Name
    if nome in _FOGLI_CON_TITOLI:
        inizio, colonna, fine = _RIGA_TITOLI, 41, ultima
        if nome == 'Elenco Prezzi':
            if raffronto is None:
                colonne = oSheet.getColumns()
                raffronto = any(colonne.getByIndex(i).IsVisible == False for i in (11, 12, 13))
            if raffronto:
                colonna, fine = 25, max(2, ultima)
            else:
                colonna, fine = 6, max(2, ultima - 1)
        elif nome == 'CONTABILITA':
            colonna = 15
            if oDoc is not None and oDoc.NamedRanges.hasByName('_Lib_1'):
                return None
    elif nome == 'Analisi di Prezzo':
        inizio, colonna, fine = 1, 6, max(1, ultima - 1)
    elif nome == 'cP_Cop':
        inizio, colonna, fine = 0, 7, max(0, ultima - 1)
    elif nome == 'SAL':
        inizio, colonna, fine = 2, 5, ultima
    elif nome == 'CdP':
        # l'area dati dell'ultimo CdP emesso ('_CdP_n'), esclusa l'intestazione 'segue CdP'
        inizio, colonna, fine = 0, 5, ultima
        try:
            ultimo = 0
            for n in oDoc.NamedRanges.ElementNames:
                if n.startswith('_CdP_') and n[5:].isdigit() and int(n[5:]) > ultimo:
                    ultimo = int(n[5:])
            if not ultimo:
                raise LookupError('nessun nome area _CdP_n')
            area = oDoc.NamedRanges.getByName('_CdP_%d' % ultimo).ReferredCells.RangeAddress
            inizio, fine, colonna = area.StartRow, area.EndRow, area.EndColumn
        except Exception as _exc:
            LeenoUtils.log_errore('area_stampa: area del CdP', _exc)
    else:
        inizio, colonna, fine = 0, SheetUtils.getLastUsedColumn(oSheet), ultima
    return inizio, colonna, fine


def configura_area_stampa(oSheet, raffronto=None, oDoc=None):
    '''
    Imposta sul foglio area di stampa, riga da ripetere e salti pagina automatici (cancella quelli
    manuali), come MENU_sistema_pagine. Ritorna False se il foglio non va toccato.
    '''
    oSheet.removeAllManualPageBreaks()
    nome = oSheet.Name
    if nome in _FOGLI_CON_TITOLI:
        if oSheet.getCellByPosition(0, _RIGA_TITOLI).Rows.Height != _ALTEZZA_RIGA_TITOLI:
            oSheet.getCellByPosition(0, _RIGA_TITOLI).Rows.Height = _ALTEZZA_RIGA_TITOLI
        titoli = oSheet.getTitleRows() if oSheet.getPrintTitleRows() else None
        if not titoli or titoli.StartRow != _RIGA_TITOLI or titoli.EndRow != _RIGA_TITOLI:
            oTitoli = uno.createUnoStruct('com.sun.star.table.CellRangeAddress')
            oTitoli.Sheet = oSheet.RangeAddress.Sheet
            oTitoli.StartRow = _RIGA_TITOLI
            oTitoli.EndRow = _RIGA_TITOLI
            oSheet.setTitleRows(oTitoli)
            oSheet.setPrintTitleRows(True)
    elif nome in _FOGLI_SENZA_TITOLI:
        if oSheet.getPrintTitleRows():
            oSheet.setPrintTitleRows(False)

    area = area_stampa(oSheet, raffronto, oDoc)
    if area is None:
        return False
    inizio, colonna, fine = area
    attuali = oSheet.getPrintAreas()
    if len(attuali) == 1:
        a = attuali[0]
        if a.StartColumn == 0 and a.StartRow == inizio and a.EndColumn == colonna and a.EndRow == fine:
            return True
    oStampa = uno.createUnoStruct('com.sun.star.table.CellRangeAddress')
    oStampa.Sheet = oSheet.RangeAddress.Sheet
    oStampa.StartColumn = 0
    oStampa.StartRow = inizio
    oStampa.EndColumn = colonna
    oStampa.EndRow = fine
    oSheet.setPrintAreas((oStampa,))
    return True


def imposta_interruzioni_analisi(oSheet):
    '''Analisi di Prezzo: una nuova pagina dopo ogni scheda (riga '----'), salvo l'ultima.'''
    ultima = SheetUtils.getLastUsedRow(oSheet) + 1
    oSheet.removeAllManualPageBreaks()
    for riga in range(1, ultima):
        if oSheet.getCellByPosition(0, riga).String == '----':
            prossima = oSheet.getCellByPosition(0, riga + 2)
            if prossima.CellStyle != 'Ultimus_centro':
                prossima.Rows.IsStartOfNewPage = True


# Colonna della descrizione nell'Elenco Prezzi; tolleranza (1/100 di mm) che evita di superare la
# larghezza utile per arrotondamenti, perche' la scala "adatta alla larghezza" rimpicciolirebbe la stampa.
_COLONNA_DESCRIZIONE = 1
_TOLLERANZA_LARGHEZZA = 20


def riempi_larghezza(oSheet, oStile, colonna=_COLONNA_DESCRIZIONE):
    '''
    Allarga la colonna della descrizione perche' le colonne visibili dell'area di stampa riempiano la
    larghezza utile della pagina (larghezza meno margini). Non restringe mai: se le colonne sono gia'
    piu' larghe, ci pensa la scala automatica. Va applicata alla copia da stampare, non al foglio vivo.
    Ritorna di quanto ha allargato la colonna (1/100 di mm).
    '''
    aree = oSheet.getPrintAreas()
    if not aree:
        return 0
    colonne = oSheet.getColumns()
    utile = oStile.Width - oStile.LeftMargin - oStile.RightMargin
    occupata = sum(colonne.getByIndex(i).Width
                   for i in range(aree[0].StartColumn, aree[0].EndColumn + 1)
                   if colonne.getByIndex(i).IsVisible)
    extra = utile - occupata - _TOLLERANZA_LARGHEZZA
    if extra <= 0:
        return 0
    oColonna = colonne.getByIndex(colonna)
    oColonna.Width = oColonna.Width + extra
    return extra


def scala_a_margini(oSheet, oStile, margine):
    '''
    Imposta sullo stile la scala percentuale che porta l'area di stampa del foglio a riempire la
    pagina meno il margine su ogni lato (1/100 di mm): ingrandisce o riduce, scegliendo il lato che
    limita (larghezza o altezza). Sostituisce la scala "adatta alla larghezza", che non ingrandisce.
    Si applica dopo i margini e dopo l'altezza righe. Ritorna la scala (%), o None senza area.
    '''
    aree = oSheet.getPrintAreas()
    if not aree:
        return None
    a = aree[0]
    colonne = oSheet.getColumns()
    righe = oSheet.getRows()
    larghezza = sum(colonne.getByIndex(i).Width for i in range(a.StartColumn, a.EndColumn + 1)
                    if colonne.getByIndex(i).IsVisible)
    altezza = sum(righe.getByIndex(i).Height for i in range(a.StartRow, a.EndRow + 1)
                  if righe.getByIndex(i).IsVisible)
    if larghezza <= 0 or altezza <= 0:
        return None
    utile_l = oStile.Width - 2 * margine - _TOLLERANZA_LARGHEZZA
    utile_a = oStile.Height - 2 * margine
    scala = max(10, min(400, int(min(utile_l / larghezza, utile_a / altezza) * 100)))
    oStile.ScaleToPagesX = 0
    oStile.ScaleToPagesY = 0
    oStile.PageScale = scala
    return scala
