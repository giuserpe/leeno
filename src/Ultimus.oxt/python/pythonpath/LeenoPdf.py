########################################################################
# LeenO - Computo Metrico
# Copyright (C) Giuseppe Vizziello - supporto@leeno.org
# Licenza LGPL http://www.gnu.org/licenses/lgpl.html
########################################################################

import os
import unohelper
from com.sun.star.awt import XActionListener, XItemListener

import LeenoUtils
import LeenoContab
import DocUtils
import SheetUtils
import Dialogs
import LeenoSettings
import LeenoCopertine
import LeenoTimbro
import LeenoPagina
import LeenoSheetUtils
import LeenoConfig


_EXPORTSETTINGSITEMS = (
    'cbElencoPrezzi',
    'cbComputoMetrico',
    'cbCostiManodopera',
    'cbQuadroRaffronto',
    'cbVariante',
    'cbAnalisi',
    'cbRichiesta',
    'cbLibretto',
    'cbRegistro',
    'cbSAL',
    'cbCdP',
    'cbCopertine',
    'cbFondoBianco',
    'cbTimbro',
)

# caselle attive se il valore manca (documenti o config precedenti)
_EXPORTCBDEFAULT = {'cbCopertine': True, 'cbFondoBianco': True}

# Numero di tavola di ogni elaborato: fisso, a due cifre, progressivo nell'ordine del dialogo.
# L'associazione elaborato-numero e' univoca e non si modifica.
_NUMERI_TAVOLA = {'Analisi': '01', 'ElencoPrezzi': '02', 'ComputoMetrico': '03', 'Richiesta': '04',
                  'Variante': '05', 'CostiManodopera': '06', 'QuadroRaffronto': '07',
                  'Libretto': '08', 'Registro': '09', 'SAL': '10', 'CdP': '11'}

# voce dell'elenco dei SAL per lo Stato Finale (area _SAL_FINALE del foglio SAL)
_SAL_FINALE = 'Finale'


def _tavola(numero):
    """Numero di tavola a due cifre ("3" -> "03"); un testo non numerico resta com'e'."""
    testo = str(numero).strip()
    return testo.zfill(2) if testo.isdigit() else testo


# atti contabili esportabili per singolo SAL: (nome file, chiave del documento in LeenoSettings)
_DOCUMENTI_SAL = {
    'Libretto': ('LibrettoMisure', 'LIBRETTO'),
    'Registro': ('RegistroContabilita', 'REGISTRO'),
    'SAL': ('SAL', 'SAL'),
    'CdP': ('CertificatoPagamento', 'CDP'),
}

def loadExportSettings(oDoc):
    """Carica le impostazioni di esportazione PDF dal documento o dalla configurazione."""
    cfg = LeenoConfig.Config()
    data = DocUtils.loadDataBlock(oDoc, 'ImpostazioniExport')
    if data is None or len(data) == 0:
        data = cfg.readBlock('ImpostazioniExport', True)
    return data

def storeExportSettings(oDoc, es):
    """Salva le impostazioni di esportazione PDF nel documento e nella configurazione."""
    cfg = LeenoConfig.Config()

    DocUtils.storeDataBlock(oDoc, 'ImpostazioniExport', es)
    cfg.writeBlock('ImpostazioniExport', es, True)


def prepareCover(oDoc, nDoc, docSubst, chiave=None, nSal=None):
    '''
    Aggiunge al documento di stampa nDoc la copertina dell'elaborato `chiave` e la compila
    (scelta e compilazione sono in LeenoCopertine).
    docSubst: segnaposto che prevalgono su quelli di S2, soprattutto [DOCUMENTO] e [NUMERO_DOCUMENTO].
    [PAGINE] resta nella copertina fino a preparaCopia, che lo sostituisce con il numero reale.
    Ritorna True se la copertina e' stata aggiunta.
    '''
    return LeenoCopertine.aggiungi_copertina(oDoc, nDoc, chiave, docSubst, nSal) is not None


_DLG_ESPORTAZIONE_PDF = (
    'vnd.sun.star.script:UltimusFree2.DlgEsportazionePdf'
    '?language=Basic&location=application')

_EXPORTSETTINGSCHECKS = tuple(k for k in _EXPORTSETTINGSITEMS if k.startswith('cb'))


# elaborati del dialogo (chiave dei controlli np/cb) e foglio da cui dipendono, nell'ordine del dialogo
_ELABORATI = (
    ('Analisi', 'Analisi di Prezzo'),
    ('ElencoPrezzi', 'Elenco Prezzi'),
    ('ComputoMetrico', 'COMPUTO'),
    ('Richiesta', 'Richiesta offerta'),
    ('Variante', 'VARIANTE'),
    ('CostiManodopera', 'COMPUTO'),
    ('QuadroRaffronto', 'Elenco Prezzi'),
)
# atti contabili senza versione finale: con lo Stato Finale resta solo il SAL
_ATTI_SENZA_FINALE = ('Libretto', 'Registro', 'CdP')


class _AzioniDialogo(unohelper.Base, XActionListener, XItemListener):
    """
    Comportamento del dialogo di esportazione: pulsanti Tutti/Nessuno, Sfoglia e Impostazioni stampa
    (apre DlgImpostazioniStampa tramite LeenoSettings.MENU_PrintSettings), numero di tavola
    attivo solo per gli elaborati spuntati, righe disattivate se manca il foglio o con lo Stato
    Finale, conteggio degli elaborati selezionati.
    """
    def __init__(self, oDlg, assenti=(), conSal=True):
        self._oDlg = oDlg
        self._model = oDlg.getModel()
        self._assenti = frozenset(assenti)  # chiavi degli elaborati con il foglio mancante
        self._conSal = conSal
        self._memo = {}  # stato delle caselle disattivate, da ripristinare

    def _finale(self):
        return self._oDlg.getControl('listSal').getSelectedItem() == _SAL_FINALE

    def escluse(self):
        """Caselle da considerare spente nel dialogo, anche se salvate come attive."""
        chiavi = {'cb' + k for k in self._assenti}
        if self._finale():
            chiavi |= {'cb' + k for k in _ATTI_SENZA_FINALE}
        return chiavi

    def _disponibile(self, chiave):
        if chiave in self._assenti:
            return False
        if chiave in _DOCUMENTI_SAL:
            return self._conSal and not (self._finale() and chiave in _ATTI_SENZA_FINALE)
        return True

    def aggiorna(self):
        """Allinea abilitazioni, numeri di tavola, conteggio e pulsante Esporta."""
        m = self._model
        selezionati = 0
        for chiave in [k for k, _ in _ELABORATI] + list(_DOCUMENTI_SAL):
            if not (m.hasByName('cb' + chiave) and m.hasByName('np' + chiave)):
                continue
            cb, np = m.getByName('cb' + chiave), m.getByName('np' + chiave)
            if self._disponibile(chiave):
                if not cb.Enabled:
                    cb.State = self._memo.pop(chiave, cb.State)
                cb.Enabled = True
            else:
                if cb.Enabled:
                    self._memo[chiave] = cb.State
                cb.Enabled = False
                cb.State = 0
            np.Enabled = bool(cb.Enabled and cb.State)
            selezionati += 1 if (cb.Enabled and cb.State) else 0
        if m.hasByName('lblConteggio'):
            m.getByName('lblConteggio').Label = (
                'Nessun elaborato selezionato' if selezionati == 0 else
                '1 elaborato selezionato' if selezionati == 1 else
                '%d elaborati selezionati' % selezionati)
        if m.hasByName('btnOk'):
            m.getByName('btnOk').Enabled = selezionati > 0

    def _imposta_elaborati(self, stato):
        for chiave, _ in _ELABORATI:
            if self._model.hasByName('cb' + chiave) and self._disponibile(chiave):
                self._model.getByName('cb' + chiave).State = stato
        self.aggiorna()

    def actionPerformed(self, ev):
        try:
            comando = ev.ActionCommand
            if comando == 'tutti':
                self._imposta_elaborati(1)
            elif comando == 'nessuno':
                self._imposta_elaborati(0)
            elif comando == 'cartella':
                folder = Dialogs.FolderSelect()
                if folder is not None:
                    oEdit = self._model.getByName('pathEdit')
                    oEdit.Text = os.path.join(folder, '')
                    oEdit.HelpText = oEdit.Text
            elif comando == 'impostazioni':
                # dialogo modale sopra questo: salva nel documento al proprio OK, poi si torna qui
                LeenoSettings.MENU_PrintSettings()
                if self._model.hasByName('cbTimbro'):
                    percorso, _ = LeenoSettings.timbro_da_impostazioni(
                        LeenoSettings.loadPrintSettings(LeenoUtils.getDocument()))
                    if percorso:
                        self._model.getByName('cbTimbro').State = 1
        except Exception as _exc:
            LeenoUtils.log_errore('PdfDialog: azione ' + str(ev.ActionCommand), _exc)

    def itemStateChanged(self, ev):
        try:
            self.aggiorna()
        except Exception as _exc:
            LeenoUtils.log_errore('PdfDialog: aggiornamento', _exc)

    def disposing(self, ev):
        return None


def PdfDialog(es, listaSal=(), salFinale=False):
    """
    Crea la finestra di dialogo per l'esportazione dei documenti in PDF
    (UltimusFree2.DlgEsportazionePdf) precompilata con le impostazioni es.
    listaSal: numeri di SAL registrati (stringhe); se vuota gli atti contabili
    vengono disabilitati. salFinale: aggiunge in coda la voce dello Stato Finale.
    Restituisce (oDlg, azioni): le azioni vanno tenute vive finche' il dialogo e' aperto e
    danno le caselle da considerare spente (azioni.escluse()).
    """
    ctx = LeenoUtils.getComponentContext()
    dp = ctx.ServiceManager.createInstance('com.sun.star.awt.DialogProvider')
    oDlg = dp.createDialog(_DLG_ESPORTAZIONE_PDF)
    oModel = oDlg.getModel()

    base = LeenoUtils.LeenO_path() + '/python/pythonpath/'
    if oModel.hasByName('imgPdf'):
        oModel.getByName('imgPdf').ImageURL = base + 'Icons-Big/pdf.png'

    oDoc = LeenoUtils.getDocument()
    conTimbro = False
    try:
        percorso, _ = LeenoSettings.timbro_da_impostazioni(LeenoSettings.loadPrintSettings(oDoc))
        conTimbro = bool(percorso)
    except Exception as _exc:
        LeenoUtils.log_errore('PdfDialog: lettura impostazioni timbro', _exc)

    for key in _EXPORTSETTINGSITEMS:
        # il dialogo installato puo' essere piu' vecchio del codice: un controllo assente non blocca
        if not oModel.hasByName(key):
            continue
        attivo = es.get(key, _EXPORTCBDEFAULT.get(key, False))
        if key == 'cbTimbro' and conTimbro:
            attivo = True
        oModel.getByName(key).State = 1 if attivo else 0
    # numero di tavola: testo fisso di ogni elaborato
    for chiave, numero in _NUMERI_TAVOLA.items():
        if oModel.hasByName('np' + chiave):
            oModel.getByName('np' + chiave).Label = numero

    # elenco dei SAL: gli atti contabili sono disponibili solo se esiste almeno un SAL
    oList = oDlg.getControl('listSal')
    if len(listaSal) > 0:
        voci = tuple(listaSal) + ((_SAL_FINALE,) if salFinale else ())
        oList.addItems(voci, 0)
        oList.selectItem(listaSal[-1], True)  # propone l'ultimo SAL numerato

    # elaborati il cui foglio manca nel documento
    assenti = [k for k, foglio in _ELABORATI if not oDoc.Sheets.hasByName(foglio)]

    percorso = Dialogs.getDefaultPath()
    oModel.getByName('pathEdit').Text = percorso
    oModel.getByName('pathEdit').HelpText = percorso

    azioni = _AzioniDialogo(oDlg, assenti, len(listaSal) > 0)
    for nome, comando in (('btnCartella', 'cartella'), ('btnElaboratiTutti', 'tutti'),
                          ('btnElaboratiNessuno', 'nessuno'),
                          ('btnImpostazioniStampa', 'impostazioni')):
        if oModel.hasByName(nome):
            oBtn = oDlg.getControl(nome)
            oBtn.setActionCommand(comando)
            oBtn.addActionListener(azioni)
    for chiave in [k for k, _ in _ELABORATI] + list(_DOCUMENTI_SAL):
        if oModel.hasByName('cb' + chiave):
            oDlg.getControl('cb' + chiave).addItemListener(azioni)
    oList.addItemListener(azioni)
    azioni.aggiorna()
    return oDlg, azioni


def _leggiImpostazioniExport(oDlg, es, escluse=()):
    """
    Legge dal dialogo i valori elencati in _EXPORTSETTINGSITEMS.
    I controlli disabilitati conservano il valore precedente di es. escluse: caselle da dare come spente (foglio assente, Stato Finale).
    """
    oModel = oDlg.getModel()
    res = {}
    for key in _EXPORTSETTINGSITEMS:
        if key in escluse:
            res[key] = False
            continue
        if not oModel.hasByName(key):
            res[key] = es.get(key, _EXPORTCBDEFAULT.get(key, False))
            continue
        oItem = oModel.getByName(key)
        if not oItem.Enabled:
            res[key] = es.get(key, _EXPORTCBDEFAULT.get(key, False))
        else:
            res[key] = bool(oItem.State)
    return res


def _pagineFoglio(oSheet, area=None):
    """Numero di pagine di stampa del foglio o, se indicata, dell'area."""
    breaks = oSheet.RowPageBreaks
    if area is None:
        return len(breaks) - 1
    # interruzioni interne all'area + 1
    return len([b for b in breaks if area.StartRow < b.Position <= area.EndRow]) + 1


def _pagineStampa(nDoc, oSheet, area=None):
    """
    Numero di pagine che il foglio produce in stampa, a layout definitivo. Si chiede al motore di
    stampa (getRendererCount sull'area): RowPageBreaks elenca le sole interruzioni manuali, senza
    quelle automatiche, e darebbe un numero troppo basso.
    """
    aree = oSheet.getPrintAreas()
    indirizzo = aree[0] if aree else area
    try:
        if indirizzo is None:
            return nDoc.getRendererCount(oSheet, ())
        zona = oSheet.getCellRangeByPosition(indirizzo.StartColumn, indirizzo.StartRow,
                                             indirizzo.EndColumn, indirizzo.EndRow)
        return nDoc.getRendererCount(zona, ())
    except Exception as _exc:
        LeenoUtils.log_errore('LeenoPdf: conteggio pagine di ' + oSheet.Name, _exc)
        return _pagineFoglio(oSheet, indirizzo)


def _numeraSenzaCopertina(nDocPdf, nSheet, nomiStili, copertina, oDoc, nomeFoglio, ctx):
    """
    Con la copertina nel documento di stampa la numerazione deve ignorarla: la prima pagina
    dell'elaborato e' la 1 e il totale non la comprende. Il totale e' un testo (il campo [PAGINE]
    conterebbe anche la copertina) e si scrive anche nella copertina stessa.
    """
    nomeCopertina = LeenoCopertine.nome_copertina(copertina)
    if not (nomeCopertina and nDocPdf.Sheets.hasByName(nomeCopertina)):
        return
    pagine = str(_pagineStampa(nDocPdf, nSheet))
    SheetUtils.replaceText(nDocPdf.Sheets.getByName(nomeCopertina), {'[PAGINE]': pagine})
    extra = dict(ctx['extra'] or {})
    extra['[PAGINE]'] = pagine
    ctx2 = dict(ctx, extra=extra, testate={})
    pageStyles = nDocPdf.StyleFamilies.getByName('PageStyles')
    for nomeStile in nomiStili:
        oStile = pageStyles.getByName(nomeStile)
        oStile.FirstPageNumber = 1
        LeenoPagina.applica_stile_pagina(oDoc, oStile, nomeFoglio, ctx2, nDocPdf)


def _indirizzoArea(oSheet, raffronto=None):
    """Area di stampa del foglio come in MENU_sistema_pagine (LeenoPagina.area_stampa), come indirizzo."""
    inizio, colonna, fine = LeenoPagina.area_stampa(oSheet, raffronto)
    return oSheet.getCellRangeByPosition(0, inizio, colonna, fine).RangeAddress


def _areaElenco(oSheet, raffronto):
    """Area di stampa dell'Elenco Prezzi o, con raffronto, del Quadro di Raffronto (fino alla colonna Z)."""
    return _indirizzoArea(oSheet, bool(raffronto))


def _areaAnalisi(oSheet):
    """Area di stampa di Analisi di Prezzo, come in MENU_sistema_pagine."""
    return _indirizzoArea(oSheet)


# righe vuote stampate dopo l'ultima riga occupata della Richiesta offerta
_RIGHE_VUOTE_RICHIESTA = 10


def _areaRichiesta(oSheet):
    """Area di stampa della Richiesta offerta: colonne A:H, fino a dieci righe vuote dopo l'ultima occupata."""
    ultima = SheetUtils.getLastUsedRow(oSheet)
    return oSheet.getCellRangeByPosition(0, 0, 7, ultima + _RIGHE_VUOTE_RICHIESTA).RangeAddress


def _ultimaRigaStampata(ultimaOccupata, ultimaArea, interruzioni):
    """
    Ultima riga da stampare: se l'ultima pagina avrebbe solo righe vuote la si evita e ci si ferma
    alla pagina precedente. Le righe sono indici 0-based.

    ultimaOccupata: ultima riga con contenuto; ultimaArea: ultima riga dell'area di stampa;
    interruzioni: righe da cui inizia una nuova pagina (interruzioni di riga del foglio).
    """
    inizi = [riga for riga in interruzioni if riga <= ultimaArea]
    if inizi and max(inizi) > ultimaOccupata:
        return max(inizi) - 1
    return ultimaArea


def _timbraPdf(destPath, nomeFile, timbro):
    """
    Timbro sulle diciture del PDF gia' esportato (LeenoTimbro.timbra_pdf lo aggiorna in modo incrementale:
    il file originale non viene alterato, PDF/A compreso). Chi non riesce ad applicarlo non ferma
    l'esportazione: il PDF resta senza timbro e l'avviso arriva a fine lavoro.
    """
    try:
        if not LeenoTimbro.timbra_pdf(LeenoUtils.getComponentContext(), destPath, timbro['grafica'], timbro['testi']):
            LeenoTimbro.avvisa('%s: nessuna dicitura trovata, timbro non applicato.' % nomeFile)
    except Exception as _exc:
        LeenoUtils.log_errore('LeenoPdf: timbro su ' + nomeFile, _exc)
        LeenoTimbro.avvisa('%s: timbro non applicato per un errore (vedi leeno_errori.log).' % nomeFile)


def _esportaPdfFoglio(destFolder, nTavola, nomeFoglio, nomeFile, chiave, area=None, oDoc=None, nSal=None,
                      fondoBianco=True, titolo=None, areaDa=None, stileOrizzontale=None,
                      vistaManodopera=False, tagliaPaginaVuota=False, impagina=False, raffronto=None,
                      analisi=False, riempiLarghezza=False, adattaAltezze=True, senzaRigheRipetute=False,
                      copertina=None, scalaAMargine=None, timbro=None):
    """
    Esporta in formato PDF il foglio nomeFoglio nella cartella destFolder.
    chiave: documento (intestazione e piè di pagina da LeenoSettings); nSal: numero del SAL
    per gli atti contabili. Se area (CellRangeAddress) e' indicata esporta solo quell'area.
    fondoBianco: sfondo bianco delle celle nel PDF (come MENU_sistema_pagine), solo nella copia.
    titolo: [DOCUMENTO] fisso (altrimenti segue le colonne visibili, come a schermo).
    areaDa: funzione che dal foglio ricava l'area da esportare, in alternativa ad area.
    stileOrizzontale: nome dello stile A4 orizzontale da creare nella copia per questo foglio.
    vistaManodopera: applica nella copia la vista Incidenza Manodopera, qualunque sia la vista del foglio vivo.
    tagliaPaginaVuota: nella copia toglie dall'area di stampa un'ultima pagina fatta di sole righe vuote.
    impagina: nella copia area di stampa, riga da ripetere e salti pagina come MENU_sistema_pagine
        (raffronto: Elenco Prezzi come Quadro di Raffronto o no; analisi: salti pagina fra le schede).
    riempiLarghezza: nella copia allarga la colonna della descrizione fino a riempire la larghezza della pagina.
    adattaAltezze: sulla copia adatta l'altezza delle righe al contenuto (adattaAltezzaRiga); non per gli atti
        contabili, le cui altezze, righe di riempimento e salti pagina sono fissati all'emissione.
    scalaAMargine: margine (1/100 di mm) per cui la copia scala la stampa fino a riempire l'area utile (CdP).
    senzaRigheRipetute: nella copia non ripete in ogni pagina le righe da ripetere del foglio (CdP).
    copertina: chiave dell'elaborato in LeenoCopertine.FOGLI_COPERTINA (None: nessuna copertina).
    timbro: {'grafica', 'testi'} preparato da _preparaTimbro (None: nessun timbro), applicato al PDF finito.
    Tutti gli elaborati sono A4 verticale, tranne il Quadro di Raffronto (stileOrizzontale).
    I salti pagina, e il numero di pagine [PAGINE] della copertina, si leggono dalla copia dopo l'altezza righe.
    """

    if oDoc is None:
        oDoc = LeenoUtils.getDocument()
    oSheet = oDoc.Sheets.getByName(nomeFoglio)

    # lancia l'export
    nTavola = _tavola(nTavola)
    baseName = nTavola + '-' if nTavola else ''
    destPath = os.path.join(destFolder, baseName + nomeFile)
    selection = [oSheet, ]
    if areaDa is not None:
        area = areaDa(oSheet)
    ultimaOccupata = SheetUtils.getLastUsedRow(oSheet) if tagliaPaginaVuota else None
    # senza titolo fisso segue le colonne visibili del foglio, come a schermo
    docSubst = {
        '[DOCUMENTO]': titolo or LeenoSettings.titolo_a_schermo(chiave, oDoc),
        '[NUMERO_DOCUMENTO]': str(nTavola),
        '[SAL]': '' if nSal is None else str(nSal),
    }
    # intestazione, piè di pagina e geometria: stesso motore di MENU_sistema_pagine,
    # applicato agli stili della copia usa-e-getta; dati e titolo dal documento vivo
    ctx = LeenoPagina.contesto_stampa(oDoc, nSal, {'[NUMERO_DOCUMENTO]': str(nTavola)}, titolo)

    def preparaCopia(nDocPdf, nomiStili):
        pageStyles = nDocPdf.StyleFamilies.getByName('PageStyles')
        if stileOrizzontale:
            nSheet = nDocPdf.Sheets.getByName(nomeFoglio)
            SheetUtils.copiaStilePaginaOrizzontale(nDocPdf, nSheet.PageStyle, stileOrizzontale)
            nSheet.PageStyle = stileOrizzontale
            nomiStili = [stileOrizzontale]
        for nomeStile in nomiStili:
            oStile = pageStyles.getByName(nomeStile)
            LeenoPagina.imposta_a4(oStile, bool(stileOrizzontale))
            LeenoPagina.applica_stile_pagina(oDoc, oStile, nomeFoglio, ctx, nDocPdf)
        nSheet = nDocPdf.Sheets.getByName(nomeFoglio)
        if impagina:
            LeenoPagina.configura_area_stampa(nSheet, raffronto, oDoc)
        if senzaRigheRipetute and nSheet.getPrintTitleRows():
            nSheet.setPrintTitleRows(False)
        if riempiLarghezza:
            LeenoPagina.riempi_larghezza(nSheet, oStile)
        if scalaAMargine:
            LeenoPagina.scala_a_margini(nSheet, pageStyles.getByName(nSheet.PageStyle), scalaAMargine)
        if vistaManodopera:
            LeenoSheetUtils.vista_manodopera(nSheet, SheetUtils.getLastUsedRow(nSheet))
        if adattaAltezze:
            try:
                # le altezze cambiano le pagine: i salti pagina si calcolano dopo
                LeenoSheetUtils.adattaAltezzaRiga(nSheet, all=True)
            except Exception as _exc:
                LeenoUtils.log_errore('MENU_Pdf: altezza righe di ' + nomeFoglio, _exc)
        if impagina and analisi:
            LeenoPagina.imposta_interruzioni_analisi(nSheet)
        if tagliaPaginaVuota:
            fine = _ultimaRigaStampata(ultimaOccupata, area.EndRow, [b.Position for b in nSheet.RowPageBreaks])
            if fine < area.EndRow:
                nSheet.PrintAreas = (nSheet.getCellRangeByPosition(
                    area.StartColumn, area.StartRow, area.EndColumn, fine).RangeAddress,)
        if fondoBianco:
            LeenoSheetUtils.SbiancaCellePrintArea(nSheet, conservaAltezze=True)
        _numeraSenzaCopertina(nDocPdf, nSheet, nomiStili, copertina, oDoc, nomeFoglio, ctx)

    # [PAGINE] resta com'e' nella copertina fino a preparaCopia, che lo sostituisce con il numero reale
    docSubst['[PAGINE]'] = '[PAGINE]'
    printAreas = {nomeFoglio: area} if area is not None else None
    coverBuilder = None
    if copertina:
        coverBuilder = lambda oDoc, nDoc: prepareCover(oDoc, nDoc, docSubst, copertina, nSal)
    SheetUtils.pdfExport(oDoc, selection, destPath, preparaCopia, coverBuilder, printAreas)
    if timbro:
        _timbraPdf(destPath, nomeFile, timbro)


def PdfElencoPrezzi(destFolder, nTavola, fondoBianco=True, conCopertina=True, timbro=None):
    """Esporta in formato PDF il foglio Elenco Prezzi nella cartella specificata."""
    _esportaPdfFoglio(destFolder, nTavola, 'Elenco Prezzi', 'ElencoPrezzi.pdf', 'ELENCO',
                      fondoBianco=fondoBianco, titolo=LeenoSettings.titolo_documento('ELENCO'),
                      areaDa=lambda oSheet: _areaElenco(oSheet, False), impagina=True, raffronto=False,
                      riempiLarghezza=True, copertina='ELENCO' if conCopertina else None, timbro=timbro)


def PdfQuadroRaffronto(destFolder, nTavola, fondoBianco=True, conCopertina=True, timbro=None):
    """Esporta in formato PDF, A4 orizzontale, il Quadro di Raffronto: il foglio Elenco Prezzi fino alla colonna Z."""
    _esportaPdfFoglio(destFolder, nTavola, 'Elenco Prezzi', 'QuadroRaffronto.pdf', 'RAFFRONTO',
                      fondoBianco=fondoBianco, titolo=LeenoSettings.titolo_documento('RAFFRONTO'),
                      areaDa=lambda oSheet: _areaElenco(oSheet, True),
                      stileOrizzontale=LeenoSettings.STILE_PAGINA_RAFFRONTO, impagina=True, raffronto=True,
                      copertina='RAFFRONTO' if conCopertina else None, timbro=timbro)


def PdfAnalisiPrezzo(destFolder, nTavola, fondoBianco=True, conCopertina=True, timbro=None):
    """Esporta in formato PDF il foglio Analisi di Prezzo nella cartella specificata."""
    _esportaPdfFoglio(destFolder, nTavola, 'Analisi di Prezzo', 'AnalisiPrezzo.pdf', 'ANALISI',
                      fondoBianco=fondoBianco, areaDa=_areaAnalisi,
                      impagina=True, analisi=True, copertina='ANALISI' if conCopertina else None, timbro=timbro)


def PdfVariante(destFolder, nTavola, fondoBianco=True, conCopertina=True, timbro=None):
    """Esporta in formato PDF il foglio VARIANTE nella cartella specificata."""
    _esportaPdfFoglio(destFolder, nTavola, 'VARIANTE', 'Variante.pdf', 'VARIANTE', fondoBianco=fondoBianco,
                      impagina=True, copertina='VARIANTE' if conCopertina else None, timbro=timbro)


def PdfCostiManodopera(destFolder, nTavola, fondoBianco=True, foglio='COMPUTO', conCopertina=True, timbro=None):
    """Esporta in formato PDF COMPUTO (o VARIANTE) nella vista Incidenza Manodopera, applicata alla sola copia."""
    variante = foglio == 'VARIANTE'
    _esportaPdfFoglio(destFolder, nTavola, foglio, 'CostiManodopera_Variante.pdf' if variante else 'CostiManodopera.pdf',
                      foglio, fondoBianco=fondoBianco,
                      titolo='Incidenza MdO (Variante)' if variante else 'Incidenza MdO',  # come titolo_a_schermo
                      vistaManodopera=True, impagina=True, copertina='MDO' if conCopertina else None, timbro=timbro)


def PdfRichiestaOfferta(destFolder, nTavola, fondoBianco=True, conCopertina=True, timbro=None):
    """Esporta in formato PDF la Lista delle Lavorazioni e Forniture (foglio Richiesta offerta, colonne A:H)."""
    _esportaPdfFoglio(destFolder, nTavola, 'Richiesta offerta', 'RichiestaOfferta.pdf', 'RICHIESTA',
                      fondoBianco=fondoBianco, titolo=LeenoSettings.titolo_documento('RICHIESTA'),
                      areaDa=_areaRichiesta, tagliaPaginaVuota=True, copertina='RICHIESTA' if conCopertina else None, timbro=timbro)


def PdfComputoMetrico(destFolder, nTavola, fondoBianco=True, conCopertina=True, timbro=None):
    """Esporta in formato PDF il foglio COMPUTO nella cartella specificata."""
    _esportaPdfFoglio(destFolder, nTavola, 'COMPUTO', 'ComputoMetrico.pdf', 'COMPUTO', fondoBianco=fondoBianco,
                      impagina=True, copertina='COMPUTO' if conCopertina else None, timbro=timbro)


def PdfAttoSal(destFolder, nTavola, tipo, nSal, oDoc=None, fondoBianco=True, conCopertina=True, timbro=None):
    """
    Esporta in formato PDF un atto contabile (tipo: Libretto, Registro, SAL, CdP)
    del SAL nSal. Ritorna False se l'area del SAL non esiste.
    conCopertina: aggiunge la copertina dell'elaborato (il CdP non ne ha).
    Con nSal = _SAL_FINALE esporta lo Stato Finale (area _SAL_FINALE del foglio SAL), numerato
    come l'ultimo SAL + 1; gli altri atti non hanno una versione finale e ritornano False.
    """
    if oDoc is None:
        oDoc = LeenoUtils.getDocument()
    nomeFoglio, prefisso, colFine = LeenoContab.AREE_SAL[tipo]
    if nSal == _SAL_FINALE:
        if tipo != 'SAL':
            return False
        nomeArea = '_SAL_FINALE'
        ultimi = LeenoContab.ultimo_sal()
        numeroInTesta = int(ultimi[-1]) + 1 if ultimi else None
        suffisso = 'FINALE'
    else:
        nomeArea = prefisso + str(nSal)
        numeroInTesta = nSal
        suffisso = 'SAL' + str(nSal)
    if not oDoc.NamedRanges.hasByName(nomeArea):
        return False
    area = oDoc.NamedRanges.getByName(nomeArea).ReferredCells.RangeAddress
    area.EndColumn = colFine
    nomeFile, chiave = _DOCUMENTI_SAL[tipo]
    if tipo == 'CdP':
        LeenoSettings.assegna_stile_cdp(oDoc)
    _esportaPdfFoglio(destFolder, nTavola, nomeFoglio,
                      f'{nomeFile}_{suffisso}.pdf', chiave, area, oDoc, numeroInTesta, fondoBianco,
                      adattaAltezze=False, senzaRigheRipetute=(tipo == 'CdP'),
                      scalaAMargine=LeenoSettings.MARGINE_CDP if tipo == 'CdP' else None,
                      copertina=chiave if conCopertina and tipo != 'CdP' else None, timbro=timbro)
    return True


_MESSAGGIO_ATTESA = "L'operazione potrebbe richiedere qualche minuto. Elaborati in fase di generazione..."


def _preparaTimbro(oDoc):
    """
    Timbro da applicare agli elaborati: {'grafica', 'testi'} dalle impostazioni di stampa, oppure None
    (con l'avviso a fine lavoro) se manca l'immagine o non ci sono testi da cercare. L'immagine e' quella
    del documento; se su questo PC non esiste, quella della configurazione dell'utente.
    """
    ps = LeenoSettings.loadPrintSettings(oDoc)
    percorso, testi = LeenoSettings.timbro_da_impostazioni(ps)
    if not testi:
        LeenoTimbro.avvisa('Nessun testo da cercare impostato: timbro non applicato.')
        return None
    candidati = [percorso]
    try:
        candidati.append(LeenoSettings.timbro_da_impostazioni(LeenoConfig.Config().readBlock('ImpostazioniStampa', True))[0])
    except Exception as _exc:
        LeenoUtils.log_errore('LeenoPdf: percorso del timbro dalla configurazione', _exc)
    grafica = None
    for candidato in candidati:
        if not candidato or not os.path.isfile(candidato):
            continue
        try:
            grafica = LeenoTimbro.carica_grafica(LeenoUtils.getComponentContext(), candidato)
        except Exception as _exc:
            LeenoUtils.log_errore('LeenoPdf: immagine del timbro ' + candidato, _exc)
        if grafica is not None:
            break
        LeenoTimbro.avvisa("L'immagine del timbro non è valida: " + candidato)
    if grafica is None:
        if not any(c and os.path.isfile(c) for c in candidati):
            LeenoTimbro.avvisa("Immagine del timbro non trovata: " + (percorso or '(percorso non impostato)'))
        return None
    return {'grafica': grafica, 'testi': testi}


def _eseguiConAttesa(lavori):
    """
    Esegue i lavori mostrando l'avanzamento nella barra di stato (indicatore di stato del documento),
    come il resto di LeenO: si ridisegna a ogni aggiornamento, quindi l'utente vede che il programma lavora.
    L'indicatore viene sempre chiuso alla fine, anche in caso di errore.
    lavori: lista di (nome, funzione); una funzione che ritorna False o solleva un errore e' un lavoro fallito.
    Ritorna i nomi dei lavori falliti.
    """
    fallite = []
    indicator = LeenoUtils.getDocument().getCurrentController().getStatusIndicator()
    if indicator:
        indicator.start(_MESSAGGIO_ATTESA, len(lavori))
    try:
        for n, (nome, funzione) in enumerate(lavori):
            if indicator:
                indicator.Text = 'Esportazione PDF %d di %d: %s...' % (n + 1, len(lavori), nome)
                indicator.Value = n
            try:
                if funzione() is False:
                    fallite.append(nome)
            except Exception as _exc:
                LeenoUtils.log_errore('MENU_Pdf: esportazione ' + nome, _exc)
                fallite.append(nome)
        if indicator:
            indicator.Value = len(lavori)
    finally:
        if indicator:
            indicator.end()
    return fallite


def _apriCartella(cartella):
    """Apre la cartella di destinazione nel file manager del sistema."""
    import sys
    import subprocess
    try:
        if sys.platform.startswith('win'):
            subprocess.Popen(['explorer.exe', cartella])
        elif sys.platform == 'darwin':
            subprocess.Popen(['open', cartella])
        else:
            subprocess.Popen(['xdg-open', cartella])
    except Exception as _exc:
        LeenoUtils.log_errore('LeenoPdf: apertura cartella', _exc)


def MENU_Pdf():
    """Mostra la finestra di dialogo ed esegue l'esportazione PDF dei documenti selezionati."""

    oDoc = LeenoUtils.getDocument()
    es = loadExportSettings(oDoc)

    oDlg, azione = PdfDialog(es, LeenoContab.ultimo_sal(), LeenoContab.sal_finale_emesso(oDoc))
    try:
        esito = oDlg.execute()
        if esito == 1:
            es = _leggiImpostazioniExport(oDlg, es, azione.escluse())
            destFolder = oDlg.getModel().getByName('pathEdit').Text
            nSal = oDlg.getControl('listSal').getSelectedItem()
    finally:
        oDlg.dispose()

    # se premuto "annulla" non fa nulla
    if esito != 1:
        return

    storeExportSettings(oDoc, es)

    # Atti contabili: non si esporta se le misure dei SAL registrati risultano modificate
    if nSal and any(es['cb' + tipo] for tipo in _DOCUMENTI_SAL) and not LeenoContab.sal_registrati_integri(oDoc):
        return

    fb = es['cbFondoBianco']
    cop = es['cbCopertine']
    LeenoTimbro.preleva_avvisi()
    tim = _preparaTimbro(oDoc) if es.get('cbTimbro') else None
    ha = oDoc.Sheets.hasByName

    # elaborati, nell'ordine del dialogo; i fogli facoltativi mancanti vengono segnalati a fine lavoro
    lavori = []
    assenti = []
    if es['cbAnalisi']:
        lavori.append(('Analisi di Prezzo', lambda: PdfAnalisiPrezzo(destFolder, _NUMERI_TAVOLA['Analisi'], fb, conCopertina=cop, timbro=tim)))
    if es['cbElencoPrezzi']:
        lavori.append(('Elenco Prezzi', lambda: PdfElencoPrezzi(destFolder, _NUMERI_TAVOLA['ElencoPrezzi'], fb, conCopertina=cop, timbro=tim)))
    if es['cbComputoMetrico']:
        lavori.append(('Computo Metrico', lambda: PdfComputoMetrico(destFolder, _NUMERI_TAVOLA['ComputoMetrico'], fb, conCopertina=cop, timbro=tim)))
    if es['cbRichiesta']:
        if ha('Richiesta offerta'):
            lavori.append(('Lista delle Lavorazioni e Forniture',
                           lambda: PdfRichiestaOfferta(destFolder, _NUMERI_TAVOLA['Richiesta'], fb, conCopertina=cop, timbro=tim)))
        else:
            assenti.append('Lista delle Lavorazioni e Forniture (foglio assente)')
    if es['cbVariante']:
        if ha('VARIANTE'):
            lavori.append(('Variante', lambda: PdfVariante(destFolder, _NUMERI_TAVOLA['Variante'], fb, conCopertina=cop, timbro=tim)))
        else:
            assenti.append('Variante (foglio assente)')
    if es['cbCostiManodopera']:
        lavori.append(('Costi Manodopera', lambda: PdfCostiManodopera(destFolder, _NUMERI_TAVOLA['CostiManodopera'], fb, conCopertina=cop, timbro=tim)))
        # con la Variante selezionata anche i suoi costi di manodopera, con la stessa tavola
        if es['cbVariante'] and ha('VARIANTE'):
            lavori.append(('Costi Manodopera (Variante)',
                           lambda: PdfCostiManodopera(destFolder, _NUMERI_TAVOLA['CostiManodopera'], fb, 'VARIANTE', conCopertina=cop, timbro=tim)))
    if es['cbQuadroRaffronto']:
        lavori.append(('Quadro di Raffronto', lambda: PdfQuadroRaffronto(destFolder, _NUMERI_TAVOLA['QuadroRaffronto'], fb, conCopertina=cop, timbro=tim)))
    # atti contabili del SAL scelto (o dello Stato Finale: esiste solo lo Stato di Avanzamento Lavori)
    if nSal:
        for tipo in _DOCUMENTI_SAL:
            if not es['cb' + tipo]:
                continue
            nome = LeenoSettings.titolo_documento(_DOCUMENTI_SAL[tipo][1])
            if nSal == _SAL_FINALE:
                if tipo != 'SAL':
                    continue  # lo Stato Finale riguarda solo lo Stato di Avanzamento Lavori
                nome += ' (SAL finale)'
            else:
                nome += ' (SAL ' + str(nSal) + ')'
            lavori.append((nome, lambda tipo=tipo: PdfAttoSal(destFolder, _NUMERI_TAVOLA[tipo], tipo, nSal, oDoc, fb, conCopertina=cop, timbro=tim)))

    if not lavori and not assenti:
        return
    Dialogs.Info(Title='Esportazione PDF',
                 Text="Inizia l'esportazione di %d elaborati.\n"
                      "L'operazione potrebbe richiedere qualche minuto: attendere il messaggio di fine lavoro." % len(lavori))
    LeenoCopertine.preleva_avvisi()
    fallite = _eseguiConAttesa(lavori) + assenti
    # avvisi delle copertine (mancanti, segnaposto non risolti): un solo messaggio a fine lavoro
    avvisi = LeenoCopertine.preleva_avvisi()
    testoAvvisi = ('\n\nCopertine:\n' + '\n'.join(avvisi)) if avvisi else ''
    avvisiTimbro = LeenoTimbro.preleva_avvisi()
    if avvisiTimbro:
        testoAvvisi += '\n\nTimbro:\n' + '\n'.join(avvisiTimbro)
    if fallite:
        Dialogs.Exclamation(Title='Esportazione PDF',
                            Text='Non sono stati esportati: ' + ', '.join(fallite) + '.' + testoAvvisi)
    elif avvisi or avvisiTimbro:
        Dialogs.Exclamation(Title='Esportazione PDF',
                            Text='Esportazione completata: %d elaborati salvati in\n%s%s' % (len(lavori), destFolder, testoAvvisi))
    else:
        Dialogs.Info(Title='Esportazione PDF',
                     Text='Esportazione completata: %d elaborati salvati in\n%s' % (len(lavori), destFolder))
    if not fallite:
        _apriCartella(destFolder)
