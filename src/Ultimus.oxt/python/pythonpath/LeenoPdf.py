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
import LeenoPagina
import LeenoSheetUtils
import LeenoConfig
import LeenoDialogs as DLG


_EXPORTSETTINGSITEMS = (
    'npElencoPrezzi',
    'npComputoMetrico',
    'npCostiManodopera',
    'npQuadroRaffronto',
    'npVariante',
    'npAnalisi',
    'npRichiesta',
    'npLibretto',
    'npRegistro',
    'npSAL',
    'npCdP',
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
    'cbFondoBianco',
)

# caselle attive se il valore manca (documenti o config precedenti)
_EXPORTCBDEFAULT = {'cbFondoBianco': True}

# numero di tavola proposto se il valore manca (documenti o config precedenti), a due cifre, nell'ordine in cui compaiono gli elaborati
_EXPORTNPDEFAULT = {'npAnalisi': '01', 'npElencoPrezzi': '02', 'npComputoMetrico': '03', 'npRichiesta': '04',
                    'npVariante': '05', 'npCostiManodopera': '06', 'npQuadroRaffronto': '07',
                    'npLibretto': '08', 'npRegistro': '09', 'npSAL': '10', 'npCdP': '11'}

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


def prepareCover(oDoc, nDoc, docSubst):
    '''
    prepare cover page, if there's one
    copy to nDoc document and fill it's data
    return true if we've got a cover, false otherwise
    docSubst is a dictionary with additional variable replacements
    mostly used for [PAGINE], [OGGETTO] and [NUMERO_DOCUMENTO]
    which are document dependent data
    '''
    # load print settings and look for cover
    data, covers = LeenoSettings.loadPrintSettings(oDoc)
    fileCopertine = data.get('fileCopertine')
    copertina = data.get('copertina')
    if fileCopertine is None or copertina is None:
        return False
    if fileCopertine == '' or copertina == '':
        return False

    cDoc = DocUtils.loadDocument(fileCopertine)
    if cDoc is None:
        return False
    if not copertina in cDoc.Sheets:
        cDoc.close(False)
        del cDoc
        return False

    # we need to copy page style too
    sheet = cDoc.Sheets[copertina]
    pageStyle = sheet.PageStyle
    if pageStyle is not None and pageStyle != '':
        pageStyles = cDoc.StyleFamilies.getByName('PageStyles')
        style = pageStyles.getByName(pageStyle)
        SheetUtils.copyPageStyle(nDoc, style)

    # cover is OK, copy to new document
    pos = nDoc.Sheets.Count
    nDoc.Sheets.importSheet(cDoc, copertina, pos)

    # if page has a print area, copy it too...
    nDoc.Sheets[pos].PageStyle = sheet.PageStyle
    if len(sheet.PrintAreas) > 0:
        nDoc.Sheets[pos].PrintAreas = sheet.PrintAreas

    # replaces all placeholders: dati di S2 (con ripiego sulle impostazioni di lavoro) e docSubst
    settings = LeenoSettings.valori_segnaposto(
        oDoc, nomefile=LeenoSettings.nome_file_documento(oDoc), extra=docSubst)
    SheetUtils.replaceText(nDoc.Sheets[pos], settings)

    # close cover document and return
    cDoc.close(False)
    del cDoc
    return True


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
    Comportamento del dialogo di esportazione: pulsanti Tutti/Nessuno e Sfoglia, numero di tavola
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

    for key in _EXPORTSETTINGSITEMS:
        # il dialogo installato puo' essere piu' vecchio del codice: un controllo assente non blocca
        if not oModel.hasByName(key):
            continue
        if key in _EXPORTSETTINGSCHECKS:
            oModel.getByName(key).State = 1 if es.get(key, _EXPORTCBDEFAULT.get(key, False)) else 0
        else:
            oModel.getByName(key).Text = str(es.get(key, _EXPORTNPDEFAULT.get(key, '')))

    # elenco dei SAL: gli atti contabili sono disponibili solo se esiste almeno un SAL
    oList = oDlg.getControl('listSal')
    if len(listaSal) > 0:
        voci = tuple(listaSal) + ((_SAL_FINALE,) if salFinale else ())
        oList.addItems(voci, 0)
        oList.selectItem(listaSal[-1], True)  # propone l'ultimo SAL numerato

    # elaborati il cui foglio manca nel documento
    oDoc = LeenoUtils.getDocument()
    assenti = [k for k, foglio in _ELABORATI if not oDoc.Sheets.hasByName(foglio)]

    percorso = Dialogs.getDefaultPath()
    oModel.getByName('pathEdit').Text = percorso
    oModel.getByName('pathEdit').HelpText = percorso

    azioni = _AzioniDialogo(oDlg, assenti, len(listaSal) > 0)
    for nome, comando in (('btnCartella', 'cartella'), ('btnElaboratiTutti', 'tutti'),
                          ('btnElaboratiNessuno', 'nessuno')):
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
    I controlli disabilitati conservano il valore precedente di es; i numeri di tavola si leggono
    sempre. escluse: caselle da dare come spente (foglio assente, Stato Finale).
    """
    oModel = oDlg.getModel()
    res = {}
    for key in _EXPORTSETTINGSITEMS:
        if key in escluse:
            res[key] = False
            continue
        if not oModel.hasByName(key):
            res[key] = es.get(key, _EXPORTNPDEFAULT.get(key, _EXPORTCBDEFAULT.get(key, False)
                                                        if key in _EXPORTSETTINGSCHECKS else ''))
            continue
        oItem = oModel.getByName(key)
        if key not in _EXPORTSETTINGSCHECKS:
            res[key] = oItem.Text
        elif not oItem.Enabled:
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


def _areaElenco(oSheet, raffronto):
    """
    Area di stampa dell'Elenco Prezzi (colonne fino alla J: quelle nascoste non si stampano) o,
    con raffronto, del Quadro di Raffronto (fino alla Z). Righe come in set_area_stampa.
    """
    ultima = SheetUtils.getLastUsedRow(oSheet)
    if raffronto:
        colonna, riga = 25, max(2, ultima)
    else:
        colonna, riga = 9, max(2, ultima - 1)
    return oSheet.getCellRangeByPosition(0, 2, colonna, riga).RangeAddress


def _areaAnalisi(oSheet):
    """Area di stampa di Analisi di Prezzo: colonne A:G, righe come in set_area_stampa."""
    ultima = SheetUtils.getLastUsedRow(oSheet)
    return oSheet.getCellRangeByPosition(0, 1, 6, max(1, ultima - 1)).RangeAddress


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


def _esportaPdfFoglio(destFolder, nTavola, nomeFoglio, nomeFile, chiave, area=None, oDoc=None, nSal=None,
                      fondoBianco=True, titolo=None, areaDa=None, stileOrizzontale=None,
                      vistaManodopera=False, tagliaPaginaVuota=False):
    """
    Esporta in formato PDF il foglio nomeFoglio nella cartella destFolder.
    chiave: documento (intestazione e piè di pagina da LeenoSettings); nSal: numero del SAL
    per gli atti contabili. Se area (CellRangeAddress) e' indicata esporta solo quell'area.
    fondoBianco: sfondo bianco delle celle nel PDF (come MENU_sistema_pagine), solo nella copia.
    titolo: [OGGETTO] fisso (altrimenti segue le colonne visibili, come a schermo).
    areaDa: funzione che dal foglio ricava l'area da esportare, in alternativa ad area.
    stileOrizzontale: nome dello stile A4 orizzontale da creare nella copia per questo foglio.
    vistaManodopera: applica nella copia la vista Incidenza Manodopera, qualunque sia la vista del foglio vivo.
    tagliaPaginaVuota: nella copia toglie dall'area di stampa un'ultima pagina fatta di sole righe vuote.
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
        '[OGGETTO]': titolo or LeenoSettings.titolo_a_schermo(chiave, oDoc),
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
            LeenoPagina.applica_stile_pagina(oDoc, pageStyles.getByName(nomeStile),
                                             nomeFoglio, ctx, nDocPdf)
        if vistaManodopera:
            nSheet = nDocPdf.Sheets.getByName(nomeFoglio)
            LeenoSheetUtils.vista_manodopera(nSheet, SheetUtils.getLastUsedRow(nSheet))
        if tagliaPaginaVuota:
            nSheet = nDocPdf.Sheets.getByName(nomeFoglio)
            fine = _ultimaRigaStampata(ultimaOccupata, area.EndRow, [b.Position for b in nSheet.RowPageBreaks])
            if fine < area.EndRow:
                nSheet.PrintAreas = (nSheet.getCellRangeByPosition(
                    area.StartColumn, area.StartRow, area.EndColumn, fine).RangeAddress,)
        if fondoBianco:
            LeenoSheetUtils.SbiancaCellePrintArea(nDocPdf.Sheets.getByName(nomeFoglio))

    docSubst['[PAGINE]'] = _pagineFoglio(oSheet, area)
    printAreas = {nomeFoglio: area} if area is not None else None
    SheetUtils.pdfExport(oDoc, selection, destPath, preparaCopia,
                         lambda oDoc, nDoc: prepareCover(oDoc, nDoc, docSubst), printAreas)


def PdfElencoPrezzi(destFolder, nTavola, fondoBianco=True):
    """Esporta in formato PDF il foglio Elenco Prezzi nella cartella specificata."""
    _esportaPdfFoglio(destFolder, nTavola, 'Elenco Prezzi', 'ElencoPrezzi.pdf', 'ELENCO',
                      fondoBianco=fondoBianco, titolo=LeenoSettings.titolo_documento('ELENCO'),
                      areaDa=lambda oSheet: _areaElenco(oSheet, False))


def PdfQuadroRaffronto(destFolder, nTavola, fondoBianco=True):
    """Esporta in formato PDF, A4 orizzontale, il Quadro di Raffronto: il foglio Elenco Prezzi fino alla colonna Z."""
    _esportaPdfFoglio(destFolder, nTavola, 'Elenco Prezzi', 'QuadroRaffronto.pdf', 'RAFFRONTO',
                      fondoBianco=fondoBianco, titolo=LeenoSettings.titolo_documento('RAFFRONTO'),
                      areaDa=lambda oSheet: _areaElenco(oSheet, True),
                      stileOrizzontale=LeenoSettings.STILE_PAGINA_RAFFRONTO)


def PdfAnalisiPrezzo(destFolder, nTavola, fondoBianco=True):
    """Esporta in formato PDF il foglio Analisi di Prezzo nella cartella specificata."""
    _esportaPdfFoglio(destFolder, nTavola, 'Analisi di Prezzo', 'AnalisiPrezzo.pdf', 'ANALISI',
                      fondoBianco=fondoBianco, areaDa=_areaAnalisi)


def PdfVariante(destFolder, nTavola, fondoBianco=True):
    """Esporta in formato PDF il foglio VARIANTE nella cartella specificata."""
    _esportaPdfFoglio(destFolder, nTavola, 'VARIANTE', 'Variante.pdf', 'VARIANTE', fondoBianco=fondoBianco)


def PdfCostiManodopera(destFolder, nTavola, fondoBianco=True, foglio='COMPUTO'):
    """Esporta in formato PDF COMPUTO (o VARIANTE) nella vista Incidenza Manodopera, applicata alla sola copia."""
    variante = foglio == 'VARIANTE'
    _esportaPdfFoglio(destFolder, nTavola, foglio, 'CostiManodopera_Variante.pdf' if variante else 'CostiManodopera.pdf',
                      foglio, fondoBianco=fondoBianco,
                      titolo='Incidenza MdO (Variante)' if variante else 'Incidenza MdO',  # come titolo_a_schermo
                      vistaManodopera=True)


def PdfRichiestaOfferta(destFolder, nTavola, fondoBianco=True):
    """Esporta in formato PDF la Lista delle Lavorazioni e Forniture (foglio Richiesta offerta, colonne A:H)."""
    _esportaPdfFoglio(destFolder, nTavola, 'Richiesta offerta', 'RichiestaOfferta.pdf', 'RICHIESTA',
                      fondoBianco=fondoBianco, titolo=LeenoSettings.titolo_documento('RICHIESTA'),
                      areaDa=_areaRichiesta, tagliaPaginaVuota=True)


def PdfComputoMetrico(destFolder, nTavola, fondoBianco=True):
    """Esporta in formato PDF il foglio COMPUTO nella cartella specificata."""
    _esportaPdfFoglio(destFolder, nTavola, 'COMPUTO', 'ComputoMetrico.pdf', 'COMPUTO', fondoBianco=fondoBianco)


def PdfAttoSal(destFolder, nTavola, tipo, nSal, oDoc=None, fondoBianco=True):
    """
    Esporta in formato PDF un atto contabile (tipo: Libretto, Registro, SAL, CdP)
    del SAL nSal. Ritorna False se l'area del SAL non esiste.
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
    _esportaPdfFoglio(destFolder, nTavola, nomeFoglio,
                      f'{nomeFile}_{suffisso}.pdf', chiave, area, oDoc, numeroInTesta, fondoBianco)
    return True


_MESSAGGIO_ATTESA = "L'operazione potrebbe richiedere qualche minuto. Elaborati in fase di generazione..."


def _eseguiConAttesa(lavori):
    """
    Esegue i lavori mostrando il dialogo di attesa, cosi' l'utente non crede che il programma si sia bloccato.
    lavori: lista di (nome, funzione); una funzione che ritorna False o solleva un errore e' un lavoro fallito.
    Ritorna i nomi dei lavori falliti.
    """
    fallite = []
    oAttesa = DLG.dlg_attesa(_MESSAGGIO_ATTESA)
    DLG.attesa().start()
    try:
        for nome, funzione in lavori:
            try:
                if funzione() is False:
                    fallite.append(nome)
            except Exception as _exc:
                LeenoUtils.log_errore('MENU_Pdf: esportazione ' + nome, _exc)
                fallite.append(nome)
    finally:
        oAttesa.endExecute()
    return fallite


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
    fb = es['cbFondoBianco']
    ha = oDoc.Sheets.hasByName

    # elaborati, nell'ordine del dialogo; i fogli facoltativi mancanti vengono segnalati a fine lavoro
    lavori = []
    assenti = []
    if es['cbAnalisi']:
        lavori.append(('Analisi di Prezzo', lambda: PdfAnalisiPrezzo(destFolder, es['npAnalisi'], fb)))
    if es['cbElencoPrezzi']:
        lavori.append(('Elenco Prezzi', lambda: PdfElencoPrezzi(destFolder, es['npElencoPrezzi'], fb)))
    if es['cbComputoMetrico']:
        lavori.append(('Computo Metrico', lambda: PdfComputoMetrico(destFolder, es['npComputoMetrico'], fb)))
    if es['cbRichiesta']:
        if ha('Richiesta offerta'):
            lavori.append(('Lista delle Lavorazioni e Forniture',
                           lambda: PdfRichiestaOfferta(destFolder, es['npRichiesta'], fb)))
        else:
            assenti.append('Lista delle Lavorazioni e Forniture (foglio assente)')
    if es['cbVariante']:
        if ha('VARIANTE'):
            lavori.append(('Variante', lambda: PdfVariante(destFolder, es['npVariante'], fb)))
        else:
            assenti.append('Variante (foglio assente)')
    if es['cbCostiManodopera']:
        lavori.append(('Costi Manodopera', lambda: PdfCostiManodopera(destFolder, es['npCostiManodopera'], fb)))
        # con la Variante selezionata anche i suoi costi di manodopera, con la stessa tavola
        if es['cbVariante'] and ha('VARIANTE'):
            lavori.append(('Costi Manodopera (Variante)',
                           lambda: PdfCostiManodopera(destFolder, es['npCostiManodopera'], fb, 'VARIANTE')))
    if es['cbQuadroRaffronto']:
        lavori.append(('Quadro di Raffronto', lambda: PdfQuadroRaffronto(destFolder, es['npQuadroRaffronto'], fb)))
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
            lavori.append((nome, lambda tipo=tipo: PdfAttoSal(destFolder, es['np' + tipo], tipo, nSal, oDoc, fb)))

    if not lavori and not assenti:
        return
    fallite = _eseguiConAttesa(lavori) + assenti
    if fallite:
        Dialogs.Exclamation(Title='Esportazione PDF',
                            Text='Non sono stati esportati: ' + ', '.join(fallite) + '.')
