########################################################################
# LeenO - Computo Metrico
# Copyright (C) Giuseppe Vizziello - supporto@leeno.org
# Licenza LGPL http://www.gnu.org/licenses/lgpl.html
########################################################################
"""
Copertine dei PDF: scelta e compilazione.

Ogni elaborato ha la sua copertina, un foglio del template Computo_LeenO.ods. Il foglio
viene copiato nel file di lavoro (nascosto) solo quando serve, la prima volta che si esporta
l'elaborato; da quel momento l'utente puo' modificarlo (testo, layout, segnaposto) e le
modifiche restano nel file. All'esportazione la copertina del file di lavoro si copia nel
documento di stampa e li' si sostituiscono i segnaposto con i dati di S2: il foglio del
file di lavoro conserva i segnaposto, quindi segue i dati di S2 anche dopo le modifiche.

Il CdP non ha copertina: riporta i propri dati nel corpo.
"""

import re
from datetime import date

import uno

import LeenoUtils
import SheetUtils
import DocUtils
import LeenoSettings

# elaborato -> foglio copertina: cP_ per gli elaborati del computo, cT_ per gli atti contabili
# (i prefissi sono quelli che MENU_mostra_tabs_computo e MENU_mostra_tabs_contab mostrano e nascondono)
FOGLI_COPERTINA = {
    'ANALISI': 'cP_Cop_Analisi',
    'ELENCO': 'cP_Cop_Elenco',
    'COMPUTO': 'cP_Cop_Computo',
    'RICHIESTA': 'cP_Cop_Richiesta',
    'VARIANTE': 'cP_Cop_Variante',
    'MDO': 'cP_Cop_MdO',
    'RAFFRONTO': 'cP_Cop_Raffronto',
    'LIBRETTO': 'cT_Cop_Libretto',
    'REGISTRO': 'cT_Cop_Registro',
    'SAL': 'cT_Cop_SAL',
}

# i fogli cP_Cop e cT_Cop (senza suffisso) sono le copertine storiche del file di lavoro
_PREFISSI = ('cP_Cop', 'cT_Cop')

_PERCORSO_TEMPLATE = '/template/leeno/Computo_LeenO.ods'

# segnaposto che non si sostituiscono nella copertina: diventano numeri a layout definitivo
_SEGNAPOSTI_PAGINA = ('[PAGINA]', '[PAGINE]')

# Segnaposto delle copertine che si leggono da S2 per etichetta (colonna B, valore in colonna C).
# Ogni voce: (segnaposto, etichetta, occorrenza dell'etichetta o None per la prima non vuota).
_SEGNAPOSTI_S2 = (
    ('[LOCALITA]', 'Località', None),
    ('[PROVINCIA]', 'Provincia', None),
    ('[APPALTATORE]', 'Appaltatore', None),
    ('[CONTRATTO_IMPORTO]', 'Importo contrattuale', 1),
    ('[CONTRATTO_REPERTORIO]', 'Repertorio n.', 1),
    ('[CONTRATTO_DATA_REPERTORIO]', 'Data repertorio', 1),
    ('[CONTRATTO_REGISTRATO_A]', 'Registrato a', 1),
    ('[CONTRATTO_REGISTRAZIONE]', 'Registrazione n.', 1),
    ('[CONTRATTO_DATA_REGISTRAZIONE]', 'Data registrazione', 1),
    ('[DATA_OFFERTA]', 'Data offerta', None),
    ('[DATA_CONSEGNA]', 'Data consegna', None),
    ('[DATA_INIZIO_LAVORI]', 'Data inizio', None),
    ('[GIORNI_ESECUZIONE]', "Giorni per l'esecuzione", None),
    ('[DATA_ULTIMAZIONE]', 'Data ultimazione', None),
    ('[IMPORTO_CONTRATTO]', 'Importo a contratto', None),
    ('[ANTICIPAZIONE]', 'Anticipazione', None),
    ('[IMPORTO_PROGETTO]', 'Importo lavori a misura', None),
    ('[IMPORTO_SICUREZZA]', 'Di cui per la sicurezza', None),
    ('[SOMME_DISPOSIZIONE]', 'Somme a disposizione', 1),
    ('[IMPORTO_VARIANTE]', 'Importo di variante', None),
    ('[IMPORTO_SICUREZZA_VARIANTE]', 'Importo per la sicurezza (variante)', None),
    ('[SOMME_DISPOSIZIONE_VARIANTE]', 'Somme a disposizione (variante)', None),
    ('[NUMERO_SOSPENSIONI]', 'Numero sospensioni', None),
    ('[NUOVA_DATA_ULTIMAZIONE]', 'Nuova data ultimazione', None),
)

# avvisi raccolti durante un'esportazione, mostrati una sola volta a fine lavoro
_avvisi = []


def e_copertina(nome):
    """True se `nome` e' il nome di un foglio copertina (storico o per elaborato)."""
    return nome.startswith(_PREFISSI)


def nome_copertina(chiave):
    """Nome del foglio copertina dell'elaborato `chiave`; None se l'elaborato non ha copertina."""
    return FOGLI_COPERTINA.get(chiave)


def avvisa(testo):
    """Registra un avviso da mostrare a fine esportazione."""
    if testo not in _avvisi:
        _avvisi.append(testo)


def preleva_avvisi():
    """Restituisce gli avvisi raccolti e li azzera."""
    res = list(_avvisi)
    del _avvisi[:]
    return res


def _percorso_template():
    """Percorso di sistema del template installato con l'estensione."""
    return uno.fileUrlToSystemPath(LeenoUtils.LeenO_path() + _PERCORSO_TEMPLATE)


def assicura_copertine(oDoc, chiavi):
    """
    Porta nel file di lavoro le copertine mancanti degli elaborati `chiavi`, copiandole
    (nascoste) dal template. Il template si carica una sola volta, e solo se manca qualcosa.
    Una copertina gia' presente non si tocca mai: potrebbe essere stata modificata dall'utente.
    Ritorna i nomi dei fogli copertina che non e' stato possibile avere.
    """
    mancanti = []
    for chiave in chiavi:
        nome = FOGLI_COPERTINA.get(chiave)
        if nome and nome not in mancanti and not oDoc.Sheets.hasByName(nome):
            mancanti.append(nome)
    if not mancanti:
        return []

    oTemplate = DocUtils.loadDocument(_percorso_template())
    if oTemplate is None:
        avvisa('Template delle copertine non trovato: ' + _percorso_template())
        return mancanti
    mancate = []
    try:
        for nome in mancanti:
            if not oTemplate.Sheets.hasByName(nome):
                avvisa('Copertina %s assente nel template' % nome)
                mancate.append(nome)
                continue
            try:
                _importa_copertina(oDoc, oTemplate, nome)
            except Exception as _exc:
                LeenoUtils.log_errore('assicura_copertine: importazione di ' + nome, _exc)
                avvisa('Copertina %s non importata dal template' % nome)
                mancate.append(nome)
    finally:
        oTemplate.close(True)
    return mancate


def _importa_copertina(oDoc, oTemplate, nome):
    """Copia dal template il foglio `nome` in fondo al documento, nascosto e con il suo stile di pagina."""
    sorgente = oTemplate.Sheets.getByName(nome)
    stile = sorgente.PageStyle
    if stile:
        stili = oDoc.StyleFamilies.getByName('PageStyles')
        if not stili.hasByName(stile):
            SheetUtils.copyPageStyle(oDoc, oTemplate.StyleFamilies.getByName('PageStyles').getByName(stile))
    oDoc.Sheets.importSheet(oTemplate, nome, oDoc.Sheets.Count)
    nuovo = oDoc.Sheets.getByName(nome)
    if stile:
        nuovo.PageStyle = stile
    if len(sorgente.PrintAreas) > 0:
        nuovo.PrintAreas = sorgente.PrintAreas
    nuovo.IsVisible = False


def _dato_sopra(oS2, etichetta, ancora):
    """
    Valore di `etichetta` nella riga piu' vicina sopra la riga di `ancora` (colonna B, valore in C).
    I giorni di sospensione si ripetono per ogni sospensione: il totale e' l'ultimo, quello sopra
    "Numero sospensioni".
    """
    ancora_su, etichetta_su = ancora.upper(), etichetta.upper()
    for r in range(0, 200):
        if ancora_su in oS2.getCellByPosition(1, r).String.upper():
            for sopra in range(r - 1, -1, -1):
                if etichetta_su in oS2.getCellByPosition(1, sopra).String.upper():
                    return oS2.getCellByPosition(2, sopra).String.strip()
            break
    return ''


def _data_sal(oS2, nSal):
    """Data \"A tutto il\" del SAL nSal da S2: la colonna del SAL e' quella con il numero nella riga \"S.A.L. n.\"."""
    riga_sal = riga_data = None
    for r in range(0, 40):
        testo = oS2.getCellByPosition(4, r).String.strip().upper()
        if riga_sal is None and testo.startswith('S.A.L'):
            riga_sal = r
        elif riga_data is None and testo.startswith('A TUTTO IL'):
            riga_data = r
    if riga_sal is None or riga_data is None:
        return ''
    cercati = [str(nSal).upper()] if nSal not in (None, '') else []
    cercati.append('FINALE')
    for cercato in cercati:
        for c in range(5, 30):
            if oS2.getCellByPosition(c, riga_sal).String.strip().upper() == cercato:
                return oS2.getCellByPosition(c, riga_data).String.strip()
    return ''


def valori_copertina(oDoc, docSubst=None, nSal=None, oggi=None):
    """
    Valori dei segnaposto di una copertina: quelli di intestazione e piè di pagina
    (LeenoSettings.valori_segnaposto), piu' quelli propri delle copertine letti da S2.
    docSubst: segnaposto che prevalgono su tutti ([DOCUMENTO], [NUMERO_DOCUMENTO], [SAL]...).
    [DATA_ODIERNA] e' la data del giorno dell'esportazione.
    """
    valori = LeenoSettings.valori_segnaposto(
        oDoc, nSal=nSal, nomefile=LeenoSettings.nome_file_documento(oDoc))
    oS2 = oDoc.Sheets.getByName('S2')
    for segnaposto, etichetta, occorrenza in _SEGNAPOSTI_S2:
        valori[segnaposto] = SheetUtils.leggi_dato_etichettato(oS2, etichetta, occorrenza)
    valori['[GIORNI_SOSPENSIONE]'] = _dato_sopra(oS2, 'Giorni di sospensione', 'Numero sospensioni')
    valori['[DATA_SAL]'] = _data_sal(oS2, nSal)
    valori['[DATA_ODIERNA]'] = LeenoUtils.date2String(oggi or date.today(), 1)
    if docSubst:
        valori.update({k: v for k, v in docSubst.items() if k not in _SEGNAPOSTI_PAGINA})
    return valori


def segnaposto_residui(oSheet):
    """Segnaposto ancora presenti nel foglio, esclusi [PAGINA] e [PAGINE]."""
    cerca = oSheet.createSearchDescriptor()
    cerca.SearchRegularExpression = True
    cerca.SearchString = r'\[[A-Z_]+\]'
    trovati = oSheet.findAll(cerca)
    residui = []
    if trovati is None:
        return residui
    celle = trovati.Cells.createEnumeration()
    while celle.hasMoreElements():
        for m in re.findall(r'\[[A-Z_]+\]', celle.nextElement().String):
            if m not in _SEGNAPOSTI_PAGINA and m not in residui:
                residui.append(m)
    return residui


# colonna da cui si misurano i testi delle celle unite (fuori dall'area di stampa)
_COLONNA_MISURA = 12
# altezza minima dello spazio vuoto in cima (1/100 mm), dicitura e corpo del piè di pagina
_ALTEZZA_MINIMA_SPAZIO = 300
_TESTO_PIEDE_SINISTRA = 'realizzato con LeenO.org'
_ALTEZZA_CARATTERE_PIEDE = 6
# com.sun.star.util.NumberFormat.TEXT
_FORMATO_TESTO = 256


def altezza_disponibile(oStile):
    """Altezza del corpo pagina dello stile (1/100 mm), meno 3 mm di margine."""
    h = oStile.Height - oStile.TopMargin - oStile.BottomMargin
    if oStile.HeaderIsOn:
        h -= oStile.HeaderHeight + oStile.HeaderBodyDistance
    if oStile.FooterIsOn:
        h -= oStile.FooterHeight + oStile.FooterBodyDistance
    return h - 300


def adatta_altezze(oSheet, disponibile=None):
    """
    Porta ogni riga con testo almeno all'altezza che il testo richiede. Le righe vuote e quelle
    piu' alte del necessario restano come sono: danno il ritmo verticale della copertina.
    adattaAltezzaRiga non serve: Calc ignora le celle unite nell'altezza ottimale e riporterebbe
    a un'altezza minima anche le righe di spaziatura. Il testo di una cella unita si misura percio'
    in una cella di pari larghezza, a destra dell'area di stampa, che poi si svuota.
    La prima riga e' lo spazio vuoto in alto: con `disponibile` (altezza del corpo pagina) prende
    quel che resta, cosi' il contenuto sta in fondo alla pagina e il vuoto in cima.
    """
    aree = oSheet.PrintAreas
    if not aree:
        return
    ultima, colonne = aree[0].EndRow, aree[0].EndColumn
    for r in range(ultima + 1):
        misure = []
        for c in range(colonne + 1):
            cella = oSheet.getCellByPosition(c, r)
            if not cella.String:
                continue
            zona = oSheet.createCursorByRange(cella)
            zona.collapseToMergedArea()
            misure.append((cella, zona.Size.Width))
        if not misure:
            continue
        for i, (cella, larghezza) in enumerate(misure):
            colonna = oSheet.Columns.getByIndex(_COLONNA_MISURA + i)
            colonna.Width = larghezza
            aus = oSheet.getCellByPosition(_COLONNA_MISURA + i, r)
            aus.String = cella.String
            aus.CharFontName = cella.CharFontName
            aus.CharHeight = cella.CharHeight
            aus.CharWeight = cella.CharWeight
            aus.IsTextWrapped = True
        riga = oSheet.Rows.getByIndex(r)
        altezza = riga.Height
        riga.OptimalHeight = True
        necessaria = riga.Height
        riga.Height = max(altezza, necessaria)
        oSheet.getCellRangeByPosition(_COLONNA_MISURA, r, _COLONNA_MISURA + len(misure) - 1, r).clearContents(23)
    if disponibile:
        altre = sum(oSheet.Rows.getByIndex(r).Height for r in range(1, ultima + 1))
        oSheet.Rows.getByIndex(0).Height = max(_ALTEZZA_MINIMA_SPAZIO, disponibile - altre)


def imposta_piede(oStile, testoDestra):
    """
    Piè di pagina della copertina: a sinistra la dicitura di LeenO, a destra `testoDestra`
    (impostazione studioTecnico), entrambi a 6 pt.
    """
    if not oStile.FooterIsOn:
        return
    for proprieta in ('RightPageFooterContent', 'LeftPageFooterContent'):
        contenuto = getattr(oStile, proprieta)
        for testo, stringa in ((contenuto.LeftText, _TESTO_PIEDE_SINISTRA), (contenuto.CenterText, ''),
                               (contenuto.RightText, testoDestra or '')):
            testo.String = stringa
            cursore = testo.createTextCursor()
            cursore.gotoStart(False)
            cursore.gotoEnd(True)
            cursore.CharHeight = _ALTEZZA_CARATTERE_PIEDE
        setattr(oStile, proprieta, contenuto)


def aggiungi_copertina(oDoc, nDoc, chiave, docSubst=None, nSal=None):
    """
    Aggiunge al documento di stampa nDoc la copertina dell'elaborato `chiave` e la compila.
    La copertina e' quella del file di lavoro oDoc (importata dal template se manca).
    Ritorna il foglio della copia, oppure None se l'elaborato non ha copertina o non e'
    disponibile: nel secondo caso l'avviso arriva a fine esportazione.
    """
    nome = FOGLI_COPERTINA.get(chiave)
    if nome is None:
        return None
    assicura_copertine(oDoc, (chiave,))
    if not oDoc.Sheets.hasByName(nome):
        return None
    sorgente = oDoc.Sheets.getByName(nome)

    stile = sorgente.PageStyle
    nStile = None
    if stile:
        SheetUtils.copyPageStyle(nDoc, oDoc.StyleFamilies.getByName('PageStyles').getByName(stile))
        nStile = nDoc.StyleFamilies.getByName('PageStyles').getByName(stile)
        imposta_piede(nStile, LeenoSettings.loadPrintSettings(oDoc).get('studioTecnico', ''))

    pos = nDoc.Sheets.Count
    nDoc.Sheets.importSheet(oDoc, nome, pos)
    copia = nDoc.Sheets[pos]
    # la copia di stampa non ha gli altri fogli: valori, non formule
    SheetUtils.copiaValoriFormule(sorgente, copia)
    if stile:
        copia.PageStyle = stile
    if len(sorgente.PrintAreas) > 0:
        copia.PrintAreas = sorgente.PrintAreas
    # nel file di lavoro la copertina e' nascosta, ma un foglio nascosto non si stampa
    copia.IsVisible = True

    # i valori di S2 sono gia' testi formattati: senza il formato testo Calc li riconoscerebbe
    # come date o numeri e li riscriverebbe secondo la lingua (10/10/2024 diventa 10/10/24)
    if copia.PrintAreas:
        a = copia.PrintAreas[0]
        copia.getCellRangeByPosition(a.StartColumn, a.StartRow, a.EndColumn, a.EndRow).NumberFormat = \
            nDoc.NumberFormats.getStandardFormat(_FORMATO_TESTO, uno.createUnoStruct('com.sun.star.lang.Locale'))
    SheetUtils.replaceText(copia, valori_copertina(oDoc, docSubst, nSal))
    residui = segnaposto_residui(copia)
    if residui:
        avvisa('Copertina %s: segnaposto non risolti %s' % (nome, ', '.join(residui)))
    adatta_altezze(copia, altezza_disponibile(nStile) if nStile else None)
    aree = copia.PrintAreas
    if aree:
        zona = copia.getCellRangeByPosition(aree[0].StartColumn, aree[0].StartRow, aree[0].EndColumn, aree[0].EndRow)
        pagine = nDoc.getRendererCount(zona, ())
        if pagine > 1:
            avvisa('Copertina %s: occupa %d pagine, va ridotto il contenuto' % (nome, pagine))
    return copia
