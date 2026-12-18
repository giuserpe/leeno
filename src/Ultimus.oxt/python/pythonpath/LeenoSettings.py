########################################################################
# LeenO - Computo Metrico
# Copyright (C) Giuseppe Vizziello - supporto@leeno.org
# Licenza LGPL http://www.gnu.org/licenses/lgpl.html
########################################################################

'''
Modulo per la modifica delle impostazioni di LeenO
'''
import json
import os
import re

import uno
import unohelper
from com.sun.star.awt import Selection, XActionListener, XFocusListener, XItemListener, XTextListener

import Dialogs
import LeenoConfig
import LeenoUtils
import DocUtils
import LeenoSheetUtils
import LeenoTimbro
import SheetUtils
import LeenoDialogs as DLG
import pyleeno as PL

def get_my_doc():
    return LeenoUtils.getDocument()

_JOBSETTINGSITEMS = (
    'progetto',
    'committente',
    'stazioneAppaltante',
    'rup',
    'progettista',
    'data',
    'revisione',
    'dataRevisione',
)

_PRINTSETTINGSITEMS = (
    'studioTecnico',
    'intSx',
    'intCenter',
    'intDx',
    'ppSx',
    'ppCenter',
    'ppDx',
    'documenti',
    'timbroImmagine',
    'timbroTesto1',
    'timbroTesto2',
    'timbroTesto3',
)

# Timbro sulle firme dell'esportazione PDF (LeenoTimbro): percorso dell'immagine e testi da cercare nelle
# celle, salvati con le impostazioni di stampa e nei controlli omonimi del dialogo.
_TIMBRO_IMMAGINE = 'timbroImmagine'
_TIMBRO_TESTI = ('timbroTesto1', 'timbroTesto2', 'timbroTesto3')

_DOCSTRINGS = (
    '[COMMITTENTE]',
    '[DATA]',
    '[DATA_REVISIONE]',
    '[DATI_COMMITTENTE]',
    '[DATI_PROGETTISTA]',
    '[DIRETTORE_LAVORI]',
    '[DOCUMENTO]',
    '[FILE]',
    '[FIRME]',
    '[NUMERO_DOCUMENTO]',
    '[PAGINA]',
    '[PAGINE]',
    '[PROGETTISTA]',
    '[PROGETTO]',
    '[REVISIONE]',
    '[RUP]',
    '[SAL]',
    '[STAZIONE_APPALTANTE]',
)

# Segnaposto di intestazione e piè di pagina che si risolvono leggendo il foglio S2.
# Ogni voce: (segnaposto, etichette cercate in colonna B di S2, chiave 'Lavoro' di ripiego).
# Il valore di S2 prevale; se e' vuoto si usa l'impostazione di lavoro (MENU_JobSettings).
_SEGNAPOSTI_S2 = (
    ('[COMMITTENTE]', ('Committente',), 'committente'),
    ('[STAZIONE_APPALTANTE]', ('Stazione Appaltante',), 'stazioneAppaltante'),
    ('[PROGETTO]', ('OGGETTO',), 'progetto'),
    ('[RUP]', ('Responsabile del Progetto',), 'rup'),
    ('[PROGETTISTA]', ('Progettista',), 'progettista'),
    ('[DIRETTORE_LAVORI]', ('Direttore Lavori', 'Direttore dei Lavori'), None),
)

# Segnaposto senza dato corrispondente in S2: solo impostazioni di lavoro.
_SEGNAPOSTI_LAVORO = (
    ('[DATA]', 'data'),
    ('[REVISIONE]', 'revisione'),
    ('[DATA_REVISIONE]', 'dataRevisione'),
)

# Segnaposto [FIRME]: ovunque compaia nel piè di pagina, la riga delle firme viene aggiunta da
# sola in fondo (vedi piede_con_firme) e il segnaposto sparisce dal testo.
_SEGNAPOSTO_FIRME = '[FIRME]'

# Testo della riga delle firme: come nello stile Page_Style_Libretto_Misure2 del template.
_FIRME_TESTO = "L'IMPRESA\t\t\t\t\t\tIL DIRETTORE DEI LAVORI    "


def nome_file_documento(oDoc):
    """Nome del file del documento, senza percorso (segnaposto [FILE])."""
    return os.path.basename(oDoc.getURL().replace('%20', ' '))


def valori_segnaposto(oDoc, documento='', nSal=None, nomefile='', extra=None, lavoro=None):
    """
    Valori dei segnaposto di intestazione e piè di pagina per il documento oDoc.

    documento : titolo del documento prodotto ([DOCUMENTO]), es. 'Computo Metrico', 'Libretto delle Misure'
    nSal      : numero del SAL ([SAL]); None se non pertinente
    nomefile  : nome del file ([FILE]), vedi nome_file_documento
    extra     : altri segnaposto {'[NOME]': valore} che prevalgono su quelli calcolati
    lavoro    : impostazioni di lavoro; se None si caricano con loadJobSettings

    [PROGETTO] e' l'oggetto dei lavori (etichetta OGGETTO in S2); [DOCUMENTO] e' il titolo del
    documento. I dati di S2 si leggono per etichetta (colonna B, valore in colonna C) e
    prevalgono sulle impostazioni di lavoro. [PAGINA] e [PAGINE] non sono qui: diventano campi
    numerici del piè di pagina.
    """
    if lavoro is None:
        lavoro = loadJobSettings(oDoc)
    oS2 = oDoc.Sheets.getByName('S2')

    res = {}
    for segnaposto, etichette, chiave in _SEGNAPOSTI_S2:
        valore = ''
        for etichetta in etichette:
            valore = SheetUtils.leggi_dato_etichettato(oS2, etichetta)
            if valore:
                break
        if not valore and chiave:
            valore = str(lavoro.get(chiave, '') or '')
        res[segnaposto] = valore
    for segnaposto, chiave in _SEGNAPOSTI_LAVORO:
        res[segnaposto] = str(lavoro.get(chiave, '') or '')

    res['[DOCUMENTO]'] = documento
    res['[SAL]'] = '' if nSal is None else str(nSal)
    res['[FILE]'] = nomefile
    if extra:
        res.update(extra)
    return res


def sostituisci_segnaposto(testo, valori):
    """
    Sostituisce in testo i segnaposto presenti in valori, in un solo passaggio: un valore
    che contiene un segnaposto non viene espanso di nuovo. I segnaposto sconosciuti e
    [PAGINA] e [PAGINE] restano invariati.
    """
    return re.sub(r'\[[A-Z_]+\]', lambda m: valori.get(m.group(0), m.group(0)), testo)


# Documenti per i quali si configurano intestazione e piè di pagina: (chiave, titolo).
# Il titolo e' il valore di [DOCUMENTO].
_DOCUMENTI_STAMPA = (
    ('COMPUTO', 'Computo Metrico'),
    ('VARIANTE', 'Variante'),
    ('ELENCO', 'Elenco Prezzi'),
    ('RAFFRONTO', 'Quadro di Raffronto'),
    ('ANALISI', 'Analisi di Prezzo'),
    ('RICHIESTA', 'Lista delle Lavorazioni e Forniture'),
    ('LIBRETTO', 'Libretto delle Misure'),
    ('REGISTRO', 'Registro di Contabilità'),
    ('SAL', 'Stato di Avanzamento Lavori'),
    ('CDP', 'Certificato di Pagamento'),
)

# Il Certificato di Pagamento riporta i propri dati nel corpo: niente intestazione e piè di pagina.
_DOCUMENTI_SENZA_TESTATA = ('CDP',)

# Documenti per i quali il dialogo offre la casella della riga delle firme (il segnaposto
# [FIRME] si puo' comunque scrivere in qualsiasi piè di pagina).
_DOCUMENTI_CON_FIRME = ('LIBRETTO', 'REGISTRO')

# Le sei stringhe di intestazione (sinistra, centro, destra) e piè di pagina.
_TESTI_STAMPA = ('intSx', 'intCenter', 'intDx', 'ppSx', 'ppCenter', 'ppDx')

# Valori della versione con un solo set di stringhe per tutti i documenti.
_TESTI_PRECEDENTI = {
    'intSx': '[COMMITTENTE]',
    'intCenter': '',
    'intDx': '[PROGETTO]',
    'ppSx': '[DOCUMENTO]',
    'ppCenter': '',
    'ppDx': 'Pagina [PAGINA] di [PAGINE]',
}


def testi_predefiniti(chiave):
    """Le sei stringhe predefinite del documento `chiave` (copia indipendente)."""
    testi = {
        'intSx': 'Committente: [COMMITTENTE]',
        'intCenter': '[PROGETTO]',
        'intDx': '[DOCUMENTO]',
        'ppSx': 'realizzato con LeenO: [FILE]',
        'ppCenter': '',
        'ppDx': 'Pagina [PAGINA] di [PAGINE]',
    }
    if chiave in ('LIBRETTO', 'REGISTRO', 'SAL'):
        testi['intDx'] = '[DOCUMENTO] n. [SAL]'
    if chiave == 'LIBRETTO':
        testi['ppCenter'] = _SEGNAPOSTO_FIRME
    if chiave in _DOCUMENTI_SENZA_TESTATA:
        testi = dict.fromkeys(_TESTI_STAMPA, '')
    return testi


def _migra_segnaposti(testo):
    """Il segnaposto [OGGETTO] delle versioni precedenti si chiama ora [DOCUMENTO]."""
    return testo.replace('[OGGETTO]', '[DOCUMENTO]')


def _personalizzazioni(ps):
    """
    Stringhe personalizzate per documento, lette da ps['documenti'] (JSON): {chiave: {stringhe}}.
    Tollera dati non validi e ignora le voci sconosciute.
    """
    try:
        dati = json.loads(ps.get('documenti') or '{}')
    except (TypeError, ValueError):
        return {}
    if not isinstance(dati, dict):
        return {}
    res = {}
    for chiave, valori in dati.items():
        if isinstance(valori, dict):
            res[chiave] = {k: _migra_segnaposti(v) for k, v in valori.items()
                           if k in _TESTI_STAMPA and isinstance(v, str)}
    return res


def impostazioni_documento(ps, chiave):
    """
    Le sei stringhe di intestazione e piè di pagina del documento `chiave`.

    Parte dai predefiniti, applica le personalizzazioni della versione con un solo set di
    stringhe (se diverse dai vecchi valori) e infine quelle specifiche del documento.
    """
    testi = testi_predefiniti(chiave)
    if chiave in _DOCUMENTI_SENZA_TESTATA:
        return testi
    for k in _TESTI_STAMPA:
        valore = ps.get(k)
        if isinstance(valore, str):
            valore = _migra_segnaposti(valore)
            if valore != _TESTI_PRECEDENTI[k]:
                testi[k] = valore
    testi.update(_personalizzazioni(ps).get(chiave, {}))
    return testi


_PARTI_PIEDE = ('ppSx', 'ppCenter', 'ppDx')


def senza_firme(testo):
    """Il testo senza il segnaposto [FIRME] (e senza spazi o righe vuote lasciati in coda)."""
    if _SEGNAPOSTO_FIRME not in testo:
        return testo
    testo = testo.replace(_SEGNAPOSTO_FIRME, '')
    return testo.rstrip() if testo.strip() else ''


def ha_firme(testi):
    """True se una delle tre parti del piè di pagina contiene il segnaposto [FIRME]."""
    return any(_SEGNAPOSTO_FIRME in testi.get(k, '') for k in _PARTI_PIEDE)


def piede_con_firme(testi):
    """
    Le tre parti del piè di pagina (ppSx, ppCenter, ppDx) con la riga delle firme da sola in fondo.
    `testi`: le sei stringhe gia' risolte. Ritorna {'ppSx', 'ppCenter', 'ppDx'}. Se nessuna parte
    contiene [FIRME] le tre parti restano invariate.

    Le tre parti sono centrate verticalmente sulla stessa linea e le righe vuote hanno l'altezza
    delle altre (provato con LibreOffice): se hanno tutte lo stesso numero di righe, il testo
    resta in alto e le firme, ultima riga del centro, finiscono sotto "realizzato con", i numeri
    di pagina e ogni altra riga, senza sovrapporsi.
    """
    parti = {k: testi.get(k, '') for k in _PARTI_PIEDE}
    if not ha_firme(parti):
        return parti
    sx, centro, dx = (senza_firme(parti[k]) for k in _PARTI_PIEDE)

    def righe(testo):
        return testo.count('\n') + 1

    def completa(testo, n):
        return testo + '\n' * (n - righe(testo))

    occupate = [righe(t) for t in (sx, centro, dx) if t.strip()]
    if not occupate:
        return {'ppSx': sx, 'ppCenter': _FIRME_TESTO, 'ppDx': dx}
    n = max(occupate)
    return {
        'ppSx': completa(sx, n + 1),
        'ppCenter': completa(centro, n) + '\n' + _FIRME_TESTO,
        'ppDx': completa(dx, n + 1),
    }


def titolo_documento(chiave):
    """Titolo del documento `chiave` (valore di [DOCUMENTO]); stringa vuota se sconosciuto."""
    return dict(_DOCUMENTI_STAMPA).get(chiave, '')


def aggiorna_impostazioni_documenti(ps, valori):
    """
    Ritorna una copia di ps con le stringhe `valori` {chiave documento: {sei stringhe}}.

    Salva in ps['documenti'] (JSON) solo le differenze dai predefiniti; riporta ai vecchi
    valori le sei stringhe comuni, ormai assorbite nei singoli documenti.
    """
    nuovo = dict(ps)
    personalizzati = {}
    for chiave, testi in valori.items():
        if chiave in _DOCUMENTI_SENZA_TESTATA:
            continue
        predefiniti = testi_predefiniti(chiave)
        diff = {k: testi[k] for k in _TESTI_STAMPA if k in testi and testi[k] != predefiniti[k]}
        if diff:
            personalizzati[chiave] = diff
    nuovo['documenti'] = json.dumps(personalizzati, ensure_ascii=False, sort_keys=True)
    nuovo.update(_TESTI_PRECEDENTI)
    return nuovo


# ---------------------------------------------------------------------------------------
# Intestazione e piè di pagina a schermo (anteprima e stampa da Calc): MENU_sistema_pagine
# ---------------------------------------------------------------------------------------

# Stile A4 orizzontale del Quadro di Raffronto: lo crea l'esportazione PDF nella copia del
# documento (e' lo stesso foglio Elenco Prezzi, stampato su un'area piu' larga).
STILE_PAGINA_RAFFRONTO = 'PageStyle_Raffronto_A4'

# Stili di pagina di cui MENU_sistema_pagine scrive intestazione e piè di pagina.
STILI_TESTATA = frozenset((
    'PageStyle_Analisi di Prezzo',
    'PageStyle_COMPUTO_A4',
    'PageStyle_Elenco Prezzi',
    STILE_PAGINA_RAFFRONTO,
))

# Stili degli atti contabili: stessa testata, ma senza le righe vuote di impaginazione, che
# alzerebbero intestazione e piè di pagina e sposterebbero i salti pagina dei SAL gia' emessi.
STILI_ATTI_CONTABILI = frozenset((
    'Page_Style_Libretto_Misure2',
    'PageStyle_REGISTRO_A4',
    'PageStyle_SAL_A4',
))

# Stili di pagina il cui piè di pagina e' separato dal corpo da una linea, come nello stile del Computo.
STILI_CON_LINEA_PIEDE = frozenset((
    'Page_Style_Libretto_Misure2',
))
_STILE_MODELLO_LINEA_PIEDE = 'PageStyle_COMPUTO_A4'

# Font e dimensioni (punti) del testo di intestazione e piè di pagina.
_FONT_TESTATA = 'Liberation Sans Narrow'
_HTXT_PREDEFINITO = 8.0
_HTXT_ANALISI = 9.0
# Dimensione fissa di "realizzato con LeenO:" (parte sinistra del piè di pagina), in tutti gli elaborati.
_HTXT_REALIZZATO = 5.0

_ATTI_CONTABILI = ('LIBRETTO', 'REGISTRO', 'SAL', 'CDP')

# Foglio del documento e foglio attivo che scelgono il documento dello stile condiviso.
_FOGLIO_DEL_DOCUMENTO = {
    'COMPUTO': 'COMPUTO',
    'VARIANTE': 'VARIANTE',
    'ELENCO': 'Elenco Prezzi',
    'ANALISI': 'Analisi di Prezzo',
}


def documento_dello_stile(nome_stile, foglio_attivo):
    """
    Chiave del documento (vedi _DOCUMENTI_STAMPA) di cui lo stile di pagina porta la testata.
    PageStyle_COMPUTO_A4 e' condiviso da COMPUTO, VARIANTE, Analisi di Prezzo e Richiesta offerta: vale il foglio
    attivo, e per ogni altro foglio il Computo. None se lo stile non e' tra STILI_TESTATA o
    STILI_ATTI_CONTABILI.
    """
    if nome_stile == 'PageStyle_Elenco Prezzi':
        return 'ELENCO'
    if nome_stile == STILE_PAGINA_RAFFRONTO:
        return 'RAFFRONTO'
    if nome_stile == 'PageStyle_Analisi di Prezzo':
        return 'ANALISI'
    if nome_stile == 'PageStyle_COMPUTO_A4':
        return {'VARIANTE': 'VARIANTE', 'Analisi di Prezzo': 'ANALISI',
                'Richiesta offerta': 'RICHIESTA'}.get(foglio_attivo, 'COMPUTO')
    return {'Page_Style_Libretto_Misure2': 'LIBRETTO', 'PageStyle_REGISTRO_A4': 'REGISTRO',
            'PageStyle_SAL_A4': 'SAL'}.get(nome_stile)


def dimensione_testata(chiave):
    """Dimensione in punti del testo di intestazione e piè di pagina del documento."""
    return _HTXT_ANALISI if chiave == 'ANALISI' else _HTXT_PREDEFINITO


def titolo_a_schermo(chiave, oDoc):
    """
    Titolo del documento a schermo ([DOCUMENTO]): dipende dalle colonne visibili del suo foglio,
    come prima di MENU_sistema_pagine ('Incidenza MdO', 'Quadro di Raffronto'...).
    Se il foglio manca ripiega su titolo_documento.
    """
    base = titolo_documento(chiave)
    nome = _FOGLIO_DEL_DOCUMENTO.get(chiave)
    if nome is None or not oDoc.Sheets.hasByName(nome):
        return base
    oSheet = oDoc.Sheets.getByName(nome)
    if chiave == 'COMPUTO':
        visibile = oSheet.getColumns().getByIndex(30).Columns.IsVisible
        return 'Incidenza MdO' if visibile else 'Computo Metrico Estimativo'
    if chiave == 'VARIANTE':
        visibile = oSheet.getColumns().getByIndex(30).Columns.IsVisible
        return 'Incidenza MdO (Variante)' if visibile else 'Perizia di Variante'
    if chiave == 'ELENCO':
        nascoste = any(oSheet.getColumns().getByIndex(i).IsVisible == False for i in (11, 12, 13))
        return 'Quadro di Raffronto' if nascoste else 'Elenco Prezzi'
    return oSheet.Name


def testata_a_schermo(testi, valori, chiave):
    """
    Le sei stringhe di intestazione e piè di pagina pronte per lo stile di pagina del documento.

    Risolve i segnaposto con `valori`. Per Computo, Variante, Analisi ed Elenco Prezzi aggiunge
    le righe vuote che dispongono il testo come prima: committente e titolo in basso, oggetto in
    alto, "realizzato con" sotto. Gli atti contabili restano senza righe vuote: intestazione e
    piè di pagina non devono diventare piu' alti. Poi piede_con_firme porta la riga delle firme
    da sola in fondo, se c'e' [FIRME]. [PAGINA] e [PAGINE] restano: diventano campi numerici
    in scrivi_testata_stile.
    """
    t = {k: sostituisci_segnaposto(v, valori) for k, v in testi.items()}
    if chiave not in _ATTI_CONTABILI:
        t['intSx'] = '\n\n' + t['intSx']
        t['intCenter'] = t['intCenter'] + '\n\n'
        t['intDx'] = ('\n' if chiave == 'ANALISI' else '\n\n') + t['intDx']
        t['ppSx'] = '\n' + t['ppSx']
    t.update(piede_con_firme(t))
    return t


def _altezza_paragrafi(oText, contenuto, vuoti):
    """
    Altezza dei caratteri paragrafo per paragrafo: `contenuto` per quelli con testo, `vuoti` per
    quelli vuoti. Con le firme le righe vuote che riempiono la parte sinistra del piè di pagina
    hanno l'altezza delle altre parti, cosi' il testo resta sulla stessa linea.
    """
    paragrafi = oText.createEnumeration()
    while paragrafi.hasMoreElements():
        paragrafo = paragrafi.nextElement()
        paragrafo.CharHeight = contenuto if paragrafo.String.strip() else vuoti


def scrivi_testata_stile(oDoc, oAktPage, testata, htxt, con_firme):
    """
    Scrive nello stile di pagina intestazione e piè di pagina `testata` (vedi testata_a_schermo)
    con font _FONT_TESTATA e dimensione `htxt`; [PAGINA] e [PAGINE] diventano campi numerici.
    "realizzato con LeenO:" (parte sinistra) e' sempre di _HTXT_REALIZZATO punti; con le firme le
    sue righe vuote hanno la dimensione delle altre parti, altrimenti le righe non si allineano.
    """
    oHeader = oAktPage.RightPageHeaderContent
    for oTesto, chiave in ((oHeader.LeftText, 'intSx'), (oHeader.CenterText, 'intCenter'),
                           (oHeader.RightText, 'intDx')):
        oTesto.Text.String = testata[chiave]
        oTesto.Text.Text.CharFontName = _FONT_TESTATA
        oTesto.Text.Text.CharHeight = htxt
        SheetUtils.paginationFields(oDoc, oTesto.Text)
    oAktPage.RightPageHeaderContent = oHeader

    oFooter = oAktPage.RightPageFooterContent
    for oTesto, chiave in ((oFooter.LeftText, 'ppSx'), (oFooter.CenterText, 'ppCenter'),
                           (oFooter.RightText, 'ppDx')):
        oTesto.Text.String = testata[chiave]
        oTesto.Text.Text.CharFontName = _FONT_TESTATA
        oTesto.Text.Text.CharHeight = _HTXT_REALIZZATO if chiave == 'ppSx' else htxt
        SheetUtils.paginationFields(oDoc, oTesto.Text)
        if chiave == 'ppSx' and con_firme:
            _altezza_paragrafi(oTesto.Text, _HTXT_REALIZZATO, htxt)
    oAktPage.RightPageFooterContent = oFooter


def loadJobSettings(oDoc):
    """
    Carica le impostazioni di lavoro dal documento o dalla configurazione predefinita.

    Args:
        oDoc: Il documento dal quale caricare le impostazioni.

    Returns:
        dict: Un dizionario con le impostazioni di lavoro.
    """
    cfg = LeenoConfig.Config()
    data = DocUtils.loadDataBlock(oDoc, 'Lavoro')
    if data is None or len(data) == 0:
        data = cfg.readBlock('Lavoro', True)
    return data

def loadPageReplacements(oDoc):
    """
    Carica e restituisce le sostituzioni di pagina basate sulle impostazioni di lavoro.

    Args:
        oDoc: Il documento dal quale caricare le impostazioni.

    Returns:
        dict: Un dizionario con le sostituzioni di pagina, dove le chiavi sono i segnaposto e i valori sono i testi da inserire.
    """
    repl = loadJobSettings(oDoc)
    res = {}
    for key, val in repl.items():
        nKey = '[' + key.upper() + ']'
        if nKey in _DOCSTRINGS:
            # if simple substitution works, do it
            # so, just add [ and ] around and put to uppercase
            res[nKey] = val
        else:
            # no simple way, try to look for similar string
            # inside _DOCSTRINGS, just removing _ chars
            for v in _DOCSTRINGS:
                vr = v.replace('_', '')
                if vr == nKey:
                    res[v] = val
                    break
    return res

def storeJobSettings(oDoc, js):
    """
    Salva le impostazioni di lavoro nel documento e nella configurazione predefinita.

    Args:
        oDoc: Il documento nel quale salvare le impostazioni.
        js: Un dizionario con le impostazioni di lavoro da salvare.
    """
    cfg = LeenoConfig.Config()

    DocUtils.storeDataBlock(oDoc, 'Lavoro', js)
    cfg.writeBlock('Lavoro', js, True)

def JobSettingsDialog():
    """
    Crea e restituisce una finestra di dialogo per modificare le impostazioni di lavoro.

    Returns:
        Dialogs.Dialog: La finestra di dialogo per le impostazioni di lavoro.
    """
    # dimensione dell'icona col punto di domanda
    imgW = Dialogs.getBigIconSize()[0] * 3
    fieldW, dummy = Dialogs.getTextBox("W" * 30)

    return Dialogs.Dialog(Title='Impostazioni dati lavoro',  Horz=False, CanClose=True,  Items=[
        Dialogs.HSizer(Items=[
            Dialogs.VSizer(Items=[
                Dialogs.Spacer(),
                Dialogs.ImageControl(Image='Icons-Big/books.png', MinWidth=imgW),
                Dialogs.Spacer(),
            ]),
            Dialogs.Spacer(),
            Dialogs.VSizer(Items=[
                Dialogs.FixedText(Text='Progetto:'),
                Dialogs.Spacer(),
                Dialogs.Edit(Id="progetto", FixedWidth=fieldW),
                Dialogs.Spacer(),

                Dialogs.FixedText(Text='Committente:'),
                Dialogs.Spacer(),
                Dialogs.Edit(Id="committente", FixedWidth=fieldW),
                Dialogs.Spacer(),

                Dialogs.FixedText(Text='Stazione appaltante'),
                Dialogs.Spacer(),
                Dialogs.Edit(Id="stazioneAppaltante"),
                Dialogs.Spacer(),

                Dialogs.FixedText(Text='Responsabile del procedimento'),
                Dialogs.Spacer(),
                Dialogs.Edit(Id="rup"),
                Dialogs.Spacer(),

                Dialogs.FixedText(Text='Progettista'),
                Dialogs.Spacer(),
                Dialogs.Edit(Id="progettista"),
                Dialogs.Spacer(),

                Dialogs.FixedText(Text='Data'),
                Dialogs.Spacer(),
                Dialogs.DateControl(Id="data"),
                Dialogs.Spacer(),

                Dialogs.FixedText(Text='Revisione'),
                Dialogs.Spacer(),
                Dialogs.Edit(Id="revisione"),
                Dialogs.Spacer(),

                Dialogs.FixedText(Text='Data revisione'),
                Dialogs.Spacer(),
                Dialogs.DateControl(Id="dataRevisione"),
                Dialogs.Spacer(),
            ]),
        ]),
        Dialogs.Spacer(),
        Dialogs.HSizer(Items=[
            Dialogs.Spacer(),
            Dialogs.Button(Label='Ok', MinWidth=Dialogs.MINBTNWIDTH, Icon='Icons-24x24/ok.png',  RetVal=1),
            Dialogs.Spacer(),
            Dialogs.Button(Label='Annulla', MinWidth=Dialogs.MINBTNWIDTH, Icon='Icons-24x24/cancel.png',  RetVal=-1),
            Dialogs.Spacer()
        ])
    ])


def MENU_JobSettings():
    """
    Mostra la finestra di dialogo per le impostazioni di lavoro e aggiorna le impostazioni se l'utente conferma.

    Carica le impostazioni di lavoro attuali, mostra la finestra di dialogo, e, se l'utente conferma, salva le nuove impostazioni.
    """
    oDoc = LeenoUtils.getDocument()
    js = loadJobSettings(oDoc)

    DLG.chi(f'js: {js}')

    dlg = JobSettingsDialog()
    dlg.setData(js)

    if dlg.run() >= 0:
        js = dlg.getData(_JOBSETTINGSITEMS)
        storeJobSettings(oDoc, js)

def loadPrintSettings(oDoc):
    """
    Carica le impostazioni di stampa del documento o, se mancano, quelle predefinite.

    Args:
        oDoc: Il documento dal quale caricare le impostazioni.

    Returns:
        dict: Le impostazioni di stampa (intestazioni, piè di pagina, testo delle copertine...).
    """
    cfg = LeenoConfig.Config()
    data = DocUtils.loadDataBlock(oDoc, 'ImpostazioniStampa')
    if data is None or len(data) == 0:
        data = cfg.readBlock('ImpostazioniStampa', True)
    return data

def timbro_da_impostazioni(ps):
    """
    Timbro delle impostazioni di stampa ps: (percorso dell'immagine, testi da cercare nelle celle).
    I testi vuoti sono ignorati; un testo mai impostato vale quello predefinito di LeenoTimbro.
    """
    percorso = str(ps.get(_TIMBRO_IMMAGINE) or '').strip()
    testi = [str(ps.get(k, d) or '').strip() for k, d in zip(_TIMBRO_TESTI, LeenoTimbro.TESTI_PREDEFINITI)]
    return percorso, [t for t in testi if t]


def storePrintSettings(oDoc, js):
    """
    Salva le impostazioni di stampa nel documento e nella configurazione predefinita.

    Args:
        oDoc: Il documento nel quale salvare le impostazioni.
        js: Un dizionario con le impostazioni di stampa da salvare.
    """
    cfg = LeenoConfig.Config()

    DocUtils.storeDataBlock(oDoc, 'ImpostazioniStampa', js)
    cfg.writeBlock('ImpostazioniStampa', js, True)

_DLG_IMPOSTAZIONI_STAMPA = (
    'vnd.sun.star.script:UltimusFree2.DlgImpostazioniStampa'
    '?language=Basic&location=application')

# Segnaposto con il pulsante nel dialogo (controllo 'chip_<NOME>'), promemoria e nota per i
# documenti senza intestazione.
_SEGNAPOSTI_CHIP = ('COMMITTENTE', 'PROGETTO', 'DOCUMENTO', 'SAL', 'FILE', 'FIRME', 'PAGINA', 'PAGINE')
_LEGENDA_SEGNAPOSTI = 'Segnaposto: un clic inserisce il codice nel campo attivo.'
_NOTA_SENZA_TESTATA = ('Il Certificato di Pagamento riporta i propri dati nel corpo: '
                       'nessuna intestazione e nessun piè di pagina.')

# Foglio attivo -> documento mostrato all'apertura del dialogo.
_DOCUMENTO_DEL_FOGLIO = {
    'COMPUTO': 'COMPUTO',
    'VARIANTE': 'VARIANTE',
    'Elenco Prezzi': 'ELENCO',
    'Analisi di Prezzo': 'ANALISI',
    'CONTABILITA': 'LIBRETTO',
    'Registro': 'REGISTRO',
    'SAL': 'SAL',
    'CdP': 'CDP',
}


def inserisci_segnaposto(testo, inizio, fine, segnaposto):
    """
    Sostituisce in `testo` la selezione [inizio, fine) con `segnaposto` (senza spazi aggiunti).
    Posizioni fuori misura o invertite vengono riportate nel testo. Restituisce
    (nuovo testo, posizione del cursore dopo il segnaposto).
    """
    n = len(testo)
    a = max(0, min(inizio, n))
    b = max(0, min(fine, n))
    if a > b:
        a, b = b, a
    return testo[:a] + segnaposto + testo[b:], a + len(segnaposto)


def documento_stampa_iniziale(oDoc):
    """Chiave del documento da mostrare per primo: quello del foglio attivo, altrimenti COMPUTO."""
    try:
        nome = oDoc.CurrentController.ActiveSheet.Name
    except Exception:
        return 'COMPUTO'
    return _DOCUMENTO_DEL_FOGLIO.get(nome, 'COMPUTO')


class _ControlloImpostazioniStampa:
    """
    Logica del dialogo: tiene in memoria le sei stringhe di ogni documento e mostra quelle
    del documento selezionato. La casella delle firme inserisce o toglie il segnaposto [FIRME]
    nel piè di pagina e riflette la sua presenza in una delle tre parti.
    """

    def __init__(self, oModel, ps, chiave):
        self._m = oModel
        self.valori = {c: impostazioni_documento(ps, c) for c, _ in _DOCUMENTI_STAMPA}
        self.corrente = None
        self._occupato = False
        self.mostra(chiave)

    def _modello(self, nome):
        return self._m.getByName(nome)

    def _salva_corrente(self):
        if self.corrente is None or self.corrente in _DOCUMENTI_SENZA_TESTATA:
            return
        for k in _TESTI_STAMPA:
            self.valori[self.corrente][k] = self._modello(k).Text

    def mostra(self, chiave):
        """Salva i testi del documento mostrato e mostra quelli di `chiave`."""
        self._salva_corrente()
        self.corrente = chiave
        senza = chiave in _DOCUMENTI_SENZA_TESTATA
        testi = self.valori[chiave]
        self._occupato = True
        try:
            for k in _TESTI_STAMPA:
                self._modello(k).Text = testi[k]
                self._modello(k).Enabled = not senza
                self._modello('lbl_' + k).Enabled = not senza
            self._modello('btnPredefiniti').Enabled = not senza
            self._modello('cbFirme').Enabled = chiave in _DOCUMENTI_CON_FIRME
            for nome in _SEGNAPOSTI_CHIP:
                attivo = (not senza) and (nome != 'FIRME' or chiave in _DOCUMENTI_CON_FIRME)
                self._modello('chip_' + nome).Enabled = attivo
            self._modello('cbFirme').State = 1 if ha_firme(testi) else 0
            self._modello('lblSegnaposto').Label = _NOTA_SENZA_TESTATA if senza else _LEGENDA_SEGNAPOSTI
        finally:
            self._occupato = False

    def cambia_documento(self, indice):
        if 0 <= indice < len(_DOCUMENTI_STAMPA):
            self.mostra(_DOCUMENTI_STAMPA[indice][0])

    def ripristina(self):
        """Riporta il documento mostrato ai testi predefiniti."""
        if self.corrente is None or self.corrente in _DOCUMENTI_SENZA_TESTATA:
            return
        chiave = self.corrente
        self.valori[chiave] = testi_predefiniti(chiave)
        self.corrente = None  # i testi mostrati non vanno salvati sopra i predefiniti
        self.mostra(chiave)

    def _testi_piede(self):
        return {k: self._modello(k).Text for k in _PARTI_PIEDE}

    def firme_cambiate(self):
        """Casella delle firme: aggiunge [FIRME] al centro del piè di pagina o lo toglie ovunque."""
        if self._occupato or self.corrente not in _DOCUMENTI_CON_FIRME:
            return
        self._occupato = True
        try:
            if self._modello('cbFirme').State:
                if not ha_firme(self._testi_piede()):
                    centro = self._modello('ppCenter')
                    centro.Text = (centro.Text + ' ' + _SEGNAPOSTO_FIRME).strip()
            else:
                for k in _PARTI_PIEDE:
                    self._modello(k).Text = senza_firme(self._modello(k).Text)
        finally:
            self._occupato = False

    def piede_cambiato(self):
        """Piè di pagina modificato a mano: la casella riflette la presenza di [FIRME]."""
        if self._occupato or self.corrente not in _DOCUMENTI_CON_FIRME:
            return
        self._occupato = True
        try:
            self._modello('cbFirme').State = 1 if ha_firme(self._testi_piede()) else 0
        finally:
            self._occupato = False

    def risultato(self):
        """Le sei stringhe di tutti i documenti: {chiave: {stringhe}}."""
        self._salva_corrente()
        return {c: dict(t) for c, t in self.valori.items()}


class _AscoltatoreImpostazioniStampa(unohelper.Base, XActionListener, XFocusListener,
                                     XItemListener, XTextListener):
    """Collega i controlli del dialogo alla logica di _ControlloImpostazioniStampa."""

    def __init__(self, oDlg, controllo):
        self._oDlg = oDlg
        self._controllo = controllo
        self._ultimo = _TESTI_STAMPA[0]  # ultimo campo di testo attivo: destinazione dei segnaposto

    def _inserisci_chip(self, segnaposto):
        """Pulsante di un segnaposto: lo inserisce nel campo attivo (FIRME passa dalla casella)."""
        if segnaposto == 'FIRME':
            self._oDlg.getModel().getByName('cbFirme').State = 1
            self._controllo.firme_cambiate()
            return
        campo = self._oDlg.getControl(self._ultimo)
        sel = campo.getSelection()
        testo, pos = inserisci_segnaposto(campo.getText(), sel.Min, sel.Max, '[' + segnaposto + ']')
        campo.setText(testo)
        campo.setSelection(Selection(pos, pos))
        campo.setFocus()

    def focusGained(self, ev):
        try:
            nome = self._nome(ev)
            if nome in _TESTI_STAMPA:
                self._ultimo = nome
        except Exception as _exc:
            LeenoUtils.log_errore('PrintSettingsDialog: fuoco', _exc)

    def focusLost(self, ev):
        return None

    @staticmethod
    def _nome(ev):
        return ev.Source.getModel().Name

    def _scegli_immagine_timbro(self):
        """Pulsante Sfoglia: sceglie il PNG del timbro e lo scrive nel campo del percorso."""
        campo = self._oDlg.getModel().getByName(_TIMBRO_IMMAGINE)
        cartella = os.path.dirname(campo.Text.strip())
        percorso = Dialogs.FileSelect("Scegli l'immagine del timbro", '*.png', 0,
                                      startPath=cartella if os.path.isdir(cartella) else None)
        if percorso:
            campo.Text = percorso

    def actionPerformed(self, ev):
        try:
            nome = self._nome(ev)
            if nome.startswith('chip_'):
                self._inserisci_chip(nome[len('chip_'):])
            elif nome == 'btnPredefiniti':
                self._controllo.ripristina()
            elif nome == 'btnTimbroImmagine':
                self._scegli_immagine_timbro()
        except Exception as _exc:
            LeenoUtils.log_errore('PrintSettingsDialog: azione', _exc)

    def itemStateChanged(self, ev):
        try:
            nome = self._nome(ev)
            if nome == 'docSel':
                self._controllo.cambia_documento(ev.Selected)
            elif nome == 'cbFirme':
                self._controllo.firme_cambiate()
        except Exception as _exc:
            LeenoUtils.log_errore('PrintSettingsDialog: selezione', _exc)

    def textChanged(self, ev):
        try:
            if self._nome(ev) in _PARTI_PIEDE:
                self._controllo.piede_cambiato()
        except Exception as _exc:
            LeenoUtils.log_errore('PrintSettingsDialog: testo', _exc)

    def disposing(self, ev):
        return None


def PrintSettingsDialog(ps, chiave='COMPUTO', url=_DLG_IMPOSTAZIONI_STAMPA, immagini=True):
    '''
    Crea il dialogo di configurazione dell'intestazione e del piè di pagina di stampa
    (UltimusFree2.DlgImpostazioniStampa) precompilato con ps e con il documento `chiave`. Restituisce (oDlg, ascoltatore, controllo): l'ascoltatore va tenuto
    vivo fino alla chiusura; il controllo fornisce le stringhe di tutti i documenti.
    '''
    ctx = LeenoUtils.getComponentContext()
    dp = ctx.ServiceManager.createInstance('com.sun.star.awt.DialogProvider')
    oDlg = dp.createDialog(url)
    oModel = oDlg.getModel()

    if immagini:
        base = LeenoUtils.LeenO_path() + '/python/pythonpath/'
        oModel.getByName('imgAnteprima').ImageURL = base + 'Icons-Big/preview.png'

    for nome in _TESTI_STAMPA:
        oDlg.getControl(nome).addItems(_DOCSTRINGS, 0)

    oDlg.getControl('docSel').addItems(tuple(titolo for _, titolo in _DOCUMENTI_STAMPA), 0)
    chiavi = [c for c, _ in _DOCUMENTI_STAMPA]
    if chiave not in chiavi:
        chiave = 'COMPUTO'
    oModel.getByName('docSel').SelectedItems = (chiavi.index(chiave),)

    oModel.getByName('studioTecnico').Text = ps.get('studioTecnico', '') or ''

    # timbro sulle firme: il dialogo installato puo' essere piu' vecchio del codice
    if oModel.hasByName(_TIMBRO_IMMAGINE):
        oModel.getByName(_TIMBRO_IMMAGINE).Text = ps.get(_TIMBRO_IMMAGINE, '') or ''
    for nome, predefinito in zip(_TIMBRO_TESTI, LeenoTimbro.TESTI_PREDEFINITI):
        if oModel.hasByName(nome):
            oModel.getByName(nome).Text = ps.get(nome, predefinito) or ''

    controllo = _ControlloImpostazioniStampa(oModel, ps, chiave)
    ascoltatore = _AscoltatoreImpostazioniStampa(oDlg, controllo)
    for nome in ('btnPredefiniti',) + tuple('chip_' + c for c in _SEGNAPOSTI_CHIP):
        oDlg.getControl(nome).addActionListener(ascoltatore)
    if oModel.hasByName('btnTimbroImmagine'):
        oDlg.getControl('btnTimbroImmagine').addActionListener(ascoltatore)
    for nome in _TESTI_STAMPA:
        oDlg.getControl(nome).addFocusListener(ascoltatore)
    oDlg.getControl('docSel').addItemListener(ascoltatore)
    oDlg.getControl('cbFirme').addItemListener(ascoltatore)
    for nome in _PARTI_PIEDE:
        oDlg.getControl(nome).addTextListener(ascoltatore)
    return oDlg, ascoltatore, controllo


def _leggiImpostazioniStampa(oDlg, ps, controllo):
    '''Impostazioni da salvare: testo delle copertine del dialogo, stringhe di tutti i documenti.'''
    res = dict(ps)
    oModel = oDlg.getModel()
    res['studioTecnico'] = oModel.getByName('studioTecnico').Text
    for nome in (_TIMBRO_IMMAGINE,) + _TIMBRO_TESTI:
        if oModel.hasByName(nome):
            res[nome] = oModel.getByName(nome).Text.strip()
    return aggiorna_impostazioni_documenti(res, controllo.risultato())


def MENU_PrintSettings():
    """
    Mostra il dialogo per modificare le impostazioni di stampa e le salva
    nel documento e nella configurazione predefinita.
    """

    oDoc = LeenoUtils.getDocument()
    ps = loadPrintSettings(oDoc)

    oDlg, ascoltatore, controllo = PrintSettingsDialog(ps, documento_stampa_iniziale(oDoc))
    try:
        esito = oDlg.execute()
        if esito == 1:
            ps = _leggiImpostazioniStampa(oDlg, ps, controllo)
    finally:
        oDlg.dispose()

    if esito == 1:
        storePrintSettings(oDoc, ps)

########################################################################

# Stile di pagina del foglio CdP: A4 verticale, senza intestazione e piè di pagina
# perche' il certificato riporta nel corpo i propri dati (ente, oggetto, committente).
# Non e' nel template: viene creato al bisogno da _crea_stile_pagina_cdp.
STILE_PAGINA_CDP = 'PageStyle_CdP_A4'


def _crea_stile_pagina_cdp(oDoc):
    '''
    Crea lo stile di pagina del CdP se il documento ha il foglio CdP e lo stile manca.
    Le impostazioni comuni (margini, scala) sono applicate da MENU_sistema_pagine.
    '''
    if not oDoc.getSheets().hasByName('CdP'):
        return
    oPageStyles = oDoc.StyleFamilies.getByName('PageStyles')
    if oPageStyles.hasByName(STILE_PAGINA_CDP):
        return
    oPageStyles.insertByName(STILE_PAGINA_CDP, oDoc.createInstance('com.sun.star.style.PageStyle'))
    oStile = oPageStyles.getByName(STILE_PAGINA_CDP)
    oStile.IsLandscape = False
    oStile.Width = 21000
    oStile.Height = 29700
    oStile.HeaderIsOn = False
    oStile.FooterIsOn = False


def assegna_stile_cdp(oDoc):
    '''
    Assegna al foglio CdP il suo stile di pagina (A4, senza intestazione e piè di pagina,
    margini propri), creandolo se manca. I documenti che non hanno eseguito setPageStyle
    lasciano il CdP sullo stile Default, condiviso con altri fogli e con il piè di pagina.
    '''
    _crea_stile_pagina_cdp(oDoc)
    if not oDoc.getSheets().hasByName('CdP'):
        return
    oStile = oDoc.StyleFamilies.getByName('PageStyles').getByName(STILE_PAGINA_CDP)
    set_page_margins(oStile)
    oStile.HeaderIsOn = False
    oStile.FooterIsOn = False
    oDoc.getSheets().getByName('CdP').PageStyle = STILE_PAGINA_CDP


def setPageStyle(silent = False):
    '''
    Attribuisce ad ogni foglio il suo specifico stile di pagina.
    Usa assegnazione diretta (oSheet.PageStyle) senza GotoSheet/dispatch
    per evitare switch di foglio e i relativi ridisegni intermedi.
    '''
    importa_stili_pagina_non_presenti(silent=silent)
    _crea_stile_pagina_cdp(LeenoUtils.getDocument())

    stili = {
        'cP_Cop': 'Page_Style_COPERTINE',
        'COMPUTO': 'PageStyle_COMPUTO_A4',
        'VARIANTE': 'PageStyle_COMPUTO_A4',
        'Elenco Prezzi': 'PageStyle_Elenco Prezzi',
        'Analisi di Prezzo': 'PageStyle_COMPUTO_A4',
        'CONTABILITA': 'Page_Style_Libretto_Misure2',
        'Registro': 'PageStyle_REGISTRO_A4',
        'SAL': 'PageStyle_SAL_A4',
        'CdP': STILE_PAGINA_CDP,
    }

    oDoc = LeenoUtils.getDocument()
    # Cache della collezione stili: evita lookup ripetuto per ogni foglio
    oPageStyles = oDoc.StyleFamilies.getByName('PageStyles')

    for el, stile_nome in stili.items():
        try:
            if not oDoc.getSheets().hasByName(el):
                continue
            oSheet = oDoc.getSheets().getByName(el)

            # Assegnazione diretta senza navigare al foglio (nessun ridisegno)
            oSheet.PageStyle = stile_nome

            # Applica le impostazioni di scala allo stile di pagina
            if oPageStyles.hasByName(stile_nome):
                set_page_scale(oPageStyles.getByName(stile_nome))
        except Exception:
            continue



########################################################################


# Geometria comune a tutti gli stili di pagina (margini e distanze in 1/100 di mm).
# Unica sorgente: la usano set_page_margins, set_page_scale e MENU_sistema_pagine.
_PAGINA_MARGINI = {
    'TopMargin': 1000,
    'BottomMargin': 1350,
    'LeftMargin': 1000,
    'RightMargin': 1000,
    'FooterLeftMargin': 0,
    'FooterRightMargin': 0,
    'HeaderLeftMargin': 0,
    'HeaderRightMargin': 0,
    'HeaderBodyDistance': 0,
    'FooterBodyDistance': 0,
}

# Margine del CdP su ogni lato (1/100 di mm): la stampa e' scalata per riempire l'area utile.
MARGINE_CDP = 1500

# Margini diversi dal comune, per nome dello stile di pagina (1/100 di mm).
_MARGINI_PER_STILE = {
    STILE_PAGINA_CDP: {'TopMargin': MARGINE_CDP, 'BottomMargin': MARGINE_CDP,
                       'LeftMargin': MARGINE_CDP, 'RightMargin': MARGINE_CDP},
}

# PageScale = 0 e ScaleToPagesX = 1: scala automatica, adatta alla larghezza
# di una pagina, altezza non specificata.
_PAGINA_SCALA = {
    'PageScale': 0,
    'CenterHorizontally': True,
    'ScaleToPagesX': 1,
    'ScaleToPagesY': 0,
}


def _imposta_proprieta(oAktPage, valori):
    """
    Scrive le proprieta' di valori {nome: valore} sullo stile di pagina con una
    sola chiamata UNO (evita le notifiche intermedie che causavano il freeze).
    I nomi sono ordinati, come richiede XMultiPropertySet; PageScale precede
    ScaleToPagesX/Y, quindi la scala automatica prevale. Se la scrittura multipla
    non e' supportata ripiega sull'assegnazione una per una.
    """
    nomi = tuple(sorted(valori))
    try:
        oAktPage.setPropertyValues(nomi, tuple(valori[n] for n in nomi))
    except Exception:
        for nome in nomi:
            setattr(oAktPage, nome, valori[nome])


def set_page_margins(oAktPage):
    """
    Imposta margini (15 mm per il CdP, 10 mm per gli altri), distanze di intestazione e
    piè di pagina, scala di pagina e centratura orizzontale per lo stile di pagina oAktPage.
    """
    margini = {**_PAGINA_MARGINI,
               **_MARGINI_PER_STILE.get(getattr(oAktPage, 'DisplayName', None), {})}
    _imposta_proprieta(oAktPage, {**margini, **_PAGINA_SCALA})


def set_page_scale(oAktPage):
    """Imposta solo scala automatica e centratura orizzontale dello stile oAktPage."""
    _imposta_proprieta(oAktPage, _PAGINA_SCALA)


def set_linea_piede(oAktPage, oStili=None):
    """
    Linea fra il corpo e il piè di pagina di oAktPage, uguale a quella dello stile del Computo
    (se manca o e' nulla, una linea nera sottilissima).

    oStili { UNO | None } : famiglia degli stili di pagina del documento
    """
    linea = None
    try:
        if oStili is not None:
            linea = oStili.getByName(_STILE_MODELLO_LINEA_PIEDE).FooterTopBorder
    except Exception as _exc:
        LeenoUtils.log_errore('set_linea_piede: stile del Computo', _exc)
    if linea is None or not (linea.LineWidth or linea.OuterLineWidth):
        linea = uno.createUnoStruct('com.sun.star.table.BorderLine2')
        linea.Color = 0
        linea.LineStyle = 0  # continua
        linea.LineWidth = 2
        linea.OuterLineWidth = 2
    _imposta_proprieta(oAktPage, {'FooterTopBorder': linea})


def set_page_borders(oAktPage):
    """Azzera i quattro bordi dello stile di pagina oAktPage."""
    bordo_zero = uno.createUnoStruct('com.sun.star.table.BorderLine2')
    bordo_zero.LineWidth = 0
    bordo_zero.OuterLineWidth = 0
    _imposta_proprieta(oAktPage, {
        'TopBorder': bordo_zero,
        'BottomBorder': bordo_zero,
        'RightBorder': bordo_zero,
        'LeftBorder': bordo_zero,
    })

########################################################################

def importa_stili_pagina(overwrite = False, silent = False):
    """
    Importa solo gli stili di pagina dal template di LeenO,
    con la possibilità di sovrascrivere quelli esistenti.

    Args:
        overwrite (bool): se True sovrascrive gli stili esistenti.
        silent (bool): se True non avvia l'indicatore di progresso.
    """
    with LeenoUtils.DocumentRefresh(False):

        filename = PL.LeenO_path() + '/template/leeno/Computo_LeenO.ods'

        oDoc = LeenoUtils.getDocument()

        # Creare la lista di PropertyValue per le opzioni di caricamento
        loadOptions = [
            PL.crea_property_value("LoadPageStyles", True),
            PL.crea_property_value("LoadCellStyles", False),
            PL.crea_property_value("LoadTextStyles", False),
            PL.crea_property_value("LoadFrameStyles", False),
            PL.crea_property_value("LoadNumberingStyles", False),
            PL.crea_property_value("OverwriteStyles", overwrite)
        ]

        try:
            # Carica gli stili di pagina dal file di riferimento
            oDoc.StyleFamilies.loadStylesFromURL(filename, tuple(loadOptions))
        except Exception as e:
            DLG.chi(f"Errore durante l'importazione degli stili: {str(e)}")

        # attiva la progressbar
        if not silent:
            indicator = oDoc.getCurrentController().getStatusIndicator()
            indicator.start('Adattamento altezze righe in corso...', len(oDoc.Sheets.ElementNames))
        n = 1
        for el in oDoc.Sheets.ElementNames:
            indicator.Value = n
            n += 1
            oDoc.CurrentController.setActiveSheet(
                oDoc.getSheets().getByName(el))
            oSheet = oDoc.getSheets().getByName(el)
            LeenoSheetUtils.adattaAltezzaRiga(oSheet)
        if not silent:
            indicator.end()

########################################################################

def importa_stili_pagina_non_presenti(silent = False):
    """
    Importa solo gli stili di pagina non presenti nel file corrente
    dal template di LeenO.

    Args:
        silent (bool): se True non avvia l'indicatore di progresso.
    """
    # Stili minimi richiesti da LeenO
    _STILI_LEENO = frozenset((
        'Page_Style_COPERTINE',
        'PageStyle_COMPUTO_A4',
        'PageStyle_Elenco Prezzi',
        'PageStyle_Analisi di Prezzo',
        'Page_Style_Libretto_Misure2',
        'PageStyle_REGISTRO_A4',
        'PageStyle_SAL_A4',
    ))

    oDoc = LeenoUtils.getDocument()
    existing_page_styles = oDoc.StyleFamilies.getByName('PageStyles')
    existing_style_names = set(
        existing_page_styles.getByIndex(i).Name
        for i in range(existing_page_styles.Count)
    )

    # Early-exit: se tutti gli stili LeenO sono già presenti,
    # non aprire il documento template (operazione costosa)
    if _STILI_LEENO.issubset(existing_style_names):
        return

    with LeenoUtils.DocumentRefreshContext(False):
        # Percorso del file di template
        filename = PL.LeenO_path() + '/template/leeno/Computo_LeenO.ods'

        lun_1 = len(existing_page_styles)



        try:
            # Carica il documento di template temporaneamente in modalità nascosta
            templateDoc = DocUtils.loadDocument(filename, Hidden=True)

            # Ottieni gli stili di pagina dal file di template
            template_page_styles = templateDoc.StyleFamilies.getByName('PageStyles')

            # Itera sugli stili nel template
            for i in range(template_page_styles.Count):
                template_style = template_page_styles.getByIndex(i)
                template_style_name = template_style.Name

                # Importa solo gli stili di pagina non presenti
                if template_style_name not in existing_style_names:
                    # Crea una lista di opzioni specifica per importare solo lo stile di pagina mancante
                    importOptions = [
                        PL.crea_property_value("PageStyleName", template_style_name),
                        PL.crea_property_value("OverwriteStyles", False)  # Non sovrascrivere
                    ]
                    # Importa lo stile specifico
                    oDoc.StyleFamilies.loadStylesFromURL(filename, tuple(importOptions))

            # Chiudi il documento di template
            templateDoc.close(True)

            # ~ DLG.chi("Stili di pagina mancanti importati correttamente.")
        except Exception:
            # ~ DLG.chi(f"Errore durante l'importazione degli stili: {str(e)}")
            pass
        # attiva la progressbar
        if not silent and lun_1 < len(oDoc.StyleFamilies.getByName('PageStyles')):
            indicator = oDoc.getCurrentController().getStatusIndicator()
            indicator.start('Adattamento altezze righe in corso...', len(oDoc.Sheets.ElementNames))
            n = 1
            for el in oDoc.Sheets.ElementNames:
                indicator.Value = n
                n += 1
                oDoc.CurrentController.setActiveSheet(
                    oDoc.getSheets().getByName(el))
                oSheet = oDoc.getSheets().getByName(el)
                LeenoSheetUtils.adattaAltezzaRiga(oSheet)
            indicator.end()
