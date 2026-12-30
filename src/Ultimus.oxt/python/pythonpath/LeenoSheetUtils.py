########################################################################
# LeenO - Computo Metrico
# Copyright (C) Giuseppe Vizziello - supporto@leeno.org
# Licenza LGPL http://www.gnu.org/licenses/lgpl.html
########################################################################

'''
Funzioni di utilità per la manipolazione dei fogli
relativamente alle funzionalità specifiche di LeenO
'''
import os
# pyrefly: ignore [missing-import]
import uno
from SheetUtils import getLastUsedRow
import pyleeno as PL
# pyrefly: ignore [missing-import]
from com.sun.star.sheet.CellFlags import \
    VALUE, DATETIME, STRING, ANNOTATION, FORMULA, HARDATTR, OBJECTS, EDITATTR, FORMATTED
# pyrefly: ignore [missing-import]
from com.sun.star.beans import PropertyValue

import LeenoUtils
import LeenoGlobals
import SheetUtils
import LeenoComputo
import Dialogs
import LeenoDialogs as DLG
from LeenoConfig import COLORE_GRIGIO_INATTIVA, COLORE_BIANCO_SFONDO


def ScriviNomeDocumentoPrincipaleInFoglio(oSheet):
    '''
    Indica qual è il Documento Principale
    nell'apposita area del foglio corrente
    '''
    # legge il percorso del documento principale
    sUltimus = LeenoGlobals.getGlobalVar('sUltimus')

    # sUltimus e' un global di processo: se il file a cui punta non esiste
    # piu' (spostato, rinominato, riferimento di una sessione precedente),
    # va trattato come non impostato invece di essere stampato come DP.
    if sUltimus and not os.path.exists(sUltimus):
        LeenoGlobals.setGlobalVar('sUltimus', '')
        sUltimus = ''

    # dal foglio risale al documento proprietario
    oDoc = SheetUtils.getDocumentFromSheet(oSheet)

    # se si sta lavorando sul Documento Principale, non fa nulla
    try:
        if sUltimus == uno.fileUrlToSystemPath(oDoc.getURL()):
            return
    except Exception:
        # file senza nome
        return

    d = {
        'COMPUTO': 'F1',
        'VARIANTE': 'F1',
        'Elenco Prezzi': 'A1',
        'CONTABILITA': 'F1',
        'Analisi di Prezzo': 'A1'
    }
    cell = d.get(oSheet.Name)
    if cell is None:
        return

    if sUltimus == '':
        oSheet.getCellRangeByName(cell).String = 'DP: nessun Documento Principale impostato'
    else:
        oSheet.getCellRangeByName(cell).String = 'DP: ' + sUltimus
    oSheet.getCellRangeByName("A1:AT1").clearContents(EDITATTR + FORMATTED + HARDATTR)

# ###############################################################

def SbiancaCellePrintArea(oSheet=None, conservaAltezze=False):
    '''
    Attribuisce lo sfondo bianco alle celle dell'area di stampa (grigio alle righe di categoria).
    oSheet { UNO | None } : foglio da trattare; se None il foglio attivo del documento corrente.
        Senza area di stampa non fa nulla.
    conservaAltezze { bool } : cambiare lo sfondo fa ricalcolare le righe ad altezza ottimale e le altezze
        cambiano (testi sovrapposti negli atti contabili); con True le righe cambiate tornano all'altezza che
        avevano (che le rende fisse). Solo per una copia da stampare, mai per il foglio vivo.
    '''
    if oSheet is None:
        oDoc = LeenoUtils.getDocument()
        oSheet = oDoc.CurrentController.ActiveSheet

    oPrintArea = oSheet.getPrintAreas()
    if len(oPrintArea) == 0:
        return

    if conservaAltezze:
        oRighe = oSheet.getRows()
        altezze = [oRighe.getByIndex(y).Height for y in range(oPrintArea[0].EndRow + 1)]

    oSheet.getCellRangeByPosition(
        oPrintArea[0].StartColumn, oPrintArea[0].StartRow,
        oPrintArea[0].EndColumn, oPrintArea[0].EndRow
        ).CellBackColor = COLORE_BIANCO_SFONDO #sbianca

    stili_cat = LeenoGlobals.getGlobalVar('stili_cat')
    for y in range(0, oPrintArea[0].EndRow):
        if oSheet.getCellByPosition(0, y).CellStyle in stili_cat:
            # conserva il colore di sfondo delle categorie
            # ~ oSheet.getCellRangeByPosition(0, y, 40, y).clearContents(HARDATTR)
            # attribuisce il grigio
            oSheet.getCellRangeByPosition(0, y, 40, y).CellBackColor = int('eeeeee', 16)
    if conservaAltezze:
        for y, altezza in enumerate(altezze):
            oRiga = oRighe.getByIndex(y)
            if oRiga.Height != altezza:
                oRiga.Height = altezza
    return

########################################################################

def DelPrintSheetArea ():
    '''
    Cancella area di stampa del foglio corrente
    '''
    LeenoUtils.DocumentRefresh(True)
    oDoc = LeenoUtils.getDocument()
    oSheet = oDoc.CurrentController.ActiveSheet
    oSheet.setPrintAreas(())
    return

# ###############################################################

def raggruppa_colonne(oSheet, start, end, nascondi=True):
    '''
    Raggruppa le colonne start-end (indici 0-based) UNA SOLA VOLTA.
    Ogni group() aggiunge un livello di struttura: prima si eliminano
    i livelli eventualmente presenti sullo stesso intervallo, poi si
    raggruppa e, se richiesto, si chiude il gruppo.
    '''
    addr = uno.createUnoStruct('com.sun.star.table.CellRangeAddress')
    addr.Sheet = oSheet.RangeAddress.Sheet
    addr.StartColumn = start
    addr.EndColumn = end
    addr.StartRow = 0
    addr.EndRow = 0
    for _ in range(10):
        oSheet.ungroup(addr, 0)
    oSheet.group(addr, 0)
    if nascondi:
        oSheet.getCellRangeByPosition(start, 0, end, 0).Columns.IsVisible = False


MARCATORE_GRUPPI_CONTABILITA = 'LeenO_gruppi_colonne_contabilita'


def _gruppi_contabilita_normalizzati(oDoc):
    '''True se il documento è già passato dalla struttura a gruppi di CONTABILITA.'''
    try:
        props = oDoc.getDocumentProperties().getUserDefinedProperties()
        return bool(props.getPropertySetInfo().hasPropertyByName(MARCATORE_GRUPPI_CONTABILITA))
    except Exception as _exc:
        LeenoUtils.log_errore('_gruppi_contabilita_normalizzati', _exc)
        return False


def _segna_gruppi_contabilita_normalizzati(oDoc):
    try:
        props = oDoc.getDocumentProperties().getUserDefinedProperties()
        if not props.getPropertySetInfo().hasPropertyByName(MARCATORE_GRUPPI_CONTABILITA):
            props.addProperty(MARCATORE_GRUPPI_CONTABILITA, 128, '1')
    except Exception as _exc:
        LeenoUtils.log_errore('_segna_gruppi_contabilita_normalizzati', _exc)


def raggruppa_colonne_contabilita(oSheet):
    '''
    Nel foglio CONTABILITA garantisce che:
    - T:X (19-23) e AB:AC (27-28) siano raggruppate una sola volta e chiuse
    - AD:AE (29-30) e AF:AL (31-37) siano raggruppate una sola volta e chiuse
    - K, M, Y, Z e AA (10, 12, 24, 25, 26) restino sempre a larghezza 0

    Y:AA restano fuori da ogni gruppo: se fossero dentro un unico gruppo
    T:AC, il pulsante + li riaprirebbe.
    '''
    if not oSheet or getattr(oSheet, 'Name', None) != 'CONTABILITA':
        return
    try:
        # pulizia del vecchio gruppo unico T:AC (anche con livelli duplicati)
        addr = uno.createUnoStruct('com.sun.star.table.CellRangeAddress')
        addr.Sheet = oSheet.RangeAddress.Sheet
        addr.StartColumn = 19
        addr.EndColumn = 28
        addr.StartRow = 0
        addr.EndRow = 0
        for _ in range(10):
            oSheet.ungroup(addr, 0)
        raggruppa_colonne(oSheet, 19, 23)
        raggruppa_colonne(oSheet, 27, 28)
        raggruppa_colonne(oSheet, 29, 30)
        raggruppa_colonne(oSheet, 31, 37)
        _segna_gruppi_contabilita_normalizzati(LeenoUtils.getDocument())
    except Exception as _exc:
        LeenoUtils.log_errore('raggruppa_colonne_contabilita: raggruppamento T:AL', _exc)
    try:
        for col in (10, 12, 24, 25, 26):
            oSheet.getColumns().getByIndex(col).IsVisible = False
    except Exception as _exc:
        LeenoUtils.log_errore('raggruppa_colonne_contabilita: chiusura K, M, Y, Z, AA', _exc)


GRUPPI_CONTABILITA = ((19, 23), (27, 28), (29, 30), (31, 37))


def gruppi_contabilita_aperti(oSheet):
    '''
    Restituisce i gruppi di colonne di CONTABILITA che al momento sono aperti
    (prima colonna del gruppo visibile). Un documento non ancora normalizzato
    non ha gruppi scelti dall'utente: restituisce [] e la vista parte chiusa.
    '''
    if not oSheet or getattr(oSheet, 'Name', None) != 'CONTABILITA':
        return []
    if not _gruppi_contabilita_normalizzati(LeenoUtils.getDocument()):
        return []
    try:
        oCols = oSheet.getColumns()
        return [g for g in GRUPPI_CONTABILITA if oCols.getByIndex(g[0]).IsVisible]
    except Exception as _exc:
        LeenoUtils.log_errore('gruppi_contabilita_aperti', _exc)
        return []


def ripristina_vista_contabilita(oSheet, aperti=None):
    '''
    Ripristina la vista predefinita di CONTABILITA (larghezze, colonne
    nascoste, gruppi) senza chiudere i gruppi che l'utente aveva aperto
    con il pulsante +.
    Args:
        aperti: gruppi da lasciare aperti, letti con gruppi_contabilita_aperti
            prima di operazioni che possono richiuderli; se None vengono
            letti al momento della chiamata.
    '''
    if not oSheet or getattr(oSheet, 'Name', None) != 'CONTABILITA':
        return
    if aperti is None:
        aperti = gruppi_contabilita_aperti(oSheet)
    setLarghezzaColonne(oSheet, altezza_righe=False)
    try:
        for start, end in aperti:
            oSheet.getCellRangeByPosition(start, 0, end, 0).Columns.IsVisible = True
    except Exception as _exc:
        LeenoUtils.log_errore('ripristina_vista_contabilita: riapertura gruppi', _exc)


def setVisibilitaColonne(oSheet, sValori):
    '''
    sValori { string } : una stringa di configurazione della visibilità colonne
    permette di visualizzare/nascondere un set di colonne
    T = visualizza
    F = nasconde
    '''
    n = 0
    for el in sValori:
        oSheet.getCellByPosition(n, 2).Columns.IsVisible = True if el == 'T' else False
        n += 1

# ###############################################################

def getColumnWidths(oSheet):
    '''
    Legge tutte le impostazioni delle colonne
    Restituisce: dict con widths, hidden_ranges, group_levels, visible_cols, freeze
    '''
    config = {
        'widths': {},
        'hidden_ranges': [],
        'group_levels': {},
        'visible_cols': '',
        'freeze': None
    }

    try:
        # 1. Rileva colonne/righe bloccate
        try:
            freeze_cols = oSheet.FreezeColumns
            freeze_rows = oSheet.FreezeRows
            if freeze_cols > 0 or freeze_rows > 0:
                config['freeze'] = (freeze_cols, freeze_rows)
        except Exception as e:
            print(f"Errore freeze: {str(e)}")

        # 2. Analizza tutte le colonne
        cols = oSheet.getColumns()
        col_count = 26
        visible_cols = []

        for col_idx in range(col_count):
            try:
                col = cols.getByIndex(col_idx)
                col_letter = SheetUtils.colonnaInLettera(col_idx)

                # Larghezza colonna
                width = col.Width
                config['widths'][col_letter] = width

                # Visibilità colonna (invertita in Calc)
                visible_cols.append('T' if col.IsVisible else 'F')

                # Livelli di raggruppamento
                outline_level = col.getPropertyValue("OutlineLevel")
                if outline_level > 0:
                    config['group_levels'][col_letter] = outline_level

            except Exception as e:
                print(f"Errore colonna {col_idx}: {str(e)}")
                continue

        # 3. Elabora i risultati
        config['visible_cols'] = optimize_visibility_string(''.join(visible_cols))
        config['hidden_ranges'] = find_hidden_ranges(visible_cols)

    except Exception as e:
        print(f"Errore generale: {str(e)}")

    return config

def ottimizza_altezza_celle():
    oDoc = LeenoUtils.getDocument()
    import LeenoSheetUtils
    for el in ("Elenco Prezzi", "COMPUTO", "VARIANTE", "CONTABILITA", "Analisi di Prezzo"):
        if oDoc.Sheets.hasByName(el):
            oSheet = oDoc.getSheets().getByName(el)
            LeenoSheetUtils.adattaAltezzaRiga(oSheet)
    LeenoUtils.DocumentRefresh(True)
    return

def optimize_visibility_string(s):
    '''Compatta la stringa di visibilità per colonne consecutive'''
    from itertools import groupby
    result = []
    for k, g in groupby(s):
        count = len(list(g))
        if count > 5:
            result.append(f"'{k}'*{count}")
        else:
            result.append(k * count)
    return '+'.join(result)

def find_hidden_ranges(visible_list):
    '''Identifica range di colonne nascoste in formato (start, end)'''
    ranges = []
    start = None

    for i, visible in enumerate(visible_list):
        if visible == 'F':
            if start is None:
                start = i
        elif start is not None:
            ranges.append((start, i-1))
            start = None

    if start is not None:
        ranges.append((start, len(visible_list)-1))

    return [r for r in ranges if r[1] >= r[0]]

def generate_config_snippet(oSheet):
    '''Genera la configurazione pronta per l'uso'''
    config = getColumnWidths(oSheet)

    if not any([config['widths'], config['freeze'], config['group_levels'], 'F' in config['visible_cols']]):
        return "Nessuna impostazione personalizzata trovata"

    snippet = [f"'{oSheet.getName()}': {{"]

    # Widths
    if config['widths']:
        snippet.append("'widths': {")
        for col in sorted(config['widths'], key=lambda x: (len(x), x)):
            snippet.append(f"'{col}': {config['widths'][col]},")
        snippet.append("},")

    # Visibilità
    # if 'F' in config['visible_cols']:
    #     snippet.append(f"'visible_cols': \"{config['visible_cols']}\",")

    # Freeze
    if config['freeze']:
        snippet.append(f"'freeze': {config['freeze']},")

    # Raggruppamenti
    if config['group_levels']:
        snippet.append(f"'group_levels': {config['group_levels']},")

    # Nascoste
    if config['hidden_ranges']:
        snippet.append(f"'hidden_ranges': {config['hidden_ranges']},")

    snippet.append("}")
    return ' '.join(snippet)

def show_config_snippet():
    '''Mostra la configurazione in una dialog'''
    try:
        oDoc = LeenoUtils.getDocument()
        oSheet = oDoc.CurrentController.ActiveSheet

        config = generate_config_snippet(oSheet)

        if "Nessuna impostazione" in config:
            DLG.chi("Nessuna impostazione personalizzata trovata")
        else:
            DLG.chi(
                "=== CONFIGURAZIONE COLONNE ===\n"
                "Copia questo codice:\n\n" +
                config +
                "\n\nSostituisci nel dizionario sheet_configs"
            )

    except Exception as e:
        DLG.chi(f"ERRORE: {str(e)}\nAssicurati che:\n1. Un foglio sia aperto\n2. Le macro siano abilitate")
# Esempio di sheet_configs risultante
'''
sheet_configs = {
    'Elenco Prezzi': {
        'widths': {'A': 1535, 'B': 11407, ...},
        'visible_cols': "T'*12+'F'*188+'T'*200",
        'hidden_ranges': [(12, 199)],
        'group_levels': {'C': 1, 'D': 2},
        'freeze': (0, 3)
    }
}
'''



def vista_manodopera(oSheet, ultima_riga):
    '''
    Vista "Incidenza Manodopera" di COMPUTO e VARIANTE: colonne AD-AE visibili, AC e misure
    (F-I) nascoste, e nelle righe di somma la colonna C riporta la formula della colonna I.
    Non raggruppa le colonne: lavora sul solo foglio dato, anche in una copia (esportazione PDF).

    oSheet { UNO } : foglio COMPUTO o VARIANTE
    ultima_riga { int } : ultima riga usata del foglio
    '''
    oSheet.getColumns().getByIndex(28).IsVisible = False
    oSheet.getCellRangeByPosition(29, 0, 30, 0).Columns.IsVisible = True
    oSheet.getCellRangeByPosition(5, 0, 8, 0).Columns.IsVisible = False

    for el in range(4, ultima_riga):
        oCell_2 = oSheet.getCellByPosition(2, el)
        if oCell_2.CellStyle in ("comp sotto centro", "comp sotto centro_R"):
            # Copia formula dalla colonna 8 alla 2
            oCell_2.Formula = oSheet.getCellByPosition(8, el).Formula

    oSheet.getColumns().getByIndex(2).Width = 7900


def setLarghezzaColonne(oSheet, altezza_righe=True):
    '''
    Regola la larghezza delle colonne e altre proprietà visive in base al foglio specifico
    Args:
        oSheet: L'oggetto foglio di lavoro su cui operare
        altezza_righe: se False salta l'adattamento dell'altezza righe (lento su fogli grandi)
    '''
    # Configurazioni predefinite per tutti i fogli
    SHEET_CONFIGS = {
        'Analisi di Prezzo': {
            'widths': {
                'A': 1600, 'B': 11000, 'C': 1500, 'D': 1500, 'E': 1500,
                'F': 1500, 'G': 1500, 'H': 2000, 'I': 1900, 'J': 1900, 'K': 1900
            },
            'freeze': (0, 2),
            'visible_cols': None
        },
        'CONTABILITA': {
            'widths': {
                'A': 600, 'B': 1500, 'C': 8700, 'F': 1300, 'G': 1300,
                'H': 1300, 'I': 1300, 'J': 1700, 'L': 1700, 'N': 1900,
                'P': 1900, 'T': 1000, 'U': 1000, 'W': 1000, 'X': 1000,
                'Z': 1900, 'AC': 1700, 'AD': 1800, 'AE': 1800,
                'AX': 1900, 'AY': 1900
            },
            'freeze': (0, 3),
            'visible_cols': 'TTTFFTTTTTFTFTFTFFFTTFTTFFFFTFFFFFFFF',
            'range_widths': [
                (13, 1023, 1900),
                (19, 23, 1000)
            ],
            # 'hidden_ranges': [
            #     (51, 1023)
            # ]
        },
        'COMPUTO': {
            'widths': {
                'A': 600, 'B': 1500, 'C': 6300, 'F': 1500, 'G': 1300,
                'H': 1300, 'I': 1300, 'J': 1700, 'L': 1700, 'S': 1950,
                'AC': 1700, 'AD': 1800, 'AE': 1800
            },
            'freeze': (0, 3),
            'visible_cols': 'TTTFFTTTTTFTFFFFFFTFFFFFFFFFFFFFFFFFFFFFFFFFTT',
            'visible_ranges': [
                (5, 8)
            ]
        },
        'VARIANTE': {
            'widths': {
                'A': 600, 'B': 1500, 'C': 6300, 'F': 1500, 'G': 1300,
                'H': 1300, 'I': 1300, 'J': 1700, 'L': 1700, 'S': 1950,
                'AC': 1700, 'AD': 1800, 'AE': 1800
            },
            'freeze': (0, 3),
            'visible_cols': 'TTTFFTTTTTFTFFFFFFTFFFFFFFFFFFFFFFFFFFFFFFFFTT',
            'visible_ranges': [
                (5, 8)
            ]
        },
        'Elenco Prezzi': {
            'default': {
                'widths': { 'A': 1600, 'B': 9999, 'C': 1499, 'D': 1499,
                    'E': 1600, 'F': 1499, 'G': 1499, 'H': 1600, 'I': 1199,
                    'J': 1199, 'K': 101, 'L': 1600, 'M': 1600, 'N': 1600,
                    'O': 101, 'P': 1600, 'Q': 1600, 'R': 1600, 'S': 101,
                    'T': 2000, 'U': 2000, 'V': 2000, 'W': 101, 'X': 2000,
                    'Y': 2000, 'Z': 1500,
                },
                'hidden_ranges': [
                    (6, 9), (3, 3)
                # ],
                # 'visible_ranges': [
                #     (6, 9), (3, 3)
                ]
            },
            'COMPUTO_VARIANTE': {
                'widths': {
                    'A': 1600, 'B': 9999, 'C': 1499, 'D': 1499, 'E': 1600,
                    'F': 1499, 'G': 1499, 'H': 1600, 'I': 1199, 'J': 1199,
                    'K': 101, 'L': 1600, 'M': 1600, 'N': 1600, 'O': 101,
                    'P': 1600, 'Q': 1600, 'R': 1600, 'S': 101, 'T': 2000,
                    'U': 2000, 'V': 2000, 'W': 101, 'X': 2000, 'Y': 2000,
                    'Z': 1500
                },
                'hidden_ranges': [
                    (3, 3), (5, 9), (13, 13), (16, 17), (21, 21)
                ]
            },
            'COMPUTO_CONTABILITÀ': {
                'widths': {
                    'A': 1600, 'B': 9999, 'C': 1499, 'D': 1499, 'E': 1600,
                    'F': 1499, 'G': 1499, 'H': 1600, 'I': 1199, 'J': 1199,
                    'K': 101, 'L': 1600, 'M': 1600, 'N': 1600, 'O': 101,
                    'P': 1600, 'Q': 1600, 'R': 1600, 'S': 101, 'T': 2000,
                    'U': 2000, 'V': 2000, 'W': 101, 'X': 2000, 'Y': 2000,
                    'Z': 1500,
                },
                'hidden_ranges': [
                    (3, 3), (5, 9), (12, 12), (15, 15), (17, 17), (20, 20)
                ],
            },
            'VARIANTE_CONTABILITÀ': {
                'widths': {
                    'A': 1600, 'B': 9999, 'C': 1499, 'D': 1499, 'E': 1600,
                    'F': 1499, 'G': 1499, 'H': 1600, 'I': 1199, 'J': 1199,
                    'K': 101, 'L': 1600, 'M': 1600, 'N': 1600, 'O': 101,
                    'P': 1600, 'Q': 1600, 'R': 1600, 'S': 101, 'T': 2000,
                    'U': 2000, 'V': 2000, 'W': 101, 'X': 2000, 'Y': 2000,
                    'Z': 1500,
                },
                'hidden_ranges': [
                    (3, 3), (6, 9), (11, 11), (15, 16), (19, 19)
                ],
            },
        }
    }
    with LeenoUtils.DocumentRefreshContext(False):
        LeenoUtils.memorizza_posizione()

        # Gestione speciale per Elenco Prezzi
        if oSheet.Name == 'Elenco Prezzi':
            oSheet.clearOutline()
            x1_value = oSheet.getCellRangeByName("X1").String

            if str(x1_value).strip() == 'COMPUTO_VARIANTE':
                variant = 'COMPUTO_VARIANTE'

            elif str(x1_value).strip() == 'COMPUTO_CONTABILITÀ':
                variant = 'COMPUTO_CONTABILITÀ'

            elif str(x1_value).strip() == 'VARIANTE_CONTABILITÀ':
                variant = 'VARIANTE_CONTABILITÀ'

            else:
                variant = 'default'

            config = SHEET_CONFIGS['Elenco Prezzi'].get(variant)

        else:
            config = SHEET_CONFIGS.get(oSheet.Name)

        if not config:
            LeenoUtils.ripristina_posizione()
            return

        # Applicazione delle configurazioni
        # try:
            # Impostazione larghezze colonne
        for col, width in config.get('widths', {}).items():
            oSheet.Columns[col].Width = width

        # Gestione proprietà speciali
        for col in config.get('optimal_widths', []):
            oSheet.Columns[col].OptimalWidth = True

        for start, end, width in config.get('range_widths', []):
            oSheet.getCellRangeByPosition(start, 0, end, 0).Columns.Width = width

        # Gestione visibilità colonne
        iSheet = oSheet.RangeAddress.Sheet
        oCellRangeAddr = uno.createUnoStruct(
            'com.sun.star.table.CellRangeAddress')
        oCellRangeAddr.Sheet = iSheet
        for start, end in config.get('hidden_ranges', []):
            oCellRangeAddr.StartColumn = start
            oCellRangeAddr.EndColumn = end
            # oSheet.ungroup(oCellRangeAddr, 0)
            # PL.struttura_off()
            oSheet.group(oCellRangeAddr, 0)
            oSheet.getCellRangeByPosition(start, 0, end, 0).Columns.IsVisible = False

        for start, end in config.get('visible_ranges', []):
            oSheet.getCellRangeByPosition(start, 0, end, 0).Columns.IsVisible = True

        if 'visible_cols' in config and config['visible_cols']:
            setVisibilitaColonne(oSheet, config['visible_cols'])

        if oSheet.Name == 'CONTABILITA':
            raggruppa_colonne_contabilita(oSheet)

        if 'freeze' in config:
            SheetUtils.freezeRowCol(oSheet, *config['freeze'])

        if altezza_righe:
            adattaAltezzaRiga(oSheet)
        # finally:
        LeenoUtils.ripristina_posizione()
# ###############################################################
def rRow(oSheet):
    '''
    Restituisce la posizione della riga rossa
    '''
    nRow = SheetUtils.getLastUsedRow(oSheet) +10
    for n in reversed(range(0, nRow)):
        if oSheet.getCellByPosition(
                0,
                n).CellStyle == 'Riga_rossa_Chiudi':
            return n

def cercaUltimaVoce(oSheet):
    '''Trova l'indice di riga dell'ultima voce o livello presente nel foglio.'''
    # if oSheet.Name == 'Elenco Prezzi':
    #     nRow = SheetUtils.getLastUsedRow(oSheet)
    #     return nRow

    # DLG.chi(nRow)
    nRow = SheetUtils.getLastUsedRow(oSheet) +1
    if nRow == 0:
        return 0
    for n in reversed(range(0, nRow)):
        # if oSheet.getCellByPosition(0, n).CellStyle in('Comp TOTALI'):
        if oSheet.getCellByPosition(
                0,
                n).CellStyle in ('EP-a -Top', 'EP-aS', 'EP-Cs', 'An-sfondo-basso Att End',
                                 'Comp End Attributo', 'Comp End Attributo_R',
                                 'comp Int_colonna',
                                 'comp Int_colonna_R_prima',
                                 'Livello-0-scritta', 'Livello-1-scritta',
                                 'livello2 valuta',):
            break
    if n == 0:
        n = nRow
    return n


# ###############################################################


def cercaPartenza(oSheet, lrow):
    '''
    oSheet      foglio corrente
    lrow        riga corrente nel foglio
    Ritorna il nome del foglio [0] e l'id della riga di codice prezzo componente [1]
    il flag '#reg' solo per la contabilità.
    partenza = (nome_foglio, id_rcodice, flag_contabilità)
    '''
    stili_computo = LeenoGlobals.getGlobalVar('stili_computo')
    stili_contab = LeenoGlobals.getGlobalVar('stili_contab')

    # COMPUTO, VARIANTE
    if oSheet.getCellByPosition(0, lrow).CellStyle in stili_computo:
        sStRange = LeenoComputo.circoscriveVoceComputo(oSheet, lrow)
        partenza = (oSheet.Name, sStRange.RangeAddress.StartRow + 1)

    # CONTABILITA
    elif oSheet.getCellByPosition(0, lrow).CellStyle in stili_contab:
        sStRange = LeenoComputo.circoscriveVoceComputo(oSheet, lrow)

        try:
            partenza = (oSheet.Name, sStRange.RangeAddress.StartRow + 1,
                        oSheet.getCellByPosition(22,
                        sStRange.RangeAddress.StartRow + 1).String)
        except:
            lrow = 3
            partenza = (oSheet.Name, lrow, '')

    # ANALISI o riga totale
    elif oSheet.getCellByPosition(0, lrow).CellStyle in ('An-lavoraz-Cod-sx', 'Comp TOTALI'):
        partenza = (oSheet.Name, lrow)

    # nulla di quanto sopra
    else:
        partenza = (oSheet.Name, lrow, '')

    return partenza


# ###############################################################


def prossimaVoce(oSheet, lrow, n=1, saltaCat=True):
    """
    Sposta il cursore prima o dopo la voce corrente restituendo l'ID riga.

    Args:
        oSheet (object): Foglio di lavoro
        lrow (int): Riga di riferimento
        n (int, optional):
            0 = sposta prima della voce corrente
            1 = sposta dopo della voce corrente (default)
        saltaCat (bool, optional): Se True salta le categorie

    Returns:
        int: Nuova posizione di riga
    """
    STILI_CAT = set(LeenoGlobals.getGlobalVar('stili_cat'))
    STILI_COMPUTO = set(LeenoGlobals.getGlobalVar('stili_computo'))
    STILI_CONTAB = set(LeenoGlobals.getGlobalVar('stili_contab'))
    STILI_VALIDI = STILI_COMPUTO | STILI_CONTAB

    # Stili da saltare (insieme per ricerca veloce)
    STILI_DA_SALTARE = {
        'uuuuu', 'Ultimus_centro_bordi_lati',
        'comp Int_colonna', 'ULTIMUS',
        'ULTIMUS_1', 'ULTIMUS_2', 'ULTIMUS_3'
    }

    # Ottieni stile corrente (una sola chiamata)
    stile_corrente = oSheet.getCellByPosition(0, lrow).CellStyle

    # Se siamo su una categoria, vogliamo sempre inserire/spostarci 
    # al rigo immediatamente successivo
    if stile_corrente in STILI_CAT:
        return lrow + 1

    # Caso riga iniziale
    if lrow == 0:
        while stile_corrente not in STILI_VALIDI:
            lrow += 1
            stile_corrente = oSheet.getCellByPosition(0, lrow).CellStyle
        return lrow

    # Trova fine documento
    fine_doc = cercaUltimaVoce(oSheet) + 1
    if lrow >= fine_doc:
        return lrow

    # Logica principale di spostamento
    if saltaCat and stile_corrente in STILI_CAT:
        # Già gestito sopra, ma lo manteniamo per sicurezza
        return lrow + 1

    if stile_corrente in STILI_VALIDI:
        voce_range = LeenoComputo.circoscriveVoceComputo(oSheet, lrow)
        if voce_range is not None:
            if n == 0:
                lrow = voce_range.RangeAddress.StartRow
            elif n == 1:
                lrow = voce_range.RangeAddress.EndRow + 1
        else:
            lrow += 1

    # Salta righe con stili particolari
    while stile_corrente in STILI_DA_SALTARE:
        lrow += 1
        stile_corrente = oSheet.getCellByPosition(0, lrow).CellStyle

    return lrow
# ###############################################################

def eliminaVoce(oSheet, lrow):
    '''
    usata in PL.MENU_elimina_voci_azzerate()

    Elimina una voce in COMPUTO, VARIANTE, CONTABILITA o Analisi di Prezzo
    lrow { long }  : numero riga
    '''
    SR, ER = PL.seleziona_voce(row=lrow)
    oSheet.getRows().removeByIndex(SR, ER - SR + 1)

# ###############################################################

def inserisciRigaRossa(oSheet):
    '''
    Inserisce la riga rossa di chiusura degli elaborati nel foglio specificato
    Questa riga è un riferimento per varie operazioni
    Errore se il foglio non è un foglio di LeenO
    '''
    lrow = 0
    oDoc = LeenoUtils.getDocument()
    nome = oSheet.Name
    if nome in ('COMPUTO', 'VARIANTE', 'CONTABILITA'):
        # Controllo preventivo veloce: se la riga rossa c'è già, esce subito
        if SheetUtils.uFindStringCol('Fine Computo', 0, oSheet, start=2, equal=1) is not None:
            return

        lrow = cercaUltimaVoce(oSheet) + 2
        last_used = SheetUtils.getLastUsedRow(oSheet)
        for n in range(lrow, last_used + 2):
            if oSheet.getCellByPosition(0, n).CellStyle == 'Riga_rossa_Chiudi':
                return
        oSheet.getRows().insertByIndex(lrow, 1)
        oSheet.getCellByPosition(0, lrow).String = 'Fine Computo'
        oSheet.getCellRangeByPosition(0, lrow, 34, lrow).CellStyle = 'Riga_rossa_Chiudi'
        oSheet.getCellByPosition(2, lrow).String = 'Questa riga NON deve essere cancellata, MAI!!!(ma può rimanere tranquillamente NASCOSTA!)'
    elif nome == 'Analisi di Prezzo':
        # Controllo preventivo veloce: se la riga rossa c'è già, esce subito
        if SheetUtils.uFindStringCol('Fine ANALISI', 0, oSheet, start=2, equal=1) is not None:
            return

        lrow = cercaUltimaVoce(oSheet) + 2
        oSheet.getCellByPosition(0, lrow).String = 'Fine ANALISI'
        oSheet.getCellRangeByPosition(0, lrow, 10, lrow).CellStyle = 'Riga_rossa_Chiudi'
        oSheet.getCellByPosition(1, lrow).String = 'Questa riga NON deve essere cancellata, MAI!!!(ma può rimanere tranquillamente NASCOSTA!)'
        # ~oSheet = oDoc.getSheets().getByName('Analisi di prezzo')
        SheetUtils.NominaArea(oDoc, 'Analisi di Prezzo',
                      '$A$3:$K$' + str(SheetUtils.getUsedArea(oSheet).EndRow), 'analisi')
    elif nome == 'Elenco Prezzi':
        # Controllo preventivo veloce: se la riga rossa c'è già, esce subito
        if SheetUtils.uFindStringCol('Fine elenco', 0, oSheet, start=2, equal=1) is not None:
            return

        lrow = cercaUltimaVoce(oSheet)
        if oSheet.getCellByPosition(0, lrow).CellStyle != 'Riga_rossa_Chiudi':
            lrow += 1

        oSheet.getCellByPosition(0, lrow).String = 'Fine elenco'
        oSheet.getCellByPosition(1, lrow).String = 'Questa riga NON deve essere cancellata, MAI!!!(ma può rimanere tranquillamente NASCOSTA!)'

        oSheet.getCellRangeByPosition(0, lrow, 9, lrow).CellStyle = 'Riga_rossa_Chiudi'
        # oSheet.getCellRangeByPosition(11, lrow, 25, lrow).CellStyle = 'EP statistiche_q'
        # oSheet.getCellRangeByPosition(25, lrow, 25, lrow).CellStyle = 'EP-mezzo %'

        # oSheet.getCellByPosition(19, lrow).Formula = '=SUBTOTAL(9;T:T)'
        # oSheet.getCellByPosition(21, lrow).Formula = '=SUBTOTAL(9;U:U)'
        # oSheet.getCellByPosition(21, lrow).Formula = '=SUBTOTAL(9;V:V)'
        # oSheet.getCellByPosition(23, lrow).Formula = '=SUBTOTAL(9;X:X)'
        # oSheet.getCellByPosition(24, lrow).Formula = '=SUBTOTAL(9;Y:Y)'
        # oSheet.getCellByPosition(25, lrow).Formula = '=Z2'


# ###############################################################
# pyrefly: ignore [missing-import]

def setAdatta():
    # ~da sistemare
    '''
    altezza   { integer } : altezza
    fissa il valore dell'altezza ottimale
    '''
    # oDoc = LeenoUtils.getDocument()
    # oSheet = oDoc.CurrentController.ActiveSheet
    ctx = LeenoUtils.getComponentContext()
    desktop = LeenoUtils.getDesktop()
    oFrame = desktop.getCurrentFrame()
    dispatchHelper = ctx.ServiceManager.createInstanceWithContext(
        'com.sun.star.frame.DispatchHelper', ctx)
    oProp = PropertyValue()
    oProp.Name = 'aExtraHeight'
    oProp.Value = 10
    properties = (oProp, )
    dispatchHelper.executeDispatch(oFrame, '.uno:SetOptimalRowHeight', '', 0,
                                   properties)


@LeenoUtils.preserva_posizione(step=0)
def adattaAltezzaRiga(oSheet=False, all=True, lrow=None):
    """
    Adatta l'altezza delle righe al contenuto delle celle in modo ottimizzato.
    Versione bilanciata tra velocità e manutenibilità.
    """
    # Configurazioni (modificabili)
    import pyleeno as PL

    STILI_CELLA = {
        'comp 1-a',
        'Comp-Bianche in mezzo Descr_R',
        'Comp-Bianche in mezzo Descr',
        'EP-a',
        'Ultimus_centro_bordi_lati'
    }
    FOGLI_SPECIALI = {'Elenco Prezzi', 'VARIANTE', 'COMPUTO', 'CONTABILITA'}
    RIGA_SPECIALE = 2
    ALTEZZA_SPECIALE = 1050

    try:
        # --- INIZIALIZZAZIONE VELOCE ---
        oDoc = LeenoUtils.getDocument()
        oSheet = oSheet or oDoc.CurrentController.ActiveSheet
        usedArea = SheetUtils.getUsedArea(oSheet)
        versione_lo = float(PL.loVersion()[:5].replace('.', ''))

        # --- GESTIONE PROTEZIONE ---
        # Essenziale per fogli di contabilità che sono protetti di default
        is_protected = oSheet.isProtected()
        if is_protected:
            oSheet.unprotect("") # Password standard LeenO (vuota)

        # --- OPERAZIONE PRINCIPALE ---
        # Applica a tutto il foglio solo se richiesto (all=True)
        # altrimenti causa freeze su fogli enormi come Elenco Prezzi
        if all:
            last_row = getLastUsedRow(oSheet)
            if last_row >= 0:
                try:
                    oSheet.getCellRangeByPosition(0, 0, 0, last_row).Rows.OptimalHeight = True
                except Exception:
                    for r in range(0, last_row + 1):
                        try:
                            oSheet.getRows().getByIndex(r).OptimalHeight = True
                        except Exception:
                            pass

        # --- CASI SPECIALI ---
        if oSheet.Name in FOGLI_SPECIALI:
            oSheet.getCellByPosition(0, RIGA_SPECIALE).Rows.Height = ALTEZZA_SPECIALE

        # --- GESTIONE VERSIONI LO (Workaround per bug storici) ---
        if 520 < versione_lo < 642:
            cell_styles = oDoc.StyleFamilies.getByName("CellStyles")
            for stile in STILI_CELLA:
                try:
                    cell_styles.getByName(stile).IsTextWrapped = True
                except Exception:
                    continue

        # --- LOGICA DI ADATTAMENTO SPECIFICO ---
        if all:
            # Se versioni vecchie, serve forzare riga per riga per gli stili wrap
            if 520 < versione_lo < 642:
                for y in range(0, usedArea.EndRow + 1):
                    if oSheet.getCellByPosition(2, y).CellStyle in STILI_CELLA:
                        oSheet.getRows().getByIndex(y).OptimalHeight = True
        else:
            # Se all=False, ci limitiamo alla riga corrente e adiacenti o all'intera voce se siamo in fogli speciali
            if lrow is None:
                try:
                    doc = SheetUtils.getDocumentFromSheet(oSheet)
                    active_sheet = doc.CurrentController.ActiveSheet
                    if active_sheet.Name == oSheet.Name:
                        pos = LeenoUtils.getCursorPosition(doc)
                        if pos is not None:
                            lrow = pos[0]
                except Exception:
                    pass
            if lrow is None:
                try:
                    lrow = PL.LeggiPosizioneCorrente()[1]
                except Exception:
                    lrow = 0

            if oSheet.Name in ('COMPUTO', 'VARIANTE', 'CONTABILITA'):
                import LeenoComputo
                try:
                    sStRange = LeenoComputo.circoscriveVoceComputo(oSheet, lrow)
                    if sStRange is not None:
                        start_row = sStRange.RangeAddress.StartRow
                        end_row = sStRange.RangeAddress.EndRow
                    else:
                        start_row = max(0, lrow - 15)
                        end_row = min(usedArea.EndRow, lrow + 15)
                except Exception:
                    start_row = max(0, lrow - 15)
                    end_row = min(usedArea.EndRow, lrow + 15)
            else:
                start_row = max(0, lrow - 1)
                end_row = min(usedArea.EndRow, lrow + 1)
            # Adatta l'altezza ottimale solo per il piccolo range o l'intera voce
            for r in range(start_row, end_row + 1):
                try:
                    oSheet.getRows().getByIndex(r).OptimalHeight = True
                except Exception:
                    pass

        # --- RIPRISTINO PROTEZIONE ---
        if is_protected:
            oSheet.protect("")

    except Exception as e:
        # Tenta di ripristinare la protezione anche in caso di errore
        try:
            if is_protected and not oSheet.isProtected():
                oSheet.protect("")
        except:
            pass
        DLG.chi(f"Errore in adattaAltezzaRiga: {str(e)}")
        raise
# ###############################################################


def _inserisciCapitolo(oSheet, lrow, sTesto, livello):
    '''
    Inserisce una riga di categoria in COMPUTO, VARIANTE o CONTABILITA.
    livello { int } : 0 per la super categoria, 1 per la categoria
                      (stili 'Livello-0-scritta...' o 'Livello-1-scritta...')
    '''
    if oSheet.Name not in ('COMPUTO', 'VARIANTE', 'CONTABILITA'):
        return
    if not sTesto:
        sTesto = 'senza_titolo'
    stile = f'Livello-{livello}-scritta'
    if oSheet.getCellByPosition(1, lrow).CellStyle == 'Default':
        # se oltre la riga rossa
        lrow -= 2
    if oSheet.getCellByPosition(1, lrow).CellStyle == 'Riga_rossa_Chiudi':
        # se riga rossa
        lrow -= 1

    oSheet.getRows().insertByIndex(lrow, 1)
    oSheet.getCellByPosition(2, lrow).String = sTesto

    # inserisco i valori e le formule
    oSheet.getCellRangeByPosition(0, lrow, 36, lrow).CellStyle = stile
    oSheet.getCellRangeByPosition(2, lrow, 17, lrow).CellStyle = stile + ' mini'
    oSheet.getCellRangeByPosition(18, lrow, 18, lrow).CellStyle = stile + ' mini val'
    oSheet.getCellRangeByPosition(24, lrow, 24, lrow).CellStyle = stile + ' mini %'
    oSheet.getCellRangeByPosition(29, lrow, 29, lrow).CellStyle = stile + ' mini %'
    oSheet.getCellRangeByPosition(30, lrow, 30, lrow).CellStyle = stile + ' mini val'
    oSheet.getCellRangeByPosition(2, lrow, 11, lrow).merge(True)

    # rinumero e ricalcolo
    lrowProvv = lrow - 1
    while oSheet.getCellByPosition(31, lrowProvv).CellStyle != stile:
        if lrowProvv > 4:
            lrowProvv -= 1
        else:
            break
    oSheet.getCellByPosition(31, lrow).Value = oSheet.getCellByPosition(1, lrowProvv).Value + 1


def inserSuperCapitolo(oSheet, lrow, sTesto='Super Categoria'):
    '''
    lrow    { double } : id della riga di inserimento
    sTesto  { string } : titolo della super categoria
    '''
    _inserisciCapitolo(oSheet, lrow, sTesto, 0)


# ###############################################################


def inserCapitolo(oSheet, lrow, sTesto='Categoria'):
    '''
    lrow    { double } : id della riga di inserimento
    sTesto  { string } : titolo della categoria
    '''
    _inserisciCapitolo(oSheet, lrow, sTesto, 1)


# ###############################################################


def inserSottoCapitolo(oSheet, lrow, sTesto):
    '''
    lrow    { double } : id della riga di inserimento
    sTesto  { string } : titolo della sottocategoria
    '''
    if oSheet.Name not in ('COMPUTO', 'VARIANTE', 'CONTABILITA'):
        return
    if not sTesto:
        sTesto ='senza_titolo'

    if oSheet.getCellByPosition(1, lrow).CellStyle == 'Default':
        # se oltre la riga rossa
        lrow -= 2
    if oSheet.getCellByPosition(1, lrow).CellStyle == 'Riga_rossa_Chiudi':
        # se riga rossa
        lrow -= 1

    oSheet.getRows().insertByIndex(lrow, 1)
    oSheet.getCellByPosition(2, lrow).String = sTesto

    # inserisco i valori e le formule
    oSheet.getCellRangeByPosition(0, lrow, 36,lrow).CellStyle = 'livello2 valuta'
    oSheet.getCellRangeByPosition(2, lrow, 17, lrow).CellStyle = 'livello2_'
    oSheet.getCellRangeByPosition(18, lrow, 18, lrow).CellStyle = 'livello2 scritta mini'
    oSheet.getCellRangeByPosition(24, lrow, 24, lrow).CellStyle = 'livello2 valuta mini %'
    oSheet.getCellRangeByPosition(29, lrow, 29, lrow).CellStyle = 'livello2 valuta mini %'
    oSheet.getCellRangeByPosition(30, lrow, 30, lrow).CellStyle = 'livello2 valuta mini'
    oSheet.getCellRangeByPosition(31, lrow, 33, lrow).CellStyle = 'livello2_'
    oSheet.getCellRangeByPosition(2, lrow, 11, lrow).merge(True)

    # oSheet.getCellByPosition(1, lrow).Formula = '=AF' + str(lrow+1) + '''&"."&''' + 'AG' + str(lrow+1)
    # rinumero e ricalcolo
    # ocellBaseA = oSheet.getCellByPosition(1, lrow)
    # ocellBaseR = oSheet.getCellByPosition(31, lrow)

    lrowProvv = lrow - 1
    while oSheet.getCellByPosition(32, lrowProvv).CellStyle != 'livello2 valuta':
        if lrowProvv > 4:
            lrowProvv -= 1
        else:
            break
    oSheet.getCellByPosition(
        32, lrow).Value = oSheet.getCellByPosition(1, lrowProvv).Value + 1
    lrowProvv = lrow - 1
    while oSheet.getCellByPosition(31, lrowProvv).CellStyle != 'Livello-1-scritta':
        if lrowProvv > 4:
            lrowProvv -= 1
        else:
            break
    oSheet.getCellByPosition(31, lrow).Value = oSheet.getCellByPosition(1, lrowProvv).Value
    # SubSum_Cap(lrow)


# ###############################################################


def invertiUnSegno(oSheet, lrow):
    '''
    Inverte il segno delle formule di quantità nel rigo di misurazione lrow.
    lrow    { int }  : riga di riferimento
    Implementazione unica condivisa sia dall'import XPWE (LeenoImport_XPWE.py)
    sia dal comando interattivo "Inverti segno" (pyleeno.inverti_segno(), che
    fa da wrapper per selezione multipla/undo e delega a questa funzione).
    '''
    if oSheet.Name in ('COMPUTO', 'VARIANTE'):
        if 'comp 1-a' in oSheet.getCellByPosition(2, lrow).CellStyle:
            if 'ROSSO' in oSheet.getCellByPosition(2, lrow).CellStyle:
                oSheet.getCellByPosition(
                    9, lrow
                ).Formula = '=IF(PRODUCT(E' + str(lrow + 1) + ':I' + str(
                    lrow + 1) + ')=0;"";PRODUCT(E' + str(
                        lrow + 1) + ':I' + str(lrow + 1) + '))'
                          # se VediVoce
                for x in range(2, 10):
                    oSheet.getCellByPosition(
                        x, lrow).CellStyle = oSheet.getCellByPosition(
                            x, lrow).CellStyle.split(' ROSSO')[0]
            else:
                oSheet.getCellByPosition(
                    9, lrow
                ).Formula = '=IF(PRODUCT(E' + str(lrow + 1) + ':I' + str(
                    lrow + 1) + ')=0;"";-PRODUCT(E' + str(
                        lrow + 1) + ':I' + str(lrow + 1) + '))'  # se VediVoce

                for x in range(2, 10):
                    oSheet.getCellByPosition(
                        x, lrow).CellStyle = oSheet.getCellByPosition(
                            x, lrow).CellStyle + ' ROSSO'
    if oSheet.Name in ('CONTABILITA'):
        formula1 = oSheet.getCellByPosition(9, lrow).Formula
        formula2 = oSheet.getCellByPosition(11, lrow).Formula
        oSheet.getCellByPosition(11, lrow).Formula = formula1
        oSheet.getCellByPosition(9, lrow).Formula = formula2

        # Gestione stili: il refresh esplicito è necessario per evitare di
        # leggere il valore della cella prima che Calc abbia ricalcolato la
        # formula appena scritta sopra.
        with LeenoUtils.DocumentRefreshContext(True):
            is_negative = oSheet.getCellByPosition(11, lrow).String != ''
            for x in range(2, 12):
                cell = oSheet.getCellByPosition(x, lrow)
                curr_style = cell.CellStyle
                if is_negative:
                    if ' ROSSO' not in curr_style:
                        cell.CellStyle = curr_style + ' ROSSO'
                else:
                    if ' ROSSO' in curr_style:
                        cell.CellStyle = curr_style.replace(' ROSSO', '')


# ###############################################################

def numeraVoci(oSheet, lrow, tutte):
    '''
    tutte { boolean }  : True  rinumera tutto
                       False rinumera dalla voce corrente in giù
    '''
    #qui il refresh è inutile
    lastRow = SheetUtils.getUsedArea(oSheet).EndRow + 1
    n = 1

    if not tutte:
        for x in reversed(range(0, lrow)):
            if(
               oSheet.getCellByPosition(1, x).CellStyle in ('comp Art-EP', 'comp Art-EP_R') and
               oSheet.getCellByPosition(1, x).CellBackColor != COLORE_GRIGIO_INATTIVA):
                n = oSheet.getCellByPosition(0, x).Value + 1
                break
        for row in range(lrow, lastRow):
            if oSheet.getCellByPosition(1, row).CellBackColor == COLORE_GRIGIO_INATTIVA:
                oSheet.getCellByPosition(0, row).String = ''
            elif oSheet.getCellByPosition(1,row).CellStyle in ('comp Art-EP', 'comp Art-EP_R'):
                oSheet.getCellByPosition(0, row).Value = n
                n += 1
    else:
        for row in range(0, lastRow):
            if oSheet.getCellByPosition(1, row).CellStyle in ('comp Art-EP','comp Art-EP_R'):
                oSheet.getCellByPosition(0, row).Value = n
                n += 1


# ###############################################################
import LeenoUtils
from undo_utils import with_undo
@with_undo # abilita il supporto undo
@LeenoUtils.no_refresh # evita il refresh del documento durante l'esecuzione
def MENU_elimina_righe_vuote():
    '''Elimina le righe vuote negli elaborati di COMPUTO, VARIANTE o CONTABILITA'''
    # with LeenoUtils.DocumentRefreshContext(False):
    LeenoUtils.memorizza_posizione()
    oDoc = LeenoUtils.getDocument()
    oSheet = oDoc.CurrentController.ActiveSheet
    valid_sheets = ('COMPUTO', 'VARIANTE', 'CONTABILITA')

    if oSheet.Name not in valid_sheets:
        Dialogs.Exclamation(Title='Avviso!', Text=f'Puoi usare questo comando solo nelle tabelle {", ".join(valid_sheets)}.')
        return

    confirmation_text = f'Stai per eliminare tutte le righe\ndi misura vuote nell\'elaborato {oSheet.Name}.\n\nVuoi procedere?'
    if Dialogs.DLG_ask(IconType="question", Title='ATTENZIONE!', Text=confirmation_text) == 0:
        return

    # lrow_c = PL.LeggiPosizioneCorrente()[1]
    sString = 'T O T A L E' if oSheet.Name == 'CONTABILITA' else 'TOTALI COMPUTO'
    lrow = SheetUtils.uFindStringCol(sString, 2, oSheet, start=2, equal=1, up=True) or SheetUtils.getLastUsedRow(oSheet)

    indicator = oDoc.getCurrentController().getStatusIndicator()
    indicator.start("", lrow)  # 100 = max progresso
    indicator.Text = 'Eliminazione delle righe vuote in corso...'

    for y in reversed(range(0, lrow)):
        indicator.Value = y

        if oSheet.getCellByPosition(0, y).CellStyle not in ('Comp Start Attributo', 'Comp Start Attributo_R'):
            row_has_data = any(oSheet.getCellByPosition(x, y).Type.value != 'EMPTY' for x in range(0, 8 + 1))

        if not row_has_data:
            oSheet.getRows().removeByIndex(y, 1)

    indicator.end()

    # PL._gotoCella(1, 4)
    # Dialogs.Info(Title='Ricerca conclusa', Text=f'Eliminate {lrow - lrow_} righe vuote.')
    LeenoUtils.ripristina_posizione()
def cerca_errori():
    """
    Cerca celle contenenti errori (#N/D, #DIV/0!, ecc.) in Calc
    partendo dalla selezione corrente fino alla fine del foglio.
    """
    # pyrefly: ignore [missing-import]
    import uno
    # Utilizzo uno.Enum per evitare problemi di importazione diretta di com.sun.star.table
    ENUM_FORMULA = uno.Enum("com.sun.star.table.CellContentType", "FORMULA")

    oDoc = LeenoUtils.getDocument()
    oController = oDoc.getCurrentController()
    oSheet = oController.getActiveSheet()
    oSelezione = oController.getSelection()

    # Identificazione cella di partenza (gestione singola cella o range)
    if oSelezione.supportsService("com.sun.star.sheet.SheetCell"):
        start_row = oSelezione.getCellAddress().Row + 1
        # start_col = oSelezione.getCellAddress().Column + 1
    elif oSelezione.supportsService("com.sun.star.sheet.SheetCellRange"):
        start_row = oSelezione.getRangeAddress().StartRow + 1
        # start_col = oSelezione.getRangeAddress().StartColumn + 1
    else:
        DLG.errore("Selezionare una cella o un range valido.")
        return
    start_col = 0
    # Ottieni i limiti del foglio per l'iterazione
    oCursor = oSheet.createCursor()
    oCursor.gotoEndOfUsedArea(False)
    last_row = oCursor.getRangeAddress().EndRow
    last_col = oCursor.getRangeAddress().EndColumn
    # Iterazione efficiente
    for row in range(start_row, last_row + 1):
        # Salta righe nascoste
        if not oSheet.getRows().getByIndex(row).IsVisible:
            continue

        for col in range(start_col, last_col + 1):
            # Salta colonne nascoste
            if not oSheet.getColumns().getByIndex(col).IsVisible:
                continue

            cell = oSheet.getCellByPosition(col, row)

            # Controlla se il contenuto è un errore (Formula che restituisce errore)
            if cell.getType() == ENUM_FORMULA:
                if cell.Error != 0:
                    oController.select(cell)
                    # Estrazione indirizzo leggibile (es. A1 invece di $Foglio1.$A$1)
                    # Dialogs.Info(Title="Errore trovato", Text=f"Errore trovato alla cella {address}")
                    trovato_errore = True
                    return # Si ferma al primo errore trovato per permettere all'utente di correggere

    try:
        if trovato_errore:
            # Dialogs.Info(Title="Errore trovato", Text=f"Errore trovato alla cella {address}")
            pass
    except:
        Dialogs.Info(Title="Ricerca completata", Text="Nessun errore trovato.")


########################################################################
@LeenoUtils.release_ram
@LeenoUtils.no_refresh
@with_undo
def riepilogo_quantita():
    """Inserisce colonne di riepilogo per Computo,
    Variante e Contabilità su ogni voce del foglio attivo."""
    
    is_ctrl, is_shift = PL.GetModifiers()
    if is_ctrl:
        cancella_riepilogo_quantita()
        return
    
    oDoc = LeenoUtils.getDocument()
    oSheet = oDoc.CurrentController.ActiveSheet

    is_contab = (oSheet.Name == 'CONTABILITA')
    if is_contab:
        col_start, col_end = 38, 40
        s_string = 'T O T A L E'
        header_cells = ("AM3", "AN3", "AO3", "AM3:AO3")
        QUANTITA_COL = {
            'COMPUTO': (38, '=LET(_s; SUMIF(AA; B{n}; BB); IF(_s; _s; "--"))'),
            'VARIANTE': (39, '=LET(_s; SUMIF(varAA; B{n}; varBB);IFERROR(IF(_s; _s; "--"); "--"))'),
            'CONTABILITA': (40, '=LET(_s; SUMIF(GG; B{n}; G1G1);IFERROR(IF(_s; _s; "--"); "--"))')
        }
    else:
        col_start, col_end = 44, 46
        s_string = 'TOTALI COMPUTO'
        header_cells = ("AS3", "AT3", "AU3", "AS3:AU3")
        QUANTITA_COL = {
            'COMPUTO': (44, '=LET(_s; SUMIF(AA; B{n}; BB); IF(_s; _s; "--"))'),
            'VARIANTE': (45, '=LET(_s; SUMIF(varAA; B{n}; varBB);IFERROR(IF(_s; _s; "--"); "--"))'),
            'CONTABILITA': (46, '=LET(_s; SUMIF(GG; B{n}; G1G1);IFERROR(IF(_s; _s; "--"); "--"))')
        }

    # Determinazione riga del totale
    riga_totale = SheetUtils.uFindStringCol(s_string, 2, oSheet, start=2, equal=1, up=True)
    if riga_totale is None:
        riga_totale = cercaUltimaVoce(oSheet) + 1

    # Verifica se l'area interessata contiene già dei dati
    if not _riepilogo_quantita_attivo(oSheet):
        start_check_row = 2
        area_range = oSheet.getCellRangeByPosition(col_start, start_check_row, col_end, riga_totale)
        contiene_dati = False
        try:
            flags = VALUE | DATETIME | STRING | FORMULA
            content_cells = area_range.queryContentCells(flags)
            contiene_dati = content_cells.getCount() > 0
        except Exception:
            data = area_range.getDataArray()
            contiene_dati = any(
                val not in ("", 0, 0.0, None)
                for row_data in data
                for val in row_data
            )

        if contiene_dati:
            try:
                addr = uno.createUnoStruct('com.sun.star.table.CellRangeAddress')
                addr.Sheet = oSheet.RangeAddress.Sheet
                addr.StartColumn = col_start
                addr.EndColumn = col_end
                addr.StartRow = start_check_row
                addr.EndRow = riga_totale
                # Sposta verso destra inserendo nuove celle
                insert_mode = uno.Enum("com.sun.star.sheet.CellInsertMode", "RIGHT") if hasattr(uno, 'Enum') else 2
                oSheet.insertCells(addr, insert_mode)
            except Exception as _exc:
                LeenoUtils.log_errore('riepilogo_quantita: shift celle verso destra', _exc)

    oSheet.getCellRangeByName(header_cells[0]).String = "Quantità\nComputo"
    oSheet.getCellRangeByName(header_cells[1]).String = "Quantità\nVariante"
    oSheet.getCellRangeByName(header_cells[2]).String = "Quantità\nContabilità"
    oSheet.getCellRangeByName(header_cells[3]).CellStyle = "comp Int_colonna"

    row = prossimaVoce(oSheet, 0, 1, True)
    last = cercaUltimaVoce(oSheet) 
    while row < last:
        voce_range = PL.seleziona_voce(row)
        if voce_range is None:
            # Fallback sicuro per evitare errori se la riga non è una voce valida
            next_row = prossimaVoce(oSheet, row, 1, True)
            row = next_row if next_row > row else row + 1
            continue
            
        SR, ER = voce_range
        # righe di firma e simili non sono voci: niente riepilogo
        if 'Comp End Attributo' not in oSheet.getCellByPosition(0, ER).CellStyle:
            next_row = prossimaVoce(oSheet, row, 1, True)
            row = next_row if next_row > row else row + 1
            continue
        n = SR + 2
        for sheetName, (col, formula) in QUANTITA_COL.items():
            s = oSheet.getCellByPosition(col, ER)
            s.Formula = formula.format(n=n)
            s.CellStyle = 'Comp-Variante num sotto'
            
        next_row = prossimaVoce(oSheet, row, 1, True)
        row = next_row if next_row > row else row + 1

    return

def _riepilogo_quantita_config(oSheet):
    """Restituisce (col_start, QUANTITA_COL) per il foglio dato,
    oppure (None, None) se il foglio non è supportato."""
    if oSheet.Name == 'CONTABILITA':
        col_start = 38
        QUANTITA_COL = {
            'COMPUTO':      (38, '=LET(_s; SUMIF(AA; B{n}; BB); IF(_s; _s; "--"))'),
            'VARIANTE':     (39, '=LET(_s; SUMIF(varAA; B{n}; varBB);IFERROR(IF(_s; _s; "--"); "--"))'),
            'CONTABILITA':  (40, '=LET(_s; SUMIF(GG; B{n}; G1G1);IFERROR(IF(_s; _s; "--"); "--"))'),
        }
    elif oSheet.Name in ('COMPUTO', 'VARIANTE'):
        col_start = 44
        QUANTITA_COL = {
            'COMPUTO':      (44, '=LET(_s; SUMIF(AA; B{n}; BB); IF(_s; _s; "--"))'),
            'VARIANTE':     (45, '=LET(_s; SUMIF(varAA; B{n}; varBB);IFERROR(IF(_s; _s; "--"); "--"))'),
            'CONTABILITA':  (46, '=LET(_s; SUMIF(GG; B{n}; G1G1);IFERROR(IF(_s; _s; "--"); "--"))'),
        }
    else:
        return None, None
    return col_start, QUANTITA_COL


def _riepilogo_quantita_attivo(oSheet):
    """Restituisce True se il riepilogo quantità è attivo sul foglio,
    rilevando la presenza della stringa 'Quantità' nella cella di intestazione
    (AS3 per COMPUTO/VARIANTE, AM3 per CONTABILITA)."""
    if oSheet.Name == 'CONTABILITA':
        header_cell = 'AM3'
    elif oSheet.Name in ('COMPUTO', 'VARIANTE'):
        header_cell = 'AS3'
    else:
        return False
    return 'Quantità' in oSheet.getCellRangeByName(header_cell).getString()


def aggiorna_riepilogo_quantita_voce(oSheet, SR, ER):
    """Inserisce le formule di riepilogo quantità nella voce (SR, ER) del foglio,
    ma solo se il riepilogo è già attivo (non lo attiva da zero).
    Da chiamare dopo ogni insertVoce* se si vuole mantenere il riepilogo aggiornato."""
    if not _riepilogo_quantita_attivo(oSheet):
        return
    _, QUANTITA_COL = _riepilogo_quantita_config(oSheet)
    if QUANTITA_COL is None:
        return
    if 'Comp End Attributo' not in oSheet.getCellByPosition(0, ER).CellStyle:
        return
    n = SR + 2          # numero di riga formula (1-based, come in riepilogo_quantita)
    for _sheetName, (col, formula) in QUANTITA_COL.items():
        s = oSheet.getCellByPosition(col, ER)
        s.Formula = formula.format(n=n)
        s.CellStyle = 'Comp-Variante num sotto'


def cancella_riepilogo_quantita():

    """Cancella le colonne di riepilogo per Computo,
    Variante e Contabilità su ogni voce del foglio attivo."""
    oDoc = LeenoUtils.getDocument()
    for el in ('COMPUTO', 'VARIANTE', 'CONTABILITA'):
        try:
            oSheet = oDoc.Sheets.getByName(el)
            last = cercaUltimaVoce(oSheet)
        except:
            continue
        if oSheet.Name == 'CONTABILITA':
            oSheet.getCellRangeByPosition(38, 2, 40, last).clearContents(HARDATTR+FORMATTED+EDITATTR+VALUE+DATETIME+STRING+ANNOTATION+FORMULA+OBJECTS)
            oSheet.getCellRangeByPosition(38, 2, 40, last).CellStyle = "Predefinito" 
        else:
            oSheet.getCellRangeByPosition(44, 2, 46, last).clearContents(HARDATTR+FORMATTED+EDITATTR+VALUE+DATETIME+STRING+ANNOTATION+FORMULA+OBJECTS)
            oSheet.getCellRangeByPosition(44, 2, 46, last).CellStyle = "Predefinito" 
    return
