########################################################################
# LeenO - Computo Metrico
# Copyright (C) Giuseppe Vizziello - supporto@leeno.org
# Licenza LGPL http://www.gnu.org/licenses/lgpl.html
########################################################################

"""
    LeenO - modulo di gestione eventi del documento e dei fogli
"""
import uno
import sys
from com.sun.star.beans import PropertyValue
import LeenoUtils
import LeenoBasicBridge
import LeenoDialogs as DLG


def avvisoPassword(oDoc=None):
    '''
    Mostra un avviso se il documento è protetto da password.
    '''
    if oDoc is None:
        oDoc = LeenoUtils.getDocument()
    if LeenoUtils.isPasswordProtected(oDoc):
        DLG.MsgBox("ATTENZIONE: Questo documento o parte di esso è protetto da password.", "Sicurezza")

# Macro Basic rimosse dall'estensione: i documenti creati con i vecchi template
# ne conservano il collegamento nell'accelerator del documento, che ha la
# precedenza sulle scorciatoie globali e produce l'errore "script not found".
SCORCIATOIE_OBSOLETE = (
    'UltimusFree2.Varie.elimina_riga',
)


def rimuoviScorciatoieObsolete(oDoc=None):
    '''
    Toglie dall'accelerator del documento le scorciatoie verso macro Basic
    che non esistono piu' (SCORCIATOIE_OBSOLETE). Il tasto torna a quello
    globale di Accelerators.xcu. Con store() la modifica viene scritta al prossimo salvataggio.
    Restituisce il numero di scorciatoie rimosse.
    '''
    if oDoc is None:
        oDoc = LeenoUtils.getDocument()
    if oDoc is None:
        return 0
    rimosse = 0
    try:
        mgr = oDoc.getUIConfigurationManager().getShortCutManager()
        for ev in mgr.getAllKeyEvents():
            try:
                comando = mgr.getCommandByKeyEvent(ev)
            except Exception as _exc:
                LeenoUtils.log_errore('rimuoviScorciatoieObsolete: lettura comando', _exc)
                continue
            if any(o in comando for o in SCORCIATOIE_OBSOLETE):
                mgr.removeKeyEvent(ev)
                rimosse += 1
        if rimosse:
            # senza store() la modifica non viene scritta al salvataggio del documento
            mgr.store()
    except Exception as _exc:
        LeenoUtils.log_errore('rimuoviScorciatoieObsolete', _exc)
    return rimosse


def macro_SHEET(nSheet, nEvento, miamacro, oDoc=None):
    '''
    Attribuisce specifica macro ad evento di un foglio
    '''
 # ~nEvento:
 # ~"OnFocus"       entrando nel foglio
 # ~"OnUnfocus"     uscendo dal foglio
 # ~"OnSelect"      selezionando
 # ~"OnDoubleClick" doppio click
 # ~"OnRightClick"  click destro
 # ~"OnChange"      modificando il contenuto
 # ~"OnCalculate"   mboh...

    oProp0 = PropertyValue()
    oProp0.Name = 'EventType'
    oProp0.Value = 'Script'
    oProp1 = PropertyValue()
    oProp1.Name = 'Script'
    oProp1.Value = miamacro
    
    oProp = [oProp0, oProp1]

    if oDoc is None:
        oDoc = LeenoUtils.getDocument()
    oSheet = oDoc.getSheets().getByName(nSheet)
    uno.invoke(
        oSheet.Events, 'replaceByName',
        (nEvento, uno.Any('[]com.sun.star.beans.PropertyValue', tuple(oProp)))
    )
    return

########################################################################

def macro_DOC(nEvento, miamacro, oDoc=None):
    '''
    Attribuisce specifica macro ad evento del documento
    '''
# ~http://bit.ly/1EgROQt
# ~esempio: macro_DOC("OnUnfocus", "vnd.sun.star.script:UltimusFree2.Menu.SeeComponentsElements?language=Basic&location=application")

    oProp = []
    oProp0 = PropertyValue()
    oProp0.Name = 'EventType'
    oProp0.Value = 'Script'
    oProp1 = PropertyValue()
    oProp1.Name = 'Script'
    oProp1.Value = miamacro # persorso macro da assegnare
    
    oProp.append(oProp0)
    oProp.append(oProp1)

    properties = tuple(oProp)
    if oDoc is None:
        oDoc = LeenoUtils.getDocument()
   
    uno.invoke(
        oDoc.Events, 'replaceByName',
        (nEvento, uno.Any('[]com.sun.star.beans.PropertyValue', properties))
    )
    return

########################################################################

def macro_URL (modulo, miamacro):
    '''
    Ricostruisce la URL della macro
    '''
    if sys.platform == 'linux' or sys.platform == 'darwin':
        pmacro = LeenoBasicBridge.myPath.split('/')
    elif sys.platform == 'win32':
        pmacro = LeenoBasicBridge.myPath.split('\\')
    return 'vnd.sun.star.script:' + '|'.join((pmacro[-3:])) + '|' + modulo + '.py$' + miamacro + '?language=Python&location=user:uno_packages'

########################################################################

def assegna(oDoc=None):
    '''
    Assegna le macro agli eventi del documento  dei fogli
    '''
    # ~OnFocus
    # ~OnUnfocus
    # ~OnSelect
    # ~OnDoubleClick
    # ~OnRightClick
    # ~OnChange
    # ~OnCalculate
    if oDoc is None:
        oDoc = LeenoUtils.getDocument()

    '''sotto Linux l'assegnazione delle macro agli eventi deve passare attraverso Basic, quindi:'''

    # ~ macro_SHEET ("Elenco Prezzi", "OnFocus", macro_URL("LeenoToolbars", "Vedi"))
    try:
        macro_SHEET ("Elenco Prezzi", "OnFocus", 'vnd.sun.star.script:UltimusFree2.PY_bridge.Vedi?language=Basic&location=application', oDoc=oDoc)

        if oDoc.getSheets().hasByName('Analisi di Prezzo'):
            # ~ macro_SHEET ("Analisi di Prezzo", "OnFocus", macro_URL("LeenoToolbars", "Vedi"))
            macro_SHEET ("Analisi di Prezzo", "OnFocus", 'vnd.sun.star.script:UltimusFree2.PY_bridge.Vedi?language=Basic&location=application', oDoc=oDoc)

        # ~ macro_SHEET ("COMPUTO", "OnFocus", macro_URL("LeenoToolbars", "Vedi"))
        macro_SHEET ("COMPUTO", "OnFocus", 'vnd.sun.star.script:UltimusFree2.PY_bridge.Vedi?language=Basic&location=application', oDoc=oDoc)

        if oDoc.getSheets().hasByName("VARIANTE"):
            # ~ macro_SHEET ("VARIANTE", "OnFocus", macro_URL("LeenoToolbars", "Vedi"))
            macro_SHEET ("VARIANTE", "OnFocus", 'vnd.sun.star.script:UltimusFree2.PY_bridge.Vedi?language=Basic&location=application', oDoc=oDoc)

        if oDoc.getSheets().hasByName("CONTABILITA"):
            # ~ macro_SHEET ("CONTABILITA", "OnFocus", macro_URL("LeenoToolbars", "Vedi"))
            macro_SHEET ("CONTABILITA", "OnFocus", 'vnd.sun.star.script:UltimusFree2.PY_bridge.Vedi?language=Basic&location=application', oDoc=oDoc)
        # macro_SHEET ("S2", "OnUnfocus", "vnd.sun.star.script:UltimusFree2.Header_Footer.set_header_auto?language=Basic&location=application")
        # ~ macro_SHEET ("S1", "OnUnfocus", macro_URL("LeenoToolbars", "Vedi"))
        macro_SHEET ("S1", "OnUnfocus", 'vnd.sun.star.script:UltimusFree2.PY_bridge.Vedi?language=Basic&location=application', oDoc=oDoc)
        # ~OnStartApp
        # ~OnCloseApp
        # ~macro_DOC ("OnCreate", "vnd.sun.star.script:Standard.Controllo.Controlla_Esistenza_LibUltimus?language=Basic&location=document")
        macro_DOC ("OnNew", "vnd.sun.star.script:Standard.Controllo.Controlla_Esistenza_LibUltimus?language=Basic&location=document", oDoc=oDoc)
        # ~OnLoadFinished
        macro_DOC ("OnLoad", "vnd.sun.star.script:Standard.Controllo.Controlla_Esistenza_LibUltimus?language=Basic&location=document", oDoc=oDoc)
        
        # Aggiunge l'avviso password all'apertura
        # NOTA: OnLoad può essere sovrascritto, verifichiamo se possiamo accodare o usare un altro evento
        # Se OnLoad è già usato da Basic, potremmo dover chiamare il nostro avviso da lì 
        # o usare OnFocus se vogliamo che appaia ogni volta che prende il focus (forse troppo)
        # Proviamo ad assegnare avvisoPassword
        try:
            # macro_DOC ("OnLoad", macro_URL("LeenoEvents", "avvisoPassword"))
            # Per non sovrascrivere il controllo esistente, chiamiamo la funzione direttamente 
            # se assegna() viene chiamata all'apertura.
            avvisoPassword(oDoc=oDoc)
        except:
            pass
        macro_DOC ("OnPrepareUnload", "vnd.sun.star.script:UltimusFree2._variabili.autoexec_off?language=Basic&location=application", oDoc=oDoc)
        macro_DOC ("OnUnload", "vnd.sun.star.script:UltimusFree2.Lupo_0.Svuota_Globale?language=Basic&location=application", oDoc=oDoc)
        macro_DOC ("OnSave", 'vnd.sun.star.script:UltimusFree2.PY_bridge.bak0?language=Basic&location=application', oDoc=oDoc)
        # ~OnSaveDone
        # ~OnSaveFailed
        macro_DOC ("OnSaveAs", "vnd.sun.star.script:UltimusFree2.Lupo_0.Svuota_Globale?language=Basic&location=application", oDoc=oDoc)
        # ~OnSaveAsDone
        macro_DOC ("OnSaveAsFailed", "vnd.sun.star.script:UltimusFree2._variabili.autoexec?language=Basic&location=application", oDoc=oDoc)
        # ~macro_DOC ("OnCopyTo", "vnd.sun.star.script:UltimusFree2.Lupo_0.Svuota_Globale?language=Basic&location=application")
        # ~OnCopyToDone
        # ~OnCopyToFailed
        macro_DOC ("OnFocus", 'vnd.sun.star.script:UltimusFree2.PY_bridge.Vedi?language=Basic&location=application', oDoc=oDoc)
        # ~macro_DOC ("OnUnfocus", "vnd.sun.star.script:UltimusFree2.PY_bridge.ScriviNomeDocumentoPrincipale?language=Basic&location=application")
    except Exception:
        # ~ PL.DLG.chi(f'Errore: {e}')
        pass
    sheets = oDoc.getSheets()
    for i in range(sheets.getCount()):
        sheet = sheets.getByIndex(i)
        sheet_name = sheet.getName()
        if "lista" in sheet_name.lower():  # Ignora maiuscole/minuscole
            try:
                # DLG.chi(f'Assegno macro a {sheet_name}')
                macro_SHEET(sheet_name, "OnRightClick", 'vnd.sun.star.script:UltimusFree2.PY_bridge.calendario_liste?language=Basic&location=application', oDoc=oDoc)
            except Exception:
                # DLG.errore(e)
                pass
    # ~OnPrint
    # ~OnViewCreated
    # ~OnPrepareViewClosing
    # ~OnViewClosed
    # ~OnModifyChanged
    # ~OnTitleChanged
    # ~OnVisAreaChanged
    # ~OnModeChanged
    # ~OnStorageChanged

########################################################################


def pulisci(oDoc=None):
    '''
    Rimuove le macro dagli eventi del codumento e dei fogli.
    Assegna al document le macro per il controllo dell'esistenza di LeenO
    '''
    if oDoc is None:
        oDoc = LeenoUtils.getDocument()
    lista_fogli = oDoc.Sheets.ElementNames

    eventi = oDoc.CurrentController.ActiveSheet.Events.ElementNames
    eventi_doc = oDoc.Events.ElementNames
    for nome in lista_fogli:
        for ev in eventi:
            
            macro_SHEET(nome, ev, '', oDoc=oDoc)
    for ev in eventi_doc:
        macro_DOC(ev, '', oDoc=oDoc)
    macro_DOC ("OnNew", "vnd.sun.star.script:Standard.Controllo.Controlla_Esistenza_LibUltimus?language=Basic&location=document", oDoc=oDoc)
    macro_DOC ("OnLoad", "vnd.sun.star.script:Standard.Controllo.Controlla_Esistenza_LibUltimus?language=Basic&location=document", oDoc=oDoc)
