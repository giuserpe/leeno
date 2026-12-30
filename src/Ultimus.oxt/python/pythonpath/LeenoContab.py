########################################################################
# LeenO - Computo Metrico
# Copyright (C) Giuseppe Vizziello - supporto@leeno.org
# Licenza LGPL http://www.gnu.org/licenses/lgpl.html
########################################################################

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# LeenoContab.py
'''
LeenoContab.py - Contabilità per Leeno
'''

# _gotoCella è disponibile tramite 'import pyleeno as PL' (vedi sotto)
import LeenoSettings
from LeenoDispatcher import handle_exception
import re
import zlib
from datetime import date
# pyrefly: ignore [missing-import]
from com.sun.star.table import CellRangeAddress
# pyrefly: ignore [missing-import]
from com.sun.star.sheet.CellFlags import \
    VALUE, DATETIME, STRING, FORMULA, HARDATTR

import LeenoUtils
import LeenoGlobals
import SheetUtils
import LeenoSheetUtils
import LeenoSettings as LS
import LeenoPagina
import LeenoComputo
import Dialogs
import LeenoDialogs as DLG
import pyleeno as PL
from undo_utils import with_undo
import LeenoEvents
import LeenoBasicBridge
# pyrefly: ignore [missing-import]
import uno
import itertools
import DocUtils
import LeenoConfig
import LeenoImport_XPWE
cfg = LeenoConfig.Config()

from collections import defaultdict
from functools import wraps


class ProgressIndicatorManager:
    """
    Context manager e decorator per gestire il ciclo di vita dell'indicatore di progresso
    e prevenire l'hijacking da parte di operazioni interne di Calc.
    """
    def __init__(self, oDoc, total_steps=4):
        """Inizializza il gestore della barra di avanzamento dello stato del documento."""
        self.oDoc = oDoc
        self.indicator = oDoc.getCurrentController().getStatusIndicator()
        self.total_steps = total_steps
        self.current_step = 0
        self.current_message = "In corso..."

    def start(self, message="In corso...", steps=None):
        """Avvia l'indicatore con un messaggio"""
        if steps is not None:
            self.total_steps = steps
        self.current_message = message
        self.indicator.start(message, self.total_steps)

    def update(self, step, message=None):
        """Aggiorna step e messaggio, reclamando l'indicatore"""
        self.current_step = step
        if message:
            self.current_message = message
            self.indicator.start(self.current_message, self.total_steps)
        self.indicator.setValue(step)

    def reclaim(self):
        """Reclama l'indicatore dopo operazioni che potrebbero averlo hijackato"""
        self.indicator.start(self.current_message, self.total_steps)
        self.indicator.setValue(self.current_step)

    def end(self):
        """Termina l'indicatore"""
        self.indicator.end()

    def __enter__(self):
        """Restituisce l'istanza del gestore all'entrata nel blocco di contesto."""
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        """Termina la barra di avanzamento all'uscita dal blocco di contesto."""
        self.end()
        return False


def with_progress_reclaim(manager_attr='progress'):
    """
    Decorator che reclama automaticamente l'indicatore dopo l'esecuzione della funzione.
    Utile per funzioni che potrebbero triggerare operazioni interne di Calc.

    Args:
        manager_attr: nome dell'attributo che contiene il ProgressIndicatorManager
    """
    def decorator(func):
        """Decoratore che invoca la liberazione delle risorse del gestore di avanzamento."""
        @wraps(func)
        def wrapper(*args, **kwargs):
            """Esegue la funzione e rilascia le risorse dell'indicatore di avanzamento."""
            result = func(*args, **kwargs)
            # Cerca il manager negli argomenti o nel primo argomento (self/cls)
            if args and hasattr(args[0], manager_attr):
                manager = getattr(args[0], manager_attr)
                manager.reclaim()
            return result
        return wrapper
    return decorator


_RE_NOME_LIB = re.compile(r'_Lib_(\d+)')
_COL_MISURE = (2, 8)  # colonne C:I delle righe di misura
_TITOLO_PROTEZIONE = 'Voce registrata'
_PREFISSO_IMPRONTA = 'Impronta_Lib_'
_PREFISSO_IMPORTO = 'Importo_Lib_'
_PREFISSO_IMPORTI_VOCI = 'ImportiVoci_Lib_'
_PREFISSO_CORREZIONI = 'Correzioni_Lib_'
_MAX_CORREZIONI = 10
_COL_IMPORTO = 15  # colonna P: importo della voce, sulla riga di fine voce


def _ultima_riga_voce(oSheet, daRiga, aRiga):
    '''
    Riga dell'ultima voce (stile di fine voce) nell'area daRiga-aRiga di un libretto,
    None se non ce ne sono. Da qui in giu' restano solo firme, filler e riga di chiusura.
    '''
    for r in range(aRiga, daRiga - 1, -1):
        if oSheet.getCellByPosition(0, r).CellStyle in _STILI_FINE_VOCE:
            return r
    return None


def _sal_sbloccati(oDoc):
    '''
    Insieme (modificabile) dei SAL sbloccati per correzione nella sessione, mai salvato nel file.
    Lo stato sta in LeenoGlobals ({RuntimeUID del documento: {nSal}}) e non in una variabile di
    modulo: il dispatcher ricarica tutti i moduli a ogni comando e la variabile andrebbe persa.
    '''
    stato = LeenoGlobals.getGlobalVar('sal_sbloccati')
    if stato is None:
        stato = {}
        LeenoGlobals.setGlobalVar('sal_sbloccati', stato)
    return stato.setdefault(getattr(oDoc, 'RuntimeUID', None) or id(oDoc), set())


def intervalli_registrati(oSheet, oDoc=None, tutti=False):
    '''
    Intervalli di righe di CONTABILITA occupati dalle voci dei SAL registrati:
    [(nSal, riga_inizio, riga_fine_ultima_voce)], uno per nome area '_Lib_n'.
    Esclude i SAL sbloccati per correzione (vedi sblocca_sal), che non sono piu'
    protetti, salvo tutti=True (per ricalcolare l'impronta o ribloccarli).
    E' l'unica fonte del criterio "voce registrata": il nome area non si perde
    sovrascrivendo le celle. Le righe di firme e chiusura in fondo al libretto
    restano fuori, perche' li' si inseriscono le nuove voci.
    Per controlli in ciclo va calcolato una volta e passato come `intervalli`.
    '''
    if oSheet.Name != 'CONTABILITA':
        return []
    if oDoc is None:
        oDoc = LeenoUtils.getDocument()
    oRanges = oDoc.NamedRanges
    nFoglio = oSheet.RangeAddress.Sheet
    intervalli = []
    for nome in oRanges.getElementNames():
        m = _RE_NOME_LIB.fullmatch(nome)
        if not m:
            continue
        try:
            area = oRanges.getByName(nome).ReferredCells.RangeAddress
            if area.Sheet != nFoglio:
                continue
            fine = _ultima_riga_voce(oSheet, area.StartRow, area.EndRow)
        except Exception as _exc:
            LeenoUtils.log_errore('intervalli_registrati: ' + nome, _exc)
            continue
        if fine is not None:
            intervalli.append((int(m.group(1)), area.StartRow, fine))
    if not tutti:
        sbloccati = _sal_sbloccati(oDoc)
        intervalli = [i for i in intervalli if i[0] not in sbloccati]
    return intervalli


def sal_della_riga(oSheet, lrow, oDoc=None, intervalli=None):
    '''
    Numero del SAL registrato a cui appartiene la riga lrow di CONTABILITA,
    0 se la riga non e' in un SAL registrato.
    '''
    if oSheet.Name != 'CONTABILITA':
        return 0
    if intervalli is None:
        intervalli = intervalli_registrati(oSheet, oDoc)
    for nSal, da, a in intervalli:
        if da <= lrow <= a:
            return nSal
    return 0


def is_voce_registrata(oSheet, lrow, oDoc=None, intervalli=None):
    '''
    Verifica se la riga lrow di CONTABILITA appartiene a una voce di un SAL gia'
    registrato negli atti contabili (vedi intervalli_registrati).
    '''
    return sal_della_riga(oSheet, lrow, oDoc, intervalli) > 0


def riga_dopo_area_registrata(oSheet, lrow, oDoc=None):
    '''
    Se lrow cade dentro un'area '_Lib_n' di CONTABILITA (ultima riga compresa, cioe'
    firme e filler del libretto) ritorna la riga successiva alla fine dell'area, altrimenti lrow.
    Inserire righe dentro l'area la allarga e le nuove voci risulterebbero registrate.
    Vale anche per i SAL sbloccati per correzione: l'area resta comunque quella del libretto.
    '''
    if oSheet.Name != 'CONTABILITA':
        return lrow
    if oDoc is None:
        oDoc = LeenoUtils.getDocument()
    oRanges = oDoc.NamedRanges
    nFoglio = oSheet.RangeAddress.Sheet
    for nome in oRanges.getElementNames():
        if not _RE_NOME_LIB.fullmatch(nome):
            continue
        try:
            area = oRanges.getByName(nome).ReferredCells.RangeAddress
        except Exception as _exc:
            LeenoUtils.log_errore('riga_dopo_area_registrata: ' + nome, _exc)
            continue
        if area.Sheet == nFoglio and area.StartRow < lrow <= area.EndRow:
            return area.EndRow + 1
    return lrow


def proteggi_misure_sal(oSheet, oDoc=None, nSal=None):
    '''
    Protegge le celle di input delle misure (colonne C:I: descrizione, P.U./Coeff.,
    Lung., Larg., Alt./Peso) delle voci dei SAL registrati, senza proteggere il foglio:
    una convalida dati di tipo STOP rifiuta la digitazione diretta.
    Non copre incolla, Canc e trascinamento, ne' le scritture da macro: i comandi di
    LeenO sono gia' bloccati da is_voce_registrata. Idempotente; nSal limita a un SAL.
    Ritorna il numero di intervalli protetti.
    '''
    protetti = 0
    for sal, da, a in intervalli_registrati(oSheet, oDoc):
        if nSal is not None and sal != nSal:
            continue
        oRange = oSheet.getCellRangeByPosition(_COL_MISURE[0], da, _COL_MISURE[1], a)
        val = oRange.Validation
        val.Type = uno.Enum('com.sun.star.sheet.ValidationType', 'CUSTOM')
        val.setFormula1('FALSE()')
        val.IgnoreBlankCells = False
        val.ShowErrorMessage = True
        val.ErrorAlertStyle = uno.Enum('com.sun.star.sheet.ValidationAlertStyle', 'STOP')
        val.ErrorTitle = _TITOLO_PROTEZIONE
        val.ErrorMessage = (
            "Questa riga appartiene a un SAL già registrato negli atti contabili: "
            "non è modificabile."
        )
        oRange.Validation = val
        protetti += 1
    return protetti


def _impronte_righe(oSheet, da, a):
    '''crc32 (esadecimale) di formule e testi di C:I, uno per ciascuna riga da..a.'''
    dati = oSheet.getCellRangeByPosition(_COL_MISURE[0], da, _COL_MISURE[1], a).getFormulaArray()
    return [format(zlib.crc32('\x1f'.join(str(c) for c in riga).encode('utf-8')), '08x') for riga in dati]


def _fmt2(valore):
    '''Importo con 2 decimali, come salvato nel documento (mai '-0.00').'''
    return '%.2f' % (round(valore, 2) + 0.0)


def _importi_voci(oSheet, da, a):
    '''
    Importi delle voci del libretto da..a: [(riga di fine voce, importo)], dalla colonna P.
    Una sola lettura di colonna; lo stile si legge solo per le celle numeriche (i subtotali
    di categoria non sono voci). Piu' veloce di circoscriveVoceComputo su ogni voce, che
    legge lo stile riga per riga (misurato: circa 17 volte piu' lento).
    '''
    valori = oSheet.getCellRangeByPosition(_COL_IMPORTO, da, _COL_IMPORTO, a).getDataArray()
    return [(da + i, riga[0]) for i, riga in enumerate(valori)
            if isinstance(riga[0], float)
            and oSheet.getCellByPosition(0, da + i).CellStyle in _STILI_FINE_VOCE]


def _importo_sal(oSheet, da, a):
    '''Importo totale (stringa con 2 decimali) delle voci del libretto da..a.'''
    return _fmt2(sum(v for _riga, v in _importi_voci(oSheet, da, a)))


def _voci_con_importo_variato(oSheet, oDoc, sal, da, a):
    '''
    Voci del SAL il cui importo e' diverso da quello salvato: [(riga di inizio voce
    1-based, originario, attuale)]. None se il numero di voci e' cambiato (non confrontabili),
    [] se manca l'importo per voce salvato. circoscriveVoceComputo serve solo per
    trovare l'inizio delle (poche) voci variate.
    '''
    salvati = DocUtils.getDocUserDefinedAttribute(oDoc, _PREFISSO_IMPORTI_VOCI + str(sal))
    if salvati is None:
        return []
    salvati = salvati.split(',') if salvati else []
    voci = _importi_voci(oSheet, da, a)
    if len(salvati) != len(voci):
        return None
    variate = []
    for (riga, importo), originario in zip(voci, salvati):
        if _fmt2(importo) != originario:
            voce = LeenoComputo.circoscriveVoceComputo(oSheet, riga)
            inizio = voce.RangeAddress.StartRow if voce is not None else riga
            variate.append((inizio + 1, originario, _fmt2(importo)))
    return variate


def registra_impronta_sal(oSheet, oDoc, nSal):
    '''
    Salva nel documento l'impronta delle misure (C:I) del SAL nSal: un crc32 per riga,
    calcolato su formule e testi, e l'importo totale del SAL (vedi _importo_sal).
    '''
    for sal, da, a in intervalli_registrati(oSheet, oDoc, tutti=True):
        if sal == nSal:
            DocUtils.setDocUserDefinedAttribute(
                oDoc, _PREFISSO_IMPRONTA + str(sal), ','.join(_impronte_righe(oSheet, da, a)))
            voci = _importi_voci(oSheet, da, a)
            DocUtils.setDocUserDefinedAttribute(
                oDoc, _PREFISSO_IMPORTO + str(sal), _fmt2(sum(v for _riga, v in voci)))
            DocUtils.setDocUserDefinedAttribute(
                oDoc, _PREFISSO_IMPORTI_VOCI + str(sal), ','.join(_fmt2(v) for _riga, v in voci))


def verifica_impronte_sal(oSheet, oDoc, solo=None):
    '''
    Confronta le misure (C:I) e gli importi (totale e per voce) dei SAL registrati con quanto
    salvato alla registrazione. Ritorna (alterati, nuovi): alterati = {nSal: [righe 1-based
    modificate], None se righe aggiunte o eliminate, [] se cambiano solo gli importi}; nuovi =
    SAL senza impronta (documenti precedenti), a cui viene salvata quella attuale. Un SAL con
    impronta ma senza importi salvati riceve quelli attuali, senza allarme. Non modifica le misure.
    Non controlla i SAL sbloccati per correzione, salvo siano indicati in `solo` (insieme di SAL).
    '''
    alterati, nuovi = {}, []
    for sal, da, a in intervalli_registrati(oSheet, oDoc, tutti=solo is not None):
        if solo is not None and sal not in solo:
            continue
        attuali = _impronte_righe(oSheet, da, a)
        voci = _importi_voci(oSheet, da, a)
        importo = _fmt2(sum(v for _riga, v in voci))
        importi_voci = ','.join(_fmt2(v) for _riga, v in voci)
        nome = _PREFISSO_IMPRONTA + str(sal)
        nome_importo = _PREFISSO_IMPORTO + str(sal)
        nome_voci = _PREFISSO_IMPORTI_VOCI + str(sal)
        salvate = DocUtils.getDocUserDefinedAttribute(oDoc, nome)
        if salvate is None:
            DocUtils.setDocUserDefinedAttribute(oDoc, nome, ','.join(attuali))
            DocUtils.setDocUserDefinedAttribute(oDoc, nome_importo, importo)
            DocUtils.setDocUserDefinedAttribute(oDoc, nome_voci, importi_voci)
            nuovi.append(sal)
            continue
        importo_salvato = DocUtils.getDocUserDefinedAttribute(oDoc, nome_importo)
        if importo_salvato is None:
            DocUtils.setDocUserDefinedAttribute(oDoc, nome_importo, importo)
            importo_salvato = importo
        voci_salvate = DocUtils.getDocUserDefinedAttribute(oDoc, nome_voci)
        if voci_salvate is None:
            DocUtils.setDocUserDefinedAttribute(oDoc, nome_voci, importi_voci)
            voci_salvate = importi_voci
        salvate = salvate.split(',')
        if len(salvate) != len(attuali):
            alterati[sal] = None
        else:
            diverse = [da + i + 1 for i, (x, y) in enumerate(zip(salvate, attuali)) if x != y]
            if diverse or importo != importo_salvato or importi_voci != voci_salvate:
                alterati[sal] = diverse
    return alterati, nuovi


def _formatta_importo(testo):
    '''Importo salvato ('1234.50') in formato italiano ('1.234,50').'''
    return f"{float(testo):,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.')


_MAX_VOCI_ELENCATE = 5


def _righe_sal_alterati(voci):
    '''
    Righe di testo a larghezza fissa (per un carattere monospazio): per ogni SAL le
    modifiche e, una sotto l'altra, gli importi originario e attuale; sotto, le prime
    voci con importo variato (stesso schema, rientrato). Cifre allineate a destra in tutti
    i blocchi. voci: [(SAL, originario, attuale, modifiche, [(riga, originario, attuale)])].
    '''
    larg = max(len(v[i]) for v in voci for i in (1, 2))
    larg_voci = max([len(x) for v in voci for var in v[4] for x in var[1:3]] + [0])
    fine = max(14 + larg, 16 + larg_voci)
    righe = []
    for sal, originario, attuale, dettaglio, variate in voci:
        if righe:
            righe.append('')
        righe += [f"SAL {sal}: {dettaglio}",
                  f"  Originario  {originario:>{fine - 14}}",
                  f"  Attuale     {attuale:>{fine - 14}}"]
        for riga, v_orig, v_att in variate[:_MAX_VOCI_ELENCATE]:
            righe += [f"  Voce a riga {riga}",
                      f"    Originario  {v_orig:>{fine - 16}}",
                      f"    Attuale     {v_att:>{fine - 16}}"]
        if len(variate) > _MAX_VOCI_ELENCATE:
            righe.append(f"  ... e altre {len(variate) - _MAX_VOCI_ELENCATE} voci")
    return righe


def _registra_correzione(oDoc, nSal, originario, attuale):
    '''
    Aggiunge al documento la traccia di una modifica accettata (data, importo originario e
    attuale del SAL), nella proprieta' Correzioni_Lib_n; conserva le ultime _MAX_CORREZIONI.
    '''
    nome = _PREFISSO_CORREZIONI + str(nSal)
    voci = [v for v in (DocUtils.getDocUserDefinedAttribute(oDoc, nome) or '').split(' | ') if v]
    voci.append(f"{date.today().isoformat()} {originario} -> {attuale}")
    DocUtils.setDocUserDefinedAttribute(oDoc, nome, ' | '.join(voci[-_MAX_CORREZIONI:]))


def controlla_sal_registrati(oSheet, oDoc, solo=None):
    '''
    Avvisa se le misure dei SAL registrati risultano modificate dopo la registrazione
    (incolla, Canc, trascinamento: la convalida non li intercetta) e chiede se accettare
    le modifiche aggiornando l'impronta; l'accettazione lascia traccia (_registra_correzione).
    solo: insieme di SAL da controllare, anche se sbloccati. Ritorna i SAL alterati.
    '''
    alterati, _nuovi = verifica_impronte_sal(oSheet, oDoc, solo)
    if not alterati:
        return alterati
    intervalli = {sal: (da, a) for sal, da, a in intervalli_registrati(oSheet, oDoc, tutti=True)}
    voci = []
    for sal, diverse in sorted(alterati.items()):
        originario = DocUtils.getDocUserDefinedAttribute(oDoc, _PREFISSO_IMPORTO + str(sal))
        originario = _formatta_importo(originario) if originario is not None else '-'
        attuale = _formatta_importo(_importo_sal(oSheet, *intervalli[sal])) if sal in intervalli else '-'
        if diverse is None:
            dettaglio = "righe aggiunte o eliminate"
        elif diverse:
            dettaglio = "righe " + ', '.join(str(r) for r in diverse[:10]) + (' ...' if len(diverse) > 10 else '')
        else:
            dettaglio = "importi variati"
        variate = []
        if sal in intervalli:
            variate = _voci_con_importo_variato(oSheet, oDoc, sal, *intervalli[sal]) or []
        variate = [(r, _formatta_importo(o), _formatta_importo(n)) for r, o, n in variate]
        voci.append((str(sal), originario, attuale, dettaglio, variate))
    accetta = Dialogs.YesNoDialog(
        Title="ATTENZIONE! SAL registrato modificato",
        Text="Le misure di SAL già registrati risultano modificate dopo la registrazione:\n\n"
             + "\n".join(_righe_sal_alterati(voci))
             + "\n\nVuoi accettare le modifiche e aggiornare l'impronta di controllo?",
        FontName="Liberation Mono")
    if accetta == 1:
        importi = {int(v[0]): v[1:3] for v in voci}
        for sal in alterati:
            registra_impronta_sal(oSheet, oDoc, sal)
            _registra_correzione(oDoc, sal, *importi[sal])
    return alterati


def sal_registrati_integri(oDoc):
    '''
    Controllo da fare prima di emettere atti contabili o esportarli in PDF.
    Ritorna True se le misure dei SAL registrati sono integre oppure l'utente accetta
    le modifiche (aggiornando l'impronta); altrimenti avvisa che l'operazione e'
    annullata e ritorna False.
    '''
    if not oDoc.Sheets.hasByName('CONTABILITA'):
        return True
    oSheet = oDoc.Sheets.getByName('CONTABILITA')
    if _sal_sbloccati(oDoc) and not blocca_sal(oSheet, oDoc):
        Dialogs.Exclamation(
            Title="Operazione annullata",
            Text="Ci sono SAL sbloccati per correzione le cui modifiche non sono state accettate.\n\n"
                 "Verifica le righe indicate oppure accetta le modifiche per procedere.")
        return False
    if not controlla_sal_registrati(oSheet, oDoc):
        return True
    if not verifica_impronte_sal(oSheet, oDoc)[0]:
        return True
    Dialogs.Exclamation(
        Title="Operazione annullata",
        Text="Le misure di SAL già registrati risultano modificate.\n\n"
             "Verifica le righe indicate oppure accetta le modifiche per procedere."
    )
    return False


def sblocca_misure_sal(oSheet, oDoc, nSal):
    '''Toglie la convalida STOP dalle misure del SAL nSal (inverso di proteggi_misure_sal).'''
    for sal, da, a in intervalli_registrati(oSheet, oDoc, tutti=True):
        if sal == nSal:
            oRange = oSheet.getCellRangeByPosition(_COL_MISURE[0], da, _COL_MISURE[1], a)
            val = oRange.Validation
            val.Type = uno.Enum('com.sun.star.sheet.ValidationType', 'ANY')
            val.ShowErrorMessage = False
            oRange.Validation = val


def sblocca_sal(oSheet, oDoc, nSal):
    '''
    Sblocca il SAL nSal per correggerne le misure: toglie la convalida e lo esclude dai
    controlli di voce registrata. Stato di sessione: non viene salvato nel documento, che
    alla riapertura ritrova il SAL protetto (e le modifiche da accettare). Ritorna True se sbloccato.
    '''
    if nSal not in {sal for sal, _da, _a in intervalli_registrati(oSheet, oDoc, tutti=True)}:
        return False
    _sal_sbloccati(oDoc).add(nSal)
    sblocca_misure_sal(oSheet, oDoc, nSal)
    return True


def blocca_sal(oSheet, oDoc):
    '''
    Riblocca i SAL sbloccati per correzione: mostra le modifiche (importi originario e
    attuale) e chiede se accettarle; accettando aggiorna l'impronta e riapplica la
    protezione. I SAL con modifiche non accettate restano sbloccati.
    Ritorna True se tutti i SAL sono stati ribloccati.
    '''
    sbloccati = set(_sal_sbloccati(oDoc))
    if not sbloccati:
        return True
    controlla_sal_registrati(oSheet, oDoc, solo=sbloccati)
    ancora = set(verifica_impronte_sal(oSheet, oDoc, solo=sbloccati)[0])
    for sal in sorted(sbloccati - ancora):
        _sal_sbloccati(oDoc).discard(sal)
        proteggi_misure_sal(oSheet, oDoc, sal)
    return not ancora


def MENU_SbloccaSAL():
    '''
    Correzione di un SAL registrato. Se ci sono SAL sbloccati li riblocca, verificando e
    registrando le correzioni; altrimenti sblocca il SAL della riga corrente di CONTABILITA.
    '''
    PL.chiudi_dialoghi()
    oDoc = LeenoUtils.getDocument()
    if not oDoc.Sheets.hasByName('CONTABILITA'):
        return
    oSheet = oDoc.Sheets.getByName('CONTABILITA')
    sbloccati = sorted(_sal_sbloccati(oDoc))
    if sbloccati:
        elenco = ', '.join(str(s) for s in sbloccati)
        if Dialogs.YesNoDialog(
                Title="SAL sbloccati per correzione",
                Text=f"SAL sbloccati: {elenco}.\n\n"
                     "Vuoi ribloccarli ora e verificare le correzioni?") == 1 and blocca_sal(oSheet, oDoc):
            Dialogs.Info(Text="SAL ribloccati.")
        return
    nSal = 0
    if oDoc.CurrentController.ActiveSheet.Name == 'CONTABILITA':
        nSal = sal_della_riga(oSheet, PL.LeggiPosizioneCorrente()[1], oDoc)
    if not nSal:
        Dialogs.Exclamation(
            Title="Sblocca SAL",
            Text="Posizionati su una voce di un SAL registrato in CONTABILITA e riprova.")
        return
    if Dialogs.YesNoDialog(
            IconType="warning", Title="Sblocca SAL per correzione",
            Text=f"Stai per sbloccare il SAL n. {nSal} per correggerne le misure.\n\n"
                 "Le correzioni modificano anche gli importi dei SAL successivi.\n"
                 "Rilancia questo comando per ribloccare: le modifiche vengono verificate\n"
                 "e registrate. Prima di emettere atti o PDF il SAL viene ribloccato in automatico.\n\n"
                 "Vuoi procedere?") == 1:
        sblocca_sal(oSheet, oDoc, nSal)


def sbloccaContabilita(oSheet, lrow, oDoc=None):
    '''
    Controlla se la riga appartiene a un SAL registrato (vedi intervalli_registrati).
    Se è registrata, non è modificabile: espone un alert e ritorna False.
    '''
    if oSheet.Name != 'CONTABILITA':
        return True

    if is_voce_registrata(oSheet, lrow, oDoc=oDoc):
        Dialogs.Exclamation(
            Title="ATTENZIONE! Voce registrata",
            Text="Questa voce risulta già registrata negli atti contabili (#reg).\n\n"
                 "Non è modificabile."
        )
        return False
    return True


# ###############################################################

def insertVoceContabilitaGrezza(oSheet, lrow):
    '''
    Inserisce una voce grezza in CONTABILITA (usato dall'importazione)
    '''
    # pyrefly: ignore [missing-import]
    from com.sun.star.table import CellRangeAddress
    import SheetUtils
    oDoc = SheetUtils.getDocumentFromSheet(oSheet)
    oSheetto = oDoc.getSheets().getByName('S5')
    oRangeAddress = oSheetto.getCellRangeByPosition(0, 22, 48, 26).getRangeAddress()
    oCellAddress = oSheet.getCellByPosition(0, lrow).getCellAddress()
    
    oSheet.getRows().insertByIndex(lrow, 5)
    oSheet.copyRange(oCellAddress, oRangeAddress)
    oSheet.getCellRangeByPosition(0, lrow, 48, lrow + 5).Rows.OptimalHeight = True
    
    # raggruppo i righi di misura
    iSheet = oSheet.RangeAddress.Sheet
    oCellRangeAddr = CellRangeAddress()
    oCellRangeAddr.Sheet = iSheet
    oCellRangeAddr.StartColumn = 0
    oCellRangeAddr.EndColumn = 0
    oCellRangeAddr.StartRow = lrow + 2
    oCellRangeAddr.EndRow = lrow + 2
    oSheet.group(oCellRangeAddr, 1)

    # correggo le formule base
    oSheet.getCellByPosition(23, lrow + 1).Value = 1
    oSheet.getCellByPosition(23, lrow + 1).CellStyle = 'Sal'
    oSheet.getCellByPosition(35, lrow + 4).Formula = '=B' + str(lrow + 2)
    oSheet.getCellByPosition(36, lrow + 4).Formula = (
       '=IF(ISERROR(P' + str(lrow + 5) + ');"";IF(P' +
       str(lrow + 5) + '<>"";P' + str(lrow + 5) + ';""))')
    oSheet.getCellByPosition(36, lrow + 4).CellStyle = "comp -controolo"

def insertVoceContabilita(lrow=0, arg=1, cod=None):
    '''
    Inserisce una nuova voce in CONTABILITA.
    '''
    from datetime import date
    oDoc = LeenoUtils.getDocument()
    oSheet = oDoc.Sheets.getByName('CONTABILITA')

    if lrow == 0:
        lrow = PL.LeggiPosizioneCorrente()[1]
        if oSheet.getCellByPosition(0, lrow + 1).CellStyle == 'uuuuu':
            return False

    # controllo che non ci siano atti registrati
    # se ci sono, chiede conferma per poter operare
    if not sbloccaContabilita(oSheet, lrow):
        return False

    stili_contab = LeenoGlobals.getGlobalVar('stili_contab') + LeenoGlobals.getGlobalVar('stili_cat')
    stile = oSheet.getCellByPosition(0, lrow).CellStyle
    nSal = 0
    if stile == 'comp Int_colonna_R_prima':
        lrow += 1
    elif stile == 'Ultimus_centro_bordi_lati':
        i = lrow
        while i != 0:
            if oSheet.getCellByPosition(23, i).Value != 0:
                nSal = int(oSheet.getCellByPosition(23, i).Value)
                break
            i -= 1
        while oSheet.getCellByPosition(0, lrow).CellStyle == stile:
            lrow += 1
        if oSheet.getCellByPosition(0, lrow).CellStyle == 'uuuuu':
            lrow += 1
        # il filler di chiusura puo' chiamarsi 'Ultimus_': l'inserimento non deve cadere nell'area _Lib_n
        lrow = riga_dopo_area_registrata(oSheet, lrow, oDoc)

    elif stile == 'Comp TOTALI':
        pass
    elif stile in stili_contab:
        sStRange = LeenoComputo.circoscriveVoceComputo(oSheet, lrow)
        if sStRange is not None:
            # Estrae l'SAL dalla voce su cui ci si trovava, se esiste
            val_sal = oSheet.getCellByPosition(23, sStRange.RangeAddress.StartRow + 1).Value
            nSal = int(val_sal) if val_sal else 0
        else:
            # Se siamo su un capitolo o altra riga senza attributi, nSal di default è 0
            nSal = 0
            
        lrow = LeenoSheetUtils.prossimaVoce(oSheet, lrow)
    else:
        return False

    oDoc = SheetUtils.getDocumentFromSheet(oSheet)
    oSheetto = oDoc.getSheets().getByName('S5')
    oRangeAddress = oSheetto.getCellRangeByPosition(0, 22, 48, 26).getRangeAddress()
    oCellAddress = oSheet.getCellByPosition(0, lrow).getCellAddress()
    # inserisco le righe
    oSheet.getRows().insertByIndex(lrow, 5)
    oSheet.copyRange(oCellAddress, oRangeAddress)
    oSheet.getCellRangeByPosition(0, lrow, 48, lrow + 5).Rows.OptimalHeight = True

    PL._gotoCella(1, lrow + 1)

    sStRange = LeenoComputo.circoscriveVoceComputo(oSheet, lrow)
    sopra = sStRange.RangeAddress.StartRow
    data = None
    for n in reversed(range(0, sopra)):
        if oSheet.getCellByPosition(1, n).CellStyle == 'Ultimus_centro_bordi_lati':
            break
        if oSheet.getCellByPosition(1, n).CellStyle == 'Data_bianca':
            data = _leggi_data_misura(oSheet.getCellByPosition(1, n))
            break
    try:
        # senza una data precedente (0 = 30/12/1899) si annota la data odierna
        _scrivi_data_misura(oSheet.getCellByPosition(1, sopra + 2), data or date.today())
    except Exception:
        oSheet.getCellByPosition(1, sopra + 2).Value = date.today().toordinal() - 693594

    # raggruppo i righi di misura
    iSheet = oSheet.RangeAddress.Sheet
    oCellRangeAddr = CellRangeAddress()
    oCellRangeAddr.Sheet = iSheet
    oCellRangeAddr.StartColumn = 0
    oCellRangeAddr.EndColumn = 0
    oCellRangeAddr.StartRow = lrow + 2
    oCellRangeAddr.EndRow = lrow + 2
    oSheet.group(oCellRangeAddr, 1)
    ###################################

    if oDoc.NamedRanges.hasByName('_Lib_' + str(nSal)):
        try:
            if lrow - 1 == oDoc.getCellRangeByName('_Lib_' + str(nSal)).getRangeAddress().EndRow:
                nSal += 1
        except Exception:
            pass

    oSheet.getCellByPosition(23, sopra + 1).Value = nSal
    oSheet.getCellByPosition(23, sopra + 1).CellStyle = 'Sal'

    oSheet.getCellByPosition(35, sopra + 4).Formula = '=B' + str(sopra + 2)
    oSheet.getCellByPosition(36, sopra +4).Formula = (
       '=IF(ISERROR(P' + str(sopra + 5) + ');"";IF(P' +
       str(sopra + 5) + '<>"";P' + str(sopra + 5) + ';""))')
    oSheet.getCellByPosition(36, sopra + 4).CellStyle = "comp -controolo"

    if cod:
        oSheet.getCellByPosition(1, sopra + 1).String = cod

    PL.numera_voci()
    LeenoComputo.annota_categorie_voci(oSheet, lrow=sopra + 1)
    LeenoSheetUtils.aggiorna_riepilogo_quantita_voce(oSheet, sopra, sopra + 4)

    if cfg.read('Generale', 'pesca_auto') == '1':
        if arg == 0:
            return True
        PL.pesca_cod()

    return True

# ###############################################################

_DATA_ATTI = None  # data di emissione scelta nel dialogo (None = oggi)


def data_atti():
    """Data di emissione degli atti contabili: quella del dialogo, altrimenti oggi."""
    return _DATA_ATTI or date.today()


def _leggi_data_atti_dialogo(dlg):
    """Legge il campo "Data atti" del dialogo; None se non valido."""
    try:
        d = dlg.getControl('DataAtti').Date
        return date(d.Year, d.Month, d.Day)
    except Exception:
        return None


def _leggi_data_misura(cell):
    """Data di una cella misura (valore vero o testo gg/mm/aaaa): date oppure None."""
    try:
        tipo = cell.Type.value
        if tipo == 'VALUE':
            return date.fromordinal(int(cell.Value) + 693594) if cell.Value > 0 else None
        m = re.match(r'^\s*(\d{1,2})/(\d{1,2})/(\d{4})\s*$', cell.String)
        if m:
            return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    except (ValueError, OverflowError):
        pass
    return None


def copia_data_misura(origine, destinazione):
    """Copia la data tra due celle misura (valore vero o testo), nel formato dello stile."""
    d = _leggi_data_misura(origine)
    if d:
        _scrivi_data_misura(destinazione, d)
    else:
        destinazione.setPropertyToDefault('NumberFormat')
        destinazione.Value = 0.0


def _scrivi_data_misura(cell, data):
    """Scrive la data come valore vero, con il formato dello stile (GG/MM/AAAA)."""
    cell.setPropertyToDefault('NumberFormat')
    cell.Value = data.toordinal() - 693594


def _celle_data_voci(oSheet, da_voce, a_voce):
    """Celle data (colonna B, stile Data_bianca) delle voci da_voce..a_voce di CONTABILITA."""
    r0 = SheetUtils.uFindStringCol(str(da_voce), 0, oSheet, equal=1)
    r1 = SheetUtils.uFindStringCol(str(a_voce), 0, oSheet, equal=1)
    if r0 is None or r1 is None or int(r1) < int(r0):
        return []
    inizio = LeenoComputo.circoscriveVoceComputo(oSheet, int(r0)).RangeAddress.StartRow
    fine = LeenoComputo.circoscriveVoceComputo(oSheet, int(r1)).RangeAddress.EndRow
    return [oSheet.getCellByPosition(1, r) for r in range(inizio, fine + 1)
            if oSheet.getCellByPosition(1, r).CellStyle == 'Data_bianca']


def imposta_date_atti_core(oSheet, da_voce, a_voce, data, sovrascrivi):
    """
    Imposta la data nelle misure delle voci da_voce..a_voce.
    sovrascrivi=False: solo le misure senza data.
    Ritorna (misure modificate, misure totali).
    """
    celle = _celle_data_voci(oSheet, da_voce, a_voce)
    n = 0
    for cell in celle:
        if sovrascrivi or _leggi_data_misura(cell) is None:
            _scrivi_data_misura(cell, data)
            n += 1
    return n, len(celle)


def nascondi_date_libretto(oDoc, nSal):
    """
    Non stampa le date delle misure nel libretto del SAL nSal: le celle
    mantengono il valore ma il formato (;;;) non lo mostra.
    """
    nome = '_Lib_' + str(nSal)
    if not oDoc.NamedRanges.hasByName(nome):
        return
    oSheet = oDoc.Sheets.getByName('CONTABILITA')
    a = oDoc.NamedRanges.getByName(nome).ReferredCells.RangeAddress
    from com.sun.star.lang import Locale
    loc = Locale()
    loc.Language, loc.Country = 'it', 'IT'
    nf = oDoc.NumberFormats
    chiave = nf.queryKey(';;;', loc, False)
    if chiave == -1:
        chiave = nf.addNew(';;;', loc)
    for r in range(a.StartRow, a.EndRow + 1):
        cell = oSheet.getCellByPosition(1, r)
        if cell.CellStyle == 'Data_bianca':
            cell.NumberFormat = chiave


_DATA_MISURE_RIF = None  # data mostrata dal campo "Data misure" e gia' applicata


def data_misure_iniziale(oSheet, da_voce, a_voce):
    """
    Data da mostrare nel campo "Data misure" all'apertura del dialogo: quella della
    prima misura tra da_voce e a_voce, altrimenti oggi. La memorizza come riferimento
    per riconoscere le modifiche dell'utente.
    """
    global _DATA_MISURE_RIF
    try:
        date_presenti = [d for d in (_leggi_data_misura(c) for c in _celle_data_voci(oSheet, da_voce, a_voce)) if d]
    except Exception:
        date_presenti = []
    _DATA_MISURE_RIF = date_presenti[0] if date_presenti else date.today()
    return _DATA_MISURE_RIF


def imposta_date_atti():
    """
    Evento del campo "Data misure" (uscita dal campo): se la data e' cambiata la
    imposta in tutte le misure ancora da registrare comprese tra "Da voce" e "a voce".
    """
    global _DATA_MISURE_RIF
    oDoc = LeenoUtils.getDocument()
    oSheet = oDoc.CurrentController.ActiveSheet
    try:
        from pyleeno import oDialog1 as dlg
        d = dlg.getControl('DataMisure').Date
        data = date(d.Year, d.Month, d.Day)
        da_voce = int(dlg.getControl('da_voce').Text)
        a_voce = int(dlg.getControl('a_voce').Text)
    except Exception:
        return
    if data == _DATA_MISURE_RIF:
        return
    imposta_date_atti_core(oSheet, da_voce, a_voce, data, True)
    _DATA_MISURE_RIF = data


def imposta_data():
    """ Imposta la data scelta nelle misure selezionate."""
    PL.chiudi_dialoghi()
    oDoc = LeenoUtils.getDocument()
    oSheet = oDoc.CurrentController.ActiveSheet
    data = Dialogs.pickDate()
    if data is None:
        return 0

    try:
        oRangeAddress = oDoc.getCurrentSelection().getRangeAddress()
    except AttributeError:
        Dialogs.Exclamation(Title = 'ATTENZIONE!',
        Text='''La selezione deve essere contigua.''')
        return 0

    dv_start = LeenoComputo.DatiVoce(oSheet, oRangeAddress.StartRow)
    prima_riga = dv_start.SR

    dv_end = LeenoComputo.DatiVoce(oSheet, oRangeAddress.EndRow)
    ultima_riga = dv_end.ER

    for el in range(prima_riga, ultima_riga + 1):
        cell = oSheet.getCellByPosition(1, el)  # colonna B
        if cell.CellStyle == 'Data_bianca':
            try:
                _scrivi_data_misura(cell, data)
            except Exception as _exc:
                LeenoUtils.log_errore('imposta_data: scrittura data', _exc)
                return
    return


# ###############################################################
# Per ogni atto contabile: (foglio, prefisso del nome area per SAL, ultima colonna di stampa)
AREE_SAL = {
    'Libretto': ('CONTABILITA', '_Lib_', 11),
    'Registro': ('Registro', '_Reg_', 9),
    'SAL': ('SAL', '_SAL_', 5),
    'CdP': ('CdP', '_CdP_', 5),
}


def ultimo_sal():
    '''
    restituisce il numero di sal registrati
    '''
    oDoc = LeenoUtils.getDocument()
    oRanges = oDoc.NamedRanges
    lista = []
    [lista.append(str(i))                           #select
    for i in range(1, 100)                          #from
    if oRanges.hasByName("_Lib_" + str(i)) == True] #where
    return lista


def mostra_sal(uSal, pagebreak=True, naviga=True):
    '''
    Mostra solo gli atti relativi al SAL scelto.

    Parametri:
    uSal { integer } : numero del SAL da mostrare
    pagebreak { boolean } : se True attiva la vista interruzioni di pagina
    naviga { boolean } : se True attiva i fogli e posiziona il cursore sul SAL
    '''
    oDoc = LeenoUtils.getDocument()

    d = list(AREE_SAL.values())

    listaSal = ultimo_sal()

    if uSal:
        if pagebreak:
            SheetUtils.visualizza_PageBreak()
        for sal in range(1, len(listaSal) + 1):
            for el in d:
                if uSal == 'FINALE' and el[0] != 'SAL':
                    continue  # la vista del SAL finale non tocca gli altri atti
                # ~ nomearea = el[1] + str(sal)
                try:
                    nomearea = el[1] + str(sal)
                    # ~ DLG.chi(el[0])
                    oSheet = oDoc.Sheets.getByName(el[0])
                    oRanges = oDoc.NamedRanges
                    oNamedRange = oRanges.getByName(nomearea).ReferredCells.RangeAddress

                    # Definisci i limiti dell'intervallo
                    daRiga = oNamedRange.StartRow
                    aRiga = oNamedRange.EndRow
                    daColonna = oNamedRange.StartColumn
                    aColonna = oNamedRange.EndColumn

                    oNamedRange.EndColumn = el[2]

                    oSheet.ungroup(oNamedRange, 1)
                    oSheet.group(oNamedRange, 1)

                    if sal == uSal:
                        oSheet.setPrintAreas((oNamedRange,))
                        oSheet.setPrintTitleRows(True)
                        if naviga:
                            PL.GotoSheet(oSheet.Name)
                        oSheet.getCellRangeByPosition(daColonna, daRiga, aColonna, aRiga).Rows.IsVisible = True
                        if naviga:
                            oDoc.CurrentController.setFirstVisibleRow(1)
                            PL._gotoCella(0, daRiga - 1)
                    else:
                        oSheet.getCellRangeByPosition(daColonna, daRiga, aColonna, aRiga).Rows.IsVisible = False
                except Exception:
                    # ~ DLG.errore(e)
                    continue

                    # ~ DLG.chi(f"Errore nell'accesso all'area nominata {nomearea}: {e}")
                    # ~ pass

        # SAL FINALE: area propria nel foglio SAL, visibile solo se richiesta
        if sal_finale_emesso(oDoc) and oDoc.Sheets.hasByName('SAL'):
            try:
                oSheet = oDoc.Sheets.getByName('SAL')
                oNamedRange = oDoc.NamedRanges.getByName('_SAL_FINALE').ReferredCells.RangeAddress
                oNamedRange.EndColumn = 5
                oSheet.ungroup(oNamedRange, 1)
                oSheet.group(oNamedRange, 1)
                visibile = (uSal == 'FINALE')
                oSheet.getCellRangeByPosition(oNamedRange.StartColumn, oNamedRange.StartRow,
                                              oNamedRange.EndColumn, oNamedRange.EndRow).Rows.IsVisible = visibile
                if visibile:
                    oSheet.setPrintAreas((oNamedRange,))
                    oSheet.setPrintTitleRows(True)
                    if naviga:
                        PL.GotoSheet(oSheet.Name)
                        oDoc.CurrentController.setFirstVisibleRow(1)
                        PL._gotoCella(0, oNamedRange.StartRow - 1)
            except Exception as _exc:
                LeenoUtils.log_errore('mostra_sal: SAL finale', _exc)

    if oDoc.Sheets.hasByName('CONTABILITA'):
        LeenoSheetUtils.raggruppa_colonne_contabilita(oDoc.Sheets.getByName('CONTABILITA'))

    return
@LeenoUtils.release_ram
@with_progress_reclaim(manager_attr='progress')
def MENU_AnnullaAttiContabili():
    '''
    Annulla gli atti dell'ultimo SAL registrato (Libretto, Registro, SAL, CdP).
    Con il SAL finale presente elimina solo quello.
    '''
    PL.chiudi_dialoghi()
    oDoc = LeenoUtils.getDocument()
    listaSal = ultimo_sal()

    if len(listaSal) == 0:
        Dialogs.Exclamation(Title='ATTENZIONE!', Text="Nessun SAL registrato da eliminare.")
        return

    # Con il SAL finale presente, "Elimina" toglie solo quello (Libretto, Registro, SAL e CdP restano)
    if sal_finale_emesso(oDoc):
        messaggio = ("Stai per eliminare il SAL finale (pagina dello Stato Finale e colonna FINALE in S2).\n"
                     "Gli altri atti non vengono toccati.\n\nVuoi procedere?")
        if Dialogs.DLG_ask(IconType="warning", Title='*** A T T E N Z I O N E ! ***', Text=messaggio) == 1:
            try:
                _rimuovi_sal_finale(oDoc)
                mostra_sal(listaSal[-1], pagebreak=False, naviga=False)
                Dialogs.Info(Text="SAL finale eliminato.")
            except Exception as _exc:
                LeenoUtils.log_errore('Elimina SAL finale', _exc)
                Dialogs.Exclamation(Title='ATTENZIONE!', Text="Eliminazione del SAL finale non riuscita. Dettagli nel file leeno_errori.log.")
        return

    messaggio = 'Stai per eliminare gli atti del SAL n.' + listaSal[-1] + '\n\nVuoi procedere?'
    if Dialogs.DLG_ask(IconType="warning", Title='*** A T T E N Z I O N E ! ***', Text=messaggio) == 1:
        indicator = oDoc.getCurrentController().getStatusIndicator()
        indicator.start("Annullamento atti in corso...", 5)
        errori = _annulla_ultimo_sal_core(oDoc, indicator, listaSal)
        indicator.end()
        PL._gotoCella(0,0)
        if errori:
            Dialogs.Exclamation(
                Title='ATTENZIONE!',
                Text=(f"Atti del SAL n. {listaSal[-1]} annullati solo in parte.\n\n"
                      "Fasi non completate:\n- " + "\n- ".join(errori) +
                      "\n\nControlla il documento prima di proseguire. "
                      "Dettagli nel file leeno_errori.log."))
        else:
            Dialogs.Info(Text=f"Atti del SAL n. {listaSal[-1]} annullati.")

@LeenoUtils.release_ram
@with_progress_reclaim(manager_attr='progress')
def MENU_AnnullaTuttiAttiContabili():
    '''
    Annulla TUTTI gli atti contabili registrati (Libretto, Registro, SAL, CdP).
    '''
    PL.chiudi_dialoghi()
    oDoc = LeenoUtils.getDocument()
    listaSal = ultimo_sal()

    if len(listaSal) == 0:
        Dialogs.Exclamation(Title='ATTENZIONE!', Text="Nessun SAL registrato da eliminare.")
        return

    messaggio = ('Stai per eliminare TUTTI gli atti contabili emessi '
                 '(SAL da 1 a ' + listaSal[-1] + ').\n\n'
                 'L\'OPERAZIONE NON È REVERSIBILE.\n\nVuoi procedere?')

    if Dialogs.DLG_ask(IconType="warning", Title='*** A T T E N Z I O N E ! ***', Text=messaggio) == 1:
        indicator = oDoc.getCurrentController().getStatusIndicator()
        count = len(listaSal)
        indicator.start("Annullamento globale atti in corso...", count)

        errori_tot = []
        while True:
            lista = ultimo_sal()
            if not lista:
                break
            indicator.setText(f"Annullamento SAL n. {lista[-1]}...")
            for fase in _annulla_ultimo_sal_core(oDoc, indicator, lista):
                if fase not in errori_tot:
                    errori_tot.append(fase)
            # se il SAL e' ancora presente, l'eliminazione e' fallita: evita il ciclo infinito
            if ultimo_sal()[-1:] == lista[-1:]:
                errori_tot.append(f"SAL n. {lista[-1]} non eliminato")
                break
            indicator.setValue(count - len(lista) + 1)

        indicator.end()
        if errori_tot:
            Dialogs.Exclamation(
                Title='ATTENZIONE!',
                Text=("Annullamento degli atti contabili non completato.\n\n"
                      "Problemi rilevati:\n- " + "\n- ".join(errori_tot) +
                      "\n\nControlla il documento prima di proseguire. "
                      "Dettagli nel file leeno_errori.log."))
        else:
            Dialogs.Info(Text="Tutti gli atti contabili sono stati annullati.")


_STILI_FINE_VOCE = ('Comp End Attributo', 'Comp End Attributo_R')


def _rimuovi_blocco_cdp(oDoc, nSal):
    '''
    Rimuove dal foglio CdP il blocco del CdP n.nSal (riga d'intestazione compresa)
    e il relativo nome area '_CdP_n'. Ritorna True se il blocco e' stato rimosso.
    '''
    nome = '_CdP_' + str(nSal)
    if not (oDoc.Sheets.hasByName('CdP') and oDoc.NamedRanges.hasByName(nome)):
        return False
    oSheet_C = oDoc.Sheets.getByName('CdP')
    oNR_C = oDoc.NamedRanges.getByName(nome).ReferredCells.RangeAddress
    oSheet_C.ungroup(oNR_C, 1)
    # L'intestazione 'segue CdP' sta una riga sopra l'area nominata
    r_start = max(0, oNR_C.StartRow - 1)
    oSheet_C.Rows.removeByIndex(r_start, oNR_C.EndRow - r_start + 1)
    oDoc.NamedRanges.removeByName(nome)
    return True


def _rimuovi_libretto(oDoc, nSal):
    '''
    Rimuove da CONTABILITA il libretto n.nSal: titoli di sezione, filler, riga di
    chiusura, firme e riga gialla "segue Libretto", poi il nome area '_Lib_n'.
    Opera sul foglio CONTABILITA per nome (mai sul foglio attivo) e controlla tutto
    prima di toccare il documento. Le voci restano, con le sole annotazioni del SAL
    (colonne T:Z) svuotate. Ritorna la riga d'inizio dell'area (per la formula di Z2).
    Il nome area si elimina solo a righe rimosse: se la rimozione fallisce il libretto
    resta riconoscibile e l'annullamento si puo' ripetere.
    '''
    nome = '_Lib_' + str(nSal)
    oRanges = oDoc.NamedRanges
    if not oRanges.hasByName(nome):
        return None
    oSheet = oDoc.Sheets.getByName('CONTABILITA')
    area = oRanges.getByName(nome).ReferredCells.RangeAddress
    daRiga, aRiga = area.StartRow, area.EndRow

    # Fine dell'ultima voce: da qui in giu' ci sono solo firme, filler e riga di chiusura
    fine_voci = _ultima_riga_voce(oSheet, daRiga, aRiga)
    if fine_voci is None:
        raise RuntimeError(f"{nome}: nessuna voce nell'area {daRiga}-{aRiga}")

    da_eliminare = set(range(fine_voci + 1, aRiga + 1))

    # Corpo: titoli di sezione, filler e righe di chiusura pagina (vuote, stile "Ultimus_")
    dati = oSheet.getCellRangeByPosition(0, daRiga, 11, fine_voci).getDataArray()
    for i, riga in enumerate(dati):
        r = daRiga + i
        testo = str(riga[2])
        if testo in ("SICUREZZA (CALCOLO ANALITICO)", "LAVORI A MISURA") or testo.startswith("–––"):
            if oSheet.getCellByPosition(0, r).CellStyle == "Ultimus_centro_bordi_lati":
                da_eliminare.add(r)
        elif not any(str(v) for v in riga):
            if oSheet.getCellByPosition(0, r).CellStyle == "Ultimus_":
                da_eliminare.add(r)

    # Riga gialla di rinvio, sopra l'area
    if daRiga > 0 and str(oSheet.getCellByPosition(2, daRiga - 1).String).startswith("segue Libretto delle Misure"):
        da_eliminare.add(daRiga - 1)

    # Annotazioni del SAL (T:Z) sulle voci che restano
    oSheet.getCellRangeByPosition(19, daRiga, 25, fine_voci).clearContents(VALUE + STRING + FORMULA)
    oSheet.getCellRangeByPosition(0, daRiga, 25, fine_voci).clearContents(HARDATTR)
    oSheet.ungroup(area, 1)

    # Rimozione a blocchi contigui, dal basso verso l'alto (gli indici restano validi)
    righe = sorted(da_eliminare, reverse=True)
    inizio = fine = righe[0]
    for r in righe[1:]:
        if r == inizio - 1:
            inizio = r
            continue
        oSheet.Rows.removeByIndex(inizio, fine - inizio + 1)
        inizio = fine = r
    oSheet.Rows.removeByIndex(inizio, fine - inizio + 1)

    if oRanges.hasByName(nome):
        oRanges.removeByName(nome)
    oSheet.setPrintAreas(())
    try:
        DocUtils.removeDocUserDefinedAttribute(oDoc, _PREFISSO_IMPRONTA + str(nSal))
        DocUtils.removeDocUserDefinedAttribute(oDoc, _PREFISSO_IMPORTO + str(nSal))
        DocUtils.removeDocUserDefinedAttribute(oDoc, _PREFISSO_IMPORTI_VOCI + str(nSal))
        DocUtils.removeDocUserDefinedAttribute(oDoc, _PREFISSO_CORREZIONI + str(nSal))
        _sal_sbloccati(oDoc).discard(nSal)
    except Exception as _exc:
        LeenoUtils.log_errore('_rimuovi_libretto: impronta %s' % nome, _exc)
    return daRiga


def _rimuovi_nomi_area_orfani(oDoc, nSal):
    '''
    Elimina i nomi area degli atti del SAL n.nSal il cui foglio non esiste piu'
    (e '_SAL_FINALE' se manca il foglio SAL): resterebbero come riferimenti #REF!.
    Un nome il cui foglio c'e' ancora non si tocca: indica righe da rimuovere.
    '''
    oRanges = oDoc.NamedRanges
    per_foglio = {'CONTABILITA': '_Lib_' + str(nSal), 'Registro': '_Reg_' + str(nSal),
                  'SAL': '_SAL_' + str(nSal), 'CdP': '_CdP_' + str(nSal)}
    for foglio, nome in per_foglio.items():
        if not oDoc.Sheets.hasByName(foglio) and oRanges.hasByName(nome):
            oRanges.removeByName(nome)
    if not oDoc.Sheets.hasByName('SAL') and oRanges.hasByName('_SAL_FINALE'):
        oRanges.removeByName('_SAL_FINALE')


def _annulla_ultimo_sal_core(oDoc, indicator=None, listaSal=None, rigenera_cdp=True):
    '''
    Logica core per annullare l'ultimo SAL.
    Usata da MENU_AnnullaAttiContabili e MENU_AnnullaTuttiAttiContabili.
    Se rigenera_cdp=False, non rigenera il CdP del SAL precedente.
    Restituisce la lista delle fasi non completate (vuota se tutto e' andato a buon fine).
    Il blocco del CdP annullato viene rimosso dal foglio CdP (o l'intero foglio se e' l'ultimo SAL).
    '''
    if listaSal is None:
        listaSal = ultimo_sal()
    if not listaSal:
        return []
    errori = []

    oRanges = oDoc.NamedRanges
    nSal_str = listaSal[-1]

    # Il blocco CdP viene rimosso al punto 2 tramite il suo nome area '_CdP_n':
    # il nome area non va eliminato prima e le celle non vanno svuotate cercando
    # le etichette dall'alto del foglio, perche' colpirebbe il primo blocco.

    # 1. Elimina libretto (CONTABILITA): voci conservate, titoli, filler, firme e nome area rimossi
    try:
        daRiga = _rimuovi_libretto(oDoc, nSal_str)
        if daRiga is not None:
            # Ripristino prossimo SAL (Z2)
            oSheet = oDoc.Sheets.getByName('CONTABILITA')
            oSheet.getCellRangeByName('Z2').Formula = (
                "=$P$2-SUBTOTAL(9;$P$2:$P$" + str(daRiga - 1) + ")"
            )
    except Exception as _exc:
        errori.append('eliminazione del libretto in CONTABILITA')
        LeenoUtils.log_errore('annulla SAL: eliminazione libretto', _exc)

    # 1b. Il SAL FINALE dipende da tutti i SAL: va rimosso insieme all'ultimo
    try:
        _rimuovi_sal_finale(oDoc)
    except Exception as _exc:
        errori.append('eliminazione del SAL finale')
        LeenoUtils.log_errore('annulla SAL: eliminazione SAL finale', _exc)

    # 2. Elimina Registro, SAL, CdP (fogli interi se ultimo SAL rimasto)
    try:
        fogli_da_eliminare = []
        if len(listaSal) == 1:
            fogli_da_eliminare = ['Registro', 'SAL', 'CdP']

        prefissi_aree = {'Registro': '_Reg_', 'SAL': '_SAL_', 'CdP': '_CdP_'}
        for el in fogli_da_eliminare:
            if oDoc.Sheets.hasByName(el):
                oDoc.Sheets.removeByName(el)
            # Il nome area del foglio eliminato resterebbe orfano (#REF!)
            nome_el = prefissi_aree[el] + nSal_str
            if oRanges.hasByName(nome_el):
                oRanges.removeByName(nome_el)

        if len(listaSal) > 1:
            # Registro
            if oDoc.Sheets.hasByName('Registro'):
                oSheet_R = oDoc.Sheets.getByName('Registro')
                nome_reg = "_Reg_" + nSal_str
                if oRanges.hasByName(nome_reg):
                    oNR_R = oRanges.getByName(nome_reg).ReferredCells.RangeAddress
                    oSheet_R.ungroup(oNR_R, 1)
                    oSheet_R.Rows.removeByIndex(oNR_R.StartRow - 1, oNR_R.EndRow - oNR_R.StartRow + 2)
                    oRanges.removeByName(nome_reg)

            # SAL
            if oDoc.Sheets.hasByName('SAL'):
                oSheet_S = oDoc.Sheets.getByName('SAL')
                nome_sal = "_SAL_" + nSal_str
                if oRanges.hasByName(nome_sal):
                    oNR_S = oRanges.getByName(nome_sal).ReferredCells.RangeAddress
                    oSheet_S.ungroup(oNR_S, 1)
                    oSheet_S.Rows.removeByIndex(oNR_S.StartRow - 1, oNR_S.EndRow - oNR_S.StartRow + 2)
                    oRanges.removeByName(nome_sal)

            # CdP
            _rimuovi_blocco_cdp(oDoc, nSal_str)
    except Exception as _exc:
        errori.append('eliminazione di Registro, SAL e CdP')
        LeenoUtils.log_errore('annulla SAL: eliminazione Registro, SAL, CdP', _exc)

    try:
        _rimuovi_nomi_area_orfani(oDoc, nSal_str)
    except Exception as _exc:
        errori.append('eliminazione dei nomi area residui')
        LeenoUtils.log_errore('annulla SAL: nomi area residui', _exc)

    # 3. Pulizia SITUAZIONE CONTABILE in S2
    try:
        oS2 = oDoc.getSheets().getByName('S2')
        markerS2 = SheetUtils.uFindString("SITUAZIONE CONTABILE", oS2)
        yS2, xS2 = markerS2[0], markerS2[1]
        nSalDel = int(nSal_str)
        col_del = yS2 + nSalDel
        oS2.getCellRangeByPosition(col_del, xS2 + 1, col_del, xS2 + 25).clearContents(
            VALUE + DATETIME + STRING + FORMULA)
    except Exception as _exc:
        errori.append('pulizia della situazione contabile in S2')
        LeenoUtils.log_errore('annulla SAL: pulizia S2', _exc)

    # 4. Finalizzazione: aggiornamento UI e rigenerazione CdP precedente
    try:
        # Z3 e altezze sono di CONTABILITA, qualunque sia il foglio attivo
        oSheet = oDoc.Sheets.getByName('CONTABILITA')
        # Aggiorna il numero dell'ultimo SAL in Z3 (se rimasti SAL)
        nuova_lista = ultimo_sal()
        if nuova_lista:
            n_ultimo = nuova_lista[-1]
            oSheet.getCellRangeByName('Z3').String = n_ultimo
            # Rigenera il CdP per l'ultimo SAL rimasto
            if rigenera_cdp:
                # Il blocco dell'ultimo CdP rimasto e' consolidato (valori): lo si
                # sostituisce con uno nuovo generato dal template nella stessa posizione
                if int(n_ultimo) > 1:
                    _rimuovi_blocco_cdp(oDoc, n_ultimo)
                GeneraCdP(oDoc, nSal=int(n_ultimo), silent=True)
        else:
            oSheet.getCellRangeByName('Z3').String = ''
            SheetUtils.visualizza_PageBreak(False)

        oSheet.Rows.OptimalHeight = True
    except Exception as _exc:
        errori.append('aggiornamento finale (Z3, rigenerazione CdP)')
        LeenoUtils.log_errore('annulla SAL: finalizzazione', _exc)
    PL.GotoSheet('CONTABILITA')
    return errori


# ###############################################################

def generaContabilita(oDoc):
    '''
    Mostra il foglio di contabilità, se presente
    Altrimenti lo genera importandolo dal template Computo_LeenO.ods
    '''
    oSheet = None
    if oDoc.Sheets.hasByName('S1'):
        oDoc.Sheets.getByName('S1').getCellByPosition(7, 327).Value = 1
        if oDoc.Sheets.hasByName('CONTABILITA'):
            oSheet = oDoc.Sheets.getByName('CONTABILITA')
        else:
            # Costruisce il percorso del template
            template_path = uno.fileUrlToSystemPath(PL.LeenO_path() + '/template/leeno/Computo_LeenO.ods')
            
            # Carica il template in modalità nascosta
            oTemplate = None
            imported = False
            try:
                oTemplate = DocUtils.loadDocument(template_path, Hidden=True)
                if oTemplate:
                    # Determina la posizione di inserimento
                    pos = 5
                    if oDoc.Sheets.hasByName('VARIANTE'):
                        pos = oDoc.Sheets.getByName('VARIANTE').getRangeAddress().Sheet + 1
                    elif oDoc.Sheets.hasByName('COMPUTO'):
                        pos = oDoc.Sheets.getByName('COMPUTO').getRangeAddress().Sheet + 1
                    
                    oDoc.getSheets().importSheet(oTemplate, 'CONTABILITA', pos)
                    oSheet = oDoc.Sheets.getByName('CONTABILITA')
                    imported = True
            except Exception:
                pass
            finally:
                if oTemplate:
                    try:
                        oTemplate.close(True)
                    except Exception:
                        pass
            
            # Fallback se l'importazione fallisce
            if not imported:
                oDoc.getSheets().insertNewByName('CONTABILITA', 5)
                oSheet = oDoc.Sheets.getByName('CONTABILITA')
                insertVoceContabilita(oSheet, 0)

            LeenoEvents.assegna()
            LeenoSheetUtils.ScriviNomeDocumentoPrincipaleInFoglio(oSheet)

    return oSheet

########################################################################
# CONTABILITA ## CONTABILITA ## CONTABILITA ## CONTABILITA ## CONTABILITA #


def attiva_contabilita():
    '''
    Se presenti, attiva e visualizza le tabelle di contabilità
    @@@ MODIFICA IN CORSO CON 'LeenoContab.generaContabilita'
    '''
    PL.chiudi_dialoghi()
    oDoc = LeenoUtils.getDocument()
    if oDoc.Sheets.hasByName('S1'):
        oDoc.Sheets.getByName('S1').getCellByPosition(7, 327).Value = 1
        if oDoc.Sheets.hasByName('CONTABILITA'):
            for el in ('Registro', 'SAL', 'CONTABILITA'):
                if oDoc.Sheets.hasByName(el):
                    PL.GotoSheet(el)
        else:
            generaContabilita(oDoc)
            PL.GotoSheet('CONTABILITA')
            PL._gotoCella(0, 2)
        PL.GotoSheet('CONTABILITA')
    LeenoBasicBridge.ScriviNomeDocumentoPrincipale()
    LeenoEvents.assegna()
########################################################################

@LeenoUtils.no_refresh
def partita(testo):
    '''
    Aggiunge/detrae rigo di PARTITA PROVVISORIA
    '''
    oDoc = LeenoUtils.getDocument()
    oSheet = oDoc.CurrentController.ActiveSheet
    if oSheet.Name != "CONTABILITA":
        return
    x = PL.LeggiPosizioneCorrente()[1]
    if not sbloccaContabilita(oSheet, x):
        return
    if oSheet.getCellByPosition(0, x).CellStyle == 'comp 10 s_R':
        if oSheet.getCellByPosition(2, x).Type.value != 'EMPTY':
            PL.Copia_riga_Ent()
            x += 1
        oSheet.getCellByPosition(2, x).String = testo
        oSheet.getCellRangeByPosition(2, x, 8, x).CellBackColor = 16777113
        PL._gotoCella(5, x)


def MENU_partita_aggiungi():
    '''
    wrap di 'PARTITA PROVVISORIA'
    '''
    partita('PARTITA PROVVISORIA')


def MENU_partita_detrai():
    '''
    wrap di 'DETRAE PARTITA PROVVISORIA'
    '''
    is_ctrl, is_shift = PL.GetModifiers()
    if is_ctrl:
        count, inserted_rows = annulla_partite_provvisorie_sospese()
        if inserted_rows:
            oDoc = LeenoUtils.getDocument()
            oSheet = oDoc.getSheets().getByName('CONTABILITA')
            for sr in inserted_rows:
                LeenoSheetUtils.adattaAltezzaRiga(oSheet, all=False, lrow=sr)
    else:
        partita('SI DETRAE PARTITA PROVVISORIA')


def annulla_partite_provvisorie_sospese():
    '''
    Individua e annulla le partite provvisorie ancora sospese in CONTABILITA.
    Returns:
        tuple: (int: Numero di partite provvisorie sospese annullate, list: Righe di inizio delle voci inserite).
    '''
    oDoc = LeenoUtils.getDocument()
    try:
        oSheet = oDoc.getSheets().getByName('CONTABILITA')
    except Exception:
        return 0, []

    lastRow = LeenoSheetUtils.cercaUltimaVoce(oSheet) + 1
    if lastRow <= 1:
        return 0, []

    is_protected = oSheet.isProtected()
    if is_protected:
        oSheet.unprotect("")

    try:
        provisional_items = []
        storno_items = []

        for n in range(0, lastRow):
            cell_style = oSheet.getCellByPosition(0, n).CellStyle
            if cell_style in ('Comp Start Attributo', 'Comp Start Attributo_R'):
                sStRange = LeenoComputo.circoscriveVoceComputo(oSheet, n)
                if not sStRange:
                    continue
                sopra = sStRange.RangeAddress.StartRow
                sotto = sStRange.RangeAddress.EndRow

                num = oSheet.getCellByPosition(0, sopra + 1).String.strip()
                cod = oSheet.getCellByPosition(1, sopra + 1).String.strip()

                has_partita = False
                has_detrae = False
                partita_qty = 0.0
                storno_qty = 0.0
                ref_num = None

                for m in range(sopra + 2, max(sopra + 2, sotto)):
                    if m >= sotto:
                        break
                    cell_str = oSheet.getCellByPosition(2, m).String.upper()
                    m_val = oSheet.getCellByPosition(9, m).Value

                    if "PARTITA PROVVISORIA" in cell_str or "PARTITA IN CONTO PROVVISORIO" in cell_str:
                        if "DETRAE" in cell_str:
                            has_detrae = True
                            storno_qty += abs(m_val)
                        else:
                            has_partita = True
                            partita_qty += m_val
                    elif "DETRAE" in cell_str:
                        has_detrae = True
                        storno_qty += abs(m_val)

                    if "- VEDI VOCE N." in cell_str:
                        try:
                            ref_part = cell_str.split("- VEDI VOCE N.")[1].split()[0]
                            ref_num = ref_part.rstrip('.-;,')
                        except Exception:
                            pass

                total_item_qty = oSheet.getCellByPosition(9, sotto).Value

                if has_partita and not has_detrae:
                    qty = partita_qty if partita_qty != 0.0 else total_item_qty
                    provisional_items.append({
                        'SR': sopra,
                        'ER': sotto,
                        'num': num,
                        'cod': cod,
                        'Q_orig': qty,
                        'Q_stornata': 0.0
                    })
                elif has_detrae:
                    qty = storno_qty if storno_qty != 0.0 else abs(total_item_qty)
                    storno_items.append({
                        'SR': sopra,
                        'ER': sotto,
                        'num': num,
                        'cod': cod,
                        'Q_storno': qty,
                        'ref_num': ref_num,
                        'used_Q': 0.0
                    })

        # Corrispondenza storni -> partite provvisorie
        # Passaggio 1: Riferimento esplicito via vedi_voce (ref_num)
        for s_item in storno_items:
            if s_item['ref_num']:
                for p_item in provisional_items:
                    if p_item['num'] == s_item['ref_num'] and p_item['cod'] == s_item['cod']:
                        rem_storno = s_item['Q_storno'] - s_item['used_Q']
                        rem_prov = p_item['Q_orig'] - p_item['Q_stornata']
                        if rem_storno > 1e-4 and rem_prov > 1e-4:
                            offset = min(rem_storno, rem_prov)
                            p_item['Q_stornata'] += offset
                            s_item['used_Q'] += offset

        # Passaggio 2: Corrispondenza per codice tra storni rimanenti e partite provvisorie precedenti
        for s_item in storno_items:
            rem_storno = s_item['Q_storno'] - s_item['used_Q']
            if rem_storno > 1e-4:
                for p_item in provisional_items:
                    if p_item['SR'] < s_item['SR'] and p_item['cod'] == s_item['cod']:
                        rem_prov = p_item['Q_orig'] - p_item['Q_stornata']
                        if rem_prov > 1e-4:
                            offset = min(rem_storno, rem_prov)
                            p_item['Q_stornata'] += offset
                            s_item['used_Q'] += offset
                            rem_storno -= offset
                            if rem_storno <= 1e-4:
                                break

        suspended_items = [p for p in provisional_items if (p['Q_orig'] - p['Q_stornata']) > 1e-4]
        if not suspended_items:
            return 0, []

        # Raggruppa le partite provvisorie sospese per codice di prezzo
        suspended_by_cod = {}
        for p in suspended_items:
            cod = p['cod']
            if cod not in suspended_by_cod:
                suspended_by_cod[cod] = []
            suspended_by_cod[cod].append(p)

        stili_contab = LeenoGlobals.getGlobalVar('stili_contab') + LeenoGlobals.getGlobalVar('stili_cat')

        # Determina la posizione corrente per l'inserimento subito dopo la voce corrente
        try:
            insert_pos = PL.LeggiPosizioneCorrente()[1]
        except Exception:
            insert_pos = LeenoSheetUtils.cercaUltimaVoce(oSheet)

        inserted_rows = []
        for cod, p_list in suspended_by_cod.items():
            stile = oSheet.getCellByPosition(0, insert_pos).CellStyle
            if stile in stili_contab:
                target_row = LeenoSheetUtils.prossimaVoce(oSheet, insert_pos)
            else:
                target_row = insert_pos

            insertVoceContabilita(lrow=insert_pos, arg=1, cod=cod)

            sStRange_new = LeenoComputo.circoscriveVoceComputo(oSheet, target_row)
            if not sStRange_new:
                sStRange_new = LeenoComputo.circoscriveVoceComputo(oSheet, LeenoSheetUtils.cercaUltimaVoce(oSheet))
            if not sStRange_new:
                continue
            new_SR = sStRange_new.RangeAddress.StartRow
            inserted_rows.append(new_SR)

            # Prima riga di misura: intestazione DETRAE PARTITA PROVVISORIA
            r1 = new_SR + 2
            oSheet.getCellByPosition(2, r1).String = "DETRAE PARTITA PROVVISORIA"
            oSheet.getCellRangeByPosition(2, r1, 8, r1).CellBackColor = 16777113

            r_curr = r1
            for p_item in p_list:
                Q_residual = p_item['Q_orig'] - p_item['Q_stornata']

                # Inserisce una nuova riga di misurazione per il riferimento vedi_voce
                PL.Copia_riga_Ent(num_righe=1, target_row=r_curr)
                r_curr += 1

                PL.vedi_voce_xpwe(oSheet, r_curr, p_item['SR'])

                if abs(Q_residual - p_item['Q_orig']) >= 1e-4:
                    oSheet.getCellByPosition(4, r_curr).Value = Q_residual

                LeenoSheetUtils.invertiUnSegno(oSheet, r_curr)

            LeenoSheetUtils.adattaAltezzaRiga(oSheet, all=False, lrow=new_SR)
            sStRange_after = LeenoComputo.circoscriveVoceComputo(oSheet, new_SR)
            if sStRange_after:
                start_R = sStRange_after.RangeAddress.StartRow
                end_R = sStRange_after.RangeAddress.EndRow
                for r in range(start_R, end_R + 1):
                    try:
                        oSheet.getRows().getByIndex(r).OptimalHeight = True
                    except Exception as _exc:
                        LeenoUtils.log_errore('annulla partite: ottimizzazione altezza riga', _exc)
                insert_pos = end_R

        PL.numera_voci(oSheet)
        return len(suspended_items), inserted_rows
    finally:
        if is_protected:
            oSheet.protect("")


@LeenoUtils.release_ram
@with_undo("Annulla Partite Provvisorie Sospese")
def MENU_annulla_partite_provvisorie():
    '''
    Individua e annulla le partite provvisorie sospese.
    '''
    PL.chiudi_dialoghi()
    with LeenoUtils.no_refresh_context():
        count, inserted_rows = annulla_partite_provvisorie_sospese()
    
    if inserted_rows:
        oDoc = LeenoUtils.getDocument()
        oSheet = oDoc.getSheets().getByName('CONTABILITA')
        for sr in inserted_rows:
            LeenoSheetUtils.adattaAltezzaRiga(oSheet, all=False, lrow=sr)

    if count > 0:
        Dialogs.NotifyDialog(Title="Partite Provvisorie", Text=f"Annullate {count} partite provvisorie sospese.")
    else:
        Dialogs.NotifyDialog(Title="Partite Provvisorie", Text="Nessuna partita provvisoria sospesa da annullare.")


########################################################################
def struttura_CONTAB():
    '''
    Visualizza in modalità struttura i documenti contabili
    '''
    oDoc = LeenoUtils.getDocument()
    oSheet = oDoc.CurrentController.ActiveSheet
    PL.struttura_off()
    is_ctrl, is_shift = PL.GetModifiers()

    force_color_level = -1
    if is_ctrl and is_shift:
        force_color_level = 2 # Sotto Categoria
    elif is_ctrl:
        force_color_level = 0 # Super Categoria
    elif is_shift:
        force_color_level = 1 # Categoria

    # CTRL in CONTABILITA: le righe 'uuuuu' restano visibili
    solo_super = force_color_level == 0 and oSheet.Name == 'CONTABILITA'

    if force_color_level != -1:
        for n in range(0, 4):
            # PL.applica_livelli(n, vedi=False, force_color_level=force_color_level)
            PL.applica_livelli(n, vedi=False,
                               stili_esclusi=('uuuuu',) if solo_super else ())

    oRanges = oDoc.NamedRanges

    if oSheet.Name == 'CONTABILITA':
        pref = "_Lib_"
        y = 3
        LeenoSheetUtils.raggruppa_colonne_contabilita(oSheet)
        if solo_super:
            # le aree _Lib_n non vanno chiuse: nasconderebbero titoli e righe 'uuuuu'
            return
        if not oDoc.NamedRanges.hasByName("_Lib_1"):
            PL.struttura_ComputoM()
    elif oSheet.Name == 'Registro':
        pref = "_Reg_"
        y = 1
    elif oSheet.Name == 'SAL':
        pref = "_SAL_"
        y = 1
    for i in range(1, 50):
        try:
            oRange=oRanges.getByName(pref + str(i)).ReferredCells.RangeAddress
            # ~oSheet.ungroup(oRange, 1)
            oSheet.group(oRange, 1)
            oSheet.getCellRangeByPosition(0, oRange.StartRow,
                11, oRange.EndRow).Rows.IsVisible = False
        except Exception:
            try:
                oSheet.getCellRangeByPosition(0, oRange.StartRow,
                    11, oRange.EndRow).Rows.IsVisible = True
                PL._gotoCella(0, oRange.StartRow -1)
                oDoc.CurrentController.setFirstVisibleRow(y)
            except Exception as _exc:
                LeenoUtils.log_errore('struttura_CONTAB: ripristino visibilita righe', _exc)
            return

def aggiorna_S2_libretto(oDoc, nSal, aVoce, nPag):
    '''
    Aggiorna specificamente i dati del Libretto nel foglio Situazione Contabile.
    Sincronizza: Numero SAL, Data, Ultima Voce e Ultima Pagina.
    '''
    try:
        oS2 = oDoc.getSheets().getByName('S2')

        # 1. Trovo la colonna corretta (nSal)
        # Assumendo che il titolo "SITUAZIONE CONTABILE" sia in colonna A (0)
        # Il SAL 1 sarà in colonna B (1), il SAL 2 in colonna C (2), ecc.
        col_sal = nSal

        # 2. Aggiorno l'intestazione del SAL (Righe fisse in alto come da immagine)
        # Riferimenti basati sull'immagine: Riga 2 (SAL n.), Riga 3 (A tutto il)
        oS2.getCellByPosition(col_sal, 1).Value = nSal
        # Conversione data corretta per LibreOffice
        oS2.getCellByPosition(col_sal, 2).Value = data_atti().toordinal() - 693594

        # 3. Aggiorno i riferimenti a fondo pagina tramite ricerca etichette
        # Questo rende il codice immune all'inserimento di nuove righe nel foglio S2
        mappa_celle = {
            "Ultima voce registrata n.": aVoce,
            "Ultima pagina libretto n.": nPag
        }

        for etichetta, valore in mappa_celle.items():
            # Cerchiamo l'etichetta nella colonna A (0)
            pos = SheetUtils.uFindStringCol(etichetta, 0, oS2)
            if pos:
                riga = int(pos)
                oS2.getCellByPosition(col_sal, riga).Value = valore

    except Exception as e:
        # Usiamo il gestore errori centralizzato di LeenoDispatcher
        handle_exception(e)





def _voce_successiva(oSheet, lrow):
    '''
    Come prossimaVoce, ma avanza sempre: su una riga di stile non previsto
    prossimaVoce restituisce la riga stessa e il chiamante resterebbe in ciclo.
    '''
    nuova = LeenoSheetUtils.prossimaVoce(oSheet, lrow, saltaCat=True)
    if nuova > lrow:
        return nuova
    LeenoUtils.log_errore('Libretto: riga %d non riconosciuta, saltata' % (lrow + 1))
    return lrow + 1


def _raccogli_voci_sal(oSheet, r_start, r_end):
    '''
    Raccoglie le voci di CONTABILITA tra le righe r_start e r_end (cumulative,
    incluse quelle gia' registrate nei libretti precedenti).
    Ritorna (voci lavori, voci sicurezza analitica VDS_).
    '''
    SAL = []
    SAL_VDS = []
    c_i = r_start
    voci_coll = set()
    while c_i <= r_end:
        resp = LeenoComputo.datiVoceComputo(oSheet, c_i)
        if resp:
            d_v = resp[1]
            num_v = str(d_v[0]).strip()
            if num_v not in voci_coll:
                if 'VDS_' in str(d_v[1]):
                    SAL_VDS.append(d_v)
                else:
                    SAL.append(d_v)
                voci_coll.add(num_v)
        c_i = _voce_successiva(oSheet, c_i)
    return SAL, SAL_VDS


def _aggrega_dati_sal(SAL, SAL_VDS):
    '''
    Raggruppa per articolo le voci raccolte e numera in sequenza da 1.
    Ritorna (datiSAL, datiSAL_VDS, totale sicurezza analitica, totale manodopera).
    '''
    tot_sic = sum([float(el[6]) for el in SAL_VDS if el[6]])
    tot_mdo = sum([float(el[8]) for el in SAL if el[8]]) + sum([float(el[8]) for el in SAL_VDS if el[8]])

    def raggruppa_voci(dati_lista):
        """Raggruppa le voci per articolo sommando quantita' e importi."""
        gruppi_quant = defaultdict(float)
        gruppi_importo = defaultdict(float)
        gruppo_dati = {}

        for i, row in enumerate(dati_lista):
            art = str(row[1]).strip()
            if not art or art == "LAVORI":
                continue

            q = float(row[4]) if row[4] else 0.0
            imp = float(row[6]) if row[6] else 0.0

            if q == 0.0 and imp == 0.0:
                continue

            gruppi_quant[art] += q
            gruppi_importo[art] += imp
            if art not in gruppo_dati:
                gruppo_dati[art] = [row[2], row[3], float(row[5]), i]

        res_list = []
        for art in sorted(gruppo_dati.keys()):
            desc, um, prezzo, _ = gruppo_dati[art]
            res_list.append([art, desc, um, gruppi_quant[art], prezzo, gruppi_importo[art]])
        return res_list

    n_ord_global = 1
    datiSAL = []
    for art, desc, um, quant, prezzo, importo in raggruppa_voci(SAL):
        datiSAL.append([f"{n_ord_global}\n{art}", desc, um, quant, prezzo, importo])
        n_ord_global += 1

    datiSAL_VDS = []
    for art, desc, um, quant, prezzo, importo in raggruppa_voci(SAL_VDS):
        datiSAL_VDS.append([f"{n_ord_global}\n{art}", desc, um, quant, prezzo, importo])
        n_ord_global += 1

    return datiSAL, datiSAL_VDS, tot_sic, tot_mdo


_ATTR_DETTAGLIO_SAL = 'Dettaglio_Misure_SAL'


def _dettaglio_scelto_sal(oDoc):
    '''
    Scelta sul dettaglio delle misure fatta al SAL n.1: '1', '0' o None se non salvata.
    Nei documenti con SAL e senza scelta salvata la deduce dalla presenza del
    separatore (\u25ba) nelle descrizioni delle voci registrate.
    '''
    scelta = DocUtils.getDocUserDefinedAttribute(oDoc, _ATTR_DETTAGLIO_SAL)
    if scelta in ('0', '1'):
        return scelta
    try:
        oSheet = oDoc.Sheets.getByName('CONTABILITA')
        for _n, da, a in intervalli_registrati(oSheet, oDoc, tutti=True):
            testi = oSheet.getCellRangeByPosition(2, da, 2, a).getDataArray()
            if any(' \u25ba' in str(r[0]) for r in testi):
                return '1'
        return '0' if intervalli_registrati(oSheet, oDoc, tutti=True) else None
    except Exception as _exc:
        LeenoUtils.log_errore('_dettaglio_scelto_sal', _exc)
        return None


def _dettaglio_scelta_emissione(oDoc, nSal):
    '''
    Scelta sul dettaglio delle misure per l'emissione di un SAL: '1', '0' oppure None se
    l'utente annulla. Al SAL n.1 chiede (Si / No / Annulla, predefinito il valore corrente
    di cfg dettaglio), la salva nel documento e la scrive in cfg; ai SAL successivi la
    eredita, senza toccare cfg. Va applicata alle sole misure coinvolte nel SAL.
    '''
    if nSal == 1:
        res = Dialogs.YesNoCancelDialog(
            IconType='question',
            Title='Dettaglio delle misure',
            Text=("Emissione del primo SAL.\n\n"
                  "Vuoi mostrare il dettaglio delle misure nelle descrizioni delle voci "
                  "(es. \u25ba(2+2)*5)?\n\n"
                  "La scelta vale per le misure di ogni SAL emesso, anche successivo. "
                  "Le voci di un SAL registrato non vengono piu' modificate."),
            Default='yes' if PL.cfg.read('Generale', 'dettaglio') == '1' else 'no')
        if res == 2:
            return None
        scelta = '1' if res == 1 else '0'
        PL.cfg.write('Generale', 'dettaglio', scelta)
    else:
        scelta = _dettaglio_scelto_sal(oDoc)
        if scelta is None:
            scelta = PL.cfg.read('Generale', 'dettaglio')
    DocUtils.setDocUserDefinedAttribute(oDoc, _ATTR_DETTAGLIO_SAL, scelta)
    return scelta


def GeneraLibretto(oDoc):
    '''
    CONTABILITA' - Genera il Libretto delle Misure.
    Include gestione analitica VDS, firme, riempimento pagina e marcatura.
    '''
    PL.chiudi_dialoghi()
    oSheet = oDoc.CurrentController.ActiveSheet
    if oSheet.Name != 'CONTABILITA':
        return

    PL.numera_voci()
    oRanges = oDoc.NamedRanges

    # 1. IDENTIFICAZIONE NUMERO NUOVO SAL
    nSal = 1
    for i in reversed(range(1, 50)):
        if oRanges.hasByName("_Lib_" + str(i)):
            nSal = i + 1
            break

    scelta_dettaglio = _dettaglio_scelta_emissione(oDoc, nSal)
    if scelta_dettaglio is None:
        return

    # --- DETERMINAZIONE PAGINA DI PARTENZA ---
    oS2 = oDoc.getSheets().getByName('S2')
    markerS2 = SheetUtils.uFindString("SITUAZIONE CONTABILE", oS2)
    yS2, xS2 = markerS2[0], markerS2[1]

    if nSal == 1:
        start_nPage = 0
    else:
        last_sal_page = oS2.getCellByPosition(yS2 + (nSal - 1), xS2 + 25).Value
        start_nPage = int(last_sal_page) + 1

    # 2. SUGGERIMENTO INTERVALLO VOCI (daVoce / aVoce)
    daVoceSuggerita = 1
    libretti = SheetUtils.sStrColtoList('segue Libretto delle Misure n.', 2, oSheet, start=2)
    try:
        daVoceSuggerita = int(oSheet.getCellByPosition(2, libretti[-1]).String.split('÷')[1]) + 1
    except:
        daVoceSuggerita = 1

    dialogo = PL.oDialog1
    daVoce = dialogo.getControl('da_voce').Text


    try:
        lrow_start = int(SheetUtils.uFindStringCol(daVoce, 0, oSheet))
    except: return

    sStRange_start = LeenoComputo.circoscriveVoceComputo(oSheet, lrow_start)
    primariga = sStRange_start.RangeAddress.StartRow

    for _ in range(1, 10):
        if primariga > 0 and oSheet.getCellByPosition(0, primariga - 1).CellStyle in ('Livello-0-scritta', 'Livello-1-scritta', 'livello2 valuta'):
            primariga -= 1

    last_row_contab = LeenoSheetUtils.cercaUltimaVoce(oSheet)
    aVoceMassima = 0
    for el in reversed(range(3, last_row_contab + 1)):
        s_val = oSheet.getCellByPosition(0, el).String.strip()
        if s_val.isdigit():
            aVoceMassima = int(s_val)
            break

    aVoce = dialogo.getControl('a_voce').Text
    if not aVoce or int(aVoce) < int(daVoce): return

    try:
        lrow_end = int(SheetUtils.uFindStringCol(aVoce, 0, oSheet))
    except: return
    ultimariga = LeenoComputo.circoscriveVoceComputo(oSheet, lrow_end).RangeAddress.EndRow

    # Dettaglio delle misure solo per le voci coinvolte, prima di registrare area e impronta
    PL.dettaglio_misure(1 if scelta_dettaglio == '1' else 0, primariga, ultimariga)

    # --- RACCOLTA DATI CUMULATIVA PER IL SAL ---
    # Cerchiamo la riga della prima voce assoluta (1)
    try:
        if oRanges.hasByName("_Lib_1"):
            r_start_abs = oRanges.getByName("_Lib_1").ReferredCells.RangeAddress.StartRow
        else:
            r_start_abs = int(SheetUtils.uFindStringCol("1", 0, oSheet, equal=1))
    except:
        r_start_abs = primariga

    SAL, SAL_VDS = _raccogli_voci_sal(oSheet, r_start_abs, ultimariga)

    # Eseguiamo l'adattamento delle altezze prima del calcolo dei filler
    # per avere coordinate Y corrette
    PL.comando('CalculateHard')
    LeenoSheetUtils.adattaAltezzaRiga(oSheet)
    PL.comando('CalculateHard')

    last_hard_break_y = 0.0
    if nSal > 1:
        # Per i SAL successivi al primo, il punto zero è l'inizio della sezione
        last_hard_break_y = oSheet.getCellByPosition(0, primariga).Position.Y

    voci_elaborate = set() # Per evitare duplicazioni durante gli shift di riga
    curr_i = primariga
    current_section_type = None

    while curr_i <= ultimariga:
        # In questo loop gestiamo solo la formattazione del Libretto (Titoli e Filler)
        res = LeenoComputo.datiVoceComputo(oSheet, curr_i)
        if res is None:
            curr_i += 1
            continue

        num_voce = str(res[1][0]).strip()
        if num_voce in voci_elaborate:
            curr_i = _voce_successiva(oSheet, curr_i)
            continue
        voci_elaborate.add(num_voce)

        datiVoce = res[1]
        is_vds = 'VDS_' in str(datiVoce[1])
        voce_type = 'VDS' if is_vds else 'LAVORI'

        # Inserimento titoli di sezione (logica Registro)
        if voce_type != current_section_type:
            # Riempimento pagina e salto (solo se non è il primo titolo del blocco)
            if current_section_type is not None:
                # 1. Calcolo filler per finire la pagina
                PL.comando('CalculateHard')
                h_pagina_std = 25510 # Altezza Libretto
                oCellPrev = oSheet.getCellByPosition(2, curr_i - 1)
                y_pos = oCellPrev.Position.Y
                h_prev = oSheet.getRows().getByIndex(curr_i - 1).Height

                # Calcola spazio partendo dalla FINE della riga precedente
                current_y = y_pos + h_prev

                # Calcolo relatvo all'ultimo Hard Break
                dist_from_break = current_y - last_hard_break_y
                ingombro_pag = dist_from_break % h_pagina_std

                spazio_da_coprire = h_pagina_std - ingombro_pag - 1500 # margine sicuro (1.5 cm)

                if spazio_da_coprire > 1000 and (ingombro_pag > 3000):
                    num_righe_filler = int(spazio_da_coprire // 500)

                    # Inserimento batch filler
                    oSheet.getRows().insertByIndex(curr_i, num_righe_filler)
                    oFRange = oSheet.getCellRangeByPosition(0, curr_i, 32, curr_i + num_righe_filler - 1)
                    oFRange.CellStyle = "Ultimus_centro_bordi_lati"
                    oFRange.Rows.Height = 500

                    filler_text = "––––––––––––––––––––––––––––––"
                    oFTextRange = oSheet.getCellRangeByPosition(2, curr_i, 2, curr_i + num_righe_filler - 1)
                    oFTextRange.setDataArray(tuple((filler_text,) for _ in range(num_righe_filler)))

                    curr_i += num_righe_filler
                    ultimariga += num_righe_filler

                    # Riga finale di chiusura pagina (senza tratteggio, stile "Ultimus_")
                    oSheet.getRows().insertByIndex(curr_i, 1)
                    oEndRange = oSheet.getCellRangeByPosition(0, curr_i, 32, curr_i)
                    oEndRange.CellStyle = "Ultimus_"
                    oEndRange.Rows.Height = 500
                    curr_i += 1
                    ultimariga += 1

                oSheet.getRows().insertByIndex(curr_i, 1)
                oSheet.getRows().getByIndex(curr_i).IsStartOfNewPage = True

                # Aggiorna il punto zero per la nuova pagina (Hard Break)
                last_hard_break_y = oSheet.getCellByPosition(0, curr_i).Position.Y
            else:
                oSheet.getRows().insertByIndex(curr_i, 1)
                if nSal > 1:
                    oSheet.getRows().getByIndex(curr_i).IsStartOfNewPage = True
                    last_hard_break_y = oSheet.getCellByPosition(0, curr_i).Position.Y
            oSheet.getCellRangeByPosition(0, curr_i, 32, curr_i).CellStyle = "Ultimus_centro_bordi_lati"
            titolo = "SICUREZZA (CALCOLO ANALITICO)" if is_vds else "LAVORI A MISURA"
            oSheet.getCellByPosition(2, curr_i).String = titolo

            current_section_type = voce_type
            curr_i += 1
            ultimariga += 1
            # Ricarichiamo i dati dopo lo shift
            res_after = LeenoComputo.datiVoceComputo(oSheet, curr_i)
            if res_after:
                datiVoce = res_after[1]

        curr_i = _voce_successiva(oSheet, curr_i)

    try:
        datiSAL, datiSAL_VDS, tot_sic, tot_mdo = _aggrega_dati_sal(SAL, SAL_VDS)

        PL.comando('DeletePrintArea')
        SheetUtils.visualizza_PageBreak()

        # Annotazione SAL e Totale
        oSheet.getCellByPosition(25, ultimariga - 1).String = f"SAL n.{nSal}"
        oSheet.getCellByPosition(25, ultimariga).Formula = f"=SUBTOTAL(9;P{primariga+1}:P{ultimariga+1})"
        oSheet.getCellByPosition(25, ultimariga).CellStyle = "comp sotto Euro 3_R"

        # 5. GESTIONE FIRME
        inizioFirme = ultimariga + 1
        fineFirme = firme_libretto(inizioFirme)

        # 6. CREAZIONE AREA NOMINALE
        nomearea = f"_Lib_{nSal}"
        area_str = f"$A${primariga + 1}:$AJ${fineFirme + 1}"
        SheetUtils.NominaArea(oDoc, "CONTABILITA", area_str, nomearea)

        # 7. RIEMPIMENTO PAGINA
        insrow()

        # Recupero parametri post-filler
        oNamedRange = oRanges.getByName(nomearea).ReferredCells.RangeAddress
        daRiga = oNamedRange.StartRow
        aRiga = oNamedRange.EndRow

        # Stili firme + filler (l'ultima riga chiude con stile "Ultimus_")
        if aRiga > inizioFirme:
            oSheet.getCellRangeByPosition(0, inizioFirme, 32, aRiga - 1).CellStyle = "Ultimus_centro_bordi_lati"
        oSheet.getCellRangeByPosition(0, aRiga, 32, aRiga).CellStyle = "Ultimus_"
        oSheet.getCellByPosition(2, inizioFirme + 1).CellStyle = "Ultimus_destra"

        # 8. IMPOSTAZIONE PAGINA (Omissis intestazioni standard)
        # ... [Qui rimangono le tue impostazioni LS.setPageStyle, header, footer] ...

        oPrintRange = oNamedRange
        oPrintRange.EndColumn = 11
        oSheet.setPrintAreas((oPrintRange,))

        # --- BUGFIX: Imposta intestazione di stampa alla riga 2 (indice 2, terza riga) ---
        oTitles = uno.createUnoStruct('com.sun.star.table.CellRangeAddress')
        oTitles.Sheet = oSheet.RangeAddress.Sheet
        oTitles.StartRow = 2
        oTitles.EndRow = 2
        oSheet.setTitleRows(oTitles)
        oSheet.setPrintTitleRows(True)

    except Exception as e:
        DLG.errore(e)
        return

    oSheet.getCellRangeByPosition(0, daRiga, 11, aRiga).CellBackColor = -1
    LeenoSheetUtils.adattaAltezzaRiga(oSheet)
    SheetUtils.visualizza_PageBreak()

    # --- 9. RIGA DI RINVIO E MARCATURA (Metodo a due passaggi) ---
    # Inseriamo prima la riga di rinvio per far sì che Calc ricalcoli i salti con essa presente
    oSheet.getRows().insertByIndex(daRiga, 1)
    aRiga += 1 # Slittamento indici dovuto all'inserimento della riga di rinvio
    primariga += 1
    ultimariga += 1

    # Forza Calc a ricalcolare i salti pagina rinfrescando la vista
    SheetUtils.visualizza_PageBreak(False)
    SheetUtils.visualizza_PageBreak(True)

    # --- 10. ANNOTAZIONE E MARCATURA IN BATCH ---
    # Estrai i salti di pagina orizzontali (righe) da Calc
    breaks = sorted([b.Position for b in oSheet.getRowPageBreaks()])

    # Preparazione dei dati per l'inserimento batch (Colonne 19, 20, 21, 22, 23)
    # 19: nSal, 20: nPag, 21: -, 22: #reg, 23: nSal

    # Recuperiamo gli stili della colonna 1 in un colpo solo per il filtraggio
    # Nota: CellStyle non si recupera in batch facilmente con DataArray,
    # ma possiamo minimizzare le chiamate.

    nPagFinale = start_nPage

    # Preparazione array per le colonne 19-23
    anno_data = [] # Conterrà liste di 5 elementi per ogni riga

    for i in range(daRiga, aRiga + 1):
        num_breaks_between = len([b for b in breaks if daRiga < b <= i])
        nPagCorrente = start_nPage + num_breaks_between

        row_data = [None] * 5 # Fallback: non sovrascrivere se non necessario

        if i == daRiga:
            # Configura riga di rinvio
            oSheet.getCellRangeByPosition(0, daRiga, 36, daRiga).CellStyle = "uuuuu"
            oSheet.getCellByPosition(2, daRiga).String = f"segue Libretto delle Misure n.{nSal} - {daVoce}÷{aVoce}"

            # Subtotale nella riga di rinvio (corretto per lo slittamento riga)
            formula_sum = f"=SUBTOTAL(9;$P${primariga + 1}:$P${ultimariga + 1})"
            for c in (15, 25):
                cell = oSheet.getCellByPosition(c, daRiga)
                cell.Formula, cell.CellStyle = formula_sum, "comp sotto Euro 3_R"

            row_data = [nSal, nPagCorrente, None, None, nSal]
        else:
            # Verifica se la riga è una riga di 'voce'
            if oSheet.getCellByPosition(1, i).CellStyle == "comp Art-EP_R":
                row_data = [nSal, nPagCorrente, None, "#reg", nSal]
                nPagFinale = nPagCorrente

        anno_data.append(tuple(row_data))

    # Scrittura batch delle annotazioni (Colonne 19-23)
    oAnnoRange = oSheet.getCellRangeByPosition(19, daRiga, 23, aRiga)
    # Filtriamo i None per non cancellare celle esistenti che non vogliamo toccare?
    # In realtà in queste colonne (T-X) solitamente non c'è altro nel libretto generato.
    # Per sicurezza, potremmo recuperare il DataArray esistente e aggiornarlo.
    current_data = list(oAnnoRange.getDataArray())
    for idx, new_row in enumerate(anno_data):
        updated_row = list(current_data[idx])
        for c_idx, val in enumerate(new_row):
            if val is not None:
                updated_row[c_idx] = val
        current_data[idx] = tuple(updated_row)

    oAnnoRange.setDataArray(tuple(current_data))

    # Scrive l'ultimo numero di pagina annotato nella riga gialla di riepilogo
    oSheet.getCellByPosition(20, daRiga).Value = nPagFinale

    # --- 11. AGGIORNAMENTO S2 ---
    oS2.getCellByPosition(yS2 + nSal, xS2 + 1).Value = nSal
    oS2.getCellByPosition(yS2 + nSal, xS2 + 2).Value = data_atti().toordinal() - 693594
    oS2.getCellByPosition(yS2 + nSal, xS2 + 24).Value = int(aVoce)
    oS2.getCellByPosition(yS2 + nSal, xS2 + 25).Value = nPagFinale

    # Protezione delle misure del SAL appena registrato (convalida STOP, foglio non protetto)
    try:
        proteggi_misure_sal(oSheet, oDoc, nSal)
        registra_impronta_sal(oSheet, oDoc, nSal)
    except Exception as _exc:
        LeenoUtils.log_errore('GeneraLibretto: protezione misure SAL %s' % nSal, _exc)

    PL._gotoCella(0, daRiga)

    # RESTITUZIONE 9 PARAMETRI
    return nSal, daVoce, aVoce, primariga + 1, aRiga + 1, datiSAL, tot_sic, tot_mdo, datiSAL_VDS



#######################################################################



def scrivi_intestazioni_fisse(oSheet, nome_foglio):
    ''' Scrive i titoli delle colonne e imposta le larghezze in base al tipo di foglio '''

    # Configurazione per il Registro
    if nome_foglio == "Registro":
        cols_config = [
            ("N. ord.\nArticolo\nData", 1600),
            ("LAVORAZIONI\nE SOMMINISTRAZIONI", 7500),
            ("Lib.\nN.", 650),
            ("Lib.\nP.", 650),
            ("U.M.", 1000),
            ("Quantità\nPositive", 1600),
            ("Quantità\nNegative", 1600),
            ("Prezzo\nunitario", 1400),
            ("Importo\ndebito", 1950),
            ("Importo\npagamento", 1950)
        ]

    # Configurazione per il SAL
    elif nome_foglio == "SAL":
        cols_config = [
            ("N. ord.\nArticolo", 1600),
            ("LAVORAZIONI\nE SOMMINISTRAZIONI", 11050),
            ("U.M.", 1500),
            ("Quantità", 1800),
            ("Prezzo\nunitario", 1400),
            ("Importo", 1900)
        ]
    else:
        return # Altri fogli non gestiti qui

    # Applicazione Intestazioni (Riga 0)
    oRangeHead = oSheet.getCellRangeByPosition(0, 0, len(cols_config) - 1, 0)
    oRangeHead.CellStyle = "comp Int_colonna_R"

    for i, (titolo, width) in enumerate(cols_config):
        oCell = oSheet.getCellByPosition(i, 0)
        oCell.String = titolo
        oCell.Columns.Width = width

    # Ottimizzazione altezza riga intestazione
    oSheet.getRows().getByIndex(0).OptimalHeight = True






def setup_foglio(oDoc, nome_foglio, dopo_di="CONTABILITA"):
    ''' Crea il foglio o lo sposta se necessario dopo 'dopo_di' '''
    sheets = oDoc.getSheets()

    # Calcolo posizione di destinazione
    try:
        anchor_idx = sheets.getByName(dopo_di).RangeAddress.Sheet
        target_pos = anchor_idx + 1
    except:
        target_pos = sheets.getCount() # mette in fondo se non trova l'ancora

    if not sheets.hasByName(nome_foglio):
        sheets.insertNewByName(nome_foglio, target_pos)
        sheet = sheets.getByName(nome_foglio)
        LeenoSettings.setPageStyle()
        scrivi_intestazioni_fisse(sheet, nome_foglio)
    else:
        # Se esiste, lo spostiamo nella posizione corretta
        sheets.moveByName(nome_foglio, target_pos)
        sheet = sheets.getByName(nome_foglio)
    return sheet




#######################################################################


def GeneraRegistro(oDoc, dati):
    '''
    REGISTRO - Genera il Registro di Contabilità mantenendo l'ordine esatto di CONTABILITA.
    Inserisce titoli di sezione quando cambia il tipo di voce (LAVORI ↔ VDS).
    '''
    # 0. Spacchettamento dei parametri
    nSal_corrente, daVoce, aVoce, p_riga, u_riga, _, tot_sic, _, datiSAL_VDS = dati

    oRegSheet = setup_foglio(oDoc, "Registro")
    oSheetContab = oDoc.Sheets.getByName("CONTABILITA")

    start_i = p_riga - 1
    end_i = u_riga - 1

    # 1. Recupero posizione di inserimento
    if nSal_corrente == 1:
        insRow = 1
    else:
        try:
            oPrevRange = oDoc.NamedRanges.getByName(f"_Reg_{nSal_corrente-1}").ReferredCells.RangeAddress
            insRow = oPrevRange.EndRow + 1
        except:
            insRow = SheetUtils.getLastUsedRow(oRegSheet) + 1

    # 2. Raccolta dati MANTENENDO L'ORDINE e marcando il tipo
    REG_DATA_ORDERED = []  # Lista di tuple: (dati_riga, is_vds)
    visti = set()

    for r in range(start_i, end_i + 1):
        res = LeenoComputo.datiVoceComputo(oSheetContab, r)
        if res is not None:
            dati_riga = res[0]  # REG tuple
            dati_sal = res[1]   # SAL tuple
            if str(dati_riga[1]).strip() == "" or str(dati_riga[4]).strip() == "":
                continue

            # Il codice articolo è in SAL[1]
            codice_articolo = str(dati_sal[1]).strip()
            riga_tuple = tuple(dati_riga)

            if riga_tuple not in visti:
                is_vds = codice_articolo.startswith("VDS_")
                REG_DATA_ORDERED.append((dati_riga, is_vds))
                visti.add(riga_tuple)

    if not REG_DATA_ORDERED:
        return True

    # 3. INTESTAZIONE GENERALE (solo una volta all'inizio)
    oRegSheet.getRows().insertByIndex(insRow, 2)
    oRegSheet.getCellRangeByPosition(0, insRow, 9, insRow).CellStyle = "uuuuu"
    oRegSheet.getCellByPosition(1, insRow).String = f"segue Registro n.{nSal_corrente} - {daVoce}÷{aVoce}"

    oRegSheet.getCellByPosition(1, insRow + 1).String = "R I P O R T O"
    oRegSheet.getCellByPosition(8, insRow + 1).Formula = f'=IF(SUBTOTAL(9;$I$2:$I${insRow+1})=0;"";SUBTOTAL(9;$I$2:$I${insRow+1}))'
    oRegSheet.getCellRangeByPosition(0, insRow + 1, 9, insRow + 1).CellStyle = "Ultimus_Bordo_sotto"

    current_row = insRow + 2
    prima_riga_dati = current_row

    # 4. INSERIMENTO VOCI CON SEZIONI DINAMICHE IN BATCH
    current_section_type = None
    current_section_start = None

    # Raggruppa le voci per tipo (LAVORI o VDS) per inserirle in blocchi
    def get_type(entry):
        """Determina la categoria della voce distinguendo tra 'VDS' e 'LAVORI'."""
        return 'VDS' if entry[1] else 'LAVORI'

    for voce_type, group in itertools.groupby(REG_DATA_ORDERED, key=get_type):
        block = [entry[0] for entry in group]
        num_voci = len(block)
        is_vds = (voce_type == 'VDS')

        # A. Gestione cambio sezione
        if voce_type != current_section_type:
            # Chiudi sezione precedente con parziale
            if current_section_type is not None:
                section_end_row = current_row - 1
                oRegSheet.getRows().insertByIndex(current_row, 2)
                oRegSheet.getCellRangeByPosition(0, current_row, 9, current_row + 1).CellStyle = "Ultimus_centro_bordi_lati"
                current_row += 1

                testo_parziale = "Parziale della Sicurezza €" if current_section_type == 'VDS' else "Parziale dei Lavori a Misura €"
                oRegSheet.getCellByPosition(1, current_row).String = testo_parziale
                oRegSheet.getCellByPosition(1, current_row).CellStyle = "Ultimus_destra"
                oRegSheet.getCellByPosition(8, current_row).Formula = f"=SUBTOTAL(9;I{current_section_start+1}:I{section_end_row+1})"
                oRegSheet.getCellByPosition(8, current_row).CellStyle = "Ultimus_destra_totali"
                current_row += 1

                # Filler tra sezioni
                num_filler = _riempi_pagina(oRegSheet, current_row, col=1, last_col=9, h_pagina=25810, margine=2000, inizio_blocco=insRow + 1, ottimizza_altezze=True)
                if num_filler > 0:
                    oRegSheet.getCellRangeByPosition(0, current_row + num_filler, 9, current_row + num_filler).CellStyle = "Ultimus_"
                current_row += num_filler + 1

            # Titolo nuova sezione
            oRegSheet.getRows().insertByIndex(current_row, 1)
            if current_section_type is not None:
                oRegSheet.getRows().getByIndex(current_row).IsStartOfNewPage = True
            titolo = "SICUREZZA (CALCOLO ANALITICO)" if is_vds else "LAVORI A MISURA"
            oRegSheet.getCellByPosition(1, current_row).String = titolo
            oRegSheet.getCellRangeByPosition(0, current_row, 9, current_row).CellStyle = "Ultimus_centro_bordi_lati"
            current_row += 1

            current_section_type = voce_type
            current_section_start = current_row

        # B. Inserimento batch del blocco voci
        oRegSheet.getRows().insertByIndex(current_row, num_voci)
        oRange = oRegSheet.getCellRangeByPosition(0, current_row, 8, current_row + num_voci - 1)
        oRange.setDataArray(tuple(tuple(d) for d in block))

        # Styling batch
        oRegSheet.getCellRangeByPosition(0, current_row, 1, current_row + num_voci - 1).CellStyle = "List-stringa-sin"
        oRegSheet.getCellRangeByPosition(2, current_row, 4, current_row + num_voci - 1).CellStyle = "List-num-centro"
        oRegSheet.getCellRangeByPosition(5, current_row, 9, current_row + num_voci - 1).CellStyle = "List-num-euro"

        # Forza il testo a capo sulla colonna B (descrizioni) perché
        # lo stile 'List-stringa-sin' non lo prevede di default
        oRegSheet.getCellRangeByPosition(1, current_row, 1, current_row + num_voci - 1).IsTextWrapped = True

        current_row += num_voci

    # Chiudi l'ultima sezione con parziale
    if current_section_type is not None:
        section_end_row = current_row - 1

        # Riga vuota prima del parziale
        oRegSheet.getRows().insertByIndex(current_row, 1)
        oRegSheet.getCellRangeByPosition(0, current_row, 9, current_row + 1).CellStyle = "Ultimus_centro_bordi_lati"
        current_row += 1

        # Riga parziale
        oRegSheet.getRows().insertByIndex(current_row, 1)
        testo_parziale = "Parziale della Sicurezza €" if current_section_type == 'VDS' else "Parziale dei Lavori a Misura €"
        oRegSheet.getCellByPosition(1, current_row).String = testo_parziale
        oRegSheet.getCellByPosition(1, current_row).CellStyle = "Ultimus_destra"
        oRegSheet.getCellByPosition(8, current_row).Formula = f"=SUBTOTAL(9;I{current_section_start+1}:I{section_end_row+1})"
        oRegSheet.getCellByPosition(8, current_row).CellStyle = "Ultimus_destra_totali"
        current_row += 2  # Spazio prima delle firme

    # 6. TOTALE GENERALE E FIRME
    lastRowWithData = current_row - 2

    # --- BUGFIX: Aggiunge l'importo totale alla riga gialla di riepilogo (insRow) ---
    oRegSheet.getCellByPosition(8, insRow).Formula = f"=SUBTOTAL(9;$I${prima_riga_dati+1}:$I${lastRowWithData+1})"
    oRegSheet.getCellByPosition(8, insRow).CellStyle = "comp sotto Euro 3_R"

    num_righe_firme = 22
    oRegSheet.getRows().insertByIndex(current_row, num_righe_firme)

    # Stile blocco firme
    oRegSheet.getCellRangeByPosition(0, current_row, 9, current_row + num_righe_firme - 1).CellStyle = "Ultimus_centro_bordi_lati"

    # Totale generale
    oRegSheet.getCellByPosition(1, current_row).String = "Lavori a tutto il ___/___/_________ - T O T A L E  €"
    oRegSheet.getCellByPosition(1, current_row).CellStyle = "Ultimus_destra"
    # oRegSheet.getCellByPosition(8, current_row).Formula = f"=SUBTOTAL(9;$I${prima_riga_dati+1}:$I${lastRowWithData+1})"
    oRegSheet.getCellByPosition(8, current_row).Formula = f"=SUBTOTAL(9;$I$1:$I${lastRowWithData+1})"
    oRegSheet.getCellByPosition(8, current_row).CellStyle = "Ultimus_destra_totali"

    # Dati per firme
    oS2 = oDoc.getSheets().getByName("S2")
    R = lambda label: _leggi_dato_anagrafico(oS2, label)

    luogo = R('Località')
    data_str = luogo.split(' ')[-1] if luogo else ''
    datafirme = (data_str + ", ") if data_str else "Data, "
    nome_dl = R('Direttore Lavori') or R('Direttore dei Lavori')
    nome_impresa = R('Appaltatore') or R('Impresa')

    # Posizionamento firme
    riga_base_firme = current_row + 4
    oRegSheet.getCellByPosition(1, riga_base_firme).CellStyle = "Ultimus_destra"
    oRegSheet.getCellByPosition(1, riga_base_firme).String = datafirme + data_atti().strftime('%d/%m/%Y')

    oRegSheet.getCellByPosition(1, riga_base_firme + 2).String = f'L\'Impresa esecutrice\n({nome_impresa})'
    oRegSheet.getCellByPosition(1, riga_base_firme + 2).IsTextWrapped = True
    oRegSheet.getCellByPosition(1, riga_base_firme + 6).String = f'Il Direttore dei Lavori\n({nome_dl})'
    oRegSheet.getCellByPosition(1, riga_base_firme + 6).IsTextWrapped = True

    # Certificato di Pagamento
    nSal_Cert = 1
    for i in reversed(range(1, 51)):
        if oDoc.NamedRanges.hasByName(f"_Lib_{i}"):
            nSal_Cert = i
            break

    oRegSheet.getCellByPosition(1, riga_base_firme + 10).CellStyle = "Ultimus_destra"
    oRegSheet.getCellByPosition(1, riga_base_firme + 10).Formula = f'=CONCATENATE("In data __/__/____ è stato emesso il CERTIFICATO DI PAGAMENTO n.{nSal_Cert} per un importo di €")'
    oRegSheet.getCellByPosition(1, riga_base_firme + 10).IsTextWrapped = True
    oRegSheet.getCellByPosition(9, riga_base_firme + 10).CellStyle = "List-num-euro"

    # Seconda firma del DL
    oRegSheet.getCellByPosition(1, riga_base_firme + 12).String = f'Il Direttore dei Lavori\n({nome_dl})'
    oRegSheet.getCellByPosition(1, riga_base_firme + 12).IsTextWrapped = True

    # 7. CHIUSURA (A RIPORTARE)
    riga_riportare = current_row + num_righe_firme
    oRegSheet.getCellByPosition(1, riga_riportare).String = "A   R I P O R T A R E"
    oRegSheet.getCellByPosition(8, riga_riportare).Formula = f'=IF(SUBTOTAL(9;$I$2:$I${riga_riportare})=0;"";SUBTOTAL(9;$I$2:$I${riga_riportare}))'
    oRegSheet.getCellRangeByPosition(0, riga_riportare, 9, riga_riportare).CellStyle = "Ultimus_Bordo_sotto"

    # 8. RIEMPIMENTO PAGINA finale
    num_filler = _riempi_pagina(oRegSheet, riga_riportare, col=1, last_col=9, h_pagina=25810, margine=2000, inizio_blocco=insRow + 1, ottimizza_altezze=True)
    riga_riportare += num_filler

    # 9. OTTIMIZZAZIONE E LAYOUT
    PL.comando('CalculateHard') # Forza ricalcolo layout
    LeenoSheetUtils.adattaAltezzaRiga(oRegSheet)
    SheetUtils.visualizza_PageBreak(True)

    # 10. AREA NOMINALE E STAMPA
    area_rif = f"$A${insRow+2}:$J${riga_riportare+1}"
    nome_area = f"_Reg_{nSal_corrente}"
    SheetUtils.NominaArea(oDoc, "Registro", area_rif, nome_area)

    oNamedRange = oDoc.NamedRanges.getByName(nome_area).ReferredCells.RangeAddress
    oRegSheet.setPrintAreas((oNamedRange,))

    # Ottimizzazione altezze
    oRegSheet.getCellRangeByPosition(0, 0, 9, riga_riportare + 1).Rows.OptimalHeight = True
    LeenoSheetUtils.adattaAltezzaRiga(oRegSheet)

    return True




def setup_intestazioni_registro(oSheet, nSal, oDoc):
    ''' Configura intestazioni, larghezze colonne e testata del Registro '''

    # --- 1. Intestazioni di Colonna ---
    # Definiamo titoli e larghezze in un'unica struttura per scorrere velocemente
    # Formato: (Titolo, Larghezza in 1/100mm)
    cols_config = [
        ("N. ord.\nArticolo\nData", 1600),
        ("LAVORAZIONI\nE SOMMINISTRAZIONI", 7500),
        ("Lib.\nN.", 650),
        ("Lib.\nP.", 650),
        ("U.M.", 1000),
        ("Quantità\nPositive", 1600),
        ("Quantità\nNegative", 1600),
        ("Prezzo\nunitario", 1400),
        ("Importo\ndebito", 1950),
        ("Importo\npagamento", 1950)
    ]

    # Applichiamo lo stile alla riga 0 (Intestazione)
    oRangeHead = oSheet.getCellRangeByPosition(0, 0, len(cols_config)-1, 0)
    oRangeHead.CellStyle = "comp Int_colonna_R"

    for i, (titolo, width) in enumerate(cols_config):
        oCell = oSheet.getCellByPosition(i, 0)
        oCell.String = titolo
        oCell.Columns.Width = width

    # --- 2. Configurazione Pagina e Header ---
    # Applichiamo lo stile di pagina (deve esistere nel template)
    style_name = 'PageStyle_REGISTRO_A4'
    if oDoc.StyleFamilies.getByName('PageStyles').hasByName(style_name):
        oSheet.PageStyle = style_name
        oStyle = oDoc.StyleFamilies.getByName('PageStyles').getByName(style_name)

        # geometria, intestazione e piè di pagina: stesso motore di MENU_sistema_pagine e del PDF
        LeenoPagina.applica_stile_pagina(oDoc, oStyle, oSheet.Name,
                                         LeenoPagina.contesto_stampa(oDoc, str(nSal)))

    # --- 3. Righe da ripetere in stampa ---
    # Impostiamo la riga 0 come riga di intestazione fissa su ogni pagina stampata
    iSheet = oSheet.RangeAddress.Sheet
    oTitles = uno.createUnoStruct('com.sun.star.table.CellRangeAddress')
    oTitles.Sheet = iSheet
    oTitles.StartRow = 0
    oTitles.EndRow = 0
    oSheet.setTitleRows(oTitles)
    oSheet.setPrintTitleRows(True)



def setup_intestazioni_sal(oSheet, nSal, oDoc):
    ''' Configura colonne e intestazioni specifiche per il foglio SAL '''
    cols_config = [
        ("N. ord.\nArticolo", 1600),
        ("LAVORAZIONI\nE SOMMINISTRAZIONI", 11050),
        ("U.M.", 1500),
        ("Quantità", 1800),
        ("Prezzo\nunitario", 1400),
        ("Importo", 1900)
    ]

    oRangeHead = oSheet.getCellRangeByPosition(0, 0, len(cols_config)-1, 0)
    oRangeHead.CellStyle = "comp Int_colonna_R"

    for i, (titolo, width) in enumerate(cols_config):
        oCell = oSheet.getCellByPosition(i, 0)
        oCell.String = titolo
        oCell.Columns.Width = width


def GeneraSAL(oDoc, dati, stato_finale=False, finale=False):
    """
    Genera il foglio di Stato Avanzamento Lavori compilando voci, riepiloghi e firme.
    Con finale=True accoda in SAL il SAL FINALE (area _SAL_FINALE, con pagina dello
    Stato Finale), senza aggiornare S2: nSal e' allora il numero dell'ultimo SAL + 1.
    """
    # Unpack dei dati
    nSal, daVoce, aVoce, _, _, datiSAL, sic, mdo, datiSAL_VDS = dati

    # Filtra ed esclude le voci con quantità pari a 0 e ricollega la numerazione progressiva
    filtered_datiSAL = []
    n_ord = 1
    for row in datiSAL:
        try:
            q = float(row[3])
        except (ValueError, TypeError):
            q = 0.0
        if q != 0.0:
            parts = row[0].split('\n')
            art = parts[1] if len(parts) > 1 else row[0]
            new_row = list(row)
            new_row[0] = f"{n_ord}\n{art}"
            filtered_datiSAL.append(new_row)
            n_ord += 1

    filtered_datiSAL_VDS = []
    for row in datiSAL_VDS:
        try:
            q = float(row[3])
        except (ValueError, TypeError):
            q = 0.0
        if q != 0.0:
            parts = row[0].split('\n')
            art = parts[1] if len(parts) > 1 else row[0]
            new_row = list(row)
            new_row[0] = f"{n_ord}\n{art}"
            filtered_datiSAL_VDS.append(new_row)
            n_ord += 1

    datiSAL = filtered_datiSAL
    datiSAL_VDS = filtered_datiSAL_VDS

    if not datiSAL and not datiSAL_VDS:
        return

    oSalSheet = setup_foglio(oDoc, "SAL", dopo_di="Registro")
    PL.GotoSheet('SAL')

    # --- 1. Calcolo riga di inserimento ---
    if nSal == 1:
        insRow = 1
        setup_intestazioni_sal(oSalSheet, nSal, oDoc)
    else:
        nome_precedente = f"_SAL_{nSal-1}"
        if oDoc.NamedRanges.hasByName(nome_precedente):
            oPrevRange = oDoc.NamedRanges.getByName(nome_precedente).getReferredCells().RangeAddress
            insRow = oPrevRange.EndRow + 1
        else:
            insRow = SheetUtils.getLastUsedRow(oSalSheet) + 1

    # --- 2. Inserimento Intestazione "segue SAL" ---
    oSalSheet.getRows().insertByIndex(insRow, 1)
    oSalSheet.getCellRangeByPosition(0, insRow, 5, insRow).CellStyle = "uuuuu"
    # oSalSheet.getCellByPosition(1, insRow).String = f"segue SAL n.{nSal} - {daVoce}÷{aVoce}"
    if finale:
        oSalSheet.getCellByPosition(1, insRow).String = f"segue SAL FINALE - 1÷{aVoce}"
    else:
        oSalSheet.getCellByPosition(1, insRow).String = f"segue SAL n.{nSal} - 1÷{aVoce}"

    # --- 3. Scrittura Voci SAL per sezioni ---
    current_row = insRow + 1
    stili_colonne = ["List-stringa-sin", "List-stringa-sin", "List-num-centro", "List-num-euro", "List-num-euro", "List-num-euro"]

    subtotalStartRow = current_row + 1
    foundFirstData = False
    riga_sic_partial = None

    sections = [
        ("LAVORI A MISURA", datiSAL, "Parziale dei Lavori a Misura €"),
        ("SICUREZZA (CALCOLO ANALITICO)", datiSAL_VDS, "Parziale della Sicurezza €")
    ]

    for title, data, partial_label in sections:
        if not data: continue

        # Titolo sezione
        oSalSheet.getRows().insertByIndex(current_row, 1)
        if foundFirstData:
            oSalSheet.getRows().getByIndex(current_row).IsStartOfNewPage = True
        oSalSheet.getCellRangeByPosition(0, current_row, 5, current_row).CellStyle = "Ultimus_centro_bordi_lati"
        oSalSheet.getCellByPosition(1, current_row).String = title
        current_row += 1

        # Voci
        numVoci = len(data)
        dataStartRow = current_row
        lastDataRowSec = dataStartRow + numVoci - 1

        if not foundFirstData:
            subtotalStartRow = dataStartRow
            foundFirstData = True

        oSalSheet.getRows().insertByIndex(dataStartRow, numVoci)
        oSalSheet.getCellRangeByPosition(0, dataStartRow, 5, lastDataRowSec).setDataArray(tuple(data))

        for col_idx, nome_stile in enumerate(stili_colonne):
            oSalSheet.getCellRangeByPosition(col_idx, dataStartRow, col_idx, lastDataRowSec).CellStyle = nome_stile

        # Forza il testo a capo sulla colonna B (descrizioni)
        oSalSheet.getCellRangeByPosition(1, dataStartRow, 1, lastDataRowSec).IsTextWrapped = True

        oSalSheet.getCellRangeByPosition(0, dataStartRow, 0, lastDataRowSec).Rows.OptimalHeight = True
        current_row = lastDataRowSec + 1

        # Inserimento parziale di sezione (come nel Registro)
        oSalSheet.getRows().insertByIndex(current_row, 2) # Riga vuota + Riga parziale
        oSalSheet.getCellRangeByPosition(0, current_row, 5, current_row + 1).CellStyle = "Ultimus_centro_bordi_lati"

        current_row += 1
        oSalSheet.getCellByPosition(1, current_row).String = partial_label
        oSalSheet.getCellByPosition(1, current_row).CellStyle = "Ultimus_destra"
        oSalSheet.getCellByPosition(5, current_row).Formula = f"=SUBTOTAL(9;F{dataStartRow+1}:F{lastDataRowSec+1})"
        oSalSheet.getCellByPosition(5, current_row).CellStyle = "Ultimus_destra_totali"

        if partial_label == "Parziale della Sicurezza €":
            riga_sic_partial = current_row

        if partial_label == "Parziale dei Lavori a Misura €":
            oS2 = oDoc.getSheets().getByName("S2")
            res_rib = SheetUtils.uFindString("Ribasso:", oS2)
            # addr_rib = f"$S2.${_col_letter(2)}${res_rib[1] + 1}" if res_rib else "$S2.$C$20"
            addr_rib = f"$S2.${_col_letter(2)}${res_rib[1] + 1}" if res_rib else 0.0

            if res_rib:
                cell_rib = oS2.getCellByPosition(2, res_rib[1])
                if cell_rib.Error != 0 or str(cell_rib.String).startswith("#"):
                    addr_rib = 0.0
                    try:
                        Dialogs.NotifyDialog(
                            IconType="warning",
                            Title="ATTENZIONE!",
                            Text="Errore rilevato nel valore del Ribasso nel foglio 'S2'.\nVerrà applicato un Ribasso pari a 0.00%.\n\nVerificare i dati in Anagrafica Generale."
                        )
                    except Exception:
                        pass

            current_row += 1
            oSalSheet.getRows().insertByIndex(current_row, 1)
            oSalSheet.getCellRangeByPosition(0, current_row, 5, current_row).CellStyle = "Ultimus_centro_bordi_lati"
            oSalSheet.getCellByPosition(1, current_row).Formula = f'=CONCATENATE("RIBASSO del ";TEXT({addr_rib}*100;"#.##0,000");"% da applicare su €")'
            oSalSheet.getCellByPosition(1, current_row).CellStyle = "Ultimus_destra_1"

            oSalSheet.getCellByPosition(5, current_row).Formula = f"=SUBTOTAL(9;F{dataStartRow+1}:F{lastDataRowSec+1})"
            oSalSheet.getCellByPosition(5, current_row).CellStyle = "Ultimus_destra_totali"

        # Porta current_row alla prima riga libera dopo parziale/ribasso: senza,
        # le righe inserite dopo spingono parziale e ribasso fuori dal blocco.
        current_row += 1

        # RIEMPIMENTO PAGINA (filler) tra sezioni (solo se ne seguono altre)
        is_last_section = (title == sections[-1][0])
        if not is_last_section:
            num_filler = _riempi_pagina(oSalSheet, current_row, col=1, last_col=5, h_pagina=25850, inizio_blocco=insRow + 1, ottimizza_altezze=True)
            current_row += num_filler


    lastDataRow = current_row - 1

    # --- BUGFIX: Aggiunge l'importo totale alla riga gialla di riepilogo (insRow) ---
    oSalSheet.getCellByPosition(5, insRow).Formula = f"=SUBTOTAL(9;$F${subtotalStartRow+1}:$F${lastDataRow+1})"
    oSalSheet.getCellByPosition(5, insRow).CellStyle = "comp sotto Euro 3_R"

    # --- 4. Riepilogo dopo le voci ---
    r = current_row
    oSalSheet.getRows().insertByIndex(r, 3)  # 3 righe: vuota + totale + chiusura

    # Riga vuota di separazione
    oSalSheet.getCellRangeByPosition(0, r, 5, r).CellStyle = "Ultimus_centro_bordi_lati"
    r += 1

    # Parziale complessivo (Rapporto tra Lavori e Sicurezza)
    # oSalSheet.getCellByPosition(1, r).String = "Parziale dei Lavori a Misura €"
    # oSalSheet.getCellByPosition(1, r).CellStyle = "Ultimus_destra"
    # SUBTOTAL(9;...) ignora le righe che contengono a loro volta SUBTOTAL,
    # quindi la somma finale su tutto il range è corretta.
    # oSalSheet.getCellByPosition(5, r).Formula = f"=SUBTOTAL(9;F{subtotalStartRow+1}:F{lastDataRow+1})"
    # oSalSheet.getCellByPosition(5, r).CellStyle = "Ultimus_destra_totali"
    riga_parziale = r  # Salva per passarla al riepilogo
    # r += 1

    # Lavori a tutto il __/__/____ - TOTALE
    # oSalSheet.getCellByPosition(1, r).String = "Lavori a tutto il ___/___/_________ - T O T A L E  €"
    oSalSheet.getCellByPosition(1, r).String = "T O T A L E  €"
    oSalSheet.getCellByPosition(1, r).CellStyle = "Ultimus_destra"
    # oSalSheet.getCellByPosition(5, r).Formula = f"=SUBTOTAL(9;$F$2:$F${r})"
    oSalSheet.getCellByPosition(5, r).Formula = f"=SUBTOTAL(9;$F${subtotalStartRow}:$F${r})"
    oSalSheet.getCellByPosition(5, r).CellStyle = "Ultimus_destra_totali"
    r += 1

    # Riga vuota di chiusura
    oSalSheet.getCellRangeByPosition(0, r, 5, r).CellStyle = "Ultimus_centro_bordi_lati"

    # --- 5. CHIUSURA CON FILLER E RIEPILOGO ---
    oDoc.calculate()
    fineFirme, insRowRiepilogo = firme_contabili_sal(oDoc, oSalSheet, r + 1, sic, mdo, riga_parziale, riga_sic_partial, stato_finale=stato_finale, inizio_blocco=insRow + 1)

    if stato_finale:
        fineFirme = GeneraStatoFinale(oDoc, oSalSheet, fineFirme + 1, nSal, insRowRiepilogo,
                                      nSal_anticipo=(nSal - 1 if finale else nSal))

    # --- 5. NamedRange ---
    # Escludiamo la riga "segue SAL" (insRow) dall'area del NamedRange
    # insRow è 0-indexed, quindi la riga dati successiva è insRow + 1
    # Per Calc $A$2 è riga 1, quindi insRow+2 è la coordinata corretta se insRow=1.
    area_sal = f"$A${insRow+2}:$F${fineFirme+1}"
    LeenoBasicBridge.rifa_nomearea(oDoc, "SAL", area_sal, "_SAL_FINALE" if finale else f"_SAL_{nSal}")

    # --- 6. Aggiornamento SITUAZIONE CONTABILE in S2 (per il SAL finale: colonna dopo l'ultimo SAL) ---
    credito = None
    if stato_finale:
        # credito complessivo dell'impresa, dalla pagina dello Stato Finale
        riga_cr = SheetUtils.uFindStringCol('RISULTA IL CREDITO', 1, oSalSheet, start=insRowRiepilogo)
        if riga_cr is not None:
            credito = oSalSheet.getCellByPosition(5, int(riga_cr)).Value
    aggiorna_S2_sal(oDoc, nSal, insRowRiepilogo, mdo, finale=finale,
                    aVoce=aVoce if finale else None, credito=credito, stato_finale=stato_finale)

    # Altezza ottimale finale
    oSalSheet.getCellRangeByPosition(0, 0, 5, fineFirme).Rows.OptimalHeight = True
    LeenoSheetUtils.adattaAltezzaRiga(oSalSheet)

def _cerca_riga_S2(oS2, testo, xS2, start_offset=0, max_righe=40):
    """
    Cerca nel foglio S2, in colonna E (indice 4), la prima riga il cui testo
    contiene `testo` (senza distinguere maiuscole e minuscole), a partire da
    xS2 + start_offset e per max_righe righe.

    xS2 { int } : riga del marker "SITUAZIONE CONTABILE"
    Restituisce l'indice di riga assoluto (0-based) oppure None.
    Un errore di lettura della cella non viene intercettato.
    """
    testo = testo.lower()
    for i in range(start_offset, max_righe):
        riga = xS2 + i
        if testo in oS2.getCellByPosition(4, riga).String.lower():
            return riga
    return None


def trova_cella_contratto_S2(oS2):
    """
    Cerca la cella dell'importo di contratto nel foglio S2 e ritorna una tupla (colonna, riga) o None.
    Ordine: ultima ricorrenza di "Importo contrattuale:" diversa da 0 (blocchi CONTRATTO 1-3),
    poi le altre etichette in anagrafica, infine la tabella SITUAZIONE CONTABILE.
    Etichette nelle colonne 0 o 1, valore nella colonna 2.
    """
    labels = ["importo netto di contratto", "importo di contratto", "importo contrattuale", "importo a contratto"]

    def righe_anagrafica(etichette):
        for r in range(200):
            testi = [oS2.getCellByPosition(col, r).String.lower() for col in (0, 1)]
            if any(label in testo for label in etichette for testo in testi):
                if oS2.getCellByPosition(2, r).Value:
                    yield r

    # 1a. Ultimo contratto valorizzato
    contratti = list(righe_anagrafica(["importo contrattuale:"]))
    if contratti:
        return 2, contratti[-1]

    # 1b. Altre etichette: prima ricorrenza valorizzata
    for r in righe_anagrafica(labels):
        return 2, r

    # 2. Cerca in Tabella SITUAZIONE CONTABILE
    markerS2 = SheetUtils.uFindString("SITUAZIONE CONTABILE", oS2)
    if markerS2:
        yS2, xS2 = markerS2[0], markerS2[1]
        for i in range(100):
            riga = xS2 + i
            try:
                cell_text = oS2.getCellByPosition(4, riga).String.lower()
                for label in labels:
                    if label in cell_text:
                        return yS2, riga
            except Exception:
                pass
    return None


def firme_contabili_sal(oDoc, oSheet, startRow, sic, mdo, riga_subtotale, riga_sic=None, stato_finale=False, inizio_blocco=None):
    '''
    Genera la pagina di riepilogo del SAL con filler dinamico.
    Traduzione dal VBasic originale: usa calcolo posizionale Y
    per riempire fino a fine pagina, poi scrive il riepilogo.

    Args:
        stato_finale: se True, la pagina RIEPILOGO SAL non includerà le firme
                      (verranno inserite nella pagina Stato Finale).
    '''
    fcol = 0
    ncol = "F"  # Colonna degli importi (indice 5)

    # --- 1. FILLER DINAMICO (riempimento bordi fino a fine pagina) ---
    currRow = startRow
    num_filler = _riempi_pagina(oSheet, currRow, col=1, last_col=5, h_pagina=25850, inizio_blocco=inizio_blocco, ottimizza_altezze=True)
    currRow += num_filler

    # Riga di chiusura con stile "comp Descr" come nel VBasic originale
    oSheet.getRows().insertByIndex(currRow, 1)
    oSheet.getCellRangeByPosition(fcol, currRow, fcol + 5, currRow).CellStyle = "comp Descr"
    currRow += 1

    # --- 2. PAGINA DI RIEPILOGO ---
    # Il riepilogo inizia sulla nuova pagina
    insRow = currRow  # Salviamo il punto di partenza del riepilogo

    # Inseriamo le righe necessarie per il riepilogo (14 righe)
    oSheet.getRows().insertByIndex(currRow, 14)
    # Impostiamo il salto pagina DOPO l'inserimento per evitare che venga spostato
    oSheet.getRows().getByIndex(insRow).IsStartOfNewPage = True
    oSheet.getCellRangeByPosition(fcol, insRow, fcol + 5, insRow + 13).CellStyle = "Ultimus_centro_bordi_lati"

    # Titolo
    oSheet.getCellByPosition(fcol + 1, insRow + 1).String = "R I E P I L O G O   S A L"
    oSheet.getCellByPosition(fcol + 1, insRow + 1).CellStyle = "Ultimus_centro_Dsottolineato"

    # Info Appalto
    oSheet.getCellRangeByPosition(fcol + 1, insRow + 3, fcol + 1, insRow + 4).CellStyle = "Ultimus_sx_italic"
    oSheet.getCellByPosition(fcol + 1, insRow + 3).String = "Appalto: a misura"
    oSheet.getCellByPosition(fcol + 1, insRow + 4).String = "Offerta: unico ribasso"

    # --- 3. LOGICA ECONOMICA (Valori e Formule) ---
    # Stile colonna importi
    oSheet.getCellRangeByPosition(5, insRow + 6, 5, insRow + 13).CellStyle = "ULTIMUS"

    # Riga del subtotale dei dati (riga_subtotale è 0-indexed)
    Row_Misura = riga_subtotale  # riga 0-indexed dove finiscono i dati

    # Lavori a Misura
    oSheet.getCellByPosition(fcol + 1, insRow + 6).String = "Lavori a Misura €"
    oSheet.getCellByPosition(fcol + 1, insRow + 6).CellStyle = "Ultimus_destra"
    oSheet.getCellByPosition(5, insRow + 6).Formula = f"=${ncol}${Row_Misura + 1}"

    # Detrazione Sicurezza (negativa)
    oSheet.getCellRangeByPosition(fcol + 1, insRow + 7, fcol + 1, insRow + 8).CellStyle = "Ultimus_destra_1"
    oSheet.getCellByPosition(fcol + 1, insRow + 7).String = "Di cui importo per la Sicurezza €"
    if riga_sic is not None:
        oSheet.getCellByPosition(5, insRow + 7).Formula = f"={ncol}${riga_sic + 1}"
    else:
        oSheet.getCellByPosition(5, insRow + 7).Value = sic

    # Detrazione Manodopera (negativa)
    # oSheet.getCellByPosition(fcol + 1, insRow + 8).String = "Di cui importo per la Manodopera"
    # oSheet.getCellByPosition(5, insRow + 8).CellStyle = "ULTIMUS"
    # oSheet.getCellByPosition(5, insRow + 8).Value = mdo * -1

    # Base Ribasso = somma delle 3 righe precedenti
    oSheet.getCellRangeByPosition(fcol + 1, insRow + 8, fcol + 1, insRow + 9).CellStyle = "Ultimus_destra"
    oSheet.getCellByPosition(fcol + 1, insRow + 8).String = "Importo dei Lavori a Misura su cui applicare il ribasso €"
    oSheet.getCellByPosition(5, insRow + 8).Formula = f"={ncol}{insRow + 7}-{ncol}{insRow + 8}"

    # Ribasso (testo dinamico + calcolo)
    oS2 = oDoc.getSheets().getByName("S2")
    res_rib = SheetUtils.uFindString("Ribasso:", oS2)
    # addr_rib = f"$S2.${_col_letter(2)}${res_rib[1] + 1}" if res_rib else "$S2.$C$20"
    addr_rib = f"$S2.${_col_letter(2)}${res_rib[1] + 1}" if res_rib else 0.0

    if res_rib:
        cell_rib = oS2.getCellByPosition(2, res_rib[1])
        if cell_rib.Error != 0 or str(cell_rib.String).startswith("#"):
            addr_rib = 0.0
            # try:
            #     Dialogs.NotifyDialog(
            #         IconType="warning",
            #         Title="ATTENZIONE!",
            #         Text="Errore rilevato nel valore del Ribasso nel foglio 'S2'.\nVerrà applicato un Ribasso pari a 0.00%.\n\nVerificare i dati in Anagrafica Generale."
            #     )
            # except Exception:
            #     pass

    oSheet.getCellByPosition(fcol + 1, insRow + 9).Formula = \
        f'=CONCATENATE("RIBASSO del ";TEXT({addr_rib}*100;"#.##0,000");"%")'
    oSheet.getCellByPosition(5, insRow + 9).Formula = f"={ncol}{insRow + 9}*{addr_rib}"

    # Re-integro Sicurezza e Manodopera (positivi)
    # oSheet.getCellRangeByPosition(fcol + 1, insRow + 10, fcol + 1, insRow + 11).CellStyle = "Ultimus_sx_bold"
    # oSheet.getCellByPosition(fcol + 1, insRow + 10).String = "Importo per la Sicurezza €"
    # oSheet.getCellByPosition(5, insRow + 10).Value = sic

    # oSheet.getCellByPosition(fcol + 1, insRow + 12).String = "Importo per la Manodopera"
    # oSheet.getCellByPosition(5, insRow + 12).CellStyle = "ULTIMUS"
    # oSheet.getCellByPosition(5, insRow + 12).Value = mdo

    # Totale Parziale Lavori a Misura
    oSheet.getCellRangeByPosition(fcol + 1, insRow + 11, fcol + 1, insRow + 11).CellStyle = "Ultimus_destra_1"
    oSheet.getCellByPosition(fcol + 1, insRow + 11).String = "PER I LAVORI A MISURA €"
    oSheet.getCellByPosition(5, insRow + 11).Formula = f"=SUM({ncol}{insRow + 9}:{ncol}{insRow + 10})"

    # TOTALE GENERALE
    oSheet.getCellRangeByPosition(fcol + 1, insRow + 13, fcol + 1, insRow + 13).CellStyle = "Ultimus_destra_1"
    oSheet.getCellByPosition(fcol + 1, insRow + 13).String = "T O T A L E  €"
    oSheet.getCellByPosition(5, insRow + 13).CellStyle = "Ultimus_destra_totali"
    oSheet.getCellByPosition(5, insRow + 13).Formula = f"={ncol}{insRow + 8}+{ncol}{insRow + 12}"

    # Controllo superamento importo contrattuale
    try:
        oDoc.calculate()
        valore_risultante = oSheet.getCellByPosition(5, insRow + 13).Value
        oS2 = oDoc.getSheets().getByName("S2")
        labels = ["importo netto di contratto", "importo di contratto", "importo contrattuale", "importo a contratto"]
        imp_contratto = 0.0
        found = False
        # 1. Cerca in Anagrafica (col 0/1 -> valore col 2)
        for r in range(200):
            for col in (0, 1):
                cell_txt = oS2.getCellByPosition(col, r).String.lower()
                for label in labels:
                    if label in cell_txt:
                        v = oS2.getCellByPosition(2, r).Value
                        if v:
                            imp_contratto = v
                            found = True
                            break
                if found: break
            if found: break

        # 2. Cerca in Tabella SITUAZIONE CONTABILE
        if not found:
            markerS2 = SheetUtils.uFindString("SITUAZIONE CONTABILE", oS2)
            if markerS2:
                yS2, xS2 = markerS2[0], markerS2[1]
                for i in range(40):
                    riga = xS2 + i
                    cell_text = oS2.getCellByPosition(4, riga).String.lower()
                    for label in labels:
                        if label in cell_text:
                            imp_contratto = oS2.getCellByPosition(yS2, riga).Value
                            found = True
                            break
                    if found: break

        if imp_contratto > 0 and valore_risultante > imp_contratto:
            val_ris_str = f"{valore_risultante:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            imp_contr_str = f"{imp_contratto:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            Dialogs.NotifyDialog(
                IconType="warning",
                Title="ATTENZIONE!",
                Text=(
                    f"Il valore totale del SAL (€ {val_ris_str}) "
                    f"supera l'importo contrattuale (€ {imp_contr_str}) "
                    "annotato in Anagrafica Generale!"
                    f"\n\nDifferenza: € {(valore_risultante - imp_contratto):,.2f}!"
                )
            )
    except Exception as _exc:
        LeenoUtils.log_errore('firme_contabili_sal: ricalcolo formule', _exc)

    currRow = insRow + 14

    # --- 5. FIRME (prima del filler finale, colonna B) ---
    # Se stato_finale è True le firme vengono omesse: andranno nella pagina Stato Finale.
    if not stato_finale:
        currRow = firme_libretto(currRow, oSheet, col=1, aggiungi_spazio=False)
        # La riga subito dopo il blocco firme non è inserita da firme_libretto (è la riga
        # preesistente spinta in basso): le si assegna lo stile del resto del riepilogo,
        # altrimenti resta "Predefinito".
        oSheet.getCellRangeByPosition(fcol, currRow - 1, fcol + 5, currRow - 1).CellStyle = "Ultimus_centro_bordi_lati"

    # --- 4. FILLER FINALE (fino a fine pagina del riepilogo) ---
    num_filler = _riempi_pagina(oSheet, currRow, col=1, last_col=5, h_pagina=25850, ottimizza_altezze=True)
    currRow += num_filler

    # Riga finale di chiusura (senza tratteggio, con bordi) richiesto dall'utente
    oSheet.getRows().insertByIndex(currRow, 1)
    oSheet.getCellRangeByPosition(fcol, currRow, fcol + 5, currRow).CellStyle = "Ultimus_"
    currRow += 1
    
    # Restituisce (ultima riga del blocco, inizio riepilogo) per NamedRange e S2
    return currRow - 1, insRow

def GeneraStatoFinale(oDoc, oSalSheet, start_row, nSal, insRowRiepilogo, nSal_anticipo=None):
    '''
    Genera la pagina di Riepilogo dello Stato Finale dei Lavori.
    nSal_anticipo: colonna S2 usata come ripiego se in S2 colonna C non e' annotata l'anticipazione (default nSal).
    '''
    fcol = 0
    if nSal_anticipo is None:
        nSal_anticipo = nSal

    oS2 = oDoc.getSheets().getByName('S2')
    markerS2 = SheetUtils.uFindString("SITUAZIONE CONTABILE", oS2)
    yS2, xS2 = markerS2[0], markerS2[1]

    # Conteggio certificati precedenti
    num_prev_certs = nSal - 1
    total_rows = 8 + num_prev_certs + 18

    # Inserimento righe fisiche
    oSalSheet.getRows().insertByIndex(start_row, total_rows)

    # Salto pagina all'inizio dello Stato Finale
    oSalSheet.getRows().getByIndex(start_row).IsStartOfNewPage = True

    # Stile bordi laterali per tutta la pagina
    oSalSheet.getCellRangeByPosition(0, start_row, 5, start_row + total_rows - 1).CellStyle = "Ultimus_centro_bordi_lati"

    # Altezza righe uniforme
    for i in range(total_rows):
        oSalSheet.getRows().getByIndex(start_row + i).Height = 500

    r = start_row

    # Titolo
    oSalSheet.getCellByPosition(fcol + 1, r + 1).String = "RIEPILOGO STATO FINALE DEI LAVORI"
    oSalSheet.getCellByPosition(fcol + 1, r + 1).CellStyle = "Ultimus_centro_Dsottolineato"

    # Totale Netto dei Lavori
    oSalSheet.getCellByPosition(fcol + 1, r + 3).String = "TOTALE NETTO DEI LAVORI euro"
    oSalSheet.getCellByPosition(fcol + 1, r + 3).CellStyle = "Ultimus_destra"
    oSalSheet.getCellByPosition(5, r + 3).Formula = f"=F{insRowRiepilogo + 14}"
    oSalSheet.getCellByPosition(5, r + 3).CellStyle = "ULTIMUS"

    # Detrazione Acconti
    oSalSheet.getCellByPosition(fcol + 1, r + 5).String = "A DEDURRE ACCONTI GIA' CORRISPOSTI:"
    oSalSheet.getCellByPosition(fcol + 1, r + 5).CellStyle = "Ultimus_destra"

    # Anticipazione
    oSalSheet.getCellByPosition(fcol + 1, r + 6).String = "ANTICIPAZIONE euro"
    oSalSheet.getCellByPosition(fcol + 1, r + 6).CellStyle = "Ultimus_destra"

    riga = _cerca_riga_S2(oS2, "anticipazione", xS2)
    r_anticipo = None if riga is None else riga - xS2

    # L'anticipazione e' l'importo annotato in S2 (colonna C, "Anticipazione:")
    ref_anticipazione = _riferimento_anticipazione_S2(oS2)
    if ref_anticipazione:
        oSalSheet.getCellByPosition(5, r + 6).Formula = f"={ref_anticipazione}"
    elif r_anticipo is not None:
        oSalSheet.getCellByPosition(5, r + 6).Formula = f"=$S2.{_col_letter(yS2 + nSal_anticipo)}{xS2 + r_anticipo + 1}"
    else:
        oSalSheet.getCellByPosition(5, r + 6).Value = 0.0
    oSalSheet.getCellByPosition(5, r + 6).CellStyle = "ULTIMUS"

    # Certificati di Pagamento
    oSalSheet.getCellByPosition(fcol + 1, r + 7).String = "CERTIFICATI DI PAGAMENTO:"
    oSalSheet.getCellByPosition(fcol + 1, r + 7).CellStyle = "Ultimus_destra"

    # Trova la riga dei certificati in S2
    riga = _cerca_riga_S2(oS2, "certificato di pagamento", xS2)
    r_certif = None if riga is None else riga - xS2

    cert_rows = []
    r_curr = r + 8
    for i in range(1, nSal):
        data_val = oS2.getCellByPosition(yS2 + i, xS2 + 2).String
        data_str = data_val if data_val else "__/__/____"

        oSalSheet.getCellByPosition(fcol + 1, r_curr).String = f"Certificato N.{i} del {data_str} euro"
        oSalSheet.getCellByPosition(fcol + 1, r_curr).CellStyle = "Ultimus_destra"

        if r_certif is not None:
            oSalSheet.getCellByPosition(5, r_curr).Formula = f"=$S2.{_col_letter(yS2 + i)}{xS2 + r_certif + 1}"
        else:
            oSalSheet.getCellByPosition(5, r_curr).Value = 0.0
        oSalSheet.getCellByPosition(5, r_curr).CellStyle = "ULTIMUS"

        cert_rows.append(r_curr)
        r_curr += 1

    # Sommano certificati
    oSalSheet.getCellByPosition(fcol + 1, r_curr + 1).String = "SOMMANO CERTIFICATI DI PAGAMENTO euro"
    oSalSheet.getCellByPosition(fcol + 1, r_curr + 1).CellStyle = "Ultimus_destra"
    if cert_rows:
        oSalSheet.getCellByPosition(5, r_curr + 1).Formula = f"=SUM(F{cert_rows[0] + 1}:F{cert_rows[-1] + 1})"
    else:
        oSalSheet.getCellByPosition(5, r_curr + 1).Value = 0.0
    oSalSheet.getCellByPosition(5, r_curr + 1).CellStyle = "ULTIMUS"

    # Sommano detrazioni
    oSalSheet.getCellByPosition(fcol + 1, r_curr + 3).String = "SOMMANO LE DETRAZIONI euro"
    oSalSheet.getCellByPosition(fcol + 1, r_curr + 3).CellStyle = "Ultimus_destra"
    oSalSheet.getCellByPosition(5, r_curr + 3).Formula = f"=F{r + 7}+F{r_curr + 2}"
    oSalSheet.getCellByPosition(5, r_curr + 3).CellStyle = "ULTIMUS"

    # Credito complessivo
    oSalSheet.getCellByPosition(fcol + 1, r_curr + 5).String = "RISULTA IL CREDITO COMPLESSIVO DELL'IMPRESA euro"
    oSalSheet.getCellByPosition(fcol + 1, r_curr + 5).CellStyle = "Ultimus_destra"
    oSalSheet.getCellByPosition(5, r_curr + 5).Formula = f"=F{r + 4}-F{r_curr + 4}"
    oSalSheet.getCellByPosition(5, r_curr + 5).CellStyle = "Ultimus_destra_totali"

    # Firme
    luogo_raw = _leggi_dato_anagrafico(oS2, 'Località')
    ultimo_token = luogo_raw.split(" ")[-1] if luogo_raw else ""
    luogo = f"{ultimo_token}, " if ultimo_token else "Data, "

    impresa = _leggi_dato_anagrafico(oS2, 'Appaltatore') or _leggi_dato_anagrafico(oS2, 'Impresa')
    dl = _leggi_dato_anagrafico(oS2, 'Direttore Lavori') or _leggi_dato_anagrafico(oS2, 'Direttore dei Lavori')

    # Data
    oSalSheet.getCellByPosition(fcol + 1, r_curr + 8).String = f"{luogo}{data_atti().strftime('%d/%m/%Y')}"
    oSalSheet.getCellByPosition(fcol + 1, r_curr + 8).CellStyle = "Ultimus_sx_italic"

    # Impresa
    oSalSheet.getCellByPosition(1, r_curr + 10).String = f"L'Impresa\n{impresa}"
    #centrato
    oSalSheet.getCellByPosition(1, r_curr + 10).HoriJustify = 2
    oSalSheet.getCellByPosition(1, r_curr + 10).IsTextWrapped = True

    # Direttore Lavori
    oSalSheet.getCellByPosition(1, r_curr + 14).String = f"Il Direttore dei Lavori\n{dl}"
    #centrato
    oSalSheet.getCellByPosition(1, r_curr + 14).HoriJustify = 2
    oSalSheet.getCellByPosition(1, r_curr + 14).IsTextWrapped = True

    # Riempi pagina
    curr_row = r_curr + 17
    num_filler = _riempi_pagina(oSalSheet, curr_row, col=1, last_col=5, h_pagina=25850, ottimizza_altezze=True)
    curr_row += num_filler
    total_rows += num_filler

    # Riga finale di chiusura
    oSalSheet.getCellRangeByPosition(fcol, curr_row, fcol + 5, curr_row).CellStyle = "Ultimus_"

    return start_row + total_rows - 1


def _ultima_voce_in_sal_registrato(oSheet):
    '''
    True se l'ultima voce di CONTABILITA cade dentro un SAL registrato (aree _Lib_n):
    il criterio non dipende dallo stile delle righe di chiusura.
    '''
    try:
        intervalli = intervalli_registrati(oSheet, tutti=True)
        if not intervalli:
            return False
        aVoce = 0
        for el in reversed(range(3, LeenoSheetUtils.cercaUltimaVoce(oSheet) + 1)):
            s_val = oSheet.getCellByPosition(0, el).String.strip()
            if s_val.isdigit():
                aVoce = int(s_val)
                break
        if not aVoce:
            return False
        riga = SheetUtils.uFindStringCol(str(aVoce), 0, oSheet, equal=1)
        if riga is None:
            return False
        fine = LeenoComputo.circoscriveVoceComputo(oSheet, int(riga)).RangeAddress.EndRow
        return fine <= max(i[2] for i in intervalli)
    except Exception as _exc:
        LeenoUtils.log_errore('_ultima_voce_in_sal_registrato', _exc)
        return False


def tutte_voci_registrate(oSheet):
    '''
    True se in CONTABILITA non resta nulla da registrare: la riga sopra
    "T O T A L E" e' una riga di chiusura atti (stile Ultimus_centro_bordi_lati),
    oppure l'ultima voce del libretto appartiene a un SAL registrato (aree _Lib_n).
    '''
    riga = SheetUtils.uFindStringCol('T O T A L E', 2, oSheet)
    if riga is None:
        return False
    if oSheet.getCellByPosition(0, int(riga) - 1).CellStyle == 'Ultimus_centro_bordi_lati':
        return True
    return _ultima_voce_in_sal_registrato(oSheet)


def sal_finale_emesso(oDoc):
    '''True se il SAL FINALE (area _SAL_FINALE) e' gia' presente.'''
    return oDoc.NamedRanges.hasByName('_SAL_FINALE')


def GeneraSALFinale(oDoc):
    '''
    Emette il SAL FINALE: ripropone tutte le voci gia' registrate come un SAL
    ordinario, in coda al foglio SAL, con la pagina dello Stato Finale.
    Non genera Libretto, Registro e CdP e non tocca S2. Area: _SAL_FINALE.
    Ritorna True se emesso.
    '''
    oSheet = oDoc.CurrentController.ActiveSheet
    listaSal = ultimo_sal()
    if oSheet.Name != 'CONTABILITA' or not listaSal:
        return False
    if sal_finale_emesso(oDoc):
        Dialogs.Info(Text="Il SAL finale e' gia' stato emesso.")
        return False

    oRanges = oDoc.NamedRanges
    nSal = int(listaSal[-1]) + 1
    r_start = oRanges.getByName('_Lib_1').ReferredCells.RangeAddress.StartRow

    aVoce = 0
    for el in reversed(range(3, LeenoSheetUtils.cercaUltimaVoce(oSheet) + 1)):
        s_val = oSheet.getCellByPosition(0, el).String.strip()
        if s_val.isdigit():
            aVoce = int(s_val)
            break
    if not aVoce:
        return False
    lrow_end = SheetUtils.uFindStringCol(str(aVoce), 0, oSheet, equal=1)
    if lrow_end is None:
        return False
    ultimariga = LeenoComputo.circoscriveVoceComputo(oSheet, int(lrow_end)).RangeAddress.EndRow

    SAL, SAL_VDS = _raccogli_voci_sal(oSheet, r_start, ultimariga)
    datiSAL, datiSAL_VDS, tot_sic, tot_mdo = _aggrega_dati_sal(SAL, SAL_VDS)
    dati = (nSal, 1, aVoce, 0, 0, datiSAL, tot_sic, tot_mdo, datiSAL_VDS)
    GeneraSAL(oDoc, dati, stato_finale=True, finale=True)
    return sal_finale_emesso(oDoc)


def _rimuovi_sal_finale(oDoc):
    '''Rimuove dal foglio SAL il blocco _SAL_FINALE e il suo nome area.'''
    if not sal_finale_emesso(oDoc):
        return
    if oDoc.Sheets.hasByName('SAL'):
        oSheet_S = oDoc.Sheets.getByName('SAL')
        oNR = oDoc.NamedRanges.getByName('_SAL_FINALE').ReferredCells.RangeAddress
        oSheet_S.ungroup(oNR, 1)
        oSheet_S.Rows.removeByIndex(oNR.StartRow - 1, oNR.EndRow - oNR.StartRow + 2)
    oDoc.NamedRanges.removeByName('_SAL_FINALE')

    # pulisce la colonna del SAL finale nella Situazione Contabile di S2
    try:
        oS2 = oDoc.Sheets.getByName('S2')
        yS2, xS2 = SheetUtils.uFindString("SITUAZIONE CONTABILE", oS2)
        # la colonna si riconosce dall'intestazione: ultimo_sal() puo' gia' non
        # comprendere piu' il SAL in corso di annullamento
        for col in range(yS2 + 1, yS2 + 40):
            if oS2.getCellByPosition(col, xS2 + 1).String == 'FINALE':
                oS2.getCellRangeByPosition(col, xS2 + 1, col, xS2 + 30).clearContents(1 | 2 | 4 | 16)
                break
    except Exception as _exc:
        LeenoUtils.log_errore('SAL finale: pulizia colonna S2', _exc)



def aggiorna_S2_sal(oDoc, nSal, insRowRiepilogo, mdo, finale=False, aVoce=None, credito=None,
                    stato_finale=False):
    '''
    Popola la SITUAZIONE CONTABILE nel foglio S2 con i valori del riepilogo SAL.
    Le celle vengono calcolate con formule temporanee e poi convertite in valori:
    in S2 non restano formule scritte da questa funzione.

    Parametri
    ---------
    oDoc : documento
    nSal : int – numero del SAL corrente
    insRowRiepilogo : int – riga 0-indexed di inizio del riepilogo SAL
    mdo : float – totale manodopera
    finale : bool – annota il SAL FINALE nella colonna dopo l'ultimo SAL
             (intestazione "FINALE", data odierna, ultima voce)
    aVoce : int – ultima voce registrata (solo per il SAL finale)
    credito : float – credito complessivo dell'impresa (Stato Finale), riportato
              come Importo Certificato di pagamento
    stato_finale : bool – SAL ordinario emesso con lo Stato Finale: l'intestazione
              della colonna diventa "n/FINALE"
    '''
    try:
        oS2 = oDoc.getSheets().getByName('S2')
        markerS2 = SheetUtils.uFindString("SITUAZIONE CONTABILE", oS2)
        yS2, xS2 = markerS2[0], markerS2[1]
        col = yS2 + nSal  # Colonna del SAL corrente (F per SAL1, G per SAL2, …)
        ncol = _col_letter(col)

        # Riga 1-indexed del riepilogo SAL per le formule Calc
        R = insRowRiepilogo + 1  # conversione 0-indexed → 1-indexed

        # Cerca dinamicamente le righe in colonna 4 (E) a partire da xS2
        def trova_r_S2(testo, start_offset=0):
            """Cerca l'indice di riga relativo contenente il testo specificato nella colonna 4."""
            riga = _cerca_riga_S2(oS2, testo, xS2, start_offset)
            return None if riga is None else riga - xS2

        # Troviamo gli offset relativi a yS2 per le varie voci
        r_misura = trova_r_S2("a misura")
        r_sic_mis = trova_r_S2("sicurezza", r_misura) if r_misura else None
        r_mdo_mis = trova_r_S2("quota mdo", r_misura) if r_misura else None

        r_corpo = trova_r_S2("a corpo")
        r_sic_corpo = trova_r_S2("sicurezza", r_corpo) if r_corpo else None
        r_mdo_corpo = trova_r_S2("quota mdo", r_corpo) if r_corpo else None

        r_app_rib = trova_r_S2("applicare il ribasso")
        r_ribasso = trova_r_S2("ribasso del")
        r_imp_rib = trova_r_S2("importo ribassato")

        r_garanzia = trova_r_S2("per garanzia")
        r_infortuni = trova_r_S2("per infortuni")
        r_anticipo = trova_r_S2("anticipazione")
        # Riga sotto il recupero: era "Certificati precedenti / Ultimo riporto" (mai usata),
        # ora riporta l'anticipazione ancora da recuperare.
        r_residuo = trova_r_S2("ancora da recuperare")
        if r_residuo is None:
            r_residuo = trova_r_S2("certificati precedenti")
        r_detraz = trova_r_S2("totale detrazioni")
        r_certif = trova_r_S2("Certificato di pagamento")

        celle_scritte = []

        if stato_finale and not finale:
            oS2.getCellByPosition(col, xS2 + 1).String = f'{nSal}/FINALE'

        def scrivi(offset, formula_o_valore):
            """Scrive un valore o una formula (poi convertita in valore) all'offset indicato."""
            if offset is not None:
                cell = oS2.getCellByPosition(col, xS2 + offset)
                if isinstance(formula_o_valore, str) and formula_o_valore.startswith('='):
                    cell.Formula = formula_o_valore
                    celle_scritte.append(cell)
                else:
                    cell.Value = formula_o_valore

        if finale:
            # annotazione del SAL finale nella tabella
            oS2.getCellByPosition(col, xS2 + 1).String = 'FINALE'
            oS2.getCellByPosition(col, xS2 + 2).Value = data_atti().toordinal() - 693594
            if aVoce:
                oS2.getCellByPosition(col, xS2 + 24).Value = aVoce

        # Scriviamo i valori collegati al riepilogo SAL
        scrivi(r_misura, f"=$SAL.$F${R + 6}")
        scrivi(r_sic_corpo, f"=$SAL.$F${R + 7}")
        scrivi(r_sic_mis, f"=$SAL.$F${R + 7}")
        scrivi(r_app_rib, f"=$SAL.$F${R + 8}")
        scrivi(r_ribasso, f"=$SAL.$F${R + 9}")
        scrivi(r_imp_rib, f"=$SAL.$F${R + 11}")

        # Valori diretti per MDO
        scrivi(r_mdo_corpo, mdo)
        scrivi(r_mdo_mis, mdo)

        # Formule dinamiche interne a S2 basate sulle righe effettive (1-indexed)
        def rf(offset):
            """Restituisce il riferimento alfanumerico di cella dato l'offset di riga."""
            # Ritorna il riferimento alla cella es: F14
            return f"{ncol}{xS2 + offset + 1}" if offset is not None else "0"

        # Infortuni = (Importo ribassato + Sicurezza) * Incidenza infortuni (Anagrafica C85 -> riga 84 0-idx)
        # Attenzione: l'Anagrafica usa coordinate assolute. C85 è $S2.$C$85.
        row_inf = SheetUtils.uFindStringCol('Ritenute per infortuni:', 1, oS2, start=0, equal=1)

        if r_infortuni is not None:
            scrivi(r_infortuni, f"=({rf(r_imp_rib)}+{rf(r_sic_mis)})*$S2.$C${row_inf + 1}")

        # Anticipazione = (Importo ribassato + Sicurezza) * Incidenza anticipazione (Anagrafica C80)
        row_ant = SheetUtils.uFindStringCol('Incidenza Anticipazione:', 1, oS2, start=0, equal=1)

        # Il recupero non supera l'Anticipazione annotata in S2 (colonna C)
        ref_ant_tot = _riferimento_anticipazione_S2(oS2)

        if r_anticipo is not None:
            expr_ant = f"({rf(r_imp_rib)}+{rf(r_sic_mis)})*$S2.$C${row_ant + 1}"
            if ref_ant_tot:
                expr_ant = f"MIN({expr_ant};{ref_ant_tot})"
            scrivi(r_anticipo, f"={expr_ant}")

            # Anticipazione ancora da recuperare (importo ancora garantito)
            if r_residuo is not None and ref_ant_tot:
                oS2.getCellByPosition(4, xS2 + r_residuo).String = "Anticipazione ancora da recuperare"
                scrivi(r_residuo, f"={ref_ant_tot}-{rf(r_anticipo)}")

        # Totale detrazioni = Garanzia + Infortuni + Recupero anticipazione
        if r_detraz is not None:
            somma_detraz = "+".join(filter(lambda x: x != "0", [rf(r_garanzia), rf(r_infortuni), rf(r_anticipo)]))
            if somma_detraz:
                scrivi(r_detraz, f"={somma_detraz}")

        # Importo Certificato = Importo ribassato + Sicurezza - Totale detrazioni
        if r_certif is not None:
            if credito is not None:
                scrivi(r_certif, credito)
            elif nSal == 1:
                scrivi(r_certif, f"={rf(r_imp_rib)}+{rf(r_sic_mis)}-{rf(r_detraz)}")
            else:
                # cert_prec = _col_letter(col - 1) + str(xS2 + r_detraz + 2)
                certif = f"SUM({_col_letter(yS2+1)}{r_certif+3}:{_col_letter(col-1)}{r_certif+3})"
                scrivi(r_certif, f"={rf(r_imp_rib)}+{rf(r_sic_mis)}-{rf(r_detraz)}-{certif}")

        # In S2 vanno solo valori: le formule temporanee diventano numeri
        for cell in celle_scritte:
            cell.Value = cell.Value

    except Exception as e:
        # Non bloccante: errore nel popolamento S2 non deve interrompere il SAL
        try:
            DLG.errore(f"Errore aggiornamento S2: {e}")
        except:
            pass


########################################################################

def _riempi_pagina(oSheet, insertAt, col=2, last_col=9, h_pagina=25510, margine=2000, max_filler=100, inizio_blocco=None, ottimizza_altezze=False, col_stampa_fine=None):
    """
    Riempie lo spazio residuo nella pagina corrente con righe tratteggiate.

    Lo spazio già occupato nella pagina si ricava simulando l'impaginazione di Calc
    riga per riga con le altezze reali: una riga non viene mai spezzata, quindi ogni
    salto pagina automatico lascia un vuoto a fondo pagina. Una stima per modulo
    sull'altezza totale lo ignora e produce pagine con solo filler.

    inizio_blocco: indice della prima riga dell'area di stampa del blocco. Se None si
    parte dall'ultimo salto pagina manuale prima di insertAt (o dalla prima riga).

    col_stampa_fine: ultima colonna dell'area di stampa, usata per la scala di stampa
    quando l'area non è ancora definita (default: last_col).

    ottimizza_altezze: durante la generazione il ricalcolo delle altezze è spesso
    disattivato (DocumentRefresh(False) => IsAdjustHeightEnabled = False) e le righe
    con testo a capo hanno ancora l'altezza predefinita, quindi lo spazio libero
    risulterebbe sovrastimato. Con True le altezze delle righe del blocco vengono
    ricalcolate prima della misura (stesso risultato della passata finale di
    GeneraSAL/GeneraRegistro) e lo stato del documento viene ripristinato.

    Ritorna il numero di righe filler effettivamente inserite.
    """
    PL.comando('CalculateHard')

    scala = 1.0
    try:
        oDoc = LeenoUtils.getDocument()
        pageStyles = oDoc.StyleFamilies.getByName("PageStyles")
        pageStyle = pageStyles.getByName(oSheet.PageStyle)
        
        pageHeight = pageStyle.Height
        topMargin = pageStyle.TopMargin
        bottomMargin = pageStyle.BottomMargin
        
        headerH = pageStyle.HeaderHeight if getattr(pageStyle, "HeaderIsOn", False) else 0
        headerDist = pageStyle.HeaderBodyDistance if getattr(pageStyle, "HeaderIsOn", False) else 0
        
        footerH = pageStyle.FooterHeight if getattr(pageStyle, "FooterIsOn", False) else 0
        footerDist = pageStyle.FooterBodyDistance if getattr(pageStyle, "FooterIsOn", False) else 0
        
        h_pagina_calc = pageHeight - topMargin - bottomMargin - headerH - headerDist - footerH - footerDist
        if h_pagina_calc > 0:
            h_pagina = h_pagina_calc

        # Scala di stampa: con "adatta alla larghezza di 1 pagina" Calc riduce la stampa
        # se le colonne sono più larghe dell'area utile, e in ogni pagina entrano più righe
        if getattr(pageStyle, "ScaleToPagesX", 0) == 1:
            c_ini, c_fin = 0, (col_stampa_fine if col_stampa_fine is not None else last_col)
            for _area in oSheet.getPrintAreas():
                if _area.StartRow <= insertAt <= _area.EndRow:
                    c_ini, c_fin = _area.StartColumn, _area.EndColumn
                    break
            larghezza = sum(oSheet.Columns.getByIndex(_c).Width
                            for _c in range(c_ini, c_fin + 1) if oSheet.Columns.getByIndex(_c).IsVisible)
            utile = pageStyle.Width - pageStyle.LeftMargin - pageStyle.RightMargin
            if larghezza > utile > 0:
                scala = max(10, int(utile * 100 / larghezza)) / 100.0
        elif getattr(pageStyle, "ScaleToPages", 0) == 0 and 0 < getattr(pageStyle, "PageScale", 100) != 100:
            scala = pageStyle.PageScale / 100.0
    except Exception:
        pass

    # Calcola l'altezza delle righe da ripetere (TitleRows) se presenti
    h_title = 0
    t_start, t_end = -1, -1
    try:
        if oSheet.getPrintTitleRows():
            title_range = oSheet.getTitleRows()
            t_start, t_end = title_range.StartRow, title_range.EndRow
            for i in range(title_range.StartRow, title_range.EndRow + 1):
                r_title = oSheet.getRows().getByIndex(i)
                if r_title.IsVisible:
                    h_title += r_title.Height
    except Exception:
        pass

    # Area utile di ogni pagina, al netto delle righe da ripetere
    # (altezze in unità del foglio: la pagina stampata contiene h_pagina / scala)
    h_content = h_pagina / scala - h_title
    if h_content <= 0:
        h_content = h_pagina / scala

    oRows = oSheet.getRows()

    # Prima riga della pagina da cui partire: inizio del blocco di stampa oppure
    # ultimo salto pagina manuale prima di insertAt
    if inizio_blocco is not None:
        inizio = max(0, inizio_blocco)
    else:
        inizio = 0
        for r in range(insertAt - 1, 0, -1):
            try:
                if oRows.getByIndex(r).IsStartOfNewPage:
                    inizio = r
                    break
            except Exception as _exc:
                LeenoUtils.log_errore('_riempi_pagina: ricerca salto pagina', _exc)
                break

    # Con il ricalcolo altezze disattivato le righe a altezza automatica (OptimalHeight)
    # hanno ancora l'altezza predefinita e Rows.OptimalHeight non ha effetto: lo si
    # riabilita solo per il tempo della misura. Le righe a altezza fissa non si toccano
    # e se il ricalcolo è già attivo le altezze sono aggiornate.
    oDocAltezze, adjust_prec = None, None
    if ottimizza_altezze and insertAt > inizio:
        try:
            oDocAltezze = LeenoUtils.getDocument()
            adjust_prec = oDocAltezze.IsAdjustHeightEnabled
            if adjust_prec:
                oDocAltezze, adjust_prec = None, None
            else:
                oDocAltezze.IsAdjustHeightEnabled = True
                for r in range(inizio, insertAt):
                    riga = oRows.getByIndex(r)
                    if riga.IsVisible and riga.OptimalHeight:
                        riga.OptimalHeight = True
        except Exception as _exc:
            LeenoUtils.log_errore('_riempi_pagina: ricalcolo altezze', _exc)

    # Simula l'impaginazione: spazio occupato nell'ultima pagina prima di insertAt
    try:
        ingombro_pag = 0
        for r in range(inizio, insertAt):
            if t_start <= r <= t_end:
                continue  # righe ripetute: già sottratte da h_content
            riga = oRows.getByIndex(r)
            if not riga.IsVisible:
                continue
            h_riga = riga.Height
            if r > inizio and riga.IsStartOfNewPage:
                ingombro_pag = 0
            elif ingombro_pag > 0 and ingombro_pag + h_riga > h_content:
                ingombro_pag = 0  # la riga non entra: Calc la porta nella pagina dopo
            ingombro_pag += h_riga
    except Exception as _exc:
        LeenoUtils.log_errore('_riempi_pagina: simulazione impaginazione', _exc)
        return 0
    finally:
        if oDocAltezze is not None and adjust_prec is not None:
            try:
                oDocAltezze.IsAdjustHeightEnabled = adjust_prec
            except Exception as _exc:
                LeenoUtils.log_errore('_riempi_pagina: ripristino IsAdjustHeightEnabled', _exc)

    spazio_da_coprire = h_content - ingombro_pag - margine

    if spazio_da_coprire <= 0:
        return 0

    filler = "––––––––––––––––––––––––––––––"

    # Inserisce UNA riga di prova per misurare l'altezza reale della riga filler
    oSheet.getRows().insertByIndex(insertAt, 1)
    oSheet.getCellRangeByPosition(0, insertAt, last_col, insertAt).CellStyle = "Ultimus_centro_bordi_lati"
    oSheet.getCellByPosition(col, insertAt).String = filler

    h_filler = oSheet.getRows().getByIndex(insertAt).Height
    if h_filler <= 0:
        h_filler = 500  # fallback di sicurezza

    # Calcola il numero totale di righe che ci stanno (inclusa quella di prova)
    num_righe = min(max_filler, int(spazio_da_coprire // h_filler))
    if num_righe <= 0:
        # Lo spazio non basta nemmeno per una riga: rimuovi la prova
        oSheet.getRows().removeByIndex(insertAt, 1)
        return 0

    # Inserisci le righe rimanenti (ne abbiamo già 1)
    if num_righe > 1:
        oSheet.getRows().insertByIndex(insertAt + 1, num_righe - 1)

        # Formattazione batch delle righe aggiuntive
        oRange = oSheet.getCellRangeByPosition(0, insertAt + 1, last_col, insertAt + num_righe - 1)
        oRange.CellStyle = "Ultimus_centro_bordi_lati"

        # Testo filler nelle righe aggiuntive
        oFillerRange = oSheet.getCellRangeByPosition(col, insertAt + 1, col, insertAt + num_righe - 1)
        oFillerRange.setDataArray(tuple((filler,) for _ in range(num_righe - 1)))

    # (L'applicazione dello stile "Ultimus_" è delegata al chiamante se necessaria)

    return num_righe


def insrow():
    """
    Riempie l'ultima pagina con righe tratteggiate.
    Usa il metodo VBasic collaudato: inserisce righe una alla volta finché
    Calc non segnala un salto pagina sulla riga appena inserita.
    Funziona per CONTABILITA (Libretto), Registro e SAL.
    """
    oDoc = LeenoUtils.getDocument()
    oSheet = oDoc.CurrentController.ActiveSheet
    oRanges = oDoc.NamedRanges

    nSh = {'CONTABILITA': '_Lib_', 'Registro': '_Reg_', 'SAL': '_SAL_'}

    prefix = nSh.get(oSheet.Name)
    if not prefix: return

    try:
        last_indices = ultimo_sal()
        if not last_indices: return
        nSal = last_indices[-1]
        nomearea = prefix + str(nSal)
    except: return

    if not oRanges.hasByName(nomearea): return

    oNamedRange = oRanges.getByName(nomearea).ReferredCells.RangeAddress
    sRow = oNamedRange.StartRow
    iRow = oNamedRange.EndRow
    insertAt = iRow

    col = 2 if oSheet.Name == 'CONTABILITA' else 1
    last_col = 9  # Colonne A-J per CONTABILITA

    num_righe = _riempi_pagina(oSheet, insertAt, col=col, last_col=last_col, inizio_blocco=sRow, ottimizza_altezze=True,
                               col_stampa_fine=11 if oSheet.Name == 'CONTABILITA' else None)

    if num_righe > 0:
        # Applica stile "Ultimus_" alla riga vuota successiva all'ultimo filler
        oSheet.getCellRangeByPosition(0, insertAt + num_righe, last_col, insertAt + num_righe).CellStyle = "Ultimus_"
        
        # Aggiorna l'area nominale per includere le nuove righe
        area_rif = f"$A${sRow+1}:$AJ${iRow + num_righe + 1}"
        SheetUtils.NominaArea(oDoc, oSheet.Name, area_rif, nomearea)



def _leggi_dato_anagrafico(oSheet, label):
    '''
    Ritorna il valore della colonna C accanto all'etichetta `label` (colonne B e A).
    Vedi SheetUtils.leggi_dato_etichettato, che gestisce anche le etichette ripetute.
    '''
    return SheetUtils.leggi_dato_etichettato(oSheet, label)


def firme_libretto(lrowF=None, oSheet=None, col=None, aggiungi_spazio=True):
    """
    Inserisce i dati per le firme nel foglio specificato o in quello attivo,
    con spaziatura uniforme. Funziona per Contabilità, Registro e SAL.

    Args:
        lrowF:  indice di riga (0-based) da cui iniziare ad inserire le firme.
        oSheet: foglio di destinazione; se None usa il foglio attivo.
        col:    colonna (0-based) in cui scrivere le firme. Se None la colonna
                viene scelta automaticamente in base al nome del foglio
                (Registro→8, SAL→5, altri→2).
    """
    oDoc = LeenoUtils.getDocument()

    # Se non passiamo il foglio, prendiamo quello attivo
    if oSheet is None:
        oSheet = oDoc.CurrentController.ActiveSheet

    oS2 = oDoc.getSheets().getByName("S2")
    R = lambda label: _leggi_dato_anagrafico(oS2, label)

    # --- 1. Recupero dati da S2 ---
    luogo_raw = R('Località')
    ultimo_token = luogo_raw.split(" ")[-1] if luogo_raw else ""
    luogo = f"{ultimo_token}, " if ultimo_token else "Data, "

    # --- 2. Gestione Riga di Partenza ---
    if lrowF is None:
        lrowF = LeenoSheetUtils.cercaUltimaVoce(oSheet) + 1

    # --- 3. Composizione Lista Firme ---
    firme = []
    data_firma = _DATA_ATTI.strftime('%d/%m/%Y') if _DATA_ATTI else '___/___/_________'
    firme.append(f"{luogo} {data_firma}") # Data

    impresa = R('Appaltatore') or R('Impresa')
    if impresa:
        firme.append(f"L'Impresa esecutrice\n({impresa})")

    doc = R('Direttore Operativo Contabile')
    if doc:
        firme.append(f"Il Direttore Operativo Contabile\n({doc})")

    dos = R('Direttore Operativo per le Strutture')
    if dos:
        firme.append(f"Il Direttore Operativo per le Strutture\n({dos})")

    doi = R('Direttore Operativo per gli Impianti')
    if doi:
        firme.append(f"Il Direttore Operativo per gli Impianti\n({doi})")

    cse = R('C.S.E.') or R('Coordinatore per la Sicurezza') or R('C.S.P.')
    if cse:
        firme.append(f"Visto: il C.S.E.\n({cse})")

    dl = R('Direttore Lavori') or R('Direttore dei Lavori')
    if dl:
        firme.append(f"Il Direttore dei Lavori\n({dl})")

    # --- 4. Inserimento Righe e Scrittura ---
    # Colonna di destinazione: usa il parametro `col` se fornito,
    # altrimenti sceglie in base al nome del foglio
    # (Registro→I/8, SAL→F/5, Contabilità→C/2).
    if col is None:
        col = 2  # Default (CONTABILITA)
        if oSheet.Name == "Registro": col = 8
        elif oSheet.Name == "SAL": col = 5

    # Inserimento spazio fisico
    num_righe_firme = len(firme) * 3
    oSheet.getRows().insertByIndex(lrowF, num_righe_firme)

    # Stile bordi laterali su tutte le colonne delle righe delle firme
    oSheet.getCellRangeByPosition(0, lrowF, 5, lrowF + num_righe_firme - 1).CellStyle = "Ultimus_centro_bordi_lati"

    riga_corrente = lrowF + 1
    for firma in firme:
        oCell = oSheet.getCellByPosition(col, riga_corrente)
        oCell.String = firma # Usiamo String invece di Formula per evitare errori con i nomi

        # Formattazione minima: allineamento a destra per Registro/SAL
        if col > 2:
            oCell.HoriJustify = 3 # Right

        oCell.IsTextWrapped = True

        riga_corrente += 3

    # Inserisce un ulteriore spazio finale prima del limite area stampa solo se richiesto
    if aggiungi_spazio:
        oSheet.getRows().insertByIndex(riga_corrente - 2, 2)
        # Se non si aggiunge spazio, riga_corrente si trova dopo l'area firme;
        # altrimenti riga_corrente rimane invariato (poiché l'insert non aggiorna la var) ma le righe slittano in basso.

    # RESTITUISCE l'indice dell'ultima riga (fondamentale per area_sal e area_reg)
    return riga_corrente


########################################################################
@LeenoUtils.release_ram
@with_progress_reclaim(manager_attr='progress')
def GeneraAttiContabili():
    """Avvia la generazione coordinata degli atti contabili sul documento attivo."""
    oDoc = LeenoUtils.getDocument()
    EseguiContabilita(oDoc)
    return

def EseguiContabilita(oDoc):
    ''' Coordina la generazione degli atti contabili con barra di stato visibile '''
    global _DATA_ATTI
    indicator = oDoc.getCurrentController().getStatusIndicator()
    riepilogo = None  # resta None con lo Stato Finale: nessun CdP
    try:
        from pyleeno import oDialog1
        while oDialog1.getControl('a_voce').Text == '&1367.Dialogviste_N.a_voce.Text':
            try:

                oDialog1.endExecute()
            except:
                oDialog1.dispose()
            oDialog1.dispose()
            Dialogs.Info(Text = 'Devi prima inserire un valore nella casella "a voce".', Title = 'Informazione')
            # PL.scelta_viste()
            return

        # Data di emissione degli atti, scelta nel dialogo (None = oggi)
        _DATA_ATTI = _leggi_data_atti_dialogo(oDialog1)

        # Misure di SAL gia' registrati modificate dopo la registrazione: si emette solo se accettate
        if not sal_registrati_integri(oDoc):
            PL.chiudi_dialoghi()
            return

        # Voci gia' tutte registrate e atti emessi: si puo' emettere solo il SAL finale
        oSheetAtt = oDoc.CurrentController.ActiveSheet
        if oSheetAtt.Name == 'CONTABILITA' and ultimo_sal() and tutte_voci_registrate(oSheetAtt):
            PL.chiudi_dialoghi()
            if GeneraSALFinale(oDoc):
                mostra_sal('FINALE')
                Dialogs.Info(Text='SAL finale emesso con successo.')
            return

        # Controlli preliminari su S2 per evitare di processare tutto se mancano dati
        oS2 = oDoc.getSheets().getByName('S2')
        aliquota_iva_check = _leggi_iva_da_S2(oS2)
        aliquota_anticipo_check = _leggi_anticipo_da_S2(oS2)
        aliquota_infortuni_check = _leggi_infortuni_da_S2(oS2)
        aliquota_garanzie_check = _leggi_dato_anagrafico(oS2, 'garanzia:')

        allerte = []
        if aliquota_infortuni_check == 0:
            allerte.append("Ritenuta per infortuni")
        if aliquota_anticipo_check == 0:
            allerte.append("Recupero Anticipazione")
        if aliquota_iva_check == 0:
            allerte.append("I.V.A.")
        if aliquota_garanzie_check == 0 or aliquota_garanzie_check == '':
            allerte.append("Garanzia")

        if allerte:
            msg = "I seguenti valori mancano o sono impostati a 0:\n- " + "\n- ".join(allerte) + "\n\nVuoi procedere ugualmente?\n\n(Scegliendo 'No', verrà annullata l'intera generazione degli atti in corso)"
            if Dialogs.DLG_ask(IconType="warning", Title="Valori mancanti o a zero", Text=msg) != 1:
                # _annulla_ultimo_sal_core(oDoc, rigenera_cdp=False)
                PL.chiudi_dialoghi()
                PL.GotoSheet('S2')                
                return

        # Blocca l'interfaccia per evitare sfarfallio e velocizzare
        oDoc.lockControllers()

        # Avvia l'indicatore (totale passi: 5)
        indicator.start("Inizializzazione contabilità...", 5)
        indicator.setValue(1)

        # Flag "Stampa date" e data di emissione degli atti
        stampa_date = True
        try:
            from pyleeno import oDialog1 as _dlg0
            stampa_date = bool(_dlg0.getControl('StampaDate').State)
            cfg.write('Contabilita', 'stampa_date', '1' if stampa_date else '0')
        except Exception as _exc:
            LeenoUtils.log_errore('Atti: lettura "Stampa date"', _exc)

        # 1. Genera il Libretto
        PL.struttura_off()
        indicator.setText("Generazione Libretto delle Misure...")
        dati = GeneraLibretto(oDoc)
        if not dati:
            return
        if not stampa_date:
            nascondi_date_libretto(oDoc, dati[0])

        indicator.setValue(2)

        # 2. Passa i dati al Registro
        indicator.setText("Aggiornamento Registro di Contabilità...")
        GeneraRegistro(oDoc, dati)
        indicator.setValue(3)

        # 3. Passa i dati al SAL
        indicator.setText("Compilazione Stato Avanzamento Lavori (SAL)...")
        # Legge il flag StatoFinale dal controllo del dialogo (ancora aperto)
        stato_finale = False
        try:
            from pyleeno import oDialog1 as _dlg
            stato_finale = bool(_dlg.getControl('StatoFinale').State)
        except Exception:
            pass
        GeneraSAL(oDoc, dati, stato_finale=stato_finale)
        indicator.setValue(4)

        # 4. Genera il Certificato di Pagamento (non con lo Stato Finale)
        if not stato_finale:
            indicator.setText("Compilazione Certificato di Pagamento...")
            riepilogo = GeneraCdP(oDoc, dati)

        indicator.setValue(5)

    except Exception as e:
        DLG.errore(f"Errore durante l'esecuzione: {str(e)}")
    finally:
        _DATA_ATTI = None
        # Molto importante: sblocca sempre i controller e chiudi l'indicatore
        try:
            indicator.end()
        except:
            pass
        LeenoUtils.DocumentRefresh(True)

    # L'adattamento dell'altezza va impartito dopo la compilazione dei documenti
    # e prima del raggruppamento delle celle (mostra_sal), ma solo dopo aver
    # riattivato il refresh del documento (unlockControllers + DocumentRefresh).
    oController = oDoc.getCurrentController()
    for foglio in ("Registro", "SAL", "CdP"):
        if oDoc.getSheets().hasByName(foglio):
            oSh = oDoc.getSheets().getByName(foglio)
            oController.setActiveSheet(oSh)
            LeenoSheetUtils.adattaAltezzaRiga(oSh)
    listaSal = ultimo_sal()
    if listaSal:
        nSal = int(listaSal[-1])
        mostra_sal(nSal)
    if oDoc.getSheets().hasByName("CdP"):
        oController.setActiveSheet(oDoc.getSheets().getByName("CdP"))

    _mostra_riepilogo_cdp(riepilogo)




# CONTABILITA ## CONTABILITA ## CONTABILITA ## CONTABILITA ## CONTABILITA #
########################################################################
########################################################################
# CERTIFICATO DI PAGAMENTO ## CdP ## CdP ## CdP ## CdP ## CdP ## CdP #
########################################################################

def _col_letter(n):
    '''Converte indice colonna 0-based in lettera/e (es. 0→A, 25→Z, 26→AA).'''
    return SheetUtils.colonnaInLettera(n)


def _intero_in_lettere(n):
    '''Converte un intero non-negativo in lettere italiane.'''
    if n == 0:
        return 'zero'
    uni = ['', 'uno', 'due', 'tre', 'quattro', 'cinque', 'sei',
           'sette', 'otto', 'nove', 'dieci', 'undici', 'dodici',
           'tredici', 'quattordici', 'quindici', 'sedici',
           'diciassette', 'diciotto', 'diciannove']
    deci = ['', '', 'venti', 'trenta', 'quaranta', 'cinquanta',
            'sessanta', 'settanta', 'ottanta', 'novanta']

    def _sotto_mille(m):
        """Converte in lettere italiane una cifra intera minore di mille."""
        if m == 0:
            return ''
        if m < 20:
            return uni[m]
        d, u = divmod(m, 10)
        tens = deci[d]
        if u in (1, 8):
            tens = tens[:-1]
        return tens + (uni[u] if u else '')

    def _centinaia(m):
        """Converte in lettere italiane le centinaia di un numero."""
        if m == 0:
            return ''
        c, resto = divmod(m, 100)
        pref = 'cento' if c == 1 else (uni[c] + 'cento' if c else '')
        if pref and 80 <= resto < 90:
            pref = pref[:-1]
        return pref + _sotto_mille(resto)

    res = ''
    if n >= 1_000_000_000:
        q, n = divmod(n, 1_000_000_000)
        res += ('unmiliardo' if q == 1 else _centinaia(q) + 'miliardi')
    if n >= 1_000_000:
        q, n = divmod(n, 1_000_000)
        res += ('unmilione' if q == 1 else _centinaia(q) + 'milioni')
    if n >= 1_000:
        q, n = divmod(n, 1_000)
        res += ('mille' if q == 1 else _centinaia(q) + 'mila')
    res += _centinaia(n)
    return res


def numero_in_lettere_euro(importo):
    '''
    Converte un importo in euro in lettere italiane.
    Esempio: 1234.56 → "milleduecentotrentaquattro/56"
    '''
    if importo < 0:
        return 'meno ' + numero_in_lettere_euro(-importo)
    euro = int(importo)
    cent = round((importo - euro) * 100)
    return f'{_intero_in_lettere(euro)}/{cent:02d}'


def _trova_riva(oCdP, testo, col_hint=None, equal=1):
    '''
    Cerca `testo` nel foglio CdP e restituisce (row, col) 0-indexed.
    Se col_hint è fornito, cerca solo in quella colonna.
    Ritorna (None, None) se non trovato.
    Se equal=0 esegue ricerca substring.
    '''
    try:
        if col_hint is not None:
            row = SheetUtils.uFindStringCol(testo, col_hint, oCdP, equal=equal)
            if row is not None:
                return int(row), col_hint

        if equal == 0:
            # Ricerca substring su tutto il foglio (limite 10 colonne)
            max_r = SheetUtils.getLastUsedRow(oCdP)
            for r in range(max_r + 1):
                for c in range(10):
                    if testo.lower() in oCdP.getCellByPosition(c, r).String.lower():
                        return r, c
        else:
            result = SheetUtils.uFindString(testo, oCdP)
            if result:
                return result[1], result[0]
    except Exception as _exc:
        LeenoUtils.log_errore('_trova_riva: ricerca di %r' % testo, _exc)
    return None, None


def setup_foglio_CdP(oDoc, force_clean=False):
    """
    Prepara il foglio CdP nel documento.
    Se non esiste (o force_clean=True), lo importa pulito dal template.
    Se esiste già e force_clean=False, restituisce il foglio esistente per appendere i nuovi CdP.
    Ritorna l'oggetto sheet o None se fallisce.
    """
    if not force_clean and oDoc.getSheets().hasByName('CdP'):
        return oDoc.getSheets().getByName('CdP')

    # Costruisce il percorso del template
    template_path = uno.fileUrlToSystemPath(PL.LeenO_path() + '/template/leeno/Computo_LeenO.ods')

    # Determina la posizione di inserimento: a destra di SAL o alla fine
    pos = oDoc.getSheets().Count
    if oDoc.getSheets().hasByName('SAL'):
        pos = oDoc.getSheets().getByName('SAL').getRangeAddress().Sheet + 1

    # Se il foglio CdP esiste già e si forza il reset, lo rimuove per ricrearlo da zero
    if oDoc.getSheets().hasByName('CdP'):
        idx = oDoc.getSheets().getByName('CdP').getRangeAddress().Sheet
        oDoc.getSheets().removeByName('CdP')
        # Corregge la posizione se necessario
        if idx < pos:
            pos = idx

    # Carica il template in modalità nascosta
    oTemplate = DocUtils.loadDocument(template_path, Hidden=True)
    if not oTemplate:
        Dialogs.Exclamation(
            Title='Certificato di Pagamento',
            Text=f'Impossibile caricare il template:\n{template_path}'
        )
        return None

    try:
        oDoc.getSheets().importSheet(oTemplate, 'CdP', pos)
    except Exception as e:
        Dialogs.Exclamation(
            Title='Certificato di Pagamento',
            Text=f'Errore durante l\'importazione del foglio CdP:\n{str(e)}'
        )
        return None
    finally:
        if oTemplate:
            oTemplate.close(True)

    return oDoc.getSheets().getByName('CdP')


def _leggi_aliquota_da_S2(oS2, etichette, descrizione, default=0.0):
    '''
    Cerca in S2 (colonne A o B) la prima etichetta presente tra `etichette`,
    nell'ordine dato, e restituisce il valore della colonna C sulla stessa
    riga (anche 0). Se nessuna etichetta e' presente o la lettura fallisce
    restituisce `default`. `descrizione` serve al registro errori.
    '''
    try:
        for etichetta in etichette:
            for col in (0, 1):
                riga = SheetUtils.uFindStringCol(etichetta, col, oS2, start=0)
                if riga is not None:
                    return oS2.getCellByPosition(2, int(riga)).Value
    except Exception as _exc:
        LeenoUtils.log_errore(f'CdP: lettura {descrizione} da S2, uso {default}', _exc)
    return default


def _leggi_iva_da_S2(oS2):
    '''
    Aliquota IVA in S2 (etichetta "I.V.A.", poi "IVA"): float (es. 0.22 per
    22%) oppure 0 di default. Accetta anche 0% (reverse charge, esenzione).
    '''
    return _leggi_aliquota_da_S2(oS2, ('I.V.A.', 'IVA'), 'IVA', 0)


def _leggi_anticipo_da_S2(oS2):
    '''
    Aliquota di anticipazione in S2: float (es. 0.20 per 20%) oppure 0.0.
    '''
    return _leggi_aliquota_da_S2(
        oS2, ('Incidenza Anticipazione:', 'anticipazione'), 'anticipazione')


def _riferimento_anticipazione_S2(oS2):
    '''
    Riferimento assoluto (es. "$S2.$C$85") della cella "Anticipazione:"
    (importo annotato in anagrafica S2), solo se contiene un valore > 0.
    Altrimenti None: senza importo annotato non si applica alcun tetto.
    '''
    try:
        for col in (0, 1):
            riga = SheetUtils.uFindStringCol('Anticipazione:', col, oS2, start=0, equal=1)
            if riga is not None:
                if oS2.getCellByPosition(2, int(riga)).Value > 0:
                    return f'$S2.$C${int(riga) + 1}'
                return None
    except Exception as _exc:
        LeenoUtils.log_errore('CdP: lettura importo anticipazione da S2', _exc)
    return None


def _leggi_infortuni_da_S2(oS2):
    '''
    Aliquota ritenuta infortuni in S2: float (es. 0.005 per 0.5%) oppure 0.0.
    '''
    return _leggi_aliquota_da_S2(
        oS2, ('Ritenute per infortuni:', 'infortuni'), 'infortuni')


# Righe del template CdP (righe 0..44 del foglio CdP in Computo_LeenO.ods).
# Un blocco CdP e' formato dalla riga 0 (intestazione 'segue CdP'), da una riga
# vuota e dalle righe 1..44 del template: CDP_RIGHE_BLOCCO + 1 righe in tutto.
CDP_RIGHE_BLOCCO = 45


def _copia_blocco_template_cdp(oDoc, oCdP, base_start_row):
    '''
    Replica fedelmente nel foglio CdP, a partire da base_start_row, le righe 0..44
    del foglio CdP di Computo_LeenO.ods: unioni, stili, testi, formule e altezze.
    La riga 0 va in base_start_row, la riga base_start_row + 1 resta vuota e le righe
    1..44 vanno da base_start_row + 2. Le righe di destinazione (CDP_RIGHE_BLOCCO + 1)
    devono esistere gia'. Il template e' l'unico schema di
    riferimento: nessuna coordinata di cella e' riscritta a mano in questo modulo.
    Ritorna True se la copia riesce, False altrimenti.
    '''
    template_path = uno.fileUrlToSystemPath(PL.LeenO_path() + '/template/leeno/Computo_LeenO.ods')
    oTemplate = DocUtils.loadDocument(template_path, Hidden=True)
    if not oTemplate:
        return False
    nome_tmp = None
    try:
        oSheets = oDoc.getSheets()
        idx = oSheets.importSheet(oTemplate, 'CdP', oSheets.getCount())
        oTmp = oSheets.getByIndex(idx)
        nome_tmp = oTmp.getName()
        src_tit = oTmp.getCellRangeByPosition(0, 0, 5, 0).getRangeAddress()
        src_corpo = oTmp.getCellRangeByPosition(0, 1, 5, CDP_RIGHE_BLOCCO - 1).getRangeAddress()
        oCdP.copyRange(oCdP.getCellByPosition(0, base_start_row).getCellAddress(), src_tit)
        oCdP.copyRange(oCdP.getCellByPosition(0, base_start_row + 2).getCellAddress(), src_corpo)
        for i in range(CDP_RIGHE_BLOCCO):
            r_dst = base_start_row + i + (1 if i > 0 else 0)
            oCdP.getRows().getByIndex(r_dst).Height = oTmp.getRows().getByIndex(i).Height
        return True
    except Exception as _exc:
        LeenoUtils.log_errore('_copia_blocco_template_cdp: copia dal template', _exc)
        return False
    finally:
        try:
            if nome_tmp and oDoc.getSheets().hasByName(nome_tmp):
                oDoc.getSheets().removeByName(nome_tmp)
        except Exception as _exc:
            LeenoUtils.log_errore('_copia_blocco_template_cdp: rimozione foglio temporaneo', _exc)
        oTemplate.close(True)


def _testi_cdp(importo, articolo, n_cert):
    '''
    Testi del CdP che riportano l'importo: (testo CERTIFICA, titolo). L'importo e' quello della cella
    TOTALE GENERALE, cosi' titolo, certificazione e totale coincidono sempre.
    '''
    str_importo = f"{importo:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    certifica = (
        "C E R T I F I C A\n"
        f"CHE ai termini dell'articolo {articolo or '____'} del contratto si può pagare all'impresa "
        f"la rata di euro {str_importo} oltre IVA, se dovuta, come per legge.\n\n"
        f"Diconsi: (euro {numero_in_lettere_euro(importo)})."
    )
    titolo = (
        f"CERTIFICATO DI PAGAMENTO N. {n_cert}\n"
        f"PER IL PAGAMENTO DELLA RATA N. {n_cert} DI euro {str_importo}"
    )
    return certifica, titolo


def _congela_formule_cdp(oDoc, oCdP, riga_da, riga_a, col_a):
    '''
    Sostituisce con i loro valori le formule del blocco CdP (righe riga_da..riga_a, colonne 0..col_a):
    un CdP emesso e' un atto, non deve cambiare se cambiano S2 o le altre voci.
    '''
    oDoc.calculateAll()
    area = oCdP.getCellRangeByPosition(0, riga_da, col_a, riga_a)
    for ind in area.queryContentCells(16).getRangeAddresses():  # CellFlags.FORMULA
        sub = oCdP.getCellRangeByPosition(ind.StartColumn, ind.StartRow, ind.EndColumn, ind.EndRow)
        sub.setDataArray(sub.getDataArray())
    # le formule in errore restano formule dopo setDataArray: si tiene il testo dell'errore
    for ind in area.queryFormulaCells(4).getRangeAddresses():  # FormulaResult.ERROR
        for y in range(ind.StartRow, ind.EndRow + 1):
            for x in range(ind.StartColumn, ind.EndColumn + 1):
                cella = oCdP.getCellByPosition(x, y)
                cella.String = cella.String


def GeneraCdP(oDoc, dati=None, nSal=None, silent=False):
    """
    CERTIFICATO DI PAGAMENTO - Popola il foglio CdP per il SAL corrente.
    Consolida il CdP precedente, inserisce la riga titolo con stile 'uuuuu'
    e raggruppa le righe.
    """
    daVoce, aVoce = 1, ''
    if dati:
        nSal, daVoce, aVoce, _, _, _, tot_sic, tot_mdo, _ = dati
    elif nSal is None:
        listaSal = ultimo_sal()
        if not listaSal:
            return
        nSal = int(listaSal[-1])

    # Per determinare aVoce se non passata
    if not aVoce:
        try:
            oS2_tmp = oDoc.getSheets().getByName('S2')
            m_s2 = SheetUtils.uFindString('SITUAZIONE CONTABILE', oS2_tmp)
            if m_s2:
                aVoce = int(oS2_tmp.getCellByPosition(m_s2[0] + nSal, m_s2[1] + 24).Value)
        except Exception as _exc:
            LeenoUtils.log_errore('GeneraCdP: ricerca dell\'ultima voce del SAL', _exc)
            aVoce = ''

    # 1. Consolidamento del CdP precedente (formule sostituite da valori)
    if nSal > 1:
        prev_name = f"_CdP_{nSal - 1}"
        if oDoc.NamedRanges.hasByName(prev_name):
            try:
                prev_range_addr = oDoc.NamedRanges.getByName(prev_name).ReferredCells.RangeAddress
                sheet_cdp_prev = oDoc.Sheets.getByName('CdP')
                prev_cell_range = sheet_cdp_prev.getCellRangeByPosition(
                    prev_range_addr.StartColumn,
                    prev_range_addr.StartRow,
                    prev_range_addr.EndColumn,
                    prev_range_addr.EndRow
                )
                prev_data = prev_cell_range.getDataArray()
                prev_cell_range.setDataArray(prev_data)
            except Exception as _exc:
                LeenoUtils.log_errore('GeneraCdP: consolidamento CdP precedente', _exc)

    # 2. Setup del foglio CdP (creazione se non esiste, altrimenti riuso)
    oCdP = setup_foglio_CdP(oDoc, force_clean=(nSal == 1))
    if oCdP is None:
        return

    # Inserimento/scrittura intestazione in cima a ciascun CdP (stile 'uuuuu')
    # Ciascun CdP occupa CDP_RIGHE_BLOCCO + 1 righe (intestazione, riga vuota, righe 1..44 del template)
    str_aVoce = f" - 1÷{aVoce}" if aVoce else ""
    testo_titolo = f"segue CdP n.{nSal}{str_aVoce}"

    if nSal == 1:
        base_start_row = 0
    else:
        prev_name = f"_CdP_{nSal - 1}"
        if oDoc.NamedRanges.hasByName(prev_name):
            prev_addr = oDoc.NamedRanges.getByName(prev_name).ReferredCells.RangeAddress
            insRow = prev_addr.EndRow + 1
        else:
            insRow = (nSal - 1) * (CDP_RIGHE_BLOCCO + 1)

        base_start_row = insRow

        # Inserisce le righe per il nuovo CdP e vi replica il template (righe 0..44)
        oCdP.getRows().insertByIndex(base_start_row, CDP_RIGHE_BLOCCO + 1)
        if not _copia_blocco_template_cdp(oDoc, oCdP, base_start_row):
            LeenoUtils.log_errore('GeneraCdP: copia del template CdP', RuntimeError('copia non riuscita'))

    if nSal == 1:
        # Il foglio importato dal template non ha la riga vuota sotto l'intestazione
        oCdP.getRows().insertByIndex(1, 1)

    # Riga vuota sotto l'intestazione
    oRigaVuota = oCdP.getCellRangeByPosition(0, base_start_row + 1, 5, base_start_row + 1)
    oRigaVuota.merge(False)
    oRigaVuota.clearContents(VALUE + DATETIME + STRING + FORMULA)
    oRigaVuota.CellStyle = "Default"

    # Riga titolo del blocco: la riga 0 del template e' unita su A:F, la si separa
    # perche' il testo va in B con stile 'uuuuu'
    oRigaTitolo = oCdP.getCellRangeByPosition(0, base_start_row, 5, base_start_row)
    oRigaTitolo.merge(False)
    oRigaTitolo.CellStyle = "uuuuu"
    oCdP.getCellByPosition(1, base_start_row).String = testo_titolo
    if nSal > 1:
        try:
            oCdP.getRows().getByIndex(base_start_row).IsStartOfNewPage = True
        except Exception as _exc:
            LeenoUtils.log_errore('GeneraCdP: interruzione di pagina del blocco', _exc)

    righe_inserite = 0

    # ── Dati S2 ──────────────────────────────────────────────────────────
    oS2 = oDoc.getSheets().getByName('S2')
    markerS2 = SheetUtils.uFindString('SITUAZIONE CONTABILE', oS2)
    yS2, xS2 = markerS2[0], markerS2[1]
    col_sal = yS2 + nSal          # colonna S2 del SAL corrente (0-based)
    s2_col  = _col_letter(col_sal) # lettera corrispondente

    aliquota_iva = _leggi_iva_da_S2(oS2)
    perc_iva_str = f'{aliquota_iva * 100:.0f}'

    aliquota_anticipo = _leggi_anticipo_da_S2(oS2)
    perc_anticipo_int = aliquota_anticipo * 100
    perc_anticipo_str = f'{perc_anticipo_int:.3f}'

    # Dati anagrafici
    committente = _leggi_dato_anagrafico(oS2, 'Committente') or _leggi_dato_anagrafico(oS2, 'Stazione Appaltante')
    provincia   = _leggi_dato_anagrafico(oS2, 'Località') or _leggi_dato_anagrafico(oS2, 'Ente')
    oggetto     = _leggi_dato_anagrafico(oS2, 'OGGETTO')
    impresa     = _leggi_dato_anagrafico(oS2, 'Appaltatore')
    nome_dl     = _leggi_dato_anagrafico(oS2, 'Direttore Lavori') or _leggi_dato_anagrafico(oS2, 'Direttore dei Lavori')
    nome_resp   = _leggi_dato_anagrafico(oS2, 'Responsabile') or _leggi_dato_anagrafico(oS2, 'R.U.P.') or _leggi_dato_anagrafico(oS2, 'RUP')
    luogo_raw   = _leggi_dato_anagrafico(oS2, 'Località')
    luogo       = luogo_raw.split(' ')[-1] if luogo_raw else ''
    data_odierna = date.today().strftime('%d/%m/%Y')  # il CdP non usa la "Data atti" del dialogo

    # Dati contratto
    data_contr  = _leggi_dato_anagrafico(oS2, 'Data contratto')
    rep_n       = _leggi_dato_anagrafico(oS2, 'Repertorio n.') or _leggi_dato_anagrafico(oS2, 'repertorio')
    reg_a       = _leggi_dato_anagrafico(oS2, 'Registrato a')
    data_reg    = _leggi_dato_anagrafico(oS2, 'Data registrazione')
    n_reg       = _leggi_dato_anagrafico(oS2, 'Registrazione n.')
    polizza_n   = _leggi_dato_anagrafico(oS2, 'Polizza n.') or _leggi_dato_anagrafico(oS2, 'Polizza')
    articolo    = _leggi_dato_anagrafico(oS2, 'Articolo contratto') or _leggi_dato_anagrafico(oS2, 'Articolo') or ''

    # ── Ancoraggi nel foglio CdP per il blocco corrente ───────────────────
    def R(testo, col=None):
        """Cerca testo nel blocco CdP corrente con ricerca substring (non esatta)."""
        if col is not None:
            r = SheetUtils.uFindStringCol(testo, col, oCdP, start=base_start_row, equal=0)
            return int(r) if r is not None else None
        # Cerca in colonne 0..5
        for c in range(6):
            r = SheetUtils.uFindStringCol(testo, c, oCdP, start=base_start_row, equal=0)
            if r is not None:
                return int(r)
        return None

    r_comm     = R('COMMITTENTE')
    r_imp      = R('IMPRESA')
    r_prov     = R('Provincia')
    r_ogg      = R('oggetto')
    r_Ncert    = R('N°')               # prima riga header blocco sinistra
    r_lavori   = R('Per lavori e somministrazioni')
    r_sogg     = R('SOMMANO importi soggetti')
    r_nonsogg  = R('SOMMANO importi NON soggetti')
    r_ritenuta = R('Ritenuta per infortuni')
    r_certprec = R('Ammontare dei Certificati')
    r_totdet   = R('TOTALE DETRAZIONE')
    r_credito  = R('RISULTA IL CREDITO')
    r_iva      = R('I.V.A.')
    r_totgen   = R('TOTALE GENERALE') or R('T O T A L E   G E N E R A L E')
    r_assic    = R('assicurato')
    r_certifica = R('C E R T I F I C A') or R('termini dell\'articolo') or R('si può pagare all\'impresa')
    r_luogo    = R('Luogo e data')

    # Colonna valori destra (F = 5 di default, verifica dalla riga sogg)
    val_col = 5
    if r_sogg is not None:
        for c in range(7, -1, -1):
            t = oCdP.getCellByPosition(c, r_sogg).Type.value
            if t != 'EMPTY':
                val_col = c
                break

    # Colonna importo blocco sinistra (D = 3 di default)
    imp_col_sx = 3
    if r_Ncert is not None:
        for c in range(5, 0, -1):
            t = oCdP.getCellByPosition(c, r_Ncert).Type.value
            if t != 'EMPTY':
                imp_col_sx = c
                break

    v = _col_letter(val_col)      # es. 'F'
    s = _col_letter(imp_col_sx)   # es. 'D'

    # ── 1. Intestazione ──────────────────────────────────────────────────
    if r_comm is not None:
        oCdP.getCellByPosition(4, r_comm).String = committente
    if r_imp is not None:
        oCdP.getCellByPosition(4, r_imp).String = impresa

    if r_prov is not None and provincia:
        for c in range(0, 6):
            cell = oCdP.getCellByPosition(c, r_prov)
            if 'Provincia' in cell.String:
                cell.String = provincia
                break
            if cell.Type.value == 'EMPTY':
                cell.String = provincia
                break

    if r_ogg is not None and oggetto:
        for c in range(0, 6):
            cell = oCdP.getCellByPosition(c, r_ogg)
            if 'oggetto' in cell.String.lower():
                cell.String = oggetto
                cell.IsTextWrapped = True
                try:
                    largh_totale = sum(
                        oCdP.getColumns().getByIndex(ci).Width
                        for ci in range(val_col + 1)
                    )
                    chars_per_riga = max(1, largh_totale // 220)
                    num_righe_testo = max(1, (len(oggetto) + chars_per_riga - 1) // chars_per_riga)
                    altezza_stimata = num_righe_testo * 400 + 100
                    oCdP.getRows().getByIndex(r_ogg).Height = max(
                        oCdP.getRows().getByIndex(r_ogg).Height,
                        altezza_stimata
                    )
                except Exception as _exc:
                    LeenoUtils.log_errore('GeneraCdP: altezza della riga oggetto', _exc)
                break

    # Cerca dinamicamente le righe in colonna 4 (E) a partire da xS2
    def trova_r_S2(testo, start_offset=0):
        """Cerca il numero di riga assoluto contenente la stringa cercata in colonna 4."""
        return _cerca_riga_S2(oS2, testo, xS2, start_offset)

    r2_certif   = trova_r_S2("certificato di pagamento")
    r2_n_cert   = trova_r_S2("certificato n.")

    # VISTO il Contratto... (scrive il testo dinamico con tutti i dati anagrafici)
    r_sottoscritto = R('IL SOTTOSCRITTO') or R('VISTO il Contratto')
    if r_sottoscritto is not None:
        visto_text = (
            "IL SOTTOSCRITTO DIRETTORE DEI LAVORI\n\n"
            f"VISTO il Contratto in data {data_contr or '____________'} "
            f"repertorio n. {rep_n or '________'} "
            f"registrato a {reg_a or '____________'} "
            f"in data {data_reg or '____________'} "
            f"al n. {n_reg or '________'} "
            "con il quale fu affidata alla predetta impresa l'esecuzione dei suindicati lavori;\n\n"
            "RISULTANDO dalla contabilità sino ad oggi che l'ammontare dei lavori eseguiti e delle spese fatte è quello in seguito riportato:"
        )
        for c in range(2, 6):
            cell = oCdP.getCellByPosition(c, r_sottoscritto)
            if 'SOTTOSCRITTO' in cell.String.upper() or 'VISTO' in cell.String.upper():
                cell.String = visto_text
                cell.IsTextWrapped = True
                break

    # Assicurazione operai
    if r_assic is not None and polizza_n:
        for rv in range(r_assic, r_assic + 3):
            for c in range(6):
                cell = oCdP.getCellByPosition(c, rv)
                if 'n.' in cell.String and '_' in cell.String:
                    cell.String = cell.String.replace('n.__________', f'n. {polizza_n}').replace('n.____', f'n. {polizza_n}')
                elif cell.String.strip() == 'n.':
                    for cc in range(c + 1, 7):
                        cv = oCdP.getCellByPosition(cc, rv)
                        if cv.Type.value == 'EMPTY' or '_' in cv.String:
                            cv.String = polizza_n
                            break

    # ── 2. Blocco sinistro: certificati precedenti ───────────────────────
    if r_Ncert is not None:
        r_first = r_Ncert + 1   # prima riga dati cert LIST
        num_cert = nSal - 1     # certificati precedenti da scrivere (1..nSal-1)

        # La lista occupa le righe fino alla riga del totale (stessa riga di 'per I.V.A.')
        if r_iva is not None:
            righe_disponibili = r_iva - r_first
        else:
            righe_disponibili = num_cert

        righe_da_inserire = num_cert - righe_disponibili
        if righe_da_inserire > 0:
            oCdP.getRows().insertByIndex(r_first + righe_disponibili, righe_da_inserire)
            righe_inserite = righe_da_inserire

            # Ricalcola gli ancoraggi che si sono spostati verso il basso
            r_sogg     = R('SOMMANO importi soggetti')
            r_nonsogg  = R('SOMMANO importi NON soggetti')
            r_ritenuta = R('Ritenuta per infortuni')
            r_certprec = R('Ammontare dei Certificati')
            r_totdet   = R('TOTALE DETRAZIONE')
            r_credito  = R('RISULTA IL CREDITO')
            r_iva      = R('I.V.A.')
            r_totgen   = R('TOTALE GENERALE') or R('T O T A L E   G E N E R A L E')
            r_certifica = R('C E R T I F I C A') or R('termini dell\'articolo') or R('si può pagare all\'impresa')
            r_luogo    = R('Luogo e data')
            r_lavori   = R('Per lavori e somministrazioni')
            r_sottoscritto = R('IL SOTTOSCRITTO') or R('VISTO il Contratto')
            r_assic    = R('assicurato')

        for i in range(1, nSal):
            r = r_first + (i - 1)
            col_i      = yS2 + i
            s2_col_i   = _col_letter(col_i)
            data_i = oS2.getCellByPosition(col_i, xS2 + 2).Value
            oCdP.getCellByPosition(0, r).Value  = i
            oCdP.getCellByPosition(1, r).Value = data_i
            if r2_certif is not None:
                oCdP.getCellByPosition(imp_col_sx, r).Formula =                     f'=$S2.${s2_col_i}${r2_certif + 1}'

        if r_iva is not None and r_first <= r_iva:
            oCdP.getCellByPosition(imp_col_sx, r_iva).Formula =                 f'=SUBTOTAL(9;{s}{r_first + 1}:{s}{r_iva})'

    r2_misura = trova_r_S2("a misura")
    r2_sic_mis = trova_r_S2("sicurezza", r2_misura - xS2) if r2_misura else None
    r2_imp_rib = trova_r_S2("importo ribassato")
    r2_infortuni = trova_r_S2("per infortuni")
    r2_anticipo = trova_r_S2("recupero anticipazione")

    # ── 3. Blocco destro: importi ─────────────────────────────────────────
    if r_lavori is not None and r2_certif is not None:
        ref = f'$S2.${s2_col}${r2_sic_mis + 1}+S2.${s2_col}${r2_imp_rib + 1}'
        oCdP.getCellByPosition(val_col, r_lavori).Formula =             f'=IF({ref}=0;"";{ref})'

    if r_sogg is not None and r_lavori is not None:
        sub = f'SUBTOTAL(9;{v}{r_lavori + 1}:{v}{r_sogg})'
        oCdP.getCellByPosition(val_col, r_sogg).Formula =             f'=IF({sub}=0;"";{sub})'

    if r_nonsogg is not None and r_sogg is not None:
        r_ns_start = r_sogg + 2
        oCdP.getCellByPosition(val_col, r_nonsogg).Formula =             f'=SUBTOTAL(9;{v}{r_ns_start + 1}:{v}{r_nonsogg})'

    if r_certprec is not None and r_iva is not None:
        ref_cert_prec = f'{s}{r_iva + 1}'
        oCdP.getCellByPosition(val_col, r_certprec).Formula =             f'=IF({ref_cert_prec}=0;"";{ref_cert_prec})'

    if r_ritenuta is not None and r2_infortuni is not None:
        ref = f'$S2.${s2_col}${r2_infortuni + 1}'
        oCdP.getCellByPosition(val_col, r_ritenuta).Formula =             f'=IF({ref}=0;"";{ref})'

    r_anticipo_cdp = R('b) Recupero anticipazione') or R('Recupero anticipazione')

    if r_anticipo_cdp is not None:

        # Il recupero non puo' superare l'Anticipazione annotata in S2
        ref_ant_tot = _riferimento_anticipazione_S2(oS2)

        if aliquota_anticipo > 0 and r_sogg is not None:
            expr_ant = f'{v}{r_sogg + 1}*{aliquota_anticipo}'
            if ref_ant_tot:
                expr_ant = f'MIN({expr_ant};{ref_ant_tot})'
            oCdP.getCellByPosition(val_col, r_anticipo_cdp).Formula = f'={expr_ant}'
        elif r2_anticipo is not None:
            ref_ant = f'$S2.${s2_col}${r2_anticipo + 1}'
            expr_ant = f'MIN({ref_ant};{ref_ant_tot})' if ref_ant_tot else ref_ant
            oCdP.getCellByPosition(val_col, r_anticipo_cdp).Formula = f'=IF({ref_ant}=0;"";{expr_ant})'
        else:
            oCdP.getCellByPosition(val_col, r_anticipo_cdp).Formula = '0'

        for c in range(val_col - 1, -1, -1):
            cell = oCdP.getCellByPosition(c, r_anticipo_cdp)
            lbl = cell.String
            if 'ANTICIP' in lbl.upper():
                new_lbl = f'b) Recupero anticipazione {perc_anticipo_str}%'
                # ref_ant e' definita solo nel ramo elif (r2_anticipo is not None).
                # Nel ramo aliquota_anticipo > 0, expr_ant e ref_ant sono entrambi
                # assenti: il confronto non ha senso, si mantiene la label con %.
                _ref_ant = locals().get('ref_ant')
                if _ref_ant is not None and expr_ant == _ref_ant:
                    new_lbl = 'b) Recupero anticipazione'
                cell.String = new_lbl
                break

    if r_totdet is not None and r_ritenuta is not None and r_certprec is not None:
        r_det_fine = max(r_ritenuta, r_certprec,
                         r_anticipo_cdp if r_anticipo_cdp is not None else 0)
        sub = f'=SUBTOTAL(9;{v}{r_ritenuta + 1}:{v}{r_det_fine + 1})'
        oCdP.getCellByPosition(val_col, r_totdet).Formula = sub

    if r_credito is not None and r_sogg is not None and r_totdet is not None:
        ns = f'+{v}{r_nonsogg + 1}' if r_nonsogg is not None else ''
        oCdP.getCellByPosition(val_col, r_credito).Formula =             f'={v}{r_sogg + 1}{ns}-{v}{r_totdet + 1}'

    if r_iva is not None:
        for c in range(val_col - 1, -1, -1):
            cell = oCdP.getCellByPosition(c, r_iva)
            lbl = cell.String
            if 'I.V.A.' in lbl:
                cell.String = f'per I.V.A. al {perc_iva_str}%'
                break

        oCdP.getCellByPosition(val_col, r_iva).Formula =             f'={v}{r_credito + 1}*{aliquota_iva}'

    if r_totgen is not None and r_credito is not None and r_iva is not None:
        expr = f'{v}{r_credito + 1}+{v}{r_iva + 1}'
        oCdP.getCellByPosition(val_col, r_totgen).Formula =             f'=IF({expr}=0;"";{expr})'

    # ── 4. Sezione CERTIFICA ─────────────────────────────────────────────
    importo_finale = 0.0

    if r_totgen is not None:
        was_auto = None
        try:
            was_auto = oDoc.isAutomaticCalculationEnabled()
            oDoc.enableAutomaticCalculation(True)
            oDoc.calculateAll()
            _v = oCdP.getCellByPosition(val_col, r_totgen).Value
            importo_finale = round(_v, 2)
        except Exception as _exc:
            LeenoUtils.log_errore('GeneraCdP: ricalcolo dell\'importo finale', _exc)
        finally:
            if was_auto is not None:
                oDoc.enableAutomaticCalculation(was_auto)

    if importo_finale == 0.0 and r2_certif is not None:
        _v = oS2.getCellByPosition(col_sal, r2_certif).Value
        importo_finale = round(_v, 2)

    str_n_cert = oS2.getCellByPosition(col_sal, r2_n_cert).String if r2_n_cert is not None else str(nSal)
    certifica_testo, titolo_testo = _testi_cdp(importo_finale, articolo, str_n_cert)

    _cella_certifica = None
    if r_certifica is not None:
        for c in range(10):
            cell = oCdP.getCellByPosition(c, r_certifica)
            txt_u = cell.String.upper()
            if 'C E R T I F I C A' in txt_u or 'TERMINI' in txt_u or 'PAGARE' in txt_u:
                cell.String = certifica_testo
                cell.IsTextWrapped = True
                _cella_certifica = cell
                break

    # ── 5. Firme ─────────────────────────────────────────────────────────
    if r_luogo is not None:
        oCdP.getCellByPosition(4, r_luogo).String = f'{luogo}, {data_odierna}'

    # Scansione firme limitata al blocco CdP corrente (da base_start_row in avanti)
    _max_col = SheetUtils.getLastUsedColumn(oCdP) if hasattr(SheetUtils, 'getLastUsedColumn') else 9
    _blocco_end_row = SheetUtils.getLastUsedRow(oCdP) + 1
    _scritto = False
    for _r in range(base_start_row, _blocco_end_row):
        for _col in range(_max_col + 1):
            if 'RESPONSABILE' in oCdP.getCellByPosition(_col, _r).String.upper():
                oCdP.getCellByPosition(_col, _r + 1).String = f'({nome_resp})'
                _scritto = True
                break
        if _scritto:
            break

    _cell_dl = None
    for _lbl_dl in ('Il Direttore dei Lavori', 'Direttore Lavori'):
        _lbl_dl_up = _lbl_dl.upper()
        for _r in range(base_start_row, _blocco_end_row):
            for _col in range(_max_col + 1):
                if _lbl_dl_up in oCdP.getCellByPosition(_col, _r).String.upper():
                    _cell_dl = oCdP.getCellByPosition(_col, _r)
                    break
            if _cell_dl:
                break
        if _cell_dl:
            break

    if _cell_dl is not None:
        txt = _cell_dl.String
        if 'n._' in txt and polizza_n:
            txt = txt.replace('n.__________', f'n. {polizza_n}')
        if f'({nome_dl})' not in txt:
            txt = txt.strip() + f'\n({nome_dl})'
        _cell_dl.String = txt
        _cell_dl.IsTextWrapped = True

    # ── 6. Titolo (CERTIFICATO DI PAGAMENTO...) ──────────────────────────
    r_tit_ancora = R('CERTIFICATO DI PAGAMENTO') or R('PAGAMENTO DELLA RATA')

    _cella_titolo = None
    if r_tit_ancora is not None:
        for c in range(10):
            cell = oCdP.getCellByPosition(c, r_tit_ancora)
            txt = cell.String.upper()
            if 'CERTIFICATO' in txt or 'RATA' in txt or cell.Formula.startswith('="CERTIFICATO'):
                cell.String = titolo_testo
                cell.IsTextWrapped = True
                _cella_titolo = cell
                break

    # ── 7. Area nominata e stampa ────────────────────────────────────────
    # Escludiamo la riga d'intestazione "segue CdP" (base_start_row) dall'area del NamedRange
    # in modo che il raggruppamento delle righe mantenga l'intestazione visibile all'esterno,
    # analogamente a quanto avviene per Registro e SAL.
    start_row_named = base_start_row + 1
    end_row_named = base_start_row + CDP_RIGHE_BLOCCO + righe_inserite
    area_cdp = f'$A${start_row_named + 1}:${_col_letter(val_col)}${end_row_named + 1}'
    SheetUtils.NominaArea(oDoc, 'CdP', area_cdp, f'_CdP_{nSal}')

    # L'area di stampa coincide con l'area dati '_CdP_n' (esclusa l'intestazione 'segue CdP')
    # e non ci sono righe da ripetere
    addr = oCdP.getCellRangeByPosition(0, start_row_named, val_col, end_row_named).getRangeAddress()
    oCdP.setPrintAreas((addr,))
    oCdP.setPrintTitleRows(False)

    # I dati del CdP emesso sono valori, non formule
    _congela_formule_cdp(oDoc, oCdP, base_start_row, end_row_named, val_col)

    # L'importo in cima al CdP e nel testo CERTIFICA coincide con il TOTALE GENERALE del foglio
    if r_totgen is not None:
        tot_generale = round(oCdP.getCellByPosition(val_col, r_totgen).Value, 2)
        if tot_generale != importo_finale:
            importo_finale = tot_generale
            certifica_testo, titolo_testo = _testi_cdp(importo_finale, articolo, str_n_cert)
            if _cella_certifica is not None:
                _cella_certifica.String = certifica_testo
            if _cella_titolo is not None:
                _cella_titolo.String = titolo_testo

    oCdP.getCellRangeByPosition(0, start_row_named, val_col, end_row_named).Rows.OptimalHeight = True
    LeenoSheetUtils.adattaAltezzaRiga(oCdP)
    PL.GotoSheet('CdP')

    # Dati aggiuntivi per il riepilogo
    imp_contratto = 0.0
    tot_lavori_oggi = 0.0
    r2_contratto = trova_r_S2("importo contrattuale") or trova_r_S2("contratto")
    if r2_contratto is not None:
        imp_contratto = oS2.getCellByPosition(col_sal, r2_contratto).Value
    r2_tot_lav = trova_r_S2("totale lavori") or trova_r_S2("lavori eseguiti")
    if r2_tot_lav is not None:
        tot_lavori_oggi = oS2.getCellByPosition(col_sal, r2_tot_lav).Value

    return {
        'nSal': nSal,
        'lavori': (oCdP.getCellByPosition(val_col, r_sogg).Value if r_sogg is not None else 0.0) + \
                  (oCdP.getCellByPosition(val_col, r_nonsogg).Value if r_nonsogg is not None else 0.0),
        'detrazioni': oCdP.getCellByPosition(val_col, r_totdet).Value if r_totdet is not None else 0.0,
        'netto': importo_finale,
        'iva': importo_finale * aliquota_iva,
        'totale': importo_finale * (1 + aliquota_iva),
        'imp_contratto': imp_contratto,
        'tot_lavori_oggi': tot_lavori_oggi,
        'cert_precedenti': oCdP.getCellByPosition(val_col, r_certprec).Value if r_certprec is not None else 0.0
    }


def _mostra_riepilogo_cdp(riepilogo, titolo="Atti contabili aggiornati con successo."):
    """Mostra la finestra di dialogo con il riepilogo del certificato di pagamento generato."""
    if not riepilogo:
        Dialogs.Info(Text=titolo)
        return

    n = riepilogo['nSal']
    lav = riepilogo['lavori']
    det = riepilogo['detrazioni']
    net = riepilogo['netto']
    iva = riepilogo['iva']
    tot = riepilogo['totale']
    i_contr = riepilogo['imp_contratto']
    cert_prec = riepilogo['cert_precedenti']

    # Importo lavori netto (complessivo a oggi)
    tot_lav_netto = cert_prec + net
    perc = (tot_lav_netto / i_contr * 100) if i_contr else 0.0

    msg = f"{titolo}\n\n"
    msg += f"RIEPILOGO CERTIFICATO DI PAGAMENTO N. {n}\n"
    msg += f"-------------------------------------------------------\n"
    msg += f"Importo lavori (lordo): € {lav:,.2f}\n"
    msg += f"Detrazioni e prec. cert.: € {det:,.2f}\n"
    msg += f"-------------------------------------------------------\n"
    msg += f"Netto da pagare (imponibile): € {net:,.2f}\n"
    msg += f"I.V.A.: € {iva:,.2f}\n"
    msg += f"TOTALE: € {tot:,.2f}\n"
    msg += f"-------------------------------------------------------\n"
    msg += f"Lavori eseguiti (netto): € {tot_lav_netto:,.2f}\n"
    msg += f"Importo a contratto: € {i_contr:,.2f}\n"
    # msg += f"Differenza: € {(i_contr - tot_lav_netto):,.2f}\n"
    msg += f"Avanzamento lavori: {perc:.2f}%"

    # Sostituisci separatori decimali e migliaia per formato italiano
    msg = msg.replace(",", "X").replace(".", ",").replace("X", ".")
    Dialogs.Info(Text=msg)



@with_progress_reclaim(manager_attr='progress')
def MENU_GeneraCdP():
    '''
    Rigenera il solo Certificato di Pagamento per l'ultimo SAL registrato.
    Utile per aggiornare l'IVA o i dati anagrafici senza rigenerare tutti gli atti.
    '''
    Dialogs.Info(Text="DEBUG: MENU_GeneraCdP avviato")
    PL.chiudi_dialoghi()
    oDoc = LeenoUtils.getDocument()
    listaSal = ultimo_sal()
    if not listaSal:
        Dialogs.Exclamation(
            Title='Certificato di Pagamento',
            Text='Nessun SAL registrato. Generare prima gli atti contabili.'
        )
        return

    # Utilizziamo l'helper per la rigenerazione
    try:
        indicator = oDoc.getCurrentController().getStatusIndicator()
        indicator.start('Compilazione Certificato di Pagamento...', 1)

        riepilogo = GeneraCdP(oDoc)
        if riepilogo:
            _mostra_riepilogo_cdp(riepilogo, titolo="Certificato di Pagamento aggiornato.")
        else:
            indicator.end()
            Dialogs.Exclamation(Text='Errore durante la rigenerazione del CdP.')
    except Exception as e:
        DLG.errore(e)


########################################################################
def MENU_trasferimento_onfly():
    '''
    Trasferisce i dati da COMPUTO/VARIANTE a CONTABILITA on-the-fly.
    '''
    # 1. Esecuzione logica pesante (locked)
    if not _MENU_trasferimento_onfly_core():
        return

    # 2. Finalizzazione UI (unlocked - refresh attivo)
    oDoc = LeenoUtils.getDocument()
    oSheet = oDoc.getSheets().getByName('CONTABILITA')

    # Dialogs.Ok(Text='Trasferimento completato con successo!')
    LeenoUtils.DocumentRefresh(True)
    LeenoSheetUtils.adattaAltezzaRiga(oSheet, all=True)



@LeenoUtils.no_refresh
def _MENU_trasferimento_onfly_core():
    ''' Logica core del trasferimento '''
    PL.chiudi_dialoghi()
    oDoc = LeenoUtils.getDocument()

    # Scegli elaborato sorgente
    try:
        source_name = DLG.ScegliElaborato(Titolo='Scegli foglio sorgente',
                                         flag='export')
    except Exception:
        return False

    if not source_name:
        return False

    if source_name == 'CONTABILITA':
        Dialogs.Exclamation(Title='ATTENZIONE!',
                            Text='Il foglio sorgente non può essere la CONTABILITA.')
        return False

    if not oDoc.getSheets().hasByName(source_name):
        return False

    # Raccolta dati
    data = get_transfer_data(source_name)

    # Preparazione CONTABILITA
    generaContabilita(oDoc)

    # Importazione
    LeenoImport_XPWE.compilaComputo(
        oDoc,
        'CONTABILITA',
        data['capitoliCategorie'],
        data['elencoPrezzi'],
        data['listaMisure']
    )
    return True


def get_transfer_data(source_sheet_name):
    ''' Scansiona il foglio sorgente e restituisce le strutture dati per l'import '''
    oDoc = LeenoUtils.getDocument()
    oSheet = oDoc.getSheets().getByName(source_sheet_name)
    lastRow = LeenoSheetUtils.cercaUltimaVoce(oSheet) + 1

    capitoliCategorie = {
        'SuperCategorie': [],
        'Categorie': [],
        'SottoCategorie': []
    }
    listaspcat, listacat, listasbcat = [], [], []
    listaMisure = []
    diz_articoli = {}

    # 1. Ricostruzione categorie per mapping
    for n in range(0, lastRow):
        cell_1 = oSheet.getCellByPosition(1, n)
        cell_2 = oSheet.getCellByPosition(2, n)

        if cell_1.CellStyle == 'Livello-0-scritta':
            desc = cell_2.String
            if desc not in listaspcat:
                listaspcat.append(desc)
                capitoliCategorie['SuperCategorie'].append(
                    {'id_sc': str(len(listaspcat)), 'dessintetica': desc})
        elif cell_2.CellStyle == 'Livello-1-scritta mini':
            desc = cell_2.String
            if desc not in listacat:
                listacat.append(desc)
                capitoliCategorie['Categorie'].append(
                    {'id_sc': str(len(listacat)), 'dessintetica': desc})
        elif cell_2.CellStyle == 'livello2_':
            desc = cell_2.String
            if desc not in listasbcat:
                listasbcat.append(desc)
                capitoliCategorie['SottoCategorie'].append(
                    {'id_sc': str(len(listasbcat)), 'dessintetica': desc})

    # 2. Scansione voci e misure
    nVCItem = 2
    for n in range(0, lastRow):
        if oSheet.getCellByPosition(0,
                                    n).CellStyle in ('Comp Start Attributo',
                                                     'Comp Start Attributo_R'):
            sStRange = LeenoComputo.circoscriveVoceComputo(oSheet, n)
            sopra = sStRange.RangeAddress.StartRow
            sotto = sStRange.RangeAddress.EndRow

            # Voce
            v_data = LeenoComputo.datiVoceComputo(oSheet, sopra)
            tariffa = v_data[1]
            diz_articoli[tariffa] = {'tariffa': tariffa}

            # Misure
            lista_righe = []
            for m in range(sopra + 2, sotto):
                desc_riga = oSheet.getCellByPosition(2, m).String
                idvv = '-2'
                if '- vedi voce n.' in desc_riga:
                    try:
                        idvv = str(int(desc_riga.split('- vedi voce n.')[1].split(' ')[0]) + 1)
                        desc_riga = ''
                    except:
                        pass

                riga = (
                    desc_riga,
                    '',
                    '',
                    PL.valuta_cella(oSheet.getCellByPosition(5, m)),
                    PL.valuta_cella(oSheet.getCellByPosition(6, m)),
                    PL.valuta_cella(oSheet.getCellByPosition(7, m)),
                    PL.valuta_cella(oSheet.getCellByPosition(8, m)),
                    str(oSheet.getCellByPosition(9, m).Value),
                    '0',
                    idvv,
                )
                lista_righe.append(riga)

            listaMisure.append({
                'id_vc': str(nVCItem),
                'id_ep': tariffa,
                'quantita': str(oSheet.getCellByPosition(9, sotto).Value),
                'datamis': PL.oggi(),
                'flags': '134217728' if 'VDS_' in tariffa else '0',
                'idspcat': oSheet.getCellByPosition(31, sotto).String or '0',
                'idcat': oSheet.getCellByPosition(32, sotto).String or '0',
                'idsbcat': oSheet.getCellByPosition(33, sotto).String or '0',
                'lista_rig': lista_righe
            })
            nVCItem += 1

    return {
        'listaMisure': listaMisure,
        'capitoliCategorie': capitoliCategorie,
        'elencoPrezzi': {
            'DizionarioArticoli': diz_articoli
        }
    }
