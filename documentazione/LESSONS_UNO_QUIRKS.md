# Lezioni apprese – Quirk minori UNO/ODF

Gotcha isolati, non legati a un modulo specifico.

## Nomi di stile interni LibreOffice

LibreOffice può assegnare a uno stile un nome interno anonimo (es. `uuuuu`) invece del nome leggibile mostrato nell'interfaccia (es. `'Comp TOTALI'`), tipicamente per stili generati o duplicati programmaticamente. Qualunque confronto nel codice del tipo `oCell.CellStyle == "Comp TOTALI"` fallisce silenziosamente in questi casi — nessuna eccezione, solo logica che non scatta mai. Prima di scrivere un confronto su `CellStyle`, verificare il nome interno effettivo dello stile sul documento reale, non assumerlo dal nome visualizzato in LibreOffice.

## Igiene dei template ODS

Se un file `.ods` reale di un progetto viene salvato sopra un template o usato come base per generarne uno nuovo, il percorso del file reale può restare hardcoded in una cella di `content.xml` (tipicamente le celle `F1` dei fogli `COMPUTO` e `CONTABILITA`, usate per riferimenti a percorso). Prima di distribuire o committare un template, verificare sempre queste celle: un template che punta silenziosamente al file di un progetto specifico produce comportamenti anomali difficili da diagnosticare per chi lo usa in un contesto diverso.

## `getDocument()` subito dopo un dialogo modale

`getDocument()` si basa su `desktop.getCurrentComponent()` con fallback alla scansione di `desktop.getComponents()`; nell'istante immediatamente successivo alla chiusura di un dialogo (`oDlg.execute()`), il componente corrente può non essere ancora il foglio Calc atteso, e se nessun componente aperto supera il controllo `is_valid_calc()` la funzione torna `None`. Se una funzione ha già ottenuto un riferimento valido a `oDoc` prima di aprire il dialogo, quel riferimento va passato esplicitamente alle funzioni chiamate dopo la chiusura (es. come parametro opzionale `oDoc=`), invece di richiamare di nuovo `LeenoUtils.getDocument()` — che a quel punto rischia di risolvere `None` e generare `'NoneType' object has no attribute 'CurrentController'` a valle. Vedi il fix in `LeenoToolbars.py` (`Switch`, `On`, `Ordina`, `AllOn`, `AllOff`) e la relativa chiamata da `LeenoConfig.MENU_leeno_conf()`.

## Freeze e regressioni lontane

Instrumentare la funzione sospetta con `DLG.chi()` a ogni passaggio chiave (l'ultimo checkpoint visto localizza il blocco); per regressioni lontane usare `git bisect` (good = ultimo tag funzionante, bad = `HEAD` di `dev`); diffidare di commit che sembrano toccare solo codice "non collegato": il problema può essere in un file adiacente dello stesso commit, come un file di test.

## Altezza ottimale delle righe

Nel doppio click sul bordo tra due righe, con l'intero foglio selezionato, Calc adatta l'altezza al contenuto in modo quasi istantaneo anche con moltissimi dati. L'azione non viene catturata dal registratore di macro, quindi non esiste un comando `.uno:` registrabile che la riproduca. `Rows.OptimalHeight` impostato via API, anche in un'unica operazione su aree estese, resta lento: non è equivalente al gesto della GUI e non va presentato come tale.

Percorsi proposti ma mai provati, scartati senza test: `.uno:SetOptimalRowHeight` dopo `.uno:SelectAll`; blocco di Undo, controller e ricalcolo automatico durante l'operazione. Ipotesi non verificata: il vantaggio della GUI deriva dal minor lavoro collaterale (Undo, notifiche, ridisegni) del percorso della vista. Se serve gestire l'altezza in LeenO, l'unica direzione ragionevole è ridurre il perimetro (ricalcolo solo sulle righe inserite o modificate, o altezze impostate in modo mirato), da misurare sul caso reale prima di adottarla.

## Stili di pagina: valori riletti diversi da quelli scritti

Provato su LibreOffice 24.2 con `tests/data/LeenO_Esempio.ods`: scrivendo `BottomMargin = 1350` lo stesso valore viene riletto come 1349 (conversione in unita' interne). Con `ScaleToPagesX = 1` attivo, `PageScale` viene riletto come 100 anche se scritto a 0. Nei test confrontare i margini con tolleranza di 1/100 di mm e non asserire `PageScale`; il confronto tra due scritture sullo stesso stile resta esatto. Margini, scala e bordi si scrivono con `LeenoSettings.set_page_margins`, `set_page_scale` e `set_page_borders` (una sola chiamata `setPropertyValues` con nomi ordinati), non con costanti sparse.

## Contenuto di intestazione e piè di pagina: tenere un riferimento

`stile.RightPageFooterContent.CenterText.String` in una sola catena di attributi può dare `UnknownPropertyException`: il contenuto è un oggetto temporaneo e viene rilasciato prima della lettura di `CenterText`. Assegnarlo prima a una variabile (`contenuto = stile.RightPageFooterContent`) e leggere `contenuto.CenterText.String`.

## Piè di pagina di Calc: le tre parti sono centrate verticalmente

Provato su LibreOffice 24.2 con il PDF del Libretto: sinistra, centro e destra del piè di pagina sono centrate sulla stessa linea verticale, e le righe vuote hanno l'altezza delle altre. Una riga in fondo al centro (come le firme) non finisce quindi sotto il testo delle altre parti, ma le si sovrappone. Per averla davvero per ultima le tre parti devono avere lo stesso numero di righe: testo in alto, righe vuote in coda, firme sull'ultima riga del centro (`LeenoSettings.piede_con_firme`). Misurare con `pdftotext -bbox` (vedi `tests/test_piede_firme_reale.py`). Nel template il centro del Libretto ha le firme seguite da quattro righe vuote.

## Intestazione e piè di pagina: String e CharHeight non dicono cosa viene stampato

Provato su LibreOffice 24.2: `contenuto.LeftText.String` restituisce gli "a capo" come spazi, e i paragrafi enumerati mostrano `CharHeight` 10 anche dopo `Text.Text.CharHeight = 8` (la dimensione e' applicata, ma l'enumerazione non la riflette). Per verificare testo e disposizione leggere i paragrafi con `createEnumeration()`, e per le dimensioni misurare il PDF con `pdftotext -bbox` (altezza della parola: 9 pt per un font da 8 pt). Vedi `tests/test_testata_a_schermo.py`.

## Cambiare un attributo di cella ricalcola l'altezza delle righe

Provato su LibreOffice 24.2 con `LeenO_Esempio.ods`: `CellBackColor = ...` su un intervallo con righe ad altezza ottimale (flag `OptimalHeight`) fa ricalcolare quelle righe. Nella copia di stampa del CdP una riga passava da 684 a 841 e altre da 452 a 474, e le celle unite (il titolo) non contano nel calcolo: testi sovrapposti. `Rows.OptimalHeight = False` non toglie il flag (viene ignorato). Rimedio: leggere le altezze prima, applicare l'attributo e riassegnare `Height` alle righe cambiate (assegnare l'altezza toglie il flag). Su un foglio vivo non va fatto: si perderebbe l'altezza automatica.

## `ParaAdjust` e `ParaLastLineAdjust` sono alias di `HoriJustify`

Nello stile di cella scrivere una delle due, anche con il valore letto dallo stile sorgente (0, sinistra), porta `HoriJustify` da STANDARD a LEFT, e i numeri delle celle che ereditano lo stile non sono più allineati a destra. Copiando le proprietà di uno stile si saltano entrambe e `HoriJustify` si scrive per ultima.

## `importSheet` non importa gli stili che esistono già

Un documento nuovo ha già `Default`, `Heading`, `Text`, `Note`... con la propria definizione (Liberation Sans 10): `importSheet` non li sovrascrive, e gli stili LeenO che ne ereditano (`ULTIMUS`, `ULTIMUS_1`...) cambiano carattere, dimensione e allineamento. Si copiano le proprietà impostate (`getPropertyState` = `DIRECT_VALUE`) degli stili omonimi subito dopo la creazione del documento; le chiavi di `NumberFormat` valgono solo nel proprio documento e si ricreano dal codice formato.

## Formule nelle copie

`importSheet` copia le formule: in un documento senza gli altri fogli danno `#RIF!` o risultati diversi. Per tenere i valori: `queryContentCells(16)` sul foglio vivo, poi `setDataArray(getDataArray())` sulle stesse aree della copia. Le formule in errore non sopravvivono a `setDataArray` (restano formule con `#N/D`): si ricerca con `queryFormulaCells(4)` e si copia il testo dell'errore (`String`).

## Stato di sessione: mai in variabili di modulo

`LeenoDispatcher.trigger` esegue `reloadLeenoModules()` a ogni comando: tutte le variabili a livello di modulo tornano al valore iniziale. Uno stato che deve durare tra due comandi (es. i SAL sbloccati per correzione) va tenuto con `LeenoGlobals.getGlobalVar/setGlobalVar` (dizionario `builtins`) e non salvato nel file. Nei test con `carica` ogni nuovo namespace equivale a un ricaricamento: ricostruirlo tra due chiamate per verificarlo (`test_voce_registrata_reale.py`, `_nuovo_ns`).
