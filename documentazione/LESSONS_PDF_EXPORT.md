# Lezioni apprese – Export PDF

Riguarda `SheetUtils.pdfExport()`, l'unico percorso di export PDF di LeenO.

## FilterData annidato va tipizzato esplicitamente

`FilterData` (es. per `SelectPdfVersion=2`, PDF/A-2b) è una `PropertyValue` il cui `Value` è a sua volta una sequenza di `PropertyValue`. Un tuple Python passato così com'è viene marshallato da PyUNO come `sequence<any>` generico, non `sequence<PropertyValue>`: il filtro `calc_pdf_Export` lo ignora in silenzio, senza eccezioni, e produce comunque un PDF ma non PDF/A. Va tipizzato esplicitamente con `uno.Any('[]com.sun.star.beans.PropertyValue', (...))` (o `LeenoUtils.dictToProperties(..., unoAny=True)`).

## `PrintAnnotations` non nasconde l'indicatore della nota

La proprietà del page style `PrintAnnotations` controlla solo l'elenco testuale delle note in coda al documento stampato. Non ha alcun effetto sull'icona/indicatore visivo che Calc disegna sulla cella per qualunque nota presente (anche non impostata come "sempre visibile"): quell'icona viene comunque inclusa nel rendering di stampa/export PDF. Per escluderla davvero:

- su un documento temporaneo usa-e-getta (come `nDoc` in `pdfExport()`): rimuovere le annotazioni con `Annotations.removeByIndex()` prima dell'export, nessun ripristino necessario.

## Avanzamento: indicatore di stato, non un dialogo

`_eseguiConAttesa` mostra l'avanzamento con `getStatusIndicator()` del documento (`start`, `Text`, `Value`, `end`, chiuso sempre in `finally`), come il resto di LeenO. Lo schema `dlg_attesa()` + `attesa().start()` (`execute()` modale in un thread mentre il thread principale lavora) lasciava il dialogo grigio e vuoto, perche' il thread principale non lascia ridisegnare, e, se l'elaborazione finiva prima dell'`execute()`, un dialogo che nessuno chiudeva piu'. Dentro `storeToURL` la finestra non si ridisegna comunque.

## Formato, area di stampa e altezza righe sulla copia

- Tutti gli elaborati sono A4 verticale (`LeenoPagina.imposta_a4`), solo il Quadro di Raffronto e' A4 orizzontale.
- Area di stampa, riga da ripetere e salti pagina: definizione unica in `LeenoPagina.area_stampa` e `configura_area_stampa` (le usa anche `set_area_stampa` di MENU_sistema_pagine); l'Analisi di Prezzo ha in piu' `imposta_interruzioni_analisi`. Non si passano a `pdfExport` per Computo e Variante: li' `pdfExport` renderebbe visibili le righe nascoste.
- `LeenoSheetUtils.adattaAltezzaRiga(foglio, all=True)` va chiamata sulla copia dopo l'impaginazione e prima di leggere le interruzioni (`RowPageBreaks`): le altezze cambiano le pagine.
- Elenco Prezzi: la scala "adatta alla larghezza" non ingrandisce mai, quindi con meno colonne visibili la stampa resta stretta. Sulla copia `LeenoPagina.riempi_larghezza` allarga la colonna della descrizione fino alla larghezza utile (pagina meno margini), prima di `adattaAltezzaRiga`.
- Piè di pagina del Libretto: la linea sopra il piè e' la `FooterTopBorder` dello stile del Computo, copiata da `LS.set_linea_piede` (elenco `STILI_CON_LINEA_PIEDE`).
- `adattaAltezzaRiga` non va applicata alle copie degli atti contabili (Libretto, Registro, SAL, CdP): altezze, righe di riempimento e salti pagina sono fissati all'emissione, e riadattarle sposta i salti (pagine quasi vuote nel Libretto) e fa sovrapporre i testi del CdP.
- CdP: la riga gialla "segue CdP" e' una riga da ripetere del foglio (blocco del primo CdP) e si stampava in ogni pagina: nella copia si tolgono le righe da ripetere.
- `[PAGINE]` della copertina si legge dalle interruzioni della copia (`RowPageBreaks`), dopo l'altezza righe: la copertina lo riceve intatto e `preparaCopia` lo sostituisce.
- Fondo bianco e altezze righe: in LibreOffice cambiare lo sfondo (`CellBackColor`) di un intervallo ricalcola le righe ad altezza ottimale, e le altezze della copia cambiano rispetto al foglio vivo (testi sovrapposti nel CdP, perche' il calcolo ignora le celle unite). `SbiancaCellePrintArea(oSheet, conservaAltezze=True)` rilegge le altezze prima e le ripristina dopo (solo sulla copia). Impostare `Rows.OptimalHeight = False` non basta: viene ignorato. Verificato con LibreOffice headless e `LeenO_Esempio.ods`.
- Stili di cella della copia: un documento nuovo ha gia' gli stili predefiniti (Default, Heading, Text, Note...) e `importSheet` non li sovrascrive, quindi le celle che li usano o ne derivano (date e firme, totali, riepiloghi in fondo agli elaborati) perdono carattere e dimensione di LeenO (Liberation Sans 10 al posto di Liberation Serif 8). `SheetUtils.copiaStiliCella` allinea le proprieta' degli stili omonimi subito dopo la creazione della copia, ricreando i formati numerici dal codice (le chiavi valgono solo nel proprio documento).
- Formule della copia: `importSheet` copia le formule, che nella copia danno `#RIF!` o risultati diversi (nel Computo il totale cambiava). `SheetUtils.copiaValoriFormule` scrive nella copia i valori delle celle che nel foglio vivo sono formule (anche per la copertina).
- Allineamento dei numeri nella copia: nell'API degli stili di cella `ParaAdjust` e `ParaLastLineAdjust` sono alias di `HoriJustify`; scriverli (anche con il valore letto dal sorgente) forza l'allineamento a sinistra e i numeri non stanno piu' a destra. `copiaStiliCella` non li copia, scrive `HoriJustify` per ultimo e copia solo le proprieta' impostate nello stile sorgente (`getPropertyState` e' `DIRECT_VALUE`), riportando al predefinito quelle impostate solo nella copia.
- `MENU_Pdf` avvisa con `Dialogs.Info` all'avvio (ci vorra' del tempo) e a conclusione (o `Dialogs.Exclamation` con gli elaborati non esportati); l'avanzamento resta nella barra di stato.
