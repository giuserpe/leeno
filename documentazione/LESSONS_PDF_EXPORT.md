# Lezioni apprese – Export PDF

Riguarda `SheetUtils.pdfExport()`, l'unico percorso di export PDF di LeenO.

## FilterData annidato va tipizzato esplicitamente

`FilterData` (es. per `SelectPdfVersion=2`, PDF/A-2b) è una `PropertyValue` il cui `Value` è a sua volta una sequenza di `PropertyValue`. Un tuple Python passato così com'è viene marshallato da PyUNO come `sequence<any>` generico, non `sequence<PropertyValue>`: il filtro `calc_pdf_Export` lo ignora in silenzio, senza eccezioni, e produce comunque un PDF ma non PDF/A. Va tipizzato esplicitamente con `uno.Any('[]com.sun.star.beans.PropertyValue', (...))` (o `LeenoUtils.dictToProperties(..., unoAny=True)`).

## `PrintAnnotations` non nasconde l'indicatore della nota

La proprietà del page style `PrintAnnotations` controlla solo l'elenco testuale delle note in coda al documento stampato. Non ha alcun effetto sull'icona/indicatore visivo che Calc disegna sulla cella per qualunque nota presente (anche non impostata come "sempre visibile"): quell'icona viene comunque inclusa nel rendering di stampa/export PDF. Per escluderla davvero:

- su un documento temporaneo usa-e-getta (come `nDoc` in `pdfExport()`): rimuovere le annotazioni con `Annotations.removeByIndex()` prima dell'export, nessun ripristino necessario.

## Dialogo di attesa: non modale e senza thread

`DLG.attesa_apri` mostra `DlgAttesa` con `setVisible(True)` e lo disegna subito con `processEventsToIdle`; `DLG.attesa_chiudi` lo chiude e lo rilascia sempre (blocco `finally`). Il vecchio schema, `execute()` modale in un thread mentre il thread principale lavora, lasciava il dialogo grigio e vuoto (il thread principale non lascia ridisegnare) e, se l'elaborazione finiva prima dell'`execute()`, un dialogo che nessuno chiudeva piu'. Tra un elaborato e l'altro si chiama `DLG.pompa_eventi()`. Dentro `storeToURL` la finestra non si ridisegna comunque.

## Formato, area di stampa e altezza righe sulla copia

- Tutti gli elaborati sono A4 verticale (`LeenoPagina.imposta_a4`), solo il Quadro di Raffronto e' A4 orizzontale.
- Area di stampa, riga da ripetere e salti pagina: definizione unica in `LeenoPagina.area_stampa` e `configura_area_stampa` (le usa anche `set_area_stampa` di MENU_sistema_pagine); l'Analisi di Prezzo ha in piu' `imposta_interruzioni_analisi`. Non si passano a `pdfExport` per Computo e Variante: li' `pdfExport` renderebbe visibili le righe nascoste.
- `LeenoSheetUtils.adattaAltezzaRiga(foglio, all=True)` va chiamata sulla copia dopo l'impaginazione e prima di leggere le interruzioni (`RowPageBreaks`): le altezze cambiano le pagine.
- Elenco Prezzi: la scala "adatta alla larghezza" non ingrandisce mai, quindi con meno colonne visibili la stampa resta stretta. Sulla copia `LeenoPagina.riempi_larghezza` allarga la colonna della descrizione fino alla larghezza utile (pagina meno margini), prima di `adattaAltezzaRiga`.
- Piè di pagina del Libretto: la linea sopra il piè e' la `FooterTopBorder` dello stile del Computo, copiata da `LS.set_linea_piede` (elenco `STILI_CON_LINEA_PIEDE`).
