# Lezioni apprese – Export PDF

Riguarda `SheetUtils.pdfExport()`, l'unico percorso di export PDF di LeenO.

## FilterData annidato va tipizzato esplicitamente

`FilterData` (es. per `SelectPdfVersion=2`, PDF/A-2b) è una `PropertyValue` il cui `Value` è a sua volta una sequenza di `PropertyValue`. Un tuple Python passato così com'è viene marshallato da PyUNO come `sequence<any>` generico, non `sequence<PropertyValue>`: il filtro `calc_pdf_Export` lo ignora in silenzio, senza eccezioni, e produce comunque un PDF ma non PDF/A. Va tipizzato esplicitamente con `uno.Any('[]com.sun.star.beans.PropertyValue', (...))` (o `LeenoUtils.dictToProperties(..., unoAny=True)`).

## `PrintAnnotations` non nasconde l'indicatore della nota

La proprietà del page style `PrintAnnotations` controlla solo l'elenco testuale delle note in coda al documento stampato. Non ha alcun effetto sull'icona/indicatore visivo che Calc disegna sulla cella per qualunque nota presente (anche non impostata come "sempre visibile"): quell'icona viene comunque inclusa nel rendering di stampa/export PDF. Per escluderla davvero:

- su un documento temporaneo usa-e-getta (come `nDoc` in `pdfExport()`): rimuovere le annotazioni con `Annotations.removeByIndex()` prima dell'export, nessun ripristino necessario.

## Avanzamento: indicatore di stato, non un dialogo

`_eseguiConAttesa` mostra l'avanzamento con `getStatusIndicator()` del documento (`start`, `Text`, `Value`, `end`, chiuso sempre in `finally`), come il resto di LeenO. Lo schema `dlg_attesa()` + `attesa().start()` (`execute()` modale in un thread mentre il thread principale lavora) lasciava il dialogo grigio e vuoto, perche' il thread principale non lascia ridisegnare, e, se l'elaborazione finiva prima dell'`execute()`, un dialogo che nessuno chiudeva piu'. Dentro `storeToURL` la finestra non si ridisegna comunque.

## La copia di stampa deve coincidere con il foglio vivo

`pdfExport` stampa una copia in un documento nuovo: ogni differenza tra copia e foglio vivo arriva nel PDF. Le tre che sono già arrivate, con i rimedi (quirk di dettaglio in `LESSONS_UNO_QUIRKS.md`, verifica in `tests/test_copia_stampa_reale.py`):

- **Stili.** Gli stili predefiniti del documento nuovo (`Default`, `Heading`...) non vengono sovrascritti da `importSheet`: date, firme, totali e riepiloghi in fondo agli elaborati cambiavano carattere e dimensione. `SheetUtils.copiaStiliCella` allinea gli stili omonimi subito dopo la creazione, senza `ParaAdjust` e `ParaLastLineAdjust` (alias di `HoriJustify`: portano i numeri a sinistra).
- **Valori.** Le formule danno `#RIF!` o risultati diversi (il totale del Computo cambiava). `SheetUtils.copiaValoriFormule` scrive nella copia i valori, anche per la copertina e per le formule in errore.
- **Altezze righe.** Il fondo bianco (`CellBackColor`) ricalcola le righe ad altezza ottimale e le celle unite non contano: nel CdP i testi si sovrapponevano. `LeenoSheetUtils.SbiancaCellePrintArea(oSheet, conservaAltezze=True)` rilegge le altezze prima e riassegna quelle cambiate; solo sulla copia, mai sul foglio vivo.

## Formato, area di stampa e salti pagina

- Tutti gli elaborati sono A4 verticale (`LeenoPagina.imposta_a4`), solo il Quadro di Raffronto è A4 orizzontale.
- Area di stampa, riga da ripetere e salti pagina hanno una sola definizione, `LeenoPagina.area_stampa` e `configura_area_stampa`, usata anche da `set_area_stampa` di MENU_sistema_pagine; l'Analisi di Prezzo ha in più `imposta_interruzioni_analisi`. Per Computo e Variante non si passano a `pdfExport`, che renderebbe visibili le righe nascoste.
- `LeenoSheetUtils.adattaAltezzaRiga(foglio, all=True)` sulla copia, dopo l'impaginazione e prima di leggere le interruzioni (`RowPageBreaks`): le altezze cambiano le pagine. Il totale pagine non si legge da `RowPageBreaks` (elenca le sole interruzioni manuali: dava 4 pagine per un Computo da 39) ma da `getRendererCount` sull'area di stampa della copia (`LeenoPdf._pagineStampa`), a layout definitivo.
- Elenco Prezzi: la scala "adatta alla larghezza" non ingrandisce mai, quindi con poche colonne visibili la stampa resta stretta. `LeenoPagina.riempi_larghezza` allarga la colonna della descrizione fino alla larghezza utile, prima dell'altezza righe.

## Atti contabili (Libretto, Registro, SAL, CdP)

- Altezze, righe di riempimento e salti pagina sono fissati all'emissione: `adattaAltezzaRiga` non si applica alle loro copie (spostava i salti, pagine quasi vuote nel Libretto, e sovrapponeva i testi del CdP).
- CdP: la riga gialla "segue CdP" è una riga da ripetere del foglio e usciva in ogni pagina: nella copia si tolgono le righe da ripetere.
- Libretto: la linea sopra il piè di pagina è la `FooterTopBorder` dello stile del Computo, copiata da `LS.set_linea_piede` (`STILI_CON_LINEA_PIEDE`).

## Copertine

Scelta e compilazione sono in `LeenoCopertine.py`; `LeenoPdf.prepareCover` è solo un tramite.

- Una copertina per elaborato, fogli `cP_Cop_*` (computo) e `cT_Cop_*` (atti contabili) del template `Computo_LeenO.ods`; il CdP non ne ha. I prefissi sono quelli che nascondono e mostrano `MENU_mostra_tabs_computo` e `MENU_mostra_tabs_contab`.
- La copertina si copia nel file di lavoro, nascosta, alla prima esportazione dell'elaborato e non si tocca più: l'utente può modificarla. Nel foglio del file di lavoro restano i segnaposto, che si sostituiscono con i dati di S2 solo nella copia di stampa. Un foglio nascosto non si stampa: la copia va resa visibile.
- La copertina non conta nella numerazione: `_numeraSenzaCopertina` imposta `FirstPageNumber = 1` sugli stili dell'elaborato e scrive il totale come testo (il campo `[PAGINE]` conterebbe anche la copertina). Senza copertina il campo resta.
- Le copertine usano `Page_Style_COPERTINA_PDF`, gemello senza bordi di `Page_Style_COPERTINE` (che le copertine storiche `cP_Cop` e `cT_Cop` continuano a usare).
- `adattaAltezzaRiga` non va usata sulle copertine: Calc ignora le celle unite nell'altezza ottimale e la funzione riporterebbe al minimo le righe di spaziatura. `LeenoCopertine.adatta_altezze` misura il testo in una cella ausiliaria di pari larghezza e fa solo crescere le righe.
- Piè di pagina delle copertine: a sinistra sempre "realizzato con LeenO.org", a destra il testo dell'impostazione `studioTecnico` (Impostazioni stampa / PDF), entrambi a 6 pt. Si scrivono sullo stile della copia di stampa (`imposta_piede`), non sullo stile del file di lavoro.
- La prima riga di ogni copertina è lo spazio vuoto in alto: `adatta_altezze` le assegna quel che resta del corpo pagina, così il contenuto sta in fondo e il vuoto in cima anche quando l'oggetto è lungo.
- La spunta "Stampa le copertine" (`cbCopertine`, `ImpostazioniExport`) arriva alle funzioni `Pdf*` come `conCopertina`; senza spunta `_esportaPdfFoglio` non riceve la chiave della copertina e `pdfExport` non ha il costruttore di copertina.
- Una copertina deve stare in una pagina (la verifica è `getRendererCount`): con le righe troppo alte esce su due e il totale delle pagine sbaglia.
- Copertina mancante o segnaposto non risolti non fermano l'esportazione: `LeenoCopertine.avvisa` accumula e `MENU_Pdf` mostra un solo messaggio a fine lavoro.

## Avvisi

`MENU_Pdf` avvisa con `Dialogs.Info` all'avvio e a conclusione (o `Dialogs.Exclamation` con gli elaborati non esportati). Per l'avanzamento vedi sopra: indicatore di stato, non un dialogo.
