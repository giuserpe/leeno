# Lezioni apprese – Agenda di cantiere (Brogliaccio, PWA in `tools/appunti-cantiere/`)

PWA statica (HTML/CSS/JS puro, nessun framework, nessuna dipendenza esterna in produzione) per raccogliere appunti di cantiere su smartphone e consolidarli in LeenO tramite `LeenoGiornaleImport.py`. Pubblicata su GitHub Pages all'indirizzo `https://giuserpe.github.io/leeno/brogliaccio/` dal workflow `genera_versioni.yml`, non sotto `leeno.org`: l'origine è schema più host, non il percorso, quindi un percorso condivide `localStorage`/IndexedDB con tutto il resto dell'host. L'origine `giuserpe.github.io` è condivisa con ogni altra pagina GitHub Pages dell'account: su quell'host non devono girare pagine con script di terzi né pagine che toccano lo storage.

## Non rinominare mai una chiave localStorage/IndexedDB senza un recupero

Una chiave di storage (`appunti-cantiere-v1`, poi brevemente `-v2`, poi di nuovo `-v1` con forma interna diversa) è stata cambiata durante lo sviluppo partendo dal presupposto "nessuno la sta ancora usando". Quando l'app è arrivata nelle mani dell'utente reale, un cambio di versione successivo ha fatto sparire una giornata già compilata: l'app cercava i dati sotto il nome/forma corrente e non trovava nulla sotto quello vecchio.

Regola operativa, da applicare anche durante lo sviluppo pre-rilascio: qualunque cambio al nome o alla forma di una chiave di storage persistente va accompagnato, nello stesso cambiamento, da un controllo di recupero che cerchi i dati nel nome/formato precedente e li migri in automatico (vedi `carica()` in `app.js` per il pattern già in uso: prova il formato corrente, poi la chiave intermedia nota, poi il formato piatto precedente, scrivendo subito il risultato nel formato corrente). Non rimandare la rete di sicurezza a "tanto non l'ha ancora usato nessuno": quel momento passa senza preavviso.

## Web Share API: file pronto prima, condivisione con un tocco fresco

`navigator.share()` può fallire dopo un lavoro asincrono (es. una lettura IndexedDB prima di costruire il file) perché il browser considera scaduta la "transient activation" concessa dal tocco dell'utente. Brave è più severo di Chrome su questo punto e rifiuta la condivisione dove Chrome l'avrebbe concessa.

Pattern adottato dalla 0.5.4: "Esporta per LeenO" costruisce il file (asincrono) e, se `navigator.canShare({ files })` lo consente, mostra un riquadro con "Invia o condividi" e "Salva sul telefono"; `share()` parte direttamente dal click sul pulsante, quindi con attivazione valida. Senza supporto alla condivisione il file si salva subito via `<a download>`. Qualunque fallimento di `share()` (annullamento incluso) lascia il riquadro aperto: il file non va mai perso e "Salva sul telefono" resta disponibile. `ultimo_export` si registra solo a condivisione riuscita o a file salvato, non alla semplice preparazione.

Condivisione file via Web Share API: Chromium (quindi anche Brave) ammette in `share()` solo alcuni tipi di file (testo, immagini, audio, video, PDF). `.json` e `.zip` vengono rifiutati e `canShare()` risponde `false`, con il risultato che "Invia o condividi" non compare o non funziona. Entrambi si condividono quindi come testo (`.json.txt` e `.zip.txt`, `text/plain`): l'import di LeenO (`zipfile.is_zipfile`, filtro `*.txt` incluso) e il ripristino della PWA (byte `PK`) riconoscono il contenuto, non l'estensione. "Salva sul telefono", anche come ripiego dopo un `share()` fallito, scarica sempre il file con il nome originale. Non reintrodurre la condivisione diretta del `.zip`: è già stata tolta nella 0.5.5 e rimessa per errore dopo. I test con `canShare()` sempre `true` non lo vedono: `test_export_tipi_ammessi_come_chromium` simula il filtro reale.\n\nFirefox non supporta la condivisione di file in `share()`: non c'è soluzione lato app (la condivisione come testo non produce un file importabile). Il riquadro propone solo "Salva sul telefono" e spiega di inviare il file dall'app File con Condividi.\n\nAvviso privacy (Evento infortunistico): `alert()` e `confirm()` prima di `share()` fanno scadere l'attivazione utente. Il primo tocco su "Invia o condividi" mostra l'avviso e cambia il pulsante in "Conferma e condividi"; `share()` parte dal secondo tocco.\n\nPerché non più il download automatico per primo (pattern delle versioni fino alla 0.5.3): il file finiva nella cartella Download, difficile da ritrovare per l'utente medio, mentre il menù di condivisione porta il file dove serve (posta a se stessi, cloud).

## Rimozione EXIF e orientamento foto senza libreria dedicata

`createImageBitmap(file, { imageOrientation: 'from-image' })` seguito dal ridisegno su un `<canvas>` e riesportazione (`canvas.toBlob('image/jpeg', qualità)`) applica l'orientamento EXIF corretto e scarta contestualmente tutti i metadati EXIF, inclusa la posizione GPS, senza bisogno di una libreria di parsing EXIF. Utile ogni volta che l'app acquisisce foto da fotocamera/galleria e quei metadati non vanno esportati.

## CSS di stampa: `position: fixed` per un piè di pagina ripetuto

Un elemento con `position: fixed` dentro `@media print` si ripete identico su ogni pagina fisica quando Chromium genera il PDF (comportamento verificato empiricamente, non sempre documentato in modo affidabile). Permette un piè di pagina o un'intestazione ripetuti senza bisogno di CSS Paged Media (`@page` margin boxes, supporto incompleto nei browser).

Verifica: uno screenshot in `emulate_media(media='print')` mostra solo il flusso continuo del contenuto, non l'impaginazione reale, quindi non basta a dimostrare che un elemento si ripeta su più pagine. Serve generare un vero PDF multi-pagina (Playwright `page.pdf()`, richiede Chromium headless) e leggere il testo di ciascuna pagina (es. con `pypdf`) per confermare la presenza dell'elemento su ognuna.

## Non riusare un tag HTML già investito di stile globale

Il blocco di intestazione generato per il contenuto stampabile riusava il tag `<header>`, già definito nel foglio di stile dell'app con sfondo scuro e layout flex per l'intestazione dell'interfaccia. Il risultato: il PDF ereditava quello stile invece di restare testo semplice in nero, un bug silenzioso notato solo rendendo la pagina in modalità stampa. Dare sempre al contenuto generato dinamicamente per un contesto diverso (stampa, export) un proprio tag/classe, mai un tag strutturale già usato altrove nell'app con uno scopo visivo diverso.

## Scrittore ZIP minimo: validare sempre con uno strumento indipendente

Un file ZIP valido (formato "store", senza compressione) si scrive a mano in poche righe quando il contenuto è già compresso (es. foto JPEG): CRC32, intestazioni locali, central directory, end of central directory. Un file del genere può "scaricarsi senza errori" ed essere comunque malformato in modi che solo un lettore ZIP indipendente rileva. Validare sempre con uno strumento esterno al codice che l'ha generato (es. `zipfile` di Python, `ZipFile.testzip()` per i CRC, lettura e confronto byte-per-byte dei contenuti estratti), mai fidarsi del solo fatto che il browser l'abbia prodotto senza eccezioni.

## Playwright: dialoghi multipli in sequenza da una singola azione

Registrare più `page.once('dialog', ...)` in sequenza prima di innescare una singola azione non li accoda un dialogo per listener: tutti i listener attualmente in ascolto ricevono il *primo* dialogo emesso, e il secondo listener che tenta di rispondere a un dialogo già gestito solleva un errore ("dialog already handled"). Per gestire una sequenza di dialoghi di lunghezza o ordine non noti in anticipo, usare un singolo `page.on('dialog', ...)` persistente che decide l'azione in base a `dialog.type` (e, se serve, a un contatore), non più `page.once(...)` accodati.

## Ripristino da .zip: cantiere per nome, foto senza duplicati

Il .zip dell'esportazione porta il nome del cantiere solo in `testata.lavori` del .json: il ripristino cerca il cantiere per nome (senza badare a maiuscole) e, se manca, lo crea. Il pulsante "Ripristina da file" deve restare visibile anche senza cantieri, altrimenti il caso principale (telefono nuovo o dati persi) non è raggiungibile. Le foto non hanno un identificativo stabile fuori dal dispositivo: si riconoscono per giornata, dimensione e CRC32, così ripetere lo stesso ripristino non le duplica. Il progressivo `_NNN` del nome file torna millisecondi di `creato_il`: mantiene l'ordine delle foto dello stesso minuto, e una nuova esportazione riproduce gli stessi nomi. Si scrive prima il testo (localStorage) e poi le foto (IndexedDB): se le foto falliscono a metà, rilanciare lo stesso file completa il lavoro. Verificato con Chromium reale (esporta, ripristina in un browser vuoto, ri-esporta e confronto byte per byte; zip deflate, alterato, troncato, senza json).

## Esportare e ripristinare tutti i cantieri

Il formato di un cantiere solo (json alla radice, foto in `AAAAMMGG/`) è letto da `LeenoGiornaleImport.leggi_pacchetto`, che pretende un solo .json alla radice dello .zip: non va cambiato. L'esportazione di tutti i cantieri usa quindi la stessa struttura dentro una cartella per cantiere, e il ripristino associa ogni foto al .json della propria cartella. Con un solo .json nel file tutte le foto vanno a quel cantiere, ovunque stiano: così funziona anche uno .zip ricompresso dentro un'altra cartella. Due cantieri con lo stesso nome (l'app lo consente) ottengono cartelle `nome` e `nome-2` e, ripristinati, confluiscono in un solo cantiere: il nome è l'unica chiave, per scelta. Un cantiere senza giornate non viene esportato (non ci sarebbe nulla da ripristinare). Il ripristino non scrive nulla finché l'utente non conferma (casella per cantiere, o conferma classica con un cantiere solo). Nei test con Chromium non aprire `brogliaccio-foto` prima dell'app: un `indexedDB.open()` fuori dall'app crea il database vuoto alla versione 1, senza magazzino `foto`, e l'app non lo ricrea più. Verificato su Chromium reale (esporta tutti, ripristina scegliendo, ripetizione senza duplicati, omonimi, zip ricompresso con cartella contenitore), e con il codice vero dell'importatore su uno .zip massivo (errore chiaro) e uno singolo (importato).

## Licenza e file pubblicati

La cartella `tools/appunti-cantiere/` va caricata sul server così com'è: ogni file presente finisce online, anche se non referenziato (è successo con `jspdf.min.js`, MIT, mai usato). Prima di aggiungere una libreria di terzi verificare che sia davvero caricata da `index.html` e, se resta, conservarne intestazione e licenza originali. I file propri portano l'intestazione LGPL 2.1; l'`index.html` la ha come commento HTML, senza testo visibile (nessun impatto su screenshot e manuale).

## Dettatura vocale: niente Web Speech API

Non aggiungere `SpeechRecognition`/`webkitSpeechRecognition` né un pulsante microfono. In Chromium il riconoscimento è affidato a un servizio online: l'audio lascia il telefono, in contrasto con il principio di controllo locale dei dati (i campi contengono verbali, presenti, eventi infortunistici) e senza che l'avviso privacy di export e PDF lo copra. Su Brave la funzione non è disponibile e Firefox su Android non la supporta. Un modello locale (es. Whisper in WASM) richiederebbe librerie di terzi e un modello pesante, contro la regola "nessuna dipendenza esterna in produzione". Scelta adottata: dettatura della tastiera del telefono, con un promemoria nella scheda della giornata (classe `.suggerimento`, dalla 0.7.5), le istruzioni nel README e nel manuale (consigliata la dettatura senza connessione con l'italiano scaricato).

## Pubblicazione

- `genera_versioni.yml` (copie in `.github/workflows/` e in `tools/version/`) assembla a ogni push su `dev` un solo sito Pages: `versions.html` alla radice e questa cartella in `brogliaccio/`, senza `README.md`, poi lo pubblica con `deploy-pages`. Indirizzo: `https://giuserpe.github.io/leeno/brogliaccio/`. La stessa cartella viene copiata anche su `master`. `versions.html` è incorporata in `leeno.org/versioni-sviluppo/`.
- Serve HTTPS (Service Worker e installazione): GitHub Pages lo fornisce. Il manifest usa percorsi relativi, quindi l'indirizzo deve finire con `/`.
- Non cambiare l'indirizzo dopo l'uso: i dati degli utenti sono legati all'origine. Brogliaccio è stato indicato in passato su altri indirizzi (`brogliaccio.leeno.org`, `www.giuserpe.it/brogliaccio/`): chi ha installato l'app da uno di quelli ha i dati in un archivio diverso e non li vede dall'indirizzo attuale. Per spostarli si esporta dal vecchio indirizzo e si ripristina dal nuovo.
- GitHub Pages ha un solo sito per repository e ogni deploy sostituisce il precedente: un secondo workflow con `deploy-pages` (provato con `brogliaccio-pages.yml`) fa sparire `versions.html`. Non aggiungerne altri.

## Più istanze sulla stessa origine: revisione e merge

Fino alla 0.7.1 `salva()` riscriveva l'intero stato dalla memoria della pagina senza guardare cosa c'era già salvato. Con due istanze aperte sulla stessa origine (scheda del browser e app installata, o una pagina rimasta in pausa) l'istanza più vecchia, al primo salvataggio, cancellava ciò che l'altra aveva ripristinato o scritto. Riprodotto in Chromium: una pagina caricata prima del ripristino, che poi crea un cantiere, fa sparire il cantiere ripristinato.

Dalla 0.7.2 lo stato porta `rev`, incrementato a ogni salvataggio. Prima di scrivere, `salva()` confronta `rev` con quello salvato: se è più alto porta in memoria i dati dell'altra istanza (solo aggiunte e giornate con `modificato_il` più recente, mai cancellazioni; la giornata aperta in modifica non si tocca). Gli eventi `storage` e `visibilitychange` aggiornano la schermata quando non c'è una giornata in modifica. Non togliere questo controllo da `salva()`. La chiave `appunti-cantiere-v1` non cambia: `rev` è un campo in più e `carica()` lo assume 0 se manca.

Per provarlo senza l'aiuto degli eventi, caricare la pagina "vecchia" con un init script che ignora `addEventListener('storage'|'visibilitychange')`, ripristinare da un'altra pagina, poi salvare dalla prima: senza `rev` i dati ripristinati spariscono.

## Diagnostica della perdita dati

Il browser può cancellare lo storage dell'origine (cancellazione all'uscita, spazio scarso, memoria non persistente) e l'app non può accorgersene dopo, perché sparisce anche ciò che avrebbe registrato. Dalla 0.7.2 rende visibile ciò che si può:

- `navigator.storage.persisted()` (e `persist()` se negato) all'avvio: in fondo alla schermata principale compare "Memoria del browser: protetta" oppure "non protetta" (con invito a esportare spesso), più il numero di avvio.
- Chiave `brogliaccio-diag` (nuova, nessuna rinomina): contatore degli avvii e ultimo stato noto (cantieri e giornate), aggiornato a ogni `salva()`. All'avvio, se le giornate sono meno dell'ultimo stato registrato dall'app stessa, i dati sono stati tolti da fuori: compare un avviso fisso ("Ho capito" lo chiude).
- Foto in IndexedDB ma nessun cantiere (testo perso, foto no): avviso analogo.
- Dopo "Ripristina da file" l'app rilegge dalla memoria del browser (non dalle variabili) e scrive "Verificato: ..." oppure un avviso di errore.

Se la cancellazione toglie tutto (testo, diagnostica e foto) non c'è nulla da rilevare: la difesa resta il file esportato, da cui il promemoria "Ultimo export".

## Aggiungi foto: `capture` non basta

Su Android (POCO, Brave) `<input type="file" capture="environment">` mostra comunque la scelta "Foto o File", anche senza `multiple`: `capture` è solo un suggerimento e i browser lo ignorano. Dalla 0.7.10 il pulsante apre una fotocamera integrata (`getUserMedia`, anteprima a schermo intero, tasto Scatta). Il selettore `file-foto` resta come ripiego se `getUserMedia` non è disponibile. Se il permesso viene negato si mostra un avviso, senza ripiego. Richiede HTTPS. Lo zoom usa `track.getCapabilities().zoom` se esposto (zoom di sensore, fotogramma già ingrandito); altrimenti è digitale (scala CSS e ritaglio centrale al momento dello scatto). Da web non si sceglie l'obiettivo: lo 0,6x (ultragrandangolo) è raggiungibile solo se il browser espone `zoom.min` minore o uguale a 0,6 sulla traccia; i pulsanti 0,6x, 1x e 2x si abilitano in base all'intervallo reale e una riga sotto l'anteprima ne mostra i limiti (diagnostica). Gli altri obiettivi posteriori, se il sistema li rende visibili alle app, compaiono come `videoinput` separati in `enumerateDevices`: il pulsante Obiettivo li alterna con `deviceId` esatto e ricorda la scelta in `localStorage` (`appunti-cantiere-lente`); la riga diagnostica mostra quante fotocamere posteriori vede il browser (su molti telefoni l'ultragrandangolo è nascosto alle app di terze parti). Lo scatto passa da `preparaImmagine` come ogni altra foto (EXIF e GPS rimossi). Non verificabile in headless: provare su telefono reale.

## Cache mista dopo un aggiornamento

Il service worker risponde dalla cache e aggiorna in background, quindi per un po' possono convivere un `app.js` nuovo e un `index.html` vecchio (la 0.7.11 senza elementi della fotocamera: `getElementById(...)` nullo, errore all'avvio, elenco del meteo vuoto). Regola: `app.js` non deve mai dipendere ciecamente da elementi aggiunti di recente in `index.html`; verificarli e degradare (come `cameraOk`). Dalla 0.7.12 l'installazione del service worker salta anche la cache HTTP (`cache: 'reload'`). Prova: avviare `app.js` nuovo con l'`index.html` della versione precedente e controllare che le opzioni di `#meteo` siano popolate. Dalla 0.7.13 `index.html` porta `<meta name="brogliaccio-versione">`: se non coincide con `Core.VERSIONE`, `app.js` elimina service worker e cache dell'app (mai localStorage o IndexedDB) e ricarica una volta per sessione; un errore di avvio mostra un messaggio al posto della pagina vuota. Le versioni in `core.js`, `index.html` e `sw.js` vanno sempre alzate insieme (lo verifica `tests/test_brogliaccio_versioni.py`).

## Stampa con foto: attendere la decodifica prima di `window.print()`

Fino alla 0.7.2 `stampaPDF()` inseriva le foto come immagini con data URL in `#stampa` e chiamava subito `window.print()`: le immagini non erano ancora decodificate e il PDF mostrava riquadri vuoti. Riprodotto in Chromium con 8 foto da 1600x1200: al momento di `print()` risultavano pronte 0 su 8. Dalla 0.7.3 `attendiImmagini()` attende `img.decode()` su tutte le immagini (con un tetto di 20 s) e solo dopo stampa. Con foto leggere il difetto può non comparire: provarlo sempre con foto pesanti e controllando `img.complete && img.naturalWidth > 0` dentro un `window.print` sostituito.
