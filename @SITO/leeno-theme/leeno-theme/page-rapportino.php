<?php
/**
 * Template Name: Rapportino (presentazione)
 *
 * Pagina di presentazione di Rapportino, il rapporto giornaliero di cantiere di LeenO.
 * Si applica in automatico alla pagina con slug "rapportino"; in alternativa
 * si sceglie dal selettore "Modello" nell'editor della pagina.
 * Il testo inserito nell'editor della pagina, se presente, compare in coda.
 */

get_header();

$url_app = 'https://giuserpe.github.io/leeno/rapportino/';
$url_brogliaccio = home_url('/brogliaccio/');
$url_download = home_url('/scarica-leeno/');
$url_forum = home_url('/forums/');
?>

<style>
    .rapportino-lead {
        font-size: 1.25rem;
        line-height: 1.7;
        max-width: 62ch;
        color: var(--text-dark);
        margin-bottom: 28px;
    }

    .rapportino-ctas {
        display: flex;
        flex-wrap: wrap;
        gap: 16px;
        align-items: center;
        margin-bottom: 64px;
    }

    .rapportino-ctas .btn-big,
    .rapportino-ctas .btn-outline {
        text-decoration: none !important;
    }

    .rapportino-section {
        margin-bottom: 72px;
    }

    .rapportino-section h2 {
        text-transform: uppercase;
        font-size: clamp(1.4rem, 3vw, 2rem);
        margin-bottom: 28px;
        color: var(--text-dark);
    }

    .rapportino-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(260px, 1fr));
        gap: 24px;
    }

    .rapportino-steps {
        list-style: none;
        counter-reset: passo;
        padding: 0;
        margin: 0;
        display: grid;
        gap: 20px;
    }

    .rapportino-steps li {
        counter-increment: passo;
        position: relative;
        background: #fff;
        padding: 24px 24px 24px 88px;
        border-left: 4px solid var(--accent-cyan);
    }

    .rapportino-steps li::before {
        content: counter(passo);
        position: absolute;
        left: 24px;
        top: 20px;
        width: 44px;
        height: 44px;
        background: var(--bg-dark);
        color: var(--accent-cyan);
        font-family: var(--font-display);
        font-weight: 700;
        font-size: 1.3rem;
        display: flex;
        align-items: center;
        justify-content: center;
    }

    .rapportino-steps strong {
        display: block;
        font-family: var(--font-display);
        text-transform: uppercase;
        margin-bottom: 6px;
        color: var(--text-dark);
    }

    .rapportino-steps p {
        margin: 0;
        color: var(--text-dark);
        line-height: 1.7;
    }

    .rapportino-menu {
        font-family: var(--font-mono);
        font-size: 0.9em;
        background: var(--bg-primary);
        padding: 2px 6px;
    }

    .rapportino-note {
        background: var(--bg-dark);
        color: #fff;
        padding: 32px;
        border-left: 4px solid var(--accent-cyan);
    }

    .rapportino-note h2 {
        color: #fff;
        margin-bottom: 16px;
    }

    .rapportino-note p {
        color: #d5dbe5;
        line-height: 1.7;
        margin-bottom: 12px;
    }

    .rapportino-note p:last-child {
        margin-bottom: 0;
    }

    .rapportino-campi {
        columns: 2 280px;
        column-gap: 32px;
        padding-left: 20px;
        line-height: 1.9;
        color: var(--text-dark);
    }

    @media (max-width: 600px) {
        .rapportino-steps li {
            padding-left: 24px;
            padding-top: 80px;
        }
    }
</style>

<main id="main-content" class="main-content page-content page-rapportino">

    <div class="page-header">
        <div class="container">
            <nav class="breadcrumbs" aria-label="Percorso di navigazione">
                <a href="<?php echo esc_url(home_url('/')); ?>">Home</a>
                <span class="sep" aria-hidden="true">&rsaquo;</span>
                <span class="current">Rapportino</span>
            </nav>
            <h1 class="page-title">Rapportino</h1>
        </div>
    </div>

    <div class="container">

        <p class="rapportino-lead">
            <strong>Rapportino</strong> è il rapporto giornaliero di cantiere di LeenO: un’applicazione gratuita con
            cui il capocantiere registra sul telefono personale, lavorazioni, materiali, mezzi e ore. Chi tiene la
            contabilità importa tutto in LeenO, senza ricopiare.
        </p>

        <div class="rapportino-ctas">
            <a class="btn-big" href="<?php echo esc_url($url_app); ?>" rel="noopener">Apri Rapportino</a>
        </div>

        <section class="rapportino-section" aria-labelledby="rapportino-perche">
            <h2 id="rapportino-perche">Cosa ti dà</h2>
            <div class="rapportino-grid">

                <div class="feature-card">
                    <div class="feature-icon">
                        <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><rect x="5" y="2" width="14" height="20" rx="2" /> <line x1="12" y1="18" x2="12.01" y2="18" /></svg>
                    </div>
                    <h3 class="feature-title">Nessuna installazione</h3>
                    <p class="feature-desc">Si apre dal browser del telefono, senza store e senza account. Se vuoi, la aggiungi alla schermata Home come un’app.</p>
                </div>
                <div class="feature-card">
                    <div class="feature-icon">
                        <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M1 1l22 22" /> <path d="M16.72 11.06A10.94 10.94 0 0 1 19 12.55" /> <path d="M5 12.55a10.94 10.94 0 0 1 5.17-2.39" /> <path d="M10.71 5.05A16 16 0 0 1 22.58 9" /> <path d="M1.42 9a15.91 15.91 0 0 1 4.7-2.88" /> <path d="M8.53 16.11a6 6 0 0 1 6.95 0" /> <line x1="12" y1="20" x2="12.01" y2="20" /></svg>
                    </div>
                    <h3 class="feature-title">Anche senza campo</h3>
                    <p class="feature-desc">Dopo il primo caricamento funziona senza connessione: in cantiere non serve la rete per compilare.</p>
                </div>
                <div class="feature-card">
                    <div class="feature-icon">
                        <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><circle cx="12" cy="12" r="10" /><polyline points="12 6 12 12 16 14" /></svg>
                    </div>
                    <h3 class="feature-title">Ore sotto controllo</h3>
                    <p class="feature-desc">Una barra sempre visibile confronta le ore del personale con quelle delle lavorazioni e segnala i dati da verificare.</p>
                </div>
                <div class="feature-card">
                    <div class="feature-icon">
                        <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><rect x="9" y="9" width="13" height="13" rx="2" /><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1" /></svg>
                    </div>
                    <h3 class="feature-title">Meno da digitare</h3>
                    <p class="feature-desc">Copi personale e mezzi dal rapporto precedente della stessa impresa e l’app suggerisce i nomi e le voci già usati.</p>
                </div>
                <div class="feature-card">
                    <div class="feature-icon">
                        <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M23 19a2 2 0 0 1-2 2H3a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h4l2-3h6l2 3h4a2 2 0 0 1 2 2z" /> <circle cx="12" cy="13" r="4" /></svg>
                    </div>
                    <h3 class="feature-title">Foto del giorno</h3>
                    <p class="feature-desc">Scatti dall’app. Le foto vengono ridimensionate e ripulite da tutti i metadati, posizione GPS compresa.</p>
                </div>
                <div class="feature-card">
                    <div class="feature-icon">
                        <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><polyline points="6 9 6 2 18 2 18 9" /> <path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2" /> <rect x="6" y="14" width="12" height="8" /></svg>
                    </div>
                    <h3 class="feature-title">Stampa o PDF</h3>
                    <p class="feature-desc">Stampi il rapporto o lo salvi come PDF, con le foto e gli spazi per la firma dell’esecutore e del committente. Se restano dati da verificare, l’avviso compare sulla stampa.</p>
                </div>
                <div class="feature-card">
                    <div class="feature-icon">
                        <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" /> <polyline points="7 10 12 15 17 10" /> <line x1="12" y1="15" x2="12" y2="3" /></svg>
                    </div>
                    <h3 class="feature-title">Un file per LeenO</h3>
                    <p class="feature-desc">Con «Salva copia» ottieni i rapporti di un cantiere in un solo file: un .json, oppure uno .zip se ci sono foto.</p>
                </div>
                <div class="feature-card">
                    <div class="feature-icon">
                        <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><polyline points="1 4 1 10 7 10" /> <path d="M3.51 15a9 9 0 1 0 2.13-9.36L1 10" /></svg>
                    </div>
                    <h3 class="feature-title">Ripristina da file</h3>
                    <p class="feature-desc">Da un file salvato riporti rapporti e foto, anche su un altro telefono. I rapporti già presenti vengono sostituiti, dopo conferma.</p>
                </div>

            </div>
        </section>

        <section class="rapportino-section" aria-labelledby="rapportino-come">
            <h2 id="rapportino-come">Come funziona</h2>
            <ol class="rapportino-steps">
                <li>
                    <strong>Compila in cantiere</strong>
                    <p>Crea un cantiere, tocca <em>+ Rapporto di oggi</em> e inserisci personale, lavorazioni,
                        materiali, mezzi, meteo, note e foto. Il salvataggio è automatico.</p>
                </li>
                <li>
                    <strong>Salva e consegna</strong>
                    <p>Con <em>Salva copia</em> il file finisce sul telefono, di solito nella cartella Download. Da lì
                        lo invii a chi tiene la contabilità. Il file contiene tutti i rapporti del cantiere aperto.</p>
                </li>
                <li>
                    <strong>Importa in LeenO</strong>
                    <p>In un Giornale Lavori aperto scegli <span class="rapportino-menu">LeenO &gt; Importa/Esporta...
                            &gt; Importa rapportino nel Giornale Lavori...</span> e seleziona il file. LeenO aggiorna il
                        foglio REGISTRO RAPPORTI, prepara i fogli RAPPORTI GIORNALIERI e RIEPILOGO ORE e, se il
                        documento è già salvato, crea il PDF accanto a esso. Per importare un file con foto il
                        documento deve essere salvato. Se importi di nuovo un rapporto, sostituisce il precedente. Se nel menù
                        non trovi la voce, aggiorna LeenO.</p>
                </li>
            </ol>
        </section>

        <section class="rapportino-section" aria-labelledby="rapportino-campi">
            <h2 id="rapportino-campi">Cosa contiene un rapporto</h2>
            <ul class="rapportino-campi">
                <li>Data, foglio n., impresa e meteo</li>
                <li>Personale presente: nome, impresa, mansione, ore</li>
                <li>Categorie di lavoro: tipologia, addetti, ore totali</li>
                <li>Materiali impiegati: quantità, unità di misura, fornitore, DDT</li>
                <li>Mezzi impiegati: nolo o proprietà, ore</li>
                <li>Note</li>
                <li>Foto</li>
            </ul>
        </section>

        <section class="rapportino-section" aria-labelledby="rapportino-controlli">
            <h2 id="rapportino-controlli">I controlli di coerenza</h2>
            <p>L’app segnala, tra l’altro, ore mancanti, nomi ripetuti, lavorazioni con più addetti degli operai
                registrati e differenze tra le ore del personale e quelle delle lavorazioni. Gli avvisi non bloccano:
                puoi stampare comunque, e restano scritti sul rapporto.</p>
        </section>

        <section class="rapportino-section rapportino-note" aria-labelledby="rapportino-dati">
            <h2 id="rapportino-dati">I tuoi dati restano tuoi</h2>
            <p>I rapporti e le foto restano nella memoria del browser del telefono: non esiste alcun server e non serve
                alcun account. Se cancelli i dati del browser o cambi telefono, ciò che non hai salvato in un file va
                perso: usa spesso «Salva copia».</p>
            <p>Il file e la stampa contengono nomi e ore dei lavoratori: sono dati personali, da consegnare solo a chi
                ha titolo a riceverli. L’app lo ricorda prima di crearli.</p>
            <p>Rapportino non è il Giornale dei Lavori. Per le annotazioni della direzione lavori c’è
                <a href="<?php echo esc_url($url_brogliaccio); ?>" style="color:var(--accent-cyan)">Brogliaccio</a>.</p>
        </section>

        <?php
        // Testo opzionale scritto nell'editor della pagina.
        while (have_posts()):
            the_post();
            $extra = get_the_content();
            if (trim(wp_strip_all_tags($extra))): ?>
                <div class="entry-content rapportino-section">
                    <?php echo apply_filters('the_content', $extra); ?>
                </div>
            <?php endif;
        endwhile;
        ?>

        <p class="rapportino-section">
            Hai bisogno di una mano o vuoi segnalare qualcosa? Scrivi nel <a
                href="<?php echo esc_url($url_forum); ?>">forum</a>.
            Ti serve LeenO? Lo trovi nella pagina di <a href="<?php echo esc_url($url_download); ?>">download</a>.
        </p>

    </div><!-- .container -->

</main>

<?php get_footer(); ?>
