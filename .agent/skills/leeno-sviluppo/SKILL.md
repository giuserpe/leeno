---
name: leeno-sviluppo
description: >
  Procedura per preparare l'ambiente di sviluppo di LeenO.
  Usare quando si inizia una sessione di sviluppo, si configura
  l'ambiente o si prepara il branch dev per lavorare.
---

# LeenO – Ambiente di Sviluppo

Fonte di verità: `AGENTS.md` (sezione "Ambiente di sviluppo e macchine") e `documentazione/workflow_leeno_unificato.md`. In caso di conflitto prevalgono quelli.

## Prerequisiti (una tantum, su ogni macchina)

1. Il repository sta in `W:\_dwg\ULTIMUSFREE\_SRC\leeno` (percorso fisso, non modificabile). Se manca:
   ```
   git clone --branch dev https://github.com/giuserpe/leeno W:\_dwg\ULTIMUSFREE\_SRC\leeno
   ```

2. Configurare Git nel repository (NON globale), identico su tutte le macchine:
   ```
   git config core.autocrlf true
   git config core.fileMode false
   ```
   Verificare con `git config --get core.autocrlf`. Con `false` un `pull` segna centinaia di file come modificati.

3. Creare il symlink all'estensione installata in LibreOffice:

   **Windows** (cmd come amministratore):
   ```
   cd %appdata%\LibreOffice\4\user\uno_packages\cache\uno_packages\
   cd [cartella_tmp]
   mv LeenO.oxt LeenO.oxt.old
   mklink /D LeenO.oxt W:\_dwg\ULTIMUSFREE\_SRC\leeno\src\Ultimus.oxt
   ```
   Oppure avviare `W:\_dwg\ULTIMUSFREE\LeenO.bat` come amministratore.

   **Linux**:
   ```
   cd $HOME/.config/libreoffice/4/user/uno_packages/cache/uno_packages/[cartella_tmp]
   mv LeenO.oxt LeenO.oxt.old
   ln -s /media/giuserpe/PRIVATO/_dwg/ULTIMUSFREE/_SRC/leeno/src/Ultimus.oxt LeenO.oxt
   ```

## Procedura per ogni sessione di sviluppo

1. Allinearsi a `dev` con `leeno_pull.bat` (o `leeno_restore_dev.bat`). Chiudere prima in LibreOffice i `.ods` tracciati.

2. Cancellare la cache Python (se presente):
   ```
   rm -rf src/Ultimus.oxt/python/pythonpath/__pycache__
   ```

3. Pacchettizzare con **CTRL-SHIFT-G** in LibreOffice (`make_pack()`): il bump di `description.xml` e `leeno_version_code` è automatico. Non modificare a mano la versione, salvo `Lmajor`/`Lminor` in `LeenoGlobals.py` quando la release lo richiede (vedi skill `leeno-rilascio`):
   - **`Lmajor`**: incompatibilità
   - **`Lminor`**: nuove funzionalità

4. Testare il pacchetto generato.

5. Commit e push solo su PC `giuserpe`, dopo revisione del diff (vedi `AGENTS.md`). Da PC TEST non si committa.

## File di riferimento

| File | Ruolo |
|------|-------|
| `src/Ultimus.oxt/python/pythonpath/LeenoGlobals.py` | Variabili di versione |
| `src/Ultimus.oxt/python/pythonpath/pyleeno.py` | Funzione `make_pack()` |
| `src/Ultimus.oxt/description.xml` | Metadata estensione |
| `src/Ultimus.oxt/leeno_version_code` | Codice versione |
| `documentazione/workflow_leeno_unificato.md` | Workflow completo |
