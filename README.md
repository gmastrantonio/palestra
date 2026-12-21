# Palestra — diario di allenamento (PWA)

App web personale, installabile su iPhone, che funziona offline.
I dati restano **solo sul telefono** (IndexedDB): il sito pubblicato contiene solo il codice.

## Struttura

```
index.html              pagina unica
styles.css              tema scuro, mobile-first
manifest.webmanifest    nome, icone, modalità app a schermo intero
sw.js                   service worker: cache per l'uso offline
js/db.js                archivio locale (IndexedDB)
js/excel.js             import/export Excel (programma del coach + backup)
js/coach.js             export delle ripetizioni nello stesso Excel del coach
js/drive.js             import da Google Drive (accesso Google + elenco file)
js/config.js            configurazione pubblica (ID client Google, facoltativo)
js/chart.js             grafici su canvas
js/app.js               interfaccia
vendor/xlsx.full.min.js SheetJS 0.20.3
vendor/fflate.min.js    fflate 0.8.2 (zip), per modificare l'Excel del coach senza perdere la formattazione
icons/                  icone PNG (iOS usa apple-touch-icon.png)
```

## Pubblicare gratis su GitHub Pages

1. Crea un account su https://github.com, se non lo hai già.
2. Crea un nuovo repository: pulsante **New**, nome ad esempio `palestra`, visibilità **Public**
   (con il piano gratuito GitHub Pages funziona solo su repository pubblici: è pubblico il codice, non i tuoi dati).
   Spunta "Add a README file".
3. Nel repository: **Add file → Upload files** e trascina **il contenuto** di questa cartella
   (`index.html`, `styles.css`, `manifest.webmanifest`, `sw.js` e le cartelle `js`, `vendor`, `icons`).
   `index.html` deve stare nella radice del repository, non in una sottocartella. Poi **Commit changes**.
   **Non caricare il file Excel del programma**: contiene il tuo nome e non serve all'app.
4. **Settings → Pages**: in "Build and deployment" scegli *Source: Deploy from a branch*,
   branch `main`, cartella `/ (root)`, **Save**.
5. Dopo 1–2 minuti l'app è online su `https://<tuo-utente>.github.io/palestra/`.

### Installarla sull'iPhone

1. Apri l'indirizzo con **Safari** (non con altri browser).
2. Tocca **Condividi** → **Aggiungi alla schermata Home** → **Aggiungi**.
3. Apri l'app dall'icona, vai su **Dati → Scegli file Excel** e seleziona il programma (da File, iCloud o dalla mail).
   Indica il lunedì della settimana 1 per datare le ripetizioni già annotate, poi **Importa**.

### Aggiornare l'app

Carica di nuovo i file modificati su GitHub (Upload files sovrascrive). Sul telefono la nuova versione
arriva al secondo avvio: il primo scarica gli aggiornamenti in background.
I dati salvati non vengono toccati.

## Backup

**Dati → Esporta in Excel** apre il foglio di condivisione: scegli "Salva su File".
Il file ha i fogli `Esercizi`, `Schede`, `Storico` e si reimporta da **Dati → Scegli file Excel**
(il ripristino sostituisce tutti i dati). Fallo ogni tanto: se elimini l'app dalla schermata Home,
iOS cancella anche i suoi dati.

## Import da Google Drive

**Dati → Apri da Google Drive** mostra i file Excel e Fogli Google del tuo Drive, dal più recente,
con una ricerca per nome; toccandone uno parte il normale import. Funziona solo online.
L'app può solo **leggere** il Drive, l'accesso dura un'ora e il token resta sul telefono.

Serve una volta sola un **ID client** di Google, gratuito.

1. Vai su https://console.cloud.google.com e accedi con il tuo account Google (accetta i termini se richiesto).
2. In alto, accanto al logo, apri il selettore dei progetti → **Nuovo progetto** → nome `Palestra` → **Crea**.
   Controlla che in alto sia selezionato il progetto Palestra.
3. Menu ☰ → **API e servizi → Libreria** → cerca **Google Drive API** → **Abilita**.
4. Menu ☰ → **API e servizi → Schermata consenso OAuth** (può chiamarsi *Google Auth Platform*) → **Inizia**:
   - Nome app `Palestra`, email di assistenza: la tua → **Avanti**
   - Pubblico: **Esterno** → **Avanti**
   - Dati di contatto: la tua email → **Avanti** → accetta le norme → **Crea**
5. Nella stessa sezione, **Pubblico** (Audience) → **Utenti di test** → **Add users** → la tua email Gmail → **Salva**.
   Lascia lo stato di pubblicazione su **Test**.
6. **Client** → **Crea client**:
   - Tipo di applicazione: **Applicazione web**, nome `Palestra PWA`
   - **Origini JavaScript autorizzate** → Aggiungi URI: `https://gmastrantonio.github.io`
   - **URI di reindirizzamento autorizzati** → Aggiungi URI: `https://gmastrantonio.github.io/palestra/` (con la barra finale)
   - **Crea**, poi copia l'**ID client** (finisce con `.apps.googleusercontent.com`).
     Non è un segreto: non serve il "client secret".
7. Sull'iPhone: **Dati → Apri da Google Drive** → incolla l'ID client → **Salva ID client** → **Accedi a Google**.
   Google mostra "Google non ha verificato questa app": è normale per un'app personale,
   tocca **Continua** (o *Avanzate → Vai a Palestra*), poi consenti la lettura del Drive.

In alternativa l'ID client si può scrivere in `js/config.js`, così vale su ogni dispositivo.
Le modifiche su Google Cloud possono impiegare qualche minuto ad attivarsi.

## Riscrivere le ripetizioni nell'Excel del coach

**Dati → Esporta nell'Excel del coach** restituisce lo stesso file importato, con le ripetizioni
registrate nell'app scritte nella colonna della settimana: settimana 1 in K, 2 in L, 3 in M, 4 in N
(una colonna a destra della Settimana 4 per ogni settimana). Il resto del file non cambia:
formattazione, note, foglio ALIMENTAZIONE.

- Il testo segue lo stile del coach: `10-10-8`, oppure `26kg 5 22kg 5-4` se il peso cambia
  rispetto a quello indicato in scheda.
- Vengono scritte solo le sessioni registrate nell'app (non quelle importate dall'Excel).
  Se una scheda ha due sessioni nella stessa settimana, vale la più recente.
- L'app conserva una copia del file al momento dell'import: se il programma era stato importato
  prima di questa funzione, reimportalo una volta.
- Se reimporti il file esportato, le settimane già registrate nell'app non vengono duplicate.

## Nuovo programma dal coach

Importa il nuovo Excel: sostituisce le schede (Giorno 1, 2, …) ma mantiene esercizi e storico,
così i grafici continuano. Gli esercizi sono riconosciuti per nome: se il coach scrive il nome
in modo diverso, risulteranno come esercizi nuovi.
