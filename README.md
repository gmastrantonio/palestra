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
js/chart.js             grafici su canvas
js/app.js               interfaccia
vendor/xlsx.full.min.js SheetJS 0.20.3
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

## Nuovo programma dal coach

Importa il nuovo Excel: sostituisce le schede (Giorno 1, 2, …) ma mantiene esercizi e storico,
così i grafici continuano. Gli esercizi sono riconosciuti per nome: se il coach scrive il nome
in modo diverso, risulteranno come esercizi nuovi.
