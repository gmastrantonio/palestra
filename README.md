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

**Dati → Esporta backup** apre il foglio di condivisione: scegli "Salva su File".
Il file ha i fogli `Programmi`, `Esercizi`, `Schede`, `Storico` (e `FileCoach`, con i file originali del coach)
e si reimporta da **Dati → Scegli file Excel**
(il ripristino sostituisce tutti i dati). Fallo ogni tanto: se elimini l'app dalla schermata Home,
iOS cancella anche i suoi dati.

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

## Cronometri e durata

Durante l'allenamento ci sono due cronometri:

- **Allenamento**, nella barra in alto: parte da solo con **Inizia allenamento** e si ferma con **Termina e salva**.
  È la durata salvata nello **Storico** (52 min) e nel backup (colonna *Durata (min)* del foglio Storico).
- **Recupero**, nella barra in basso, per la pausa tra le serie: **▶** avvia, **⏸** mette in pausa, **↺** azzera.
  Quando segni una serie come fatta (✓) riparte da zero da solo.

Si basano sull'orario: restano giusti anche con lo schermo bloccato o chiudendo l'app.

## Dischi per il bilanciere

Negli esercizi con il bilanciere vedi il bilanciere già carico per la serie da fare (la prima volta scegli quanto pesa). Toccandolo si apre un riquadro con i dischi da caricare per lato per il peso di ogni serie, e un campo per calcolare un altro peso.

- La prima volta chiede quanto pesa il bilanciere di quell'esercizio (20, 15, 10 kg o un altro peso) e lo ricorda; si cambia con **cambia** nel riquadro.
- **Dischi della palestra**: da **Dati**, o da **modifica** nel riquadro, scegli quali dischi ci sono e quanti (2, 4, 6 o tanti, contando i due lati), e puoi aggiungere altri pesi. Il calcolo usa solo quelli, col minor numero di dischi. All'inizio: 2,5 · 5 · 10 · 20 kg e solo due da 25 kg. Entrano nel backup (foglio *Dischi*).
- Se il peso non si fa esatto, arrotonda al peso più vicino che si può caricare (a metà strada, per eccesso) e lo dice; se supera tutti i dischi, indica il massimo.

Gli esercizi con il bilanciere sono riconosciuti dal nome (panca, squat, stacco, military, rematore, “bilanciere”…; non quelli con manubri, cavi o macchine).
Per cambiarlo su un esercizio: **Note ed esecuzione** → *Esercizio con bilanciere*.
Entrambe le scelte restano salvate ed entrano nel backup (colonne *Bilanciere* e *Peso bilanciere (kg)* del foglio Esercizi).

## Superserie, stripping e rest pause

Le ripetizioni scritte come `15(12)` sono serie doppie: 15 è la prima parte, 12 la seconda.

- **Superserie**: due esercizi diversi, righe **A** e **B**. Nei Progressi sono due voci separate.
- **Stripping** (drop set): stesso esercizio con il peso scalato, righe **1°** e **2°**. Il peso massimo conta solo la prima parte, il volume entrambe.

- **Rest pause**: stesso esercizio e stesso peso; dopo la serie, 10–20 secondi di pausa e altre ripetizioni, di solito 2–3 volte. Le riprese vanno nelle caselle sotto la serie; il tasto con il cronometro fa ripartire da zero il cronometro Recupero. Nell'Excel è `10(4-3)`: 10, poi 4, poi 3. Contano tutte nel volume.

In superserie e stripping ogni parte ha il suo peso, con un solo ✓ per la serie. Il tipo si ricava da nome, tecnica e note del coach ("superserie", "superset", "SS", "stripping", "drop set", "rest pause", "RP", oppure "ESERCIZIO + ESERCIZIO"); se ci sono valori come `15(12)` ma il tipo non è chiaro, l'app lo chiede e lo ricorda. Si cambia in **Note ed esecuzione** → *Tipo di esercizio*.
Nell'Excel del coach resta `15(12)`: il peso della seconda parte sta solo nell'app e nel backup. Per lo storico importato è vuoto (e fuori dal volume) finché non lo scrivi.

## Correggere una sessione

**Storico** → apri la sessione → **Modifica**: data, settimana, durata, tipo, pesi, ripetizioni, note, serie da aggiungere o togliere.
Vale anche per le sessioni importate: un nuovo import dello stesso programma non sovrascrive le correzioni, e l'export nell'Excel del coach le riporta (svuotando le celle di esercizi tolti o spostati di settimana).

## Ultima volta e pesi stimati

**Ultima volta** è lo stesso giorno dello stesso programma. Se hai fatto l'esercizio più di recente in un altro giorno, compare sotto, con il nome e la data.

Come vengono lette le ripetizioni annotate nell'Excel: `5x5 82,5kg` = 5 serie da 5 a 82,5; `4x60kg` = 4 ripetizioni a 60. Se la cella finisce con un peso (`1 100kg 4-3 60kg`), ogni peso vale per le ripetizioni scritte prima; altrimenti (`26kg 5 22kg 5-4`) per quelle dopo.
Se nella cella il peso manca, si usa quello della scheda o della colonna A e appare con **~** (stimato): non conta nei record finché non lo confermi da **Storico → Modifica**.

## Settimane fatte e da fare

In alto nella schermata iniziale c'è **il prossimo allenamento**: il giorno rimasto più indietro, da avviare con **Inizia** (data di oggi). Per scegliere un altro giorno, settimana o data, tocca il giorno nell'elenco.
Per cambiare programma tocca il suo nome in alto a destra.
Nell'elenco dei giorni, le tacche mostrano le settimane del programma in uso: verdi quelle fatte, grigie quelle da fare.
Toccando un giorno, ogni settimana riporta ✓ e la data se è fatta, oppure *da fare*.

## Più programmi (N°1, N°2, … N°15)

Puoi importare tutti i programmi del coach, anche quelli vecchi e in qualsiasi ordine: ognuno resta
salvato con le sue schede e il suo file. **Si possono selezionare più file insieme**: sull'iPhone, nel selettore
tocca **Seleziona** in alto a destra, scegli i file e poi **Apri**. Prima dell'import compare l'elenco ordinato per numero,
con la data di inizio di ognuno; i file che non si leggono vengono indicati e saltati. Il numero viene letto dal nome del file ("PROGRAMMA N°15" → 15)
e decide l'ordine, dal più vecchio al più recente.

- **Programma in uso**: in **Dati → Programmi** è l'unico in vista; gli altri sono sotto **Altri programmi**: tocca un programma per aprirlo, poi **Usa questo**. Si cambia anche toccando il nome del programma in cima ad **Allena**.
  Importando un programma più vecchio di quello in uso, l'app non cambia programma (puoi deciderlo con la spunta).
- **Date**: per le ripetizioni già annotate serve il lunedì della settimana 1 di ogni programma. L'app le stima
  in catena (N°14 = 4 settimane prima del N°15, N°13 = 4 prima del N°14, …); il più recente parte dalle settimane già
  annotate. Controllale, soprattutto se ci sono state pause: se ne correggi una, le altre stimate si aggiornano.
- **Progressi**: i grafici uniscono tutti i programmi in ordine di data, con una linea tratteggiata dove inizia ognuno;
  il menu *Programma* mostra un programma solo. Lo **Storico** mostra le sessioni del programma in uso; le altre sono sotto **Altri programmi**, divise per programma.
- Gli esercizi sono riconosciuti per nome: se il coach scrive un nome in modo diverso, risulta un esercizio nuovo.
- **Elimina** toglie un programma (schede e file); poi chiede se eliminare anche le sue sessioni o tenerle nello storico.
- Il backup contiene tutti i programmi, compresi i file originali del coach.

## Aggiornamenti dell'app

L'app cerca una versione nuova all'avvio e quando torna in primo piano, poi si ricarica da sola (mai con un allenamento, una modifica o un import aperti).
In fondo a **Dati** c'è il numero di versione. A ogni pubblicazione vanno aumentati insieme `CACHE` in `sw.js` e `VERSION` in `js/app.js`.
