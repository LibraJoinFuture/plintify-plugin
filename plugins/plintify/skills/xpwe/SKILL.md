---
name: xpwe
description: "Legge e scrive il computo di PriMus in formato XPWE (.xpwe). leggi trasforma il .xpwe in due tabelle JSONL, le voci di computo con tariffa, descrizione, unità, prezzo, quantità, importo, capitolo, categoria e righe di misura, e l'elenco prezzi con le analisi, più un file con i dati generali; scrivi fa il .xpwe da una tabella di voci nella stessa forma e da quei dati generali, e con --origine riscrive il .xpwe dell'utente cambiando solo ciò che la tabella cambia. I calcoli (quantità delle righe, importi, totale) li fa lo script. Usalo per ogni .xpwe che arriva e per ogni computo che l'utente chiede in XPWE, invece di leggere o scrivere l'XML a mano."
---

# XPWE: il computo di PriMus

Lo script è `scripts/xpwe.py`, accanto a questo file. Il formato non ha specifiche pubbliche: lo script segue la struttura dei file
veri di PriMus, e tu lavori sulle tabelle, non sull'XML, così i numeri escono dal codice.

```bash
python3 scripts/xpwe.py leggi <computo.xpwe>
python3 scripts/xpwe.py scrivi <voci.jsonl> <uscita.xpwe> --origine <computo.xpwe> [--dati <dati.json>]
python3 scripts/xpwe.py scrivi <voci.jsonl> <uscita.xpwe> [--dati <dati.json>]
```

## Leggere

`leggi` stampa il riepilogo (voci di computo, righe di misura, importo totale, voci dell'elenco prezzi e analisi) e scrive nella
cartella in cui lo lanci tre file, col percorso nella stampa:
- `<nome>.voci.jsonl`: una voce di computo per riga, nell'ordine del file (`n`), con `id` (il VCItem del file), `id_elenco` (la sua
  voce dell'elenco prezzi), `tariffa`, `descrizione` (quella estesa, intera), `um`, `percentuale` (true o false), `prezzo`
  (Prezzo1), `quantita`, `importo` (al centesimo), i quattro campi della sua voce di elenco (`descrizione_ridotta`,
  `incidenza_manodopera`, `incidenza_sicurezza`, `data`), `data_misura` (DataMis), capitolo e categoria su tre livelli
  (`supercapitolo`, `capitolo`, `subcapitolo`, `supercategoria`, `categoria`, `subcategoria`: id e descrizione, null se la voce non
  ha quel livello) e `righe`, le righe di misura (`id`, la RGItem del file, `descrizione`, `parti_uguali`, `lunghezza`,
  `larghezza`, `hpeso`, e la `quantita` della riga come la scrive PriMus, coi decimali della configurazione del file; la somma
  delle righe è la quantità della voce).
- `<nome>.elenco.jsonl`: una voce dell'elenco prezzi per riga, con `id`, tariffa, descrizione, unità, `percentuale`, prezzo,
  `descrizione_ridotta` (DesRidotta), `incidenza_manodopera` (IncMDO), `incidenza_sicurezza` (IncSIC), `data` (Data) e capitoli;
  se la voce ha un'analisi, `analisi` elenca i suoi elementi (`tipo`, `descrizione`, `um`, `quantita`, `prezzo`, e `voce_elenco`
  con id, tariffa e descrizione quando l'elemento è una voce dell'elenco).
- `<nome>.dati.json`: i dati generali del file (PweDGDatiGenerali), nome del campo → testo, nell'ordine del file.

Se `percentuale` è true, l'importo è quantità × prezzo / 100; altrimenti è quantità × prezzo. È la voce a percentuale di PriMus,
per esempio gli oneri della sicurezza scritti come 100 % della loro somma: la dice un flag del file, non il testo dell'unità.

Le misure sono scritte come nel file: le parti uguali possono essere un'espressione («28*2»), e la quantità della riga è già il
suo risultato.

Se il file è rovinato o non ha la struttura di un XPWE, lo script dice cosa non ha trovato, col nome dell'elemento, e non scrive
tabelle: riferisci all'utente quel messaggio. Lo stesso per una voce che rimanda a un capitolo o a una categoria che il file non
elenca («IDCap 9 non è fra gli id di PweDGCapitoli»). Le voci di quel file non le ricostruisci tu.

Un .dcf non lo leggi e non provi ad aprirlo: è il formato interno di PriMus. Dici all'utente che da PriMus si esporta in XPWE
(File → Esporta) e che ti serve quel file.

## Riscrivere un .xpwe dell'utente

Un .xpwe arrivato dall'utente lo riscrivi con `scrivi --origine` e il suo file: leggi, cambi la tabella delle voci, poi
`scrivi <voci.jsonl> <uscita.xpwe> --origine <il suo .xpwe>`. Lo script parte da quel file e cambia solo ciò che la tabella
cambia; tutto il resto resta com'era: spese generali, utile, oneri sociali, la configurazione dei numeri, la WBS, le analisi, le
voci dell'elenco che il computo non usa e gli id. Le quantità delle righe nuove o di cui cambi le misure le calcola lo script e
le arrotonda coi decimali del file; una riga di cui non cambi le misure resta con la sua quantità. Con `--origine` una chiave che
non scrivi resta com'era nel file; `null` o `""` la svuotano; `righe: []` toglie le righe. `righe`, se la scrivi, è la lista
intera della voce: una riga che non scrivi esce. Le righe che non cambi le scrivi col solo `id`.

- `id` e `id_elenco` li lasci come li scrive leggi, e così l'`id` di ogni riga di misura. Una voce nuova non ha `id`; se usa una
  voce dell'elenco che il file ha già, porta il suo `id_elenco` (lo trovi in `<nome>.elenco.jsonl`), altrimenti nasce una voce di
  elenco nuova. Una voce che togli dalla tabella esce dal computo; la sua voce di elenco resta nell'elenco prezzi. Una riga nuova
  non ha `id`, anche se la sposti da un'altra voce: l'`id` di una riga vale nella sua voce. Una riga che togli dalla tabella esce
  dalla voce, e le righe restano nell'ordine della tabella. Un `id` o un `id_elenco` che il file non ha è un errore.
- Tariffa, descrizione, unità, prezzo, `percentuale`, i quattro campi della voce di elenco e i capitoli sono della voce di elenco:
  se tutte le voci che la usano dicono la stessa cosa, la voce di elenco cambia; se una dice un'altra cosa, per lei nasce una voce
  di elenco nuova, copia di quella di prima. Un capitolo o una categoria che il file non ha si aggiunge alle sue liste.
  Quando cambi `id_elenco`, non riscrivere i campi di elenco: la voce prende quelli della voce di elenco che scegli.
- Il riepilogo dice le voci aggiunte, tolte e cambiate (con quantità e importo «da … a …»), le «Righe di misura tolte» e le voci
  dell'elenco nuove, con l'id e la tariffa: confrontale con quello che l'utente ha chiesto. Una riga tolta o un importo cambiato che
  l'utente non ha chiesto vuol dire che la tabella è sbagliata (per esempio una lista `righe` scritta a metà): correggila e riscrivi. «Prezzo cambiato su voci dell'elenco con analisi» vuol dire che la voce ha un'analisi e l'analisi resta
  quella di prima: lo dici all'utente, con la tariffa. Lo stesso per «Prezzo cambiato su voci dell'elenco che sono elementi
  dell'analisi di altre voci»: quelle analisi restano col prezzo di prima, e il riepilogo le nomina. «Righe di misura con IDVV
  diverso da -2 o Flags diverso da 0» nomina le righe del file con quei campi di PriMus, il cui significato non è noto (nei file
  veri valgono sempre -2 e 0): lo script li lascia com'erano, e la riga dice se la tabella l'ha cambiata.
- Una riga di misura « (Vedi voce numero N [um q])» porta copiata la quantità della voce numero N (il campo `n` della tabella):
  in `parti_uguali` c'è quella quantità, come numero fermo, e lo script non la aggiorna. Quando cambi la quantità della voce N,
  aggiorni `parti_uguali` e il testo fra parentesi quadre delle righe che la richiamano, come farebbe il computista, e lo dici
  all'utente; se non puoi, lo dici all'utente. Il numero N è la posizione della voce nel computo, e cambia quando aggiungi, togli
  o sposti voci: la voce richiamata la ritrovi col suo `id`, che non cambia. Quando la numerazione cambia, nelle righe che
  richiamano una voce che ha un numero nuovo aggiorni N nel testo, e lo dici all'utente; se non puoi, lo dici all'utente.
- Con `--origine` i dati generali li cambi con `--dati <nome>.dati.json`: lo script cambia nel file solo i campi che hai
  cambiato; un campo che togli da dati.json resta com'era nel file, un campo che il file non ha si aggiunge. Il riepilogo li
  elenca sotto «Dati generali cambiati». Senza `--dati` i dati generali restano quelli del file.

## Scrivere un computo nuovo

`scrivi` senza `--origine` vuole una tabella di voci nella forma di `<nome>.voci.jsonl`: per ogni voce `tariffa`, `descrizione`,
`um`, `percentuale`, `prezzo` e `righe` con le misure; capitolo e categoria se il computo li ha, con la sola `descrizione`;
`descrizione_ridotta`, `incidenza_manodopera`, `incidenza_sicurezza`, `data` e `data_misura` se la tabella li ha, e
`--dati <nome>.dati.json` per i dati generali: senza, l'incidenza è 0, le date sono quella di oggi e i dati generali vuoti. La
quantità delle righe e delle voci, l'importo e il totale li calcola lo script: nella tabella metti le misure, non i risultati. Una
voce con la sola quantità ha una riga con la quantità in `parti_uguali`, come la scrive PriMus. Da un computo .xlsx la tabella la
fai con python leggendo le celle, copiando i valori come sono; il prezzo di una voce senza prezzo (nel computo «da definire») lo
lasci vuoto. Quella voce entra nel file con la sua quantità e Prezzo1 0, perché nel file il prezzo è un numero, e lo script la
elenca nel riepilogo: nel messaggio di consegna le elenchi come voci da prezzare in PriMus.

`percentuale` c'è in ogni voce, true o false: true per la voce il cui importo nel computo di partenza è quantità × prezzo / 100.
Senza il campo lo script si ferma con «manca il campo percentuale» e l'elenco delle voci. Una chiave che leggi non scrive è un
errore che dice la voce, la chiave e le chiavi ammesse, e il file non si scrive: un dato in più non lo aggiungi come chiave.

Senza `--origine` spese generali, utile e configurazione dei numeri sono i valori predefiniti di PriMus (spese generali 14, utile
10, quantità delle righe con 2 decimali), non quelli di un file, e il riepilogo lo dice.

Lo script rilegge il file che ha scritto e ne stampa il riepilogo: prima di consegnarlo confronta il numero delle voci e il totale
con quelli del computo di partenza. Un .xpwe dopo una modifica del computo lo riscrivi con lo script, non lo
correggi a mano.

Che PriMus lo importi non è ancora provato: lo dici all'utente quando glielo consegni.
