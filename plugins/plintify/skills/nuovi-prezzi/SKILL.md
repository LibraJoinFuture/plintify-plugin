---
name: nuovi-prezzi
description: "I nuovi prezzi in corso d'opera: l'analisi di ogni nuovo prezzo dai prezzi elementari con la loro fonte, con spese generali, utile ed eventuale ribasso, e la bozza del verbale di concordamento, in un .xlsx con le formule scritto dallo script nuovi_prezzi.py. Da leggere prima di scrivere o riprendere l'analisi di un nuovo prezzo o un verbale di concordamento."
---

# Nuovi prezzi

Un nuovo prezzo serve quando in corso d'opera si esegue una lavorazione, o si impiega un materiale, che il contratto non prezza.
Nei lavori pubblici lo formano il direttore dei lavori e l'esecutore in contraddittorio e lo approva il RUP. I passi della norma,
parola per parola, con fonte e data, sono in `norme.md`.

## Criteri, spese generali e utile

- Criteri (D.Lgs. 36/2023, Allegato II.14, art. 5 c. 7): a) il prezzo si desume dal prezzario, ove esiste; b) altrimenti una
  nuova analisi sui prezzi elementari di manodopera, materiali, noli e trasporti alla data dell'offerta.
- L'analisi (Allegato I.7, art. 31 c. 2): quantità per unità di lavoro × prezzo elementare, più spese generali fra il 13 e il 17
  per cento, più utile del 10 per cento. Le percentuali scritte nel capitolato, nel contratto o nell'analisi del progetto valgono
  con la loro pagina; la scelta dentro l'intervallo spetta all'utente.
- La norma non dice su quale base si calcola l'utile né se il ribasso d'asta si applica ai nuovi prezzi: lo script calcola
  l'utile sul costo diretto più le spese generali, che è l'uso del mestiere; il ribasso lo applica solo se lo scrivi nel JSON.

## Il prezzo elementare

È il costo della risorsa alla data dell'offerta, senza spese generali, utile e IVA. Lo prendi dalla fonte più alta fra quelle che
ci sono, nell'ordine dell'art. 31 c. 2 lett. a: il prezzario dell'edizione dell'offerta, scelto con l'utente all'inizio, poi il
listino, poi il preventivo. Se Plintify è collegato a Claude, prezzari regionali, listino dello studio e carte del contratto
possono venire da lì: come si leggono e si citano lo dice la skill «dati-dello-studio», da leggere intera prima di usarli. La cifra dell'utente vale sempre come prezzo della fonte; la sua data segue la regola qui sotto. La
fonte la leggi intera, come un computista, con la sua data e ciò che comprende. Se dà altro (un'altra data, nessuna data, spese
generali e utile compresi) e la fonte dice come riportarlo, scrivi il riporto dalla fonte. Altrimenti il riporto è null, il prezzo
resta «da definire» e va nella domanda di fine lavoro: lo chiedi all'utente con una domanda, con le opzioni «usalo così alla
data dell'offerta», «riportalo con un fattore che mi dai» e «lascia da definire». La cifra che l'utente detta è il prezzo, non la
scelta sulla data, anche quando nomina l'offerta e la sua data; se cita un preventivo o un'altra carta, la sua data è quella della
carta. Il riporto dall'utente lo scrivi solo con la sua risposta a quella domanda, o con un suo messaggio che dice cosa fare di quel
prezzo senza data o con un'altra data. Una fonte che arriva a lavoro iniziato (il prezzario dell'edizione dell'offerta, un listino,
un preventivo) la leggi intera e riprendi gli elementi che prezza: se sta più in alto nell'ordine qui sopra della fonte che hai
usato, vale lei, e lo dici; il resto resta com'era.

## Lo script

I conti li fa lo script: tu scegli le fonti e scrivi il JSON delle analisi.

```bash
python3 scripts/nuovi_prezzi.py scrivi <analisi.json> <uscita.xlsx>
python3 scripts/nuovi_prezzi.py controlla <uscita.xlsx>
```

```json
{"lavoro": "Scuola media, ampliamento", "data_offerta": "2025-03",
 "nuovi_prezzi": [{"codice": "NP 1", "descrizione": "Massetto alleggerito sp. 8 cm", "um": "m²", "criterio": "b",
   "spese_generali": {"percentuale": 15, "fonte": "capitolato, art. 12, p. 8"},
   "utile": {"percentuale": 10, "fonte": "capitolato, art. 12, p. 8"},
   "ribasso": null, "arrotondamento": 2,
   "elementi": [{"tipo": "manodopera", "descrizione": "Operaio comune", "um": "h", "quantita": 0.2,
                 "base_quantita": {"tipo": "fonte", "testo": "analisi prezzi del progetto, voce del massetto"},
                 "prezzo_fonte": 27.5, "fonte": "prezzario", "riferimento": "codice della voce", "data": "2025",
                 "comprende": "costo orario, senza spese generali e utile", "riporto": null}]}]}
```

- `riporto` è null, o `{"fattore": …, "motivo": …, "da": "fonte", "riferimento": …}` con in «riferimento» la carta e la pagina
  dove la fonte dice come riportare, o `{"fattore": …, "motivo": …, "da": "utente", "parole": …}` con in «parole» le parole
  esatte e intere dell'utente: la sua risposta alla domanda o un suo messaggio che dice cosa fare di quel prezzo senza data o
  con un'altra data (fattore 1 per usarlo così, o il fattore che dà lui). Il prezzo della fonte
  resta nella sua cella com'è scritto e il prezzo elementare è una formula che lo moltiplica per il fattore. `ribasso`, se c'è, è `{"percentuale": …, "fonte": …}`. `arrotondamento` è il
  numero dei decimali, applicato a ogni importo e a ogni passo. Le date si scrivono AAAA, AAAA-MM o AAAA-MM-GG. Una data che la
  fonte non dice è null: non la ricavi dall'offerta.
- Col criterio a gli elementi sono le voci del prezzario, `spese_generali` e `utile` sono null e il prezzo è la somma degli
  importi: il foglio non aggiunge spese generali e utile.
- Ogni quantità numerica ha la sua `base_quantita`, `{"tipo": "fonte" o "ipotesi", "testo": …}`: prima la fonte (la scheda
  tecnica, l'analisi del progettista o del prezzario, ciò che il prezzo comprende; anche la cifra dell'utente, «indicata
  dall'utente in chat», e la quantità 1 di una voce del prezzario col criterio a); senza fonte il valore usuale del mestiere come
  ipotesi, come dice la regola dell'ipotesi del mestiere (skill «computo», `quantita.md`).
- Un elemento senza fonte ha `"prezzo_fonte": null`; una quantità per unità di lavoro che l'utente lascia da definire è `"quantita": null`.
  Nel file quel prezzo o quella quantità, l'analisi e il verbale mostrano «da definire» finché la cifra non entra nella sua cella
  (quella della fonte o quella della quantità), e l'elemento va nella domanda di fine lavoro.
- `scrivi` stampa il riepilogo: i prezzi, gli elementi senza prezzo, quelli con una data diversa da quella dell'offerta. Poi
  ricalcoli il file come dice la skill xlsx e lanci `controlla` sul file ricalcolato: dice se ci sono celle d'errore e se ogni
  formula ha il valore rifatto con Decimal. Se qualcosa non torna correggi il JSON e riscrivi; lo stesso per cambiare un
  elemento in una versione nuova.
- Prima di consegnare, il controllo delle regole: rileggi le regole di questa skill, una per una, e scrivi in un file di lavoro se
  le hai rispettate, controllando sul file e sul JSON, non sul ricordo della conversazione. Ciò che non hai rispettato lo
  fai adesso; ciò che non puoi fare lo scrivi nel messaggio di consegna, regola per regola, con il perché e che cosa cambia, separato da ciò che il documento non comprende, senza che l'utente lo chieda.
- La grafica la scrive lo script, con la skill «stile» (colori e riga «Generato con Plintify» nel piè di pagina): non la cambi tu. Il logo in testa è quello dello studio, se l'utente te l'ha dato; la riga si toglie se l'utente lo chiede: tutte e due da `marchio/stile.json` nella cartella da cui lanci lo script (skill «stile», «Cosa fanno da soli»). Chi prepara il file lo scrivi in `prepara` {chi, fonte},
  con la risposta alla domanda di `chi-emette.md` della skill «stile» («Lo firmi tu come direttore dei lavori o lo prepari per lui?») o la carta che lo dice,
  come nel SAL: `"impresa"` (anche senza la chiave) esce senza il logo dell'impresa, con in testa «Bozza predisposta dall'impresa per
  la Direzione dei lavori»; `"direttore_dei_lavori"` esce col logo dello studio. Nel titolo del verbale non c'è «bozza»: le firme
  vuote bastano. Ogni foglio stampa in verticale le sue colonne, e accanto tiene le colonne di lavoro (fonti dei prezzi, riporti, ipotesi),
  in Excel sì e in stampa no.

## Il verbale

Lo script scrive il foglio «Verbale» con i prezzi ripresi dalle analisi e le firme del direttore dei lavori,
dell'esecutore e del RUP vuote. Tu compili i dati di fatto: non scrivi che i prezzi sono concordati o approvati, perché lo
dichiara solo chi firma.
