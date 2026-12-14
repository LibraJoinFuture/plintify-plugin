---
name: sal
description: "La contabilità dei lavori di un appalto privato o pubblico come la tiene il direttore dei lavori: libretto delle misure → registro di contabilità → SAL → certificato di pagamento → bozza di fattura, in due .xlsx a formule scritti dallo script sal.py dello skill (gli atti del direttore dei lavori e la bozza di fattura dell'impresa), con le scelte del contratto (base della fattura, aliquota, inversione contabile, scissione dei pagamenti) prese dalle carte o chieste all'utente. Da leggere per intero prima di cominciare, ogni volta che scrivi o riprendi un SAL, la contabilità dei lavori, un certificato di pagamento o la fattura di un acconto."
---

# Il SAL

La contabilità di un appalto è una catena: il libretto raccoglie le misure, il registro le prezza, il SAL riassume i lavori a tutto il SAL, il certificato ne ricava l'acconto netto «oltre IVA», la fattura dell'impresa parte dal certificato e porta l'IVA, una volta sola. Così la tengono il direttore dei lavori e i programmi di contabilità (PriMus Contabilità, Blumatica): ogni cifra si calcola una volta e si riporta per formula.

## Lo script

I file li scrive `scripts/sal.py`, accanto a questo file. Tu raccogli in un JSON i dati delle carte e dell'utente, ciascuno con la sua fonte; lo script fa la catena, le formule e i conti, e li ricontrolla.

```bash
python3 scripts/sal.py scrivi <contabilita.json> <SAL.xlsx>
python3 scripts/sal.py opzioni <contabilita.json>
python3 scripts/sal.py controlla <contabilita.json> <SAL.xlsx>
```

Sono due file, perché sono di due persone diverse:
- `<SAL>.xlsx`: gli atti del direttore dei lavori (libretto, registro, SAL, certificato di pagamento).
- `<SAL>-bozza-di-fattura.xlsx`, accanto, solo quando la fattura è decisa: la bozza di fattura dell'impresa. Riporta come numeri l'importo del certificato e le cifre del SAL da cui parte, con la nota da dove vengono, e calcola il resto con le formule. `controlla` la trova da sola accanto agli atti.

Chi prepara gli atti lo scrivi in `prepara` {chi, fonte}, con la risposta alla domanda di `chi-emette.md` della skill «stile» («Lo firmi tu come direttore dei lavori o lo prepari per lui?») o la carta che lo dice:
- `"impresa"` (anche senza la chiave): gli atti escono senza il logo dell'impresa, con in testa «Bozza predisposta dall'impresa per la Direzione dei lavori»; la bozza di fattura col logo dell'impresa.
- `"direttore_dei_lavori"`: gli atti col logo dello studio; la bozza di fattura, che è dell'impresa, senza.

La grafica è quella dei documenti di Plintify (logo, colori e riga «Generato con Plintify» della skill «stile», testata come il computo, Fonte come colonna di lavoro fuori stampa): la mette lo script, non la cambi tu.

Il formato del JSON e i conti sono nell'aiuto dello script (`python3 scripts/sal.py --help`): leggilo prima di scrivere il JSON. Ogni dato porta la sua fonte, cioè la carta e la pagina o il messaggio dell'utente. Il JSON lo tieni fra i tuoi file di lavoro, accanto al file.

Se lo script rifiuta il JSON, il messaggio dice cosa manca: lo chiedi all'utente, non lo completi tu. Lo script accetta solo le chiavi del formato, a ogni livello: una chiave che non conosce (per esempio «altezza» in una misura, dove l'altezza va in hpeso) la rifiuta col punto, la chiave e le chiavi ammesse, perché ignorata cambierebbe quantità e importi senza dirlo. Rifiuta anche una percentuale o un importo fuori dai limiti, col valore e l'intervallo. Delle quote a corpo controlla, per ogni categoria, la somma a tutto il SAL e a tutto il SAL precedente, che sta fra 0 e 100: una quota negativa è una rettifica in diminuzione di una quota sovrastimata, come la misura a dedurre. Una correzione (una misura, un prezzo, la scelta della fattura) la fai nel JSON e riscrivi i file con lo stesso nome; i file non si correggono a mano.

## I dati

- Le misure vengono dalle carte dell'utente (il libretto, le misure rilevate col direttore dei lavori): non le stimi e non le deduci dal disegno, perché il SAL paga ciò che è stato fatto. La misura dedotta, l'ipotesi del mestiere e il «da rilevare» valgono per le quantità di progetto. Senza misure le chiedi. Una voce non ancora eseguita non è una voce mancante.
- La quantità di ogni riga del libretto è arrotondata al centesimo, come PriMus; la quantità della voce è la somma delle righe arrotondate.
- I prezzi sono quelli del contratto (elenco prezzi o computo di contratto): è un'eccezione alla regola per cui un prezzo viene solo dal listino o dal prezzario scelto, e il controllo dei codici prima di consegnare lo fai contro quell'elenco. Senza elenco prezzi di contratto lo chiedi all'utente.
- Ogni voce porta `percentuale`, true o false, preso dall'elenco prezzi del contratto: true per una voce a percentuale (in PriMus è un'opzione della voce), il cui importo è quantità × prezzo / 100. Lo script non lo deduce dall'unità di misura; se manca, o non è true né false, rifiuta il JSON ed elenca le voci.
- Le altre somme stabilite negli atti (per esempio una penale o la revisione dei prezzi) vanno in `altre_somme`, ciascuna col SAL in cui si contabilizza in detrazione (o in aggiunta), la descrizione e la fonte della carta e l'importo degli atti col segno: negativo una detrazione, positivo un'aggiunta. L'importo non lo calcoli tu: lo riporti dalla carta. Le somme restano in ogni SAL successivo, come le misure, ed entrano dopo il corrispettivo maturato: non toccano ribasso, ritenuta e recupero. Certificato = corrispettivo maturato + altre somme a tutto il SAL − acconti già corrisposti.
- Il certificato è l'acconto da corrispondere (Allegato II.14, art. 12 c. 1 lett. d, in norme.md) e non è mai negativo, come quanto si versa all'impresa (da versare o netto a pagare) nella fattura e in ogni opzione: lo script rifiuta il JSON e dice di quanto si supera e quanto regge il SAL. Una penale che il SAL non regge la dividi secondo gli atti, che decidono il direttore dei lavori e il contratto, non lo script: la parte detratta in questo SAL, il resto nel SAL in cui si detrae (una seconda somma con la stessa fonte), oppure fuori dalla contabilità se il committente escute la garanzia. Lo script non calcola residui.
- Ogni somma porta `nel_corrispettivo`, true o false, che scrivi leggendo l'atto che la stabilisce: false per una somma che non paga la prestazione, come una penale per ritardo (art. 15 DPR 633/72, in norme.md), true per una che la paga, come la revisione dei prezzi. Lo script non lo deduce dal segno né dalla descrizione; se manca, o non è true né false, rifiuta il JSON ed elenca le somme. Nella fattura conta solo la parte del periodo di una somma false (quelle dei SAL precedenti sono già negli acconti): l'imponibile è al lordo della somma, IVA e ritenuta d'acconto si calcolano su quell'imponibile, e la somma si toglie da quanto si versa all'impresa (il netto a pagare, con la ritenuta d'acconto). Il foglio Fattura lo mostra con una riga per somma, con la sua descrizione: prima dell'imponibile «Più «penale…», detratta nel certificato e fuori dal corrispettivo (art. 15 DPR 633/72)», dopo il totale «Meno «penale…»», che entra in quanto si versa; per una somma a favore dell'impresa (interessi, restituzione di una penale) i versi sono opposti. La norma di dettaglio di ogni somma sta nell'atto e in norme.md. Il certificato ha una riga per ogni altra somma, con la descrizione e la fonte. Una somma true resta dentro l'imponibile.
- Il Certificato e la Fattura hanno un segno per riga, come li scrive il direttore dei lavori: ogni importo è positivo e l'etichetta dice l'operazione («Più», «Meno», «Meno la ritenuta d'acconto»), scelta dallo script dal segno dell'atto. Il riepilogo di `scrivi` e `opzioni` scrivono la stessa etichetta e lo stesso valore della riga dopo il totale: riportali all'utente così, senza rimettere il segno.
- Se l'imponibile del periodo è negativo (per esempio una revisione dei prezzi in diminuzione), il documento è una nota di credito, una variazione in diminuzione (art. 26 DPR 633/72, in norme.md): il foglio Fattura si intitola «Bozza di nota di credito», il totale è quello della nota di credito, e il riepilogo e `opzioni` la nominano. Come nel TD04 della fattura elettronica (guida AdE, in norme.md), imponibile, IVA, totale e ritenuta d'acconto della nota sono positivi nel foglio, nel riepilogo, in `opzioni` e nel JSON: la diminuzione la dice il tipo di documento. Quanto si versa all'impresa ha «Meno il totale della nota di credito» e, con la ritenuta d'acconto, «Più la ritenuta d'acconto della nota di credito»; gli importi del conto non cambiano. La nota porta gli estremi della fattura che rettifica (campo 2.1.6) in `fattura_rettificata` {numero, data, fonte} della fattura: se mancano, lo script rifiuta il JSON e tu chiedi all'utente numero e data della fattura da rettificare.
- Dal SAL n. 2 servono le misure dei SAL precedenti, ciascuna col suo numero, e i certificati già emessi, presi dalle carte.
- Ribasso, importi non soggetti a ribasso, ritenuta, anticipazione e recupero vengono dal contratto fra le carte, con la pagina (nel pubblico la ritenuta è quella della legge, sotto). Se il contratto non li dice, è una domanda che blocca: ne dipende ogni importo.
- I dati dell'impresa danno l'intestazione, non i termini di un'opera: l'aliquota che usa di solito nei preventivi e le sue abitudini non sono fonti della base, dell'aliquota o della ritenuta di un contratto.

## Le scelte della fattura

Base (netto o lordo della ritenuta), aliquota, inversione contabile e scissione dei pagamenti: se le carte le dicono le applichi con la carta e la pagina, senza domanda. Le norme da cui dipendono sono in norme.md, accanto a questo file, con la data della lettura.
- Lordo o netto è un accordo fra impresa e committente (AdE, interpello 52/2025): se le carte non lo dicono, nella domanda nessuna opzione sulla base è raccomandata.
- L'aliquota dipende dall'intervento e dalla destinazione dell'opera (Tabella A, parte III, n. 127-quaterdecies): la scrivi col numero della tabella e la frase della carta che dice l'intervento. Se le carte non bastano, o per la manutenzione su abitazioni (fonte non letta qui), va nella domanda.
- Ritenuta d'acconto: un condominio committente, al pagamento, trattiene il 4 per cento (DPR 600/73, art. 25-ter c. 1). Nel JSON la scrivi in `ritenuta_acconto` della fattura e di ogni opzione, con la carta da cui risulta il condominio; la fattura porta la riga della ritenuta e il netto a pagare. Non la scrivi solo se fra le carte c'è la dichiarazione dell'impresa all'amministratore che la esonera (circolare 7/E del 2007, par. 4). Dal 2027 la regola passa al D.Lgs. 33/2025, non letto qui: verifichi lì il riferimento.
- Inversione contabile per il subappaltatore edile (art. 17 c. 6 lett. a); scissione dei pagamenti per i committenti dell'art. 17-ter; il subappaltatore di un'opera pubblica applica la sola inversione. Se le carte non bastano a dirlo, va nella domanda.
- Dal 1/1/2027 la Tabella A e l'art. 17 passano nel Testo unico IVA (D.Lgs. 10/2026), non letto qui: per un'operazione dal 2027 verifichi lì il riferimento prima di scriverlo. Nel documento citi la norma senza la data della lettura, che serve a te e a chi controlla: scritta accanto all'aliquota, l'impresa la legge come una scadenza dell'aliquota.

Quando qualcosa resta da scegliere, consegni prima la versione 1 senza fattura, che non dipende dalla scelta, poi fai una sola domanda all'utente: le combinazioni, al più 4, ognuna con gli importi che stampa `opzioni`; oltre 4, due domande insieme (Base e IVA) con gli importi incrociati. Consegni due volte perché la parte consegnata è finita e non dipende dalla scelta. Nessun documento porta una scelta che l'utente non ha fatto. Con la risposta riscrivi i file, versione 2 con lo stesso nome e accanto la bozza di fattura; senza risposta, o con una risposta sola, il file resta alla versione 1 e la scelta che manca la richiedi.

## L'appalto pubblico

- Pubblico o privato lo dicono le carte (contratto, bando, committente); se non bastano, è la prima domanda.
- Il SAL lo adotta il direttore dei lavori, con le tre cifre dell'Allegato II.14, art. 12 (corrispettivo maturato, acconti già corrisposti, acconto da corrispondere); il certificato lo emette il RUP (art. 125 c. 5). L'anticipazione non è un acconto già corrisposto: rientra col recupero.
- La ritenuta è lo 0,50 per cento della legge (art. 11 c. 6); una ritenuta in più prevista dal contratto la applichi con la pagina.
- Nei lavori a corpo le percentuali eseguite per categoria le dà il direttore dei lavori, come le misure.
- Sotto i 40.000 € la contabilità può essere semplificata (Allegato II.14, art. 12 c. 11-bis): lo dici all'utente e, se le carte non lo dicono, glielo chiedi.
- All'ultimo SAL la congruità della manodopera (DM 143/2021, art. 4 c. 2) la tratta la lista di chiusura del cantiere.

## Firme e consegna

- Firme vuote, nessuna dichiarazione al posto di chi firma: lo script mette le firme in fondo come in ogni documento (una nella metà destra, due nelle due metà, tre nei terzi: il ruolo, sotto lo spazio con la riga della firma); sopra, a sinistra, il luogo e la data solo se le carte o l'utente li dicono (`luogo_e_data` {testo, fonte}), altrimenti lo spazio resta bianco: non li chiedi. La bozza di fattura non è una fattura elettronica: l'impresa la emette dal suo gestionale.
- Prima di consegnare, ogni versione:
  1. ricalcoli le formule del file (per esempio aprendolo e salvandolo con LibreOffice) e lanci `controlla`, che deve uscire senza segnalazioni. `controlla` ricontrolla i conti del file contro il JSON: non è la verifica;
  2. lo verifichi, rileggendolo come chi lo controlla e non come chi l'ha scritto: le quantità del libretto contro le misure dell'utente, non contro il disegno; i prezzi e i codici contro l'elenco prezzi del contratto; ogni dato contro la sua fonte; ogni norma citata contro le sue parole in norme.md (una norma che non è lì non è verificabile, e non la citi come letta). Per la versione 2 con la fattura, o dopo una correzione, rileggi le righe cambiate e quelle che ne dipendono;
  3. consegni.
- I file si leggono a stampa come il computo (skill «computo», `consegna.md`, «La stampa»): lo script imposta la stampa, tu converti in PDF e guardi le pagine. Consegni tutti e due i file.
