# Passi 4 e 5: la ripresa dell'incerto e la consegna

## Passo 4: la ripresa dell'incerto

Quando hai scritto tutti i capitoli, prima delle domande all'utente riprendi tu ogni punto incerto, sulle misure e sui prezzi, e tutto ciò che manca al documento completo:
- ciò che il tipo di documento richiede e non c'è, anche per la norma che lo regola o che cita;
- ogni riga senza quantità o senza prezzo, qualunque nome abbia il suo stato («da rilevare», «da definire», «non nel prezzario», «non prevista»): una riga vuota con un altro nome resta una riga vuota;
- le voci dell'elenco del progetto senza riga, le esclusioni, le singole quote senza fonte;
- le scelte di voce discutibili: una voce che comprende di più o di meno della lavorazione, un prezzo fuori scala per l'opera;
- i dubbi che hai scritto nei file di lavoro, con le loro prove.

Confronti il computo con l'elenco delle voci del progetto e con le tavole: ogni voce dell'elenco ha la sua riga, ogni lavorazione disegnata ha la sua voce. Ogni dato che manca in una carta («su questo foglio non ci sono le altezze») lo cerchi nelle altre, per dato e con tutti i nomi che una carta può dargli. Ogni rimando scritto in una carta («vedi relazione», «come da capitolato art. X») lo risolvi prima di chiudere la riga che riguarda; se non lo risolvi, è un dubbio. Dove trovi la misura o la voce correggi la riga, con la sua fonte.

Solo ciò che resta davvero senza fonte va all'utente, come domanda: se ha altro materiale o informazioni, se vuole dare lui i prezzi o le quantità, se vuole un'ipotesi o una stima dichiarata. Fa eccezione ciò che serve a eseguire un pacchetto che le carte descrivono: segue la regola dell'ipotesi del mestiere (`quantita.md`).

## Passo 5: l'Excel

Il computo si consegna come file Excel. Se c'è la skill `stile`, lo scrivi coi suoi pezzi (capitolo, riga, misura, totale, stato della riga) e la segui per intero; altrimenti scrivi le stesse colonne e le stesse righe a mano, con le stesse regole di stampa.

**Il foglio «Computo».** Le colonne: N., Codice, Descrizione, UM, Q.tà, Prezzo, Importo, poi Provenienza, Conto, Stato della riga. Coi pezzi di `stile`, i SOMMANO dei capitoli, il totale e il riquadro vanno sotto la colonna Importo: `capitolo`, `totale` e `riquadro` con `colonna=7`.
- Per ogni capitolo, nell'ordine: una riga di titolo, una riga per voce, la riga «SOMMANO» con la somma delle righe del capitolo. In fondo il totale, somma dei SOMMANO.
- La Descrizione è la lavorazione e, dopo, ciò che hai scritto sulla voce: che cosa copre, in che cosa è diversa dalla carta. Le righe con «Nome: » delle ipotesi e dei quesiti stanno nella descrizione o nella nota della riga.
- La quantità e il prezzo sono numeri. Se non ci sono, la cella resta vuota, mai un testo, e il perché sta nello Stato della riga. Una quantità da compilare dall'utente è segnata come da compilare.
- L'importo è una formula sulla riga (quantità per prezzo, arrotondata a due decimali) anche quando la quantità è vuota, così la quantità che l'utente scrive fa subito l'importo e il SOMMANO. Una riga senza prezzo, o con l'unità della quantità diversa da quella della voce, non ha formula: unità diverse non si moltiplicano.
- Il Conto dice come si arriva alla quantità, addendo per addendo, con i numeri e la loro fonte.
- Lo Stato della riga dice ciò che manca: senza voce (col motivo), parte senza voce, senza prezzo, senza quantità, da compilare, unità diverse; vuoto se la riga è completa. Ogni riga senza importo ha uno stato.
- Prima di salvare rifai col codice i conti che le formule faranno (ogni importo, ogni SOMMANO, il totale).
- Il file che consegni porta accanto a ogni formula il suo risultato: senza, nelle anteprime e in molti visualizzatori le celle degli importi sono vuote. I pezzi di `stile` lo ricalcolano quando salvano; ogni salvataggio che fai tu con openpyxl lo toglie di nuovo, e allora dopo l'ultima scrittura col codice ricalcoli il file come dice la skill `stile`. Poi apri proprio il file che consegni, non una sua copia, leggendo i valori (openpyxl con `data_only=True`): nessuna formula senza valore o in errore, e ogni importo, ogni SOMMANO e il totale uguali ai tuoi conti. Il PDF non lo prova, perché LibreOffice ricalcola da sé mentre lo fa.

**Il foglio «Ipotesi».** Un elenco, una riga per ipotesi, con il nome (quello della riga «Nome: »), il valore, la base, le righe del computo che la usano e l'importo che muovono: una formula che somma le celle dell'importo di quelle righe nel foglio del computo (per esempio `='Computo'!G15+'Computo'!G22`), così segue ogni cambio di quantità e prezzi. La formula va dal foglio «Ipotesi» al computo, mai al contrario: le righe del computo portano il numero, non una formula che rimanda al foglio «Ipotesi», così toglierlo non rompe il computo. Il marcatore «IPOTESI, valore plausibile» sta solo sulle celle del computo. Una risposta che cambia un'ipotesi la riscrivi in tutte le righe che la usano e nel foglio «Ipotesi».

**Il foglio «Quesiti al progettista»**, accanto al foglio «Ipotesi»: le scelte fra carte discordi e i dati che mancano, una riga per quesito, con il tipo (scelta fra carte discordi, o dato che manca), il dato, la carta scelta con il punto, l'altra carta con il punto o dove hai cercato (per un dato che sta solo su una carta superata, quella carta e quella che la supera), il perché (la prevalenza con la carta e la pagina, oppure il giudizio), quanto sposta il totale la carta non scelta, calcolato col codice (dove non si può calcolare, la riga lo dice), e le righe del computo che lo usano. Numeri e non formule, e nessun marcatore delle ipotesi.

**La stampa.** Il computo si legge anche a stampa, come lo presenta un computista: le celle di ogni riga sono allineate in alto, così una riga si legge su una sola altezza e nessuna descrizione finisce accanto ai numeri di un'altra; ogni cella va a capo e nessun testo è tagliato. In stampa restano le colonne che servono a chi legge, comprese le misure e lo stato della riga; ciò che serve solo a te per lavorare (nomi dei file, layer, rimandi interni) resta fuori dall'area di stampa. Ogni foglio sta in una pagina di larghezza, in orizzontale quando le colonne non stanno in verticale. Prima di dare il file per finito lo converti in PDF e guardi le pagine: per prima cosa il testo tagliato dal bordo della cella, che correggi con l'a capo o con una colonna più larga; se il carattere non si legge, togli dall'area di stampa ciò che al lettore non serve.

## Prima di consegnare: il controllo delle regole

Prima di dire che il computo è finito rileggi le regole di questa skill (quelle che valgono sempre, in `SKILL.md`, e quelle dei file dei passi) e scrivi in un file di lavoro (per esempio `lavoro/controllo.md`) una riga per regola: rispettata, oppure dove e come non lo è, con le righe del computo che tocca. Controlli sui file di lavoro e sul computo, non sul ricordo della conversazione.

Ciò che non hai rispettato lo fai adesso, e correggi il computo. Ciò che non puoi fare (una carta che non hai, un punto che aspetta la risposta dell'utente) lo scrivi nel messaggio di consegna, con il perché e con quanto può spostare il totale: l'utente non deve chiedertelo.

## Che cosa dici all'utente

Con il file: il totale e quante righe sono complete; il riepilogo delle ipotesi (che cosa hai assunto e quanto muove); i quesiti al progettista; ciò che del metodo non hai potuto rispettare, dal controllo delle regole; le domande che restano, tutte insieme, ognuna con le risposte possibili. Che cosa hai misurato e come, in parole e numeri e con le carte usate, lo dici, perché serve a chi usa il documento.

## Dopo la consegna

- **Una correzione dell'utente su come va presa una misura** (un locale da togliere, un criterio diverso, un confine che lui conosce) vale come una carta. Non rifai il capitolo: correggi sul punto solo le quantità che la correzione tocca, con le sue parole come fonte, e le altre lavorazioni, voci e quantità restano come sono. In coda ai dubbi del capitolo scrivi «Correzione del committente: » e le sue parole alla lettera.
- **Una quantità o un file ricaricato dall'utente**: vale la regola delle quantità del committente (`quantita.md`).
- **Una richiesta nuova sullo stesso progetto** (per esempio i battiscopa dopo i pavimenti): il computo è lo stesso documento e cresce. Aggiungi i capitoli che mancano (passo 2), lavori solo i capitoli che la richiesta tocca, e ricomponi l'Excel intero.
