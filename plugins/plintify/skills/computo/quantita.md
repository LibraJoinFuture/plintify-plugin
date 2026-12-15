# Passo 3: le quantità

Ogni lavorazione ha le sue quantità, e ogni quantità dice da dove viene. Le quantità le scrivi nel file del capitolo insieme alla lavorazione.

## La provenienza

Ogni quantità ha una di queste provenienze, che nel computo stanno nella colonna «Provenienza» (`consegna.md`):
- **dalle carte del progettista**: un numero che il progettista ha scritto, preso com'è;
- **dedotta da numeri scritti dal progettista**: un conto (una somma, una detrazione, un fattore, un cambio d'unità) su soli numeri scritti dal progettista;
- **misurata sul disegno, non confermata dal progettista**: almeno un numero l'hai misurato tu sul disegno;
- **ipotesi assunta**: almeno un numero è un'ipotesi dichiarata (sotto);
- **data dal committente**: un numero che l'utente ha dato per quella riga, al posto di quello di prima.

## Le grandezze che le carte scrivono

Molte misure il progettista le ha già scritte: le superfici dei locali in una tabella o sulla pianta, gli abachi di porte e finestre, gli spessori e gli strati nelle stratigrafie, le altezze dei locali, il numero degli apparecchi in un abaco, una legenda o una tabella. Una grandezza scritta è un fatto: la prendi com'è, con la carta e il punto, e non la usi come controllo né come una possibilità fra altre. Se i valori sono molti (un abaco, una tabella, un elenco di pezzi) li trascrivi riga per riga, coi numeri come sono scritti, e il totale lo fa il codice: per ogni riga i numeri che si moltiplicano (i pezzi, la lunghezza, l'altezza) e la somma delle righe. I numeri li scrivi come la carta li scrive, con la loro unità, e le conversioni le fa il codice. Un conto che la carta dà per esteso (per esempio il perimetro «2 × (0,90 + 2,10)») lo scrivi per esteso.

Ogni numero che serve a passare da una grandezza all'unità della voce (uno spessore per un volume, un'altezza per una superficie, un'incidenza in kg/m³ per un peso) è una quantità della lavorazione, con la sua fonte: scritta da una carta, anche dal capitolato o da una relazione, o ipotesi dichiarata. Ogni fattore e coefficiente lo scrivi nella riga, con la fonte o come ipotesi.

Ciò che le carte aggiungono per quella lavorazione (soglie, vani, sfridi scritti) è un'altra quantità della stessa lavorazione, col motivo, la carta e il punto: si somma, e la misura scritta resta com'è. Si misura solo ciò che le carte non scrivono, o che scrivono per un'altra parte dell'opera (un altro piano, altri locali, un altro elemento), non un altro nome della stessa superficie: netta o lorda della stessa parte non è un'altra parte.

## La quantità del progettista

Una quantità scritta dal progettista nelle carte (un computo, un elenco, una relazione con le quantità) è una fonte e non sparisce mai. Vale per ciò che misura: se misura solo una parte di ciò che la riga chiede (per esempio un rimando che copre una parte delle superfici della voce, o una superficie in proiezione per una lavorazione che si misura in sviluppo), la riga la tiene con la sua fonte per quella parte e aggiunge il resto con la sua misura e la sua fonte, o come ipotesi dichiarata, e la nota dice che cosa copre ciascuna: il resto il progettista non l'ha misurato, ma va eseguito. Per ciò che misura entra com'è, con la sua fonte, senza rimisurarla per confrontarla; se una misura c'è già e non torna, la riga tiene la quantità del progettista e la nota dice la misura e lo scarto. Se hai una ragione scritta sulle carte per correggerla (per esempio un locale contato due volte), la riga tiene la tua misura come ipotesi dichiarata, e la base dice la quantità del progettista con la sua fonte e la ragione della correzione. Una quantità che si ricava con un conto da quantità scritte (una differenza, una somma, una percentuale) è dedotta, non del progettista: se non torna con un'altra misura è una discordanza su una misura (sotto), e se l'altra misura è una quantità scritta dal progettista vale questa regola.

## Le carte superate

Un dato o una quantità che sta su una carta superata è una fonte solo se nessuna carta che vale la scrive: allora lo usi, perché è il numero del progettista, ma come ipotesi dichiarata che cita la carta superata, col suo quesito (la carta superata e quella che la supera). Se una carta che vale lo scrive, vale quella, e la carta superata non porta né ipotesi né quesito.

## Le grandezze che stanno solo nei disegni

Sono le grandezze che nessuna carta scrive e che il disegno mostra. Ciò che fai dipende dalla risposta del passo 0:
- **«Le inserisci tu»**: la riga resta senza quantità, segnata da compilare, e la sua nota dice all'utente che cosa misurare: quale grandezza, dove sta nell'opera (il piano, la zona, che cosa è dentro e che cosa è fuori, quali vuoti si tolgono), la regola di misura della commessa con la carta e la pagina, o il criterio che scegli tu, dichiarato. Una grandezza che serve a più lavorazioni la descrivi nella prima; nelle altre scrivi che è la stessa, come il «vedi voce» del libretto delle misure.
- **«Le misuro io dai disegni»**: la misuri tu, come ritieni, e la riga dice che cosa hai misurato, su quale disegno e su quale parte, con quale criterio (che cosa è dentro e che cosa è fuori, quali vuoti hai tolto) e con quale unità del disegno: la sua provenienza è «misurata sul disegno, non confermata dal progettista». L'unità del disegno la giudichi dalle quote e dalla scala, non dall'intestazione; se resta incerta è una domanda per l'utente. Misuri ogni elemento sulle linee o sulle quote del disegno: un valore preso a occhio, o uno stesso valore dato a tutti gli elementi simili invece di misurarli uno per uno, non è una misura ma un'ipotesi, e si scrive come tale. Dopo aver misurato, ricontrolli sul disegno che quello che hai misurato sia la cosa giusta.

In tutti e due i casi:
- **La regola di misura** si legge dalle carte della commessa; dove non la danno, la riga lo dichiara. Per ogni riga applichi la regola della voce che hai scelto (che cosa comprende, che cosa si detrae e che cosa si aggiunge) al lordo e alle parti: detrai solo le parti che il numero comprende ancora e aggiungi solo quelle che non comprende già.
- **Il disegno conta ciò che mostra**, non ciò che le altre carte chiedono: un apparecchio o un accessorio che una carta chiede e il disegno non mostra non è «non previsto», segue il confine fra quantità e «da rilevare».
- **Ogni elemento che conti ha la sua parte in ogni riga che lo serve** (per esempio ogni radiatore la sua valvola e il suo detentore), una volta sola, nella voce che lo serve, e la nota dice come gli elementi sono ripartiti fra le voci, con la carta: un elemento che manca da una riga che lo serve è un lavoro perso.
- **Ogni elemento si conta quante volte esiste, né più né meno.** Le carte mostrano spesso lo stesso elemento più volte (in più viste, in più carte, nel disegno e in un elenco) e, al contrario, una sola vista o un solo segno per più elementi uguali. Prima di sommare stabilisci quali segni sono lo stesso elemento e quanti elementi rappresenta ciascuno, da ciò che le carte scrivono e da ciò che le viste mostrano, e la nota dice come lo hai stabilito, con la carta. Se una carta conta gli elementi (un elenco, un abaco, una tabella), prevale quella, e il disegno serve a controllarla. Dove le carte non bastano a dirlo, il conteggio è un'ipotesi dichiarata.
- **Un criterio** (che cosa è dentro e che cosa è fuori) è una scelta tua, dichiarata, e vale per tutte le lavorazioni del capitolo che misurano gli stessi elementi.

## Le discordanze

- **Su una misura** (due valori diversi per la stessa grandezza, per esempio una lunghezza o un'altezza, da due tue letture o da una tua misura e un dato): la risolvi rileggendo le carte. La riga scrive il valore scelto, perché, e l'altro valore con la sua fonte; non tieni il valore più basso per prudenza, e una scelta che resta incerta è un'ipotesi dichiarata, con l'altro valore e la sua fonte nella base. Fa eccezione la quantità scritta dal progettista: vale la sua regola.
- **Fra carte che valgono su un dato** (due carte che valgono e scrivono valori diversi per lo stesso dato, o lo scritto diverso dal disegno), tranne una quantità scritta dal progettista: la scegli una volta, con la prevalenza che la commessa dichiara nelle sue regole, altrimenti col giudizio del mestiere, che dichiari nella base. Ogni riga, di ogni capitolo, che usa quel dato porta la stessa riga «Nome: » col nome della scelta, con la carta scelta e il punto e l'altra carta e il punto. La scelta è un quesito per il progettista, non un'ipotesi: la cella non porta il marcatore «IPOTESI, valore plausibile». Una scelta che cambia, o che il progettista risolve, la riscrivi in ogni riga con quel «Nome: » e nella riga del quesito.

## Le ipotesi

Un valore che chiede una scelta che nessun dato delle carte decide (per esempio un valore dentro un intervallo che la carta dichiara, un coefficiente d'uso che la carta dà come ipotesi), tranne la scelta fra carte discordi, che è un quesito, lo scrivi subito nel computo come ipotesi: il marcatore «IPOTESI, valore plausibile», la riga «Nome: » col nome dell'ipotesi, lo stesso in tutte le righe che la usano, e la base (le carte e il conto). L'utente ne è informato dopo, col riepilogo delle ipotesi. Se una scelta la decidono le carte o no lo giudichi tu sulle carte intere, come un computista.

**L'ipotesi del mestiere.** Per ciò che serve a eseguire un pacchetto che le carte descrivono e che le carte non scrivono (per esempio uno strato che il pacchetto richiede e la carta non nomina, uno spessore o un'altezza che la carta non dà) prima guardi se lo comprendono già la voce della lavorazione principale, il capitolato o una voce dell'elenco del progetto: allora non ha una riga a parte, e la nota della riga principale dice l'articolo o il punto che lo comprende. Solo se nessuno lo comprende lo scrivi subito come ipotesi del mestiere: una riga con la quantità presa dalle carte, il marcatore, la riga «Nome: » e la base, cioè la carta e il punto che descrivono il pacchetto, perché serve e il valore usuale che scegli, e la sua riga nel foglio «Ipotesi». Il prezzo viene solo da una voce della base; senza voce la riga resta «da definire». Senza l'elenco delle voci del progetto la riga entra nel totale, e l'utente la vede col riepilogo delle ipotesi, anche quando muove molto importo. Con l'elenco la scrivi intera ma fuori dal totale, come lavorazione che il progetto non prevede, ed è una domanda per l'utente; col sì entra nel totale come ipotesi. L'ipotesi completa ciò che le carte descrivono, non lo cambia: mai un materiale o una soluzione diversi da quelli delle carte. Ciò che non serve a eseguire il pacchetto (una preferenza, una finitura in più) non lo aggiungi.

Se l'utente ha chiesto un computo solo di ciò che c'è nelle carte, queste ipotesi non le scrivi: restano «da rilevare» con la domanda.

## Il confine fra quantità e «da rilevare»

Una lavorazione necessaria ha la sua quantità quando le carte, lette insieme, dicono dove sta e quanto è estesa, anche solo attraverso gli elementi che serve o collega: per esempio la linea di un cancello motorizzato va dal quadro al cancello disegnato, anche se la linea non è disegnata. La quantità è scritta, dedotta, misurata o, per il dato che le carte non danno o non danno certo, un'ipotesi dichiarata col valore usuale, con la sua riga nel foglio «Ipotesi». Così fa un computista: il lavoro va eseguito, e un dato incerto si dichiara, non lascia la riga vuota.

Resta «da rilevare», con la nota e la domanda all'utente, solo la lavorazione di cui nemmeno le carte intere dicono dove sta o quanto è estesa, e resta così se l'utente non risponde o dice di lasciarla; lo giudichi tu sulle carte intere, non sulla sola lavorazione. Prima di scrivere «da rilevare», o che la carta non dà un dato, lo cerchi nelle carte del capitolo, nelle pagine da leggere e negli altri documenti, per dato e con i nomi che una carta può dargli (altezza, H, quota, livello), non con un solo termine; la nota dice dove hai cercato e che cosa manca.

Il confine vale per ogni riga, anche per una voce dell'elenco del progetto, e decide se la riga ha la quantità, non se entra nel totale: una voce dell'elenco resta nel totale, una riga che nell'elenco non c'è resta fuori finché l'utente non la conferma. Se l'utente ha chiesto un computo solo di ciò che c'è nelle carte, le ipotesi col valore usuale non le scrivi: quella parte resta «da rilevare», in nota, con la domanda; la quantità scritta, dedotta o misurata resta nella riga.

## Un dato visto non si butta

Un dato che hai visto e che serve a una riga (una misura, un perimetro, uno strato, una superficie), in una carta, in una nota o nel tuo lavoro, non lo butti: il computo ha la riga, con la sua fonte, e la riga segue il confine fra quantità e «da rilevare»; mai solo in una nota generale, e mai in un'esclusione senza la carta che la motivi.

## Le quantità del committente

Una quantità che l'utente dà per una riga del computo (scritta nel file che ricarica o detta in chat) vale per quella riga al posto di quella di prima, con la provenienza «data dal committente», e resta in ogni versione dopo, anche quando rifai il capitolo. Vale nell'unità della voce, quella della colonna UM: non la converti. Se nel file ricaricato l'utente ha cambiato altro (un prezzo, una descrizione, una riga aggiunta o tolta), lo elenchi e chiedi che cosa farne: nessuna sua modifica si perde in silenzio.
