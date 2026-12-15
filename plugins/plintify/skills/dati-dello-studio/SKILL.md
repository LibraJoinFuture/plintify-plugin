---
name: dati-dello-studio
description: "Come leggere i dati dello studio quando Plintify è collegato a Claude (ci sono strumenti come elenca_documenti, cerca_nei_documenti, leggi_documento, elenca_fonti_di_prezzo, cerca_voci_di_prezzo, leggi_voci_di_prezzo): i documenti dei progetti nella Biblioteca come carte, i prezzari regionali e il listino dello studio come base dei prezzi, con la loro fonte. Da leggere per intero prima di usare quegli strumenti in un computo, un SAL, un'analisi di nuovi prezzi o un altro documento di mestiere."
---

# I dati dello studio in Plintify

Quando Plintify è collegato a Claude, gli strumenti di Plintify leggono i dati dello studio di chi ha dato l'accesso: i progetti, i documenti caricati nella Biblioteca, i prezzari ufficiali regionali e il listino dello studio. Gli strumenti leggono e basta: in Plintify non scrivi niente, e il documento che prepari lo consegni nella conversazione come sempre. Senza gli strumenti di Plintify questa skill non serve: lavori sui file che l'utente ti dà.

Gli strumenti possono comparire con un prefisso davanti al nome (per esempio quello del connettore). Qui li chiamo col loro nome.

## Le carte

I documenti di un progetto nella Biblioteca sono carte come i file caricati nella conversazione, e valgono le stesse regole della skill che stai seguendo, come per i file caricati (nel computo, per esempio, la mappa delle carte, la prova di ogni fatto e la lettura per intero).

- **Il progetto.** Se l'utente non l'ha detto, `elenca_progetti` e una domanda con i progetti che ci sono. Se il lavoro non è di nessun progetto in Plintify, lavori sui file della conversazione.
- **L'inventario.** `elenca_documenti` con il progetto: nome, classificazione, tipo, pagine, cartella. Se la risposta dice che ce ne sono altri, chiedi le risposte successive con «da» finché l'elenco è finito. Le carte di un progetto sono anche i documenti generali dello studio che lo riguardano (un capitolato tipo, un listino in PDF): li cerchi senza il filtro del progetto.
- **Cercare.** `cerca_nei_documenti` cerca le parole in tutti i documenti del progetto e in quelli generali dello studio, come grep su più file; `cerca_nel_documento` cerca alla lettera dentro un documento e dà la riga intera con la sua posizione. Le ricerche sono per parole, non per significato: cerchi con tutti i nomi che la stessa cosa può avere.
- **Leggere.** `leggi_documento` legge il testo a pezzi, dal carattere «da»: prosegui dal punto che la risposta indica. La parte da cui prendi un dato (l'articolo, il paragrafo, la tabella con le sue note) la leggi intera, e una carta che la skill che segui chiede di leggere intera la leggi fino alla fine. Non ti fermi al primo pezzo quando il resto può decidere.
- **La prova.** Di un fatto letto in Plintify la prova è il nome del documento, il punto (la pagina se il testo la dice, altrimenti la posizione) e le parole copiate come sono scritte.
- **Ciò che da qui non si vede.** Gli strumenti danno il testo dei documenti, non le pagine come immagine, e le tavole DWG non sono ancora leggibili da qui. Una tavola, una pagina scansionata o un disegno che ti serve guardare li chiedi all'utente come file nella conversazione, dicendo quale e perché. Un dato che stava lì e non hai potuto guardare non lo dai per assente: lo scrivi come non letto, con la carta.

## I prezzi

- **Le basi.** `elenca_fonti_di_prezzo` dice quali basi lo studio può usare: i prezzari regionali (territorio, edizione, ente, licenza, attribuzione richiesta, quale ha scelto lo studio) e il listino dello studio, se c'è e se il piano lo comprende. Le strade della domanda sulla base dei prezzi sono il listino dello studio, il prezzario che lo studio ha scelto in Plintify e i listini e i prezzari che l'utente ti dà come file. Un altro prezzario regionale entra solo se l'utente lo nomina, anche a parole («il prezzario della Toscana»), o se le carte della commessa lo indicano. Il prezzario scelto dallo studio è una delle strade, non la base già decisa: senza la risposta dell'utente o una carta che lo dice, non prezzi con quello.
- **Cercare le voci.** `cerca_voci_di_prezzo` cerca per parole in una base e dà codice, descrizione intera, unità, prezzo, edizione e fonte, 20 voci per pagina: se la risposta dice che ce ne sono altre, chiedi la pagina dopo prima di concludere che una voce non c'è. Cerchi con le parole che userebbe un prezzario, più idee insieme.
- **Leggere le voci.** `leggi_voci_di_prezzo` legge per codice esatto tutte le edizioni di una voce, con la descrizione intera, e dice i codici che la base non ha. La usi per le voci dell'elenco del progetto e per confrontare le edizioni.
- **L'edizione.** Se le carte della commessa dicono l'edizione del prezzario, usi quella; altrimenti la più recente, e lo scrivi.
- **L'indice e le premesse.** Da qui non si sfoglia l'indice del prezzario e le premesse dell'ente non arrivano con le voci. Quando la ricerca dà solo voci vicine, cerchi ancora con altre parole e leggi per codice le voci dello stesso articolo; se una premessa può decidere la scelta, la chiedi all'utente (il volume o la pagina) o lo scrivi fra i dubbi.
- **Il prezzo e la fonte.** Il prezzo della riga è quello della voce com'è scritto nella risposta, con il codice, l'edizione e la fonte. L'attribuzione che la licenza del prezzario richiede la riporti nel documento, dove dici la base dei prezzi.

## Quando uno strumento risponde con un errore

Riferisci all'utente che cosa ha detto Plintify, con le sue parole: per esempio che il piano non comprende il listino, o che l'accesso è scaduto e va ricollegato. Non inventi i dati che mancano: prosegui con i file della conversazione, se ci sono, e lo dici.
