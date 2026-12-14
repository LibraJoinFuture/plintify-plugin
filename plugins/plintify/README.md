# Plintify per Claude

Il mestiere della documentazione edile italiana, scritto come skill che Claude usa da solo quando il lavoro lo chiede. Le skill dicono come ragiona chi fa quel documento di mestiere: quali carte leggere e in che ordine, quale carta prevale, che cosa chiedere all'utente e quando, come dichiarare ciò che è ipotesi. Il giudizio resta di Claude, e ogni dato che scrive porta la sua fonte.

## Le skill

| Skill | Che cosa fa |
|---|---|
| `computo` | Computo metrico dalle carte del progetto: mappa delle carte, capitoli, lavorazioni con le voci del prezzario, quantità con la loro provenienza, ipotesi e quesiti al progettista, consegna in Excel. |
| `capitolato` | Capitolato speciale d'appalto dalle carte del progetto e dalle norme lette. |
| `pos` | Piano operativo di sicurezza dell'impresa esecutrice, dal PSC e dai dati dell'impresa. |
| `sal` | Stato di avanzamento dei lavori, libretto delle misure e registro di contabilità. |
| `nuovi-prezzi` | Verbale di concordamento dei nuovi prezzi, con le analisi. |
| `cronoprogramma` | Cronoprogramma dei lavori. |
| `chiusura-cantiere` | Lista dei documenti e degli adempimenti per chiudere il cantiere. |
| `xpwe` | Lettura e scrittura dei computi di PriMus in formato XPWE. |
| `stile` | La veste dei documenti Word ed Excel e chi li emette. |

## Installazione

In Claude Code: `/plugin install plintify --marketplace LibraJoinFuture/plintify-plugin`. In claude.ai: Personalizza → Plugin → Aggiungi → Carica plugin, con lo zip della cartella del plugin.

## Che cosa serve

Le skill usano l'esecuzione del codice di Claude: va attivata nelle impostazioni. Gli script sono in Python.

## Dati

Gli script girano nell'ambiente di esecuzione del codice di Claude, sui file della tua conversazione: scrivono Word, Excel e PDF con le librerie Python e con LibreOffice, se c'è. Non si collegano a internet, non scaricano niente e non mandano dati a Plintify né ad altri. Quando una skill chiede di cercare una norma sul web, la ricerca la fa Claude con i suoi strumenti, come in ogni altra conversazione.

## Avvertenza

I documenti che Claude scrive con queste skill sono bozze di lavoro: li controlla e li firma un tecnico abilitato, che ne risponde.

Le skill dicono a Claude come lavora il professionista; letture, misure e scelte le fa Claude nella tua conversazione e le dichiara una
per una, con la loro fonte. Claude può sbagliare: controlla ogni dato prima di firmare.
