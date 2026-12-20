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
| `dati-dello-studio` | Con Plintify collegato a Claude: i documenti dei progetti e i prezzari e il listino dello studio, letti da Plintify con la loro fonte. |

## Installazione

In Claude Code: `/plugin install plintify --marketplace LibraJoinFuture/plintify-plugin`. In claude.ai: Personalizza → Plugin → Aggiungi → Carica plugin, con lo zip della cartella del plugin.

Il plugin porta anche il connettore di Plintify (`https://app.plintify.com/api/mcp`): se hai un account Plintify, lo colleghi con il tuo accesso e un consenso, e Claude legge i progetti, i documenti della Biblioteca, i prezzari e il listino del tuo studio. Le skill funzionano anche senza collegarlo, con i file che carichi nella conversazione.

## Che cosa serve

Le skill usano l'esecuzione del codice di Claude: va attivata nelle impostazioni. Gli script sono in Python. Il connettore chiede un account Plintify.

## Il nome di Plintify nei documenti

I Word e gli Excel che Claude crea con queste skill portano la riga «Generato con Plintify» nel piè di pagina, a destra, accanto al numero di pagina. Non c'è altrove: né nel testo né nelle celle dei fogli. Per toglierla basta chiederlo a Claude.

Il logo in testa ai documenti è quello del tuo studio, se lo dai a Claude; altrimenti i documenti escono senza logo. Il logo di Plintify non c'è.

## Dati

Gli script girano nell'ambiente di esecuzione del codice di Claude, sui file della tua conversazione: scrivono Word, Excel e PDF con le librerie Python e con LibreOffice, se c'è. Non si collegano a internet, non scaricano niente e non mandano dati a Plintify né ad altri. Quando una skill chiede di cercare una norma sul web, la ricerca la fa Claude con i suoi strumenti, come in ogni altra conversazione. Se colleghi Plintify a Claude, Claude legge i dati del tuo studio con gli strumenti di Plintify, dopo il tuo consenso; gli script restano come sopra.

Che cosa eseguono, per intero: gli script Python in `skills/*/scripts/` (sorgente leggibile, nessun pacchetto da installare); da `stile.py`, LibreOffice senza interfaccia (`soffice --headless`), con un profilo temporaneo nella cartella di lavoro (`-env:UserInstallation`, un'opzione di LibreOffice, non una variabile d'ambiente), per ricalcolare le formule e fare il PDF, e `pdftotext` per rileggere il PDF prodotto; per misurare i testi, `stile.py` legge i file dei caratteri dalle cartelle dei font del sistema; per il logo del tuo studio e la riga del piè, se ci sono, legge `marchio/stile.json` nella cartella di lavoro, che scrive Claude quando glielo chiedi. Non leggono variabili d'ambiente, chiavi o credenziali. Gli indirizzi come `http://schemas.openxmlformats.org/...` nel codice sono i nomi degli schemi XML di Word ed Excel, scritti dentro i file: nessuno script li contatta.

## Avvertenza

I documenti che Claude scrive con queste skill sono bozze di lavoro: li controlla e li firma un tecnico abilitato, che ne risponde.

Le skill dicono a Claude come lavora il professionista; letture, misure e scelte le fa Claude nella tua conversazione e le dichiara una
per una, con la loro fonte. Claude può sbagliare: controlla ogni dato prima di firmare.
