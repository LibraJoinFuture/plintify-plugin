# Plintify per Claude

Il plugin di [Plintify](https://plintify.com) per Claude: skill che insegnano a Claude il mestiere della documentazione edile
italiana (computo metrico, capitolato, POS, SAL, nuovi prezzi, cronoprogramma, chiusura del cantiere, computi PriMus in XPWE).

Il plugin e le sue skill sono descritti in [plugins/plintify/README.md](plugins/plintify/README.md).

## Installazione

- **Claude Code:** `/plugin install plintify --marketplace LibraJoinFuture/plintify-plugin`
- **claude.ai:** Personalizza → Plugin → Aggiungi → Carica plugin, con lo zip della cartella `plugins/plintify`.

Le skill usano l'esecuzione del codice di Claude, che va attivata nelle impostazioni. Il plugin porta anche il connettore di
Plintify: con un account Plintify, Claude legge i progetti, i documenti, i prezzari e il listino del tuo studio, dopo il tuo consenso.
