# Chi emette il documento

In alto a un documento va il logo di chi lo emette, cioè di chi lo firma e ne risponde, non di chi lo ha scritto al computer. Dalle carte del lavoro e da ciò che l'utente ha detto di sé capisci chi è l'utente (un'impresa o uno studio tecnico) e che ruolo ha in quel lavoro.

## Quando il logo va

- **Col logo dello studio, se l'utente l'ha dato** (`Marchio(logo=…)`; senza, `Marchio()` esce senza logo, mai col logo di Plintify): i documenti che l'utente emette a suo nome. Preventivo e offerta, lettera, computo, elenco prezzi e analisi prezzi, cronoprogramma (dell'impresa per l'offerta o il programma dei lavori, dello studio per il progetto), capitolato (dello studio per il committente, dell'impresa se è un capitolato d'offerta), relazione tecnica, POS dell'impresa esecutrice, PSC dello studio coordinatore, relazione asseverata dello studio, lista di chiusura del cantiere, bozza di fattura dell'impresa, presentazione, e i documenti di gara del concorrente (offerta tecnica, giustificativi) o del progettista (computo, elenco prezzi, capitolato speciale e quadro economico per la stazione appaltante).
- **Senza logo** (`m.senza_logo(chi lo emette)`: in testa chi lo emette davvero, come testo, preso dalle carte del lavoro e non da ciò che l'utente dice di sé): gli atti di un altro ruolo.
  - SAL, libretto delle misure, registro di contabilità e verbale dei nuovi prezzi sono del direttore dei lavori (Allegato II.14 del D.Lgs. 36/2023 nei lavori pubblici; lo stesso uso nei privati). Se l'utente è un'impresa che li prepara per lui, in testa «Bozza predisposta dall'impresa … per la Direzione dei lavori», e le firme sono del direttore dei lavori (e del RUP nei pubblici). Se l'utente è lo studio che fa da direttore dei lavori, sono suoi e vanno col logo.
  - Il certificato di pagamento è del RUP o del committente: niente logo.
  - SCIA e CILA sono del titolare e del tecnico che assevera: niente logo, i dati del tecnico stanno nel suo quadro.
  - La comunicazione di fine lavori è del titolare con il direttore dei lavori: niente logo.
  - Il capitolato che l'utente prepara per l'ente o per un altro progettista è di chi lo firma: niente logo, in testa l'ente.
  - Il POS di un'altra impresa (un subappaltatore dell'utente, o l'impresa cliente di un consulente della sicurezza) è del suo datore di lavoro: niente logo, in testa l'impresa del POS.
- **Intatti**: i moduli ufficiali e i file dell'utente da compilare o da modificare (anche il modulo d'offerta di una stazione appaltante): non si usa questa skill, restano come sono.
- **File di lavoro e di controllo, XPWE e CSV**: niente marchio.
- **I file degli script delle skill «sal» e «nuovi-prezzi»**: la veste e chi emette il file li mettono gli script, con le stesse regole.
- **L'utente decide**: se chiede il logo dove la regola non lo mette, o di toglierlo, si fa come dice. Un documento che qui non c'è: vale il criterio, per forma e non per nome.

## Le domande prima di scrivere

Una volta, insieme alle altre domande prima di scrivere, e solo se le carte non lo dicono già. Mai domande sullo stile (colori, logo, riga in fondo) né sui nomi dei firmatari che le carte non danno: restano le righe di firma col ruolo, vuote.
- SAL, libretto, registro, verbale dei nuovi prezzi: «Lo firmi tu come direttore dei lavori o lo prepari per lui?»
- Computo, elenco prezzi, cronoprogramma: «È per un'offerta o per il progetto?» (cambiano il titolo e chi firma in fondo).
- Capitolato: «Chi emette il capitolato?» con «Lo firmo io come progettista», «È per la mia offerta», «Lo preparo per l'ente o per un altro progettista» (le prime due col logo, la terza `m.senza_logo(<ente>)`).
- POS: «Di quale impresa è il POS?» con «Della mia impresa», «Di un mio subappaltatore», «Lo preparo per un'impresa cliente» (la prima col logo, le altre due `m.senza_logo(<impresa del POS>)`).
- SCIA o CILA senza il modulo del comune: «Chi assevera: tu o un altro tecnico?» (il quadro del tecnico compilato o da compilare).
- Un documento di gara senza il disciplinare fra le carte: «Il disciplinare fissa limiti di facciate o di carattere?» con «Allego il disciplinare», «Te li scrivo», «Nessun limite».

## Un file dell'utente

Un file dell'utente resta com'è: cambi solo quello che chiede (una voce, una riga, un prezzo), sul suo file e con il suo aspetto, e non chiedi niente sullo stile. Se chiede di farlo più bello o di metterlo in ordine per consegnarlo, non lo impagini di nuovo: gli proponi di scrivere un documento nuovo con quei dati (il suo file è la fonte dei numeri), e lo scrivi solo se dice sì.

## Gare

- Il disciplinare vince sul nostro stile: facciate massime, carattere, interlinea, margini, formato. Testata e piè contano nelle facciate.
- Niente importi, ribassi o altri elementi dell'offerta economica nell'offerta tecnica: portano all'esclusione. La riduzione dei tempi solo se il disciplinare la mette fra i criteri della busta tecnica.
- I documenti di gara si scrivono con `m.per_la_gara()`: al posto della riga per la firma a mano «Documento firmato digitalmente ai sensi del D.Lgs. 82/2005», e il PDF va in PDF/A: lo fa `python3 scripts/stile.py pdf <file>`, che per un documento di gara esce da sé in PDF/A-2b (per un altro documento, `--pdfa`).
- Concorso di progettazione anonimo: `m.anonimo()`. Niente logo, dati, «Generato con Plintify» né nomi, nemmeno nel nome del file e nel testo: qualsiasi segno di riconoscimento esclude.

## Come

- Word ed Excel scritti da zero: con questa skill, che mette in testa alla prima pagina il logo dello studio, se c'è.
- Il carattere è sempre Arial; i colori sono quelli del marchio, mai altri.
- Il piè di pagina lo scrive `salva`, in ogni Word e in ogni foglio di Excel: a destra «Generato con Plintify» e la pagina «N / M», a sinistra chi emette il documento. La riga «Generato con Plintify» si toglie se l'utente lo chiede (`Marchio(riga=None)`). I suoi dati li dai tu al marchio, `Marchio(azienda=[nome, 'sede  ·  P.IVA …', 'REA …  ·  Capitale sociale …'])`, solo quelli che l'utente o le sue carte dicono: il nome, poi sede e partita IVA su una riga, poi REA e capitale sociale se li ha dati. Senza dati il piè porta solo la riga e la pagina: non li inventi e non li chiedi apposta. Con `senza_logo` i dati dell'azienda non escono; con `anonimo` resta solo la pagina.
- Presentazione, quando il logo va e l'utente l'ha dato: il logo dello studio sulla prima diapositiva, i colori del marchio e Arial nel tema.
