# Le norme del SAL, come sono state lette

Ogni passo sta qui con la fonte e la data della lettura. Una norma che non è qui non è letta: non la citi come letta.

## IVA della fattura (le letture valgono fino al 31/12/2026)

Dal 1/1/2027 la Tabella A e l'art. 17 del DPR 633/72 sono sostituiti dal Testo unico IVA (D.Lgs. 19/01/2026 n. 10), non ancora letto qui: per un'operazione dal 2027 il riferimento si verifica sul Testo unico prima di scriverlo.

### Lordo o netto: Agenzia delle Entrate, risposta a interpello n. 52/2025

Letta il 10/11/2026. Il caso riguarda la scissione dei pagamenti. La risposta ammette la fattura sul controvalore complessivo, con l'IVA esigibile al pagamento.

### Aliquota: DPR 633/72, Tabella A, parte III, n. 127-quaterdecies

Il testo è quello delle risposte dell'Agenzia delle Entrate n. 4/2018 e n. 150/2026, lette il 10/11/2026. Il 10% vale per:
- le «prestazioni di servizi dipendenti da contratti di appalto relativi alla costruzione di case di abitazione di cui al n. 127-undecies)»;
- gli appalti relativi «alla realizzazione degli interventi di recupero di cui all'articolo 31 della legge 5 agosto 1978, n. 457, esclusi quelli di cui alle lettere a) e b)».

Oggi questi interventi sono quelli dell'art. 3 c. 1 lett. c), d) e f) del DPR 380/2001: restauro e risanamento conservativo, ristrutturazione edilizia, ristrutturazione urbanistica.

Il n. 127-quaterdecies non copre la manutenzione ordinaria e straordinaria, né la nuova costruzione che non è di case di abitazione. La manutenzione su abitazioni ha un'altra fonte, non letta qui.

### Inversione contabile: DPR 633/72, art. 17 c. 6 lett. a

Testo vigente dal 02/08/2025 al 31/12/2026, letto il 10/11/2026. L'inversione contabile vale per le prestazioni di servizi «rese nel settore edile da soggetti subappaltatori» verso:
- le imprese di costruzione o ristrutturazione;
- l'appaltatore principale;
- un altro subappaltatore.

Non vale per quelle rese a un contraente generale.

### Scissione dei pagamenti: DPR 633/72, art. 17-ter

Normattiva, testo vigente, letto il 10/11/2026. Il c. 1 riguarda le amministrazioni pubbliche e vale per i committenti che «non sono debitori d'imposta». Il c. 1-bis aggiunge:
- 0a) «enti pubblici economici nazionali, regionali e locali, comprese le aziende speciali e le aziende pubbliche di servizi alla persona»;
- 0b) «fondazioni partecipate da amministrazioni pubbliche di cui al comma 1 per una percentuale complessiva del fondo di dotazione non inferiore al 70 per cento»;
- a) «società controllate, ai sensi dell'articolo 2359, primo comma, n. 2), del codice civile, direttamente dalla Presidenza del Consiglio dei ministri e dai Ministeri»;
- b) «società controllate direttamente o indirettamente, ai sensi dell'articolo 2359, primo comma, n. 1), del codice civile, da amministrazioni pubbliche di cui al comma 1 o da enti e società di cui alle lettere 0a), 0b), a) e c)»;
- c) «società partecipate, per una percentuale complessiva del capitale non inferiore al 70 per cento, da amministrazioni pubbliche di cui al comma 1 o da enti e società di cui alle lettere 0a), 0b), a) e b)».

La lett. d del c. 1-bis è soppressa dal 1/7/2025.

### Penali e altre somme fuori dal corrispettivo: DPR 633/72, art. 15 c. 2, Agenzia delle Entrate, risposta n. 436/2019

Risposta n. 436 del 2019 della Divisione Contribuenti, su agenziaentrate.gov.it (https://www.agenziaentrate.gov.it/portale/documents/20143/2059938/Risposta+n.+436+del+2019.pdf/270bdd4d-7a03-4c80-be0e-cff8f3571fbd), letta il 15/11/2026. Il quesito II chiede se le somme trattenute al prestatore per penalità incidono sull'imponibile esposto in fattura. La risposta, a pagina 5 e 6:

> Con riferimento al punto II, in generale, l'articolo 15 del decreto IVA elenca una serie di somme o importi che, pur essendo addebitati alla controparte, non hanno natura di controprestazione per la cessione del bene o per la prestazione del servizio cui si riferiscono e, pertanto, vengono considerati esclusi dalla base imponibile. Ad esempio, non concorrono a formare la base imponibile le somme addebitate ai clienti a titolo di interessi moratori, penalità, ritardi o altre irregolarità commesse dagli stessi nell'adempimento degli obblighi contrattuali.
> Ai sensi del comma 2, del citato articolo 15, le somme addebitate al cedente/prestatore da parte dell'acquirente o committente a causa di ritardi o di penalità nell'esecuzione del contratto (ad esempio penalità per ritardata esecuzione di un'opera) non riducono il corrispettivo della cessione o della prestazione che resta inalterato.
> Pertanto, nel caso di decurtazione del pagamento per l'applicazione di penalità a carico del fornitore, l'IVA va calcolata sulla base imponibile al lordo della penalità.

Quali somme degli atti siano fuori dal corrispettivo lo dice l'atto che le stabilisce: nel JSON è il campo `nel_corrispettivo` di ogni somma. Nel foglio Fattura la riga di ogni somma cita la norma generale, l'art. 15 DPR 633/72: la norma di dettaglio è quella dell'atto. La risposta n. 436 vale per le penali (art. 15 c. 2, il passo sopra); per gli interessi moratori la risposta cita l'art. 15 in generale, e il comma che li riguarda (c. 1 n. 1) non è letto qui. Che anche la ritenuta d'acconto si calcoli sull'imponibile al lordo della penale non lo scrivono la risposta né l'art. 25-ter letti qui: lo script lo applica come scelta della skill, non della norma, come la base della ritenuta sotto.

### Nota di credito: DPR 633/72, art. 26 c. 2

Normattiva, testo vigente dal 31/03/2023 al 31/12/2026, letto il 15/11/2026. Comma 2:

> Se un'operazione per la quale sia stata emessa fattura, successivamente alla registrazione di cui agli articoli 23 e 24, viene meno in tutto o in parte, o se ne riduce l'ammontare imponibile, in conseguenza di dichiarazione di nullità, annullamento, revoca, risoluzione, rescissione e simili o in conseguenza dell'applicazione di abbuoni o sconti previsti contrattualmente, il cedente del bene o prestatore del servizio ha diritto di portare in detrazione ai sensi dell'articolo 19 l'imposta corrispondente alla variazione, registrandola a norma dell'articolo 25.

Con l'imponibile del periodo negativo il documento è una nota di credito, una variazione in diminuzione: lo script lo applica come scelta della skill, non della norma. Dal 1/1/2027 l'articolo è abrogato dal Testo unico IVA (D.Lgs. 10/2026), non letto qui.

### Nota di credito in positivo e fattura rettificata: Agenzia delle Entrate, guida alla compilazione delle fatture elettroniche, v1.7

Versione 1.7 del 15/07/2022, paragrafo «TD04 nota di credito, TD08 nota di credito semplificata», letta il 15/11/2026. La nota di credito si emette «indicando l'imponibile e la relativa imposta o la natura nei casi non si applichi l'imposta», con l'«indicazione degli estremi della fattura precedentemente emessa ed inviata da rettificare nel campo 2.1.6 nel caso di TD04». Il segno lo mette il registro: il prestatore «annota la nota di credito nel registro delle fatture emesse (segno negativo)». Nell'esempio della guida la nota di credito del fornitore è «dell'importo di 20 euro», mentre il documento integrativo TD18 del committente riporta «un imponibile di - 20 euro».

Per questo lo script scrive la nota di credito con imponibile, IVA, totale e ritenuta d'acconto positivi e chiede gli estremi della fattura rettificata, come nello standard della guida. La guida non dice alla lettera che gli importi del TD04 sono positivi: lo si deduce dall'esempio e dal segno negativo che chiede solo nel registro e nei documenti integrativi.

### Ritenuta d'acconto del condominio: DPR 600/73, art. 25-ter

Normattiva, testo vigente dal 13/01/2024 al 31/12/2026, letto il 10/11/2026. Comma 1:

> Il condominio quale sostituto di imposta opera all'atto del pagamento una ritenuta del 4 per cento a titolo di acconto dell'imposta sul reddito dovuta dal percipiente, con obbligo di rivalsa, sui corrispettivi dovuti per prestazioni relative a contratti di appalto di opere o servizi, anche se rese a terzi o nell'interesse di terzi, effettuate nell'esercizio di impresa.

La circolare dell'Agenzia delle Entrate n. 7/E del 7/2/2007 è stata letta il 10/11/2026 su agenziaentrate.gov.it. Il par. 4 dice che la ritenuta «non deve essere applicata sui corrispettivi delle prestazioni rese dalle persone fisiche che si avvalgono del regime fiscale agevolato per le nuove iniziative imprenditoriali, o del regime fiscale agevolato delle attività marginali» (L. 388/2000, art. 13 e 14), e che l'esonero «è comunque subordinato, da parte dell'amministratore di condominio, all'acquisizione della prescritta dichiarazione». Il par. 5 dice che la ritenuta si opera «a prescindere dalla indicazione in fattura della ritenuta medesima».

Base della ritenuta: l'imponibile della fattura, senza IVA. È l'uso delle guide alla fatturazione ai condomini (partitaiva.it, informazionefiscale.it, lette il 10/11/2026) e segue dal testo letto, perché la ritenuta è un acconto dell'imposta sul reddito e l'IVA non è reddito. Né la norma né la circolare lette lo scrivono: non è una norma letta. Lo script lo applica come scelta della skill, non della norma.

Dal 1/1/2027 la regola passa al D.Lgs. 33/2025, art. 40 (fonte secondaria, non letto).

## Contratti pubblici: D.Lgs. 36/2023

Normattiva, testo vigente, letto il 10/11/2026.

- **Allegato II.14, art. 12 c. 1 lett. d.** Il SAL, adottato dal direttore dei lavori, riassume tutte le lavorazioni dal principio dell'appalto e precisa «il corrispettivo maturato», «gli acconti già corrisposti» e «l'ammontare dell'acconto da corrispondere».
- **Allegato II.14, art. 12 c. 1 lett. b e c. 2.** Nei lavori a corpo, a ogni SAL il libretto registra per ogni categoria la quota percentuale eseguita dell'aliquota del contratto. Il sommario specifica ogni categoria con la sua aliquota di incidenza.
- **Allegato II.14, art. 12 c. 11-bis.** Per i lavori sotto i 40.000 € è consentita una contabilità semplificata.
- **Art. 125 c. 5.** Il certificato di pagamento lo emette il RUP entro sette giorni, previa verifica della regolarità contributiva.
- **Art. 125 c. 1.** L'anticipazione è «pari al 20 per cento» del valore del contratto, con un incremento possibile «fino al 30 per cento» nei documenti di gara. Le regole del recupero non sono lette qui.
- **Art. 11 c. 6.** Si legge: «sull'importo netto progressivo delle prestazioni è operata una ritenuta dello 0,50 per cento». Le ritenute si svincolano «soltanto in sede di liquidazione finale, dopo l'approvazione [...] del certificato di collaudo o di verifica di conformità, previo rilascio del documento unico di regolarità contributiva».
- La norma che dice quali importi non sono soggetti a ribasso non è letta qui.

## Congruità della manodopera: DM 143/2021, art. 4 c. 2

Letto il 10/11/2026. Nei lavori pubblici la congruità si chiede all'ultimo SAL.
