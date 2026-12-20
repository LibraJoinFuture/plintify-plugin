#!/usr/bin/env python3
"""La contabilità dei lavori di un appalto, privato o pubblico: dal JSON della contabilità scrive la catena
libretto delle misure → registro di contabilità → SAL → certificato di pagamento → bozza di fattura, con le formule, in due file:
gli atti del direttore dei lavori (<uscita>.xlsx) e, se la fattura è decisa, la bozza di fattura dell'impresa accanto
(<uscita>-bozza-di-fattura.xlsx), che riporta come numeri le cifre del certificato e del SAL da cui parte. La grafica è quella
dei documenti di Plintify (stampa_sal.py, coi colori, il logo e la riga del piano dello skill «stile»); chi emette ogni file sta
nelle sue proprietà (PlintifyEmittente), e lo decide `prepara`.

    python3 sal.py scrivi <contabilita.json> <uscita.xlsx> [--fattura <file.xlsx>] [--json]
    python3 sal.py opzioni <contabilita.json> [--json]
    python3 sal.py controlla <contabilita.json> <file.xlsx> [--fattura <file.xlsx>] [--json]

`scrivi` controlla l'ingresso (con un errore non scrive niente, elenca tutti gli errori ed esce con 1), scrive il file, lo rilegge,
ne valuta le formule e le confronta col conto fatto direttamente dal JSON, poi stampa il riepilogo (con --json lo stesso riepilogo
in JSON, importi come stringhe a due decimali). Se le formule e il conto non coincidono è un errore dello script: esce con 2.
`opzioni` dà, per ogni elemento di opzioni_fattura, il documento (fattura, o nota di credito con l'imponibile negativo), imponibile,
IVA, totale e importo da versare all'impresa (con la ritenuta d'acconto anche la ritenuta e il netto a pagare), e prima una riga
per ogni somma del periodo fuori dal corrispettivo, con la sua descrizione, come la riga dopo il totale del foglio Fattura.
`controlla` rilegge un file (anche dopo il ricalcolo di un foglio di calcolo) e segnala i numeri scritti dove serve una formula, le
formule che non si valutano o che puntano a celle vuote, i valori diversi dal conto e i valori in cache diversi dalla formula.

Il JSON (numeri come stringhe; percentuali in punti percentuali: "11.75" vuol dire 11,75%) ha solo queste chiavi, a ogni livello:
una chiave in più è un errore d'ingresso che dice il punto, la chiave e le chiavi ammesse.
  appalto "privato"|"pubblico"; sal (il numero del SAL); intestazione [[etichetta, valore], ...] (in testa a ogni foglio: la prima
  coppia è l'opera, il titolo; le altre vanno nella riga dei dati);
  prepara {chi "impresa"|"direttore_dei_lavori", fonte} (facoltativo, di norma l'impresa: chi prepara gli atti; l'impresa li prepara
  per il direttore dei lavori senza il suo logo e con la nota della bozza, lo studio del direttore dei lavori col suo logo);
  luogo_e_data {testo, fonte} (facoltativo: il luogo e la data della firma, come «Forlì, 30 novembre 2026», solo se le carte o
  l'utente li dicono; in fondo a sinistra, accanto alle firme; assente: lo spazio resta bianco);
  voci [{codice, descrizione, um, prezzo, percentuale, soggetta_a_ribasso (default true), fonte}] (percentuale obbligatorio, true
  o false: true per una voce a percentuale, come l'opzione della voce in PriMus; non si deduce dall'unità di misura);
  corpo [{codice, descrizione, importo, soggetta_a_ribasso, fonte}] (categorie a corpo, facoltativo);
  misure [{codice, sal, descrizione, parti_uguali, lunghezza, larghezza, hpeso, fonte}] (parti_uguali anche un'espressione con
  cifre, punto, + - * / e parentesi; i fattori assenti non entrano nel prodotto);
  percentuali_corpo [{codice, sal, percentuale, fonte}] (la quota della categoria eseguita nel periodo di quel SAL; una quota
  negativa è una rettifica in diminuzione, come la misura a dedurre; la somma delle quote di una categoria a tutto il SAL e a
  tutto il SAL precedente sta fra 0 e 100);
  ribasso {percentuale, fonte}|null (0 <= percentuale < 100); ritenuta {percentuale, fonte} (0 <= percentuale <= 100);
  anticipazione {importo, recupero_percentuale, fonte}|null (importo >= 0, 0 <= recupero_percentuale <= 100);
  certificati_precedenti [{numero, importo, fonte}] (i numeri 1 ... sal-1, dalle carte; importo >= 0);
  fattura null|{base "netto"|"lordo", aliquota|null, inversione, scissione, norma, ritenuta_acconto, fattura_rettificata}
  (0 <= aliquota <= 100);
  fattura_rettificata, nella sola fattura: {numero, data, fonte}|null o assente (gli estremi della fattura che la nota di credito
  rettifica, campo 2.1.6, dalle carte o dall'utente; obbligatoria quando il documento è una nota di credito);
  opzioni_fattura [{etichetta, base, aliquota, inversione, scissione, ritenuta_acconto}];
  ritenuta_acconto, nella fattura e in ogni opzione: {percentuale, norma}|null o assente (la ritenuta d'acconto che il committente
  trattiene al pagamento, con la norma e la fonte; null o assente: nessuna ritenuta; 0 < percentuale <= 100);
  altre_somme [{sal, descrizione, importo, nel_corrispettivo, fonte}] (facoltativo: le altre somme stabilite negli atti, come una
  penale o la revisione dei prezzi, con sal il SAL in cui la somma si contabilizza in detrazione (o in aggiunta), con la
  descrizione e la fonte delle carte; l'importo degli atti col segno, negativo una detrazione e positivo un'aggiunta, diverso da 0:
  lo script lo riporta, non lo ricalcola;
  nel_corrispettivo obbligatorio, true o false, letto nell'atto: false per una somma che non è corrispettivo della prestazione,
  come una penale (art. 15 DPR 633/72), true per una che lo è, come la revisione dei prezzi; non si deduce dal segno né dalla
  descrizione).

I conti, uguali nelle formule e nel conto diretto, con Decimal e arrotondamento al centesimo per eccesso da 5:
  quantità di una riga = ROUND(prodotto dei fattori; 2), arrotondata al centesimo, come PriMus; quantità a tutto il SAL n = somma
  delle righe arrotondate con sal <= n;
  importo = ROUND(quantità × prezzo; 2); voce a percentuale: ROUND(quantità × prezzo / 100; 2); a corpo: ROUND(importo × somma
  delle percentuali / 100; 2);
  ribasso = ROUND(soggetti × ribasso / 100; 2); importo netto dei lavori = soggetti − ribasso + non soggetti;
  ritenuta = ROUND(netto × ritenuta / 100; 2); recupero = MIN(ROUND(netto × recupero / 100; 2); anticipazione);
  corrispettivo maturato = netto − ritenuta − recupero; acconti già corrisposti = somma dei certificati precedenti;
  altre somme = somma delle altre somme con sal <= n, dopo il corrispettivo maturato (non toccano ribasso, ritenuta e recupero);
  certificato = corrispettivo maturato + altre somme − acconti (netto, oltre IVA);
  somme del periodo fuori dal corrispettivo = le altre somme con nel_corrispettivo false e sal = n, una per una (quelle dei SAL
  precedenti sono già negli acconti);
  fattura: imponibile = certificato (netto) o certificato + ritenuta del periodo (lordo), − ogni somma del periodo fuori dal
  corrispettivo (una penale non riduce l'imponibile: art. 15 DPR 633/72); IVA = ROUND(imponibile × aliquota / 100; 2), 0 con
  l'inversione contabile; totale = imponibile + IVA; da versare all'impresa = totale, o l'imponibile con la scissione dei
  pagamenti o l'inversione, + ogni somma del periodo fuori dal corrispettivo, col segno dell'atto; con ritenuta_acconto: ritenuta
  d'acconto = ROUND(imponibile × percentuale / 100; 2), sull'imponibile senza IVA con ogni base, anche con l'inversione o la
  scissione; netto a pagare = totale (o l'imponibile con la scissione o l'inversione) + ogni somma del periodo fuori dal
  corrispettivo − ritenuta d'acconto, ed è l'importo da versare all'impresa. Con l'imponibile negativo il documento è una nota di
  credito (art. 26 DPR 633/72), col titolo e il totale della nota di credito: imponibile, IVA, totale e ritenuta d'acconto sono
  positivi, come nel TD04 (guida AdE alla fattura elettronica, v1.7), e quanto si versa è − il totale (o l'imponibile) della
  nota + ogni somma del periodo fuori dal corrispettivo + la ritenuta d'acconto della nota, gli stessi importi del conto.
Nel Certificato e nella Fattura ogni riga ha l'importo positivo e l'operazione nell'etichetta («Più», «Meno»), scelta dal segno
dell'atto; il riepilogo e `opzioni` scrivono la stessa etichetta e lo stesso valore.
Il certificato è l'acconto da corrispondere (Allegato II.14, art. 12 c. 1 lett. d) e non è mai negativo, come quanto si versa
all'impresa (da versare o netto a pagare) nella fattura e in ogni opzione: un valore negativo è un errore d'ingresso che dice di
quanto si supera e quanto regge il SAL (il certificato, il corrispettivo maturato del periodo, le altre somme del periodo), con
uscita 1 in scrivi (nessun file scritto), opzioni e controlla. Una penale che il SAL non regge la divide l'agente secondo gli
atti, decisi dal direttore dei lavori e dal contratto e non dallo script: la parte detratta in questo SAL, il resto nel SAL in cui
si detrae (due somme con la stessa fonte), oppure fuori dalla contabilità se il committente escute la garanzia. Lo script non
calcola residui.
Le formule del file usano solo numeri, riferimenti di cella (anche fra fogli), intervalli dentro SUM, + − × ÷, parentesi, ROUND,
SUM e MIN. Libreria standard, Decimal e openpyxl.
"""
import argparse
import ast
import json
import os
import re
import sys
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation

import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter, range_boundaries

# La veste dei file viene dallo skill «stile» (colori, logo e riga del piano dell'azienda), che sta accanto a questo skill.
QUI = os.path.dirname(os.path.abspath(__file__))
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.normpath(os.path.join(QUI, '..', '..', 'stile', 'scripts')))
import stile  # noqa: E402
import stampa_sal  # noqa: E402

CENTESIMO = Decimal('0.01')
FATTORI = ('parti_uguali', 'lunghezza', 'larghezza', 'hpeso')
# Le chiavi di ogni oggetto del JSON: il contratto della docstring (le colonne di PriMus), non una tassonomia del mestiere. Ogni
# altra chiave è un errore d'ingresso, come additionalProperties: false in JSON Schema: ignorata cambierebbe gli importi in silenzio.
CHIAVI = {
    'primo livello': ('appalto', 'sal', 'intestazione', 'voci', 'corpo', 'misure', 'percentuali_corpo', 'ribasso', 'ritenuta',
                      'anticipazione', 'certificati_precedenti', 'fattura', 'opzioni_fattura', 'altre_somme', 'prepara',
                      'luogo_e_data'),
    'prepara': ('chi', 'fonte'),
    'luogo_e_data': ('testo', 'fonte'),
    'voci': ('codice', 'descrizione', 'um', 'prezzo', 'percentuale', 'soggetta_a_ribasso', 'fonte'),
    'corpo': ('codice', 'descrizione', 'importo', 'soggetta_a_ribasso', 'fonte'),
    'misure': ('codice', 'sal', 'descrizione') + FATTORI + ('fonte',),
    'percentuali_corpo': ('codice', 'sal', 'percentuale', 'fonte'),
    'ribasso': ('percentuale', 'fonte'),
    'ritenuta': ('percentuale', 'fonte'),
    'anticipazione': ('importo', 'recupero_percentuale', 'fonte'),
    'certificati_precedenti': ('numero', 'importo', 'fonte'),
    'fattura': ('base', 'aliquota', 'inversione', 'scissione', 'norma', 'ritenuta_acconto', 'fattura_rettificata'),
    'opzioni_fattura': ('etichetta', 'base', 'aliquota', 'inversione', 'scissione', 'ritenuta_acconto'),
    'ritenuta_acconto': ('percentuale', 'norma'),
    'fattura_rettificata': ('numero', 'data', 'fonte'),
    'altre_somme': ('sal', 'descrizione', 'importo', 'nel_corrispettivo', 'fonte'),
}
CHI_PREPARA = ('impresa', 'direttore_dei_lavori')
BOZZA_DELL_IMPRESA = "Bozza predisposta dall'impresa per la Direzione dei lavori"
BOZZA_PER_L_IMPRESA = "Bozza per l'impresa, che la emette dal suo gestionale"
FUNZIONI = ('ROUND', 'SUM', 'MIN')
NUMERO = re.compile(r'^[+-]?(\d+(\.\d*)?|\.\d+)$')
ESPRESSIONE = re.compile(r'^[0-9.+\-*/()]+$')
FORMATO_IMPORTO = '#,##0.00'
FORMATO_QUANTITA = '#,##0.00####'
FORMATO_PERCENTO = '0.00##" %"'
ALTO = Alignment(vertical='top')
ALTO_A_CAPO = Alignment(vertical='top', wrap_text=True)


class ErroreIngresso(Exception):
    pass


class ErroreFormula(Exception):
    """Una formula che il valutatore non sa valutare: la cella e il perché."""

    def __init__(self, foglio, cella, testo):
        super().__init__('%s!%s: %s' % (foglio, cella, testo))
        self.foglio, self.cella, self.testo = foglio, cella, testo


class _Problema(Exception):
    """Un problema della formula che si sta valutando: diventa un ErroreFormula col nome della sua cella."""


def r2(x):
    return x.quantize(CENTESIMO, rounding=ROUND_HALF_UP)


def euro(d):
    """Un importo come lo legge l'utente: 52.328,00."""
    q = r2(d)
    intero, decimali = format(abs(q), 'f').split('.')
    return '%s%s,%s' % ('-' if q < 0 else '', '{:,}'.format(int(intero)).replace(',', '.'), decimali)


def percento(testo):
    return testo.replace('.', ',') + '%'


def stringa(d):
    return str(r2(d))


# ── L'ingresso ─────────────────────────────────────────────────────────────────────────────────────────────────────────

def _testo(v):
    return '' if v is None else str(v).strip()


def _numero(v):
    """('vuoto', None), ('ok', Decimal) o ('no', testo): un numero JSON vale come il suo testo."""
    if v is None or (isinstance(v, str) and not v.strip()):
        return 'vuoto', None
    if isinstance(v, bool) or not isinstance(v, (str, int, float)):
        return 'no', str(v)
    t = str(v).strip()
    return ('ok', Decimal(t)) if NUMERO.match(t) else ('no', t)


def _intero(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, str) and v.strip().isdigit():
        return int(v.strip())
    return None


OPERAZIONI = {ast.Add: lambda a, b: a + b, ast.Sub: lambda a, b: a - b, ast.Mult: lambda a, b: a * b, ast.Div: lambda a, b: a / b}


def espressione(testo):
    """Il valore delle parti uguali scritte come espressione («2*(50+45)»), con Decimal, come in PriMus e nello skill xpwe: ast,
    senza eval; ogni elemento che non è un numero, + - * /, il segno o una parentesi è un errore (ValueError)."""
    try:
        albero = ast.parse(testo, mode='eval').body
    except SyntaxError:
        raise ValueError

    def valore(n):
        if isinstance(n, ast.Constant) and type(n.value) in (int, float):
            return Decimal(ast.get_source_segment(testo, n))
        if isinstance(n, ast.BinOp) and type(n.op) in OPERAZIONI:
            a, b = valore(n.left), valore(n.right)
            if isinstance(n.op, ast.Div) and b == 0:
                raise ValueError
            return OPERAZIONI[type(n.op)](a, b)
        if isinstance(n, ast.UnaryOp) and isinstance(n.op, (ast.USub, ast.UAdd)):
            return -valore(n.operand) if isinstance(n.op, ast.USub) else valore(n.operand)
        raise ValueError
    return valore(albero)


def _chiavi(oggetto, livello, dove, E):
    """Ogni chiave dell'oggetto che il formato non prevede a quel livello è un errore col punto, la chiave e le chiavi ammesse."""
    ammesse = CHIAVI[livello]
    for chiave in oggetto:
        if chiave not in ammesse:
            E.append('%s: la chiave «%s» non è del formato (chiavi ammesse: %s)' % (dove, chiave, ', '.join(ammesse)))


def _limiti(valore, testo, dove, campo, E, massimo=None, massimo_compreso=True):
    """Un numero fuori dal suo intervallo è un errore che dice il valore e l'intervallo: almeno 0, e se c'è al più (o minore di)
    il massimo."""
    if valore is None:
        return
    if massimo is None:
        if valore < 0:
            E.append('%s, %s: «%s» non è almeno 0' % (dove, campo, testo))
    elif valore < 0 or valore > massimo or (valore == massimo and not massimo_compreso):
        E.append('%s, %s: «%s» non è almeno 0 e %s %s' % (dove, campo, testo, 'al più' if massimo_compreso else 'minore di', massimo))


def _scelta(s, livello, dove, E):
    """Una scelta della fattura (la fattura o un'opzione), controllata."""
    if not isinstance(s, dict):
        E.append('%s: non è un oggetto {base, aliquota, inversione, scissione}' % dove)
        return None
    _chiavi(s, livello, dove, E)
    base = s.get('base')
    if base not in ('netto', 'lordo'):
        E.append('%s, base: «%s» non è «netto» né «lordo»' % (dove, _testo(base)))
    bandiere = {}
    for k in ('inversione', 'scissione'):
        v = s.get(k, False)
        if not isinstance(v, bool):
            E.append('%s, %s: «%s» non è true né false' % (dove, k, _testo(v)))
            v = False
        bandiere[k] = v
    stato, aliquota = _numero(s.get('aliquota'))
    if stato == 'no':
        E.append('%s, aliquota: «%s» non è un numero' % (dove, aliquota))
    elif stato == 'ok':
        _limiti(aliquota, _testo(s.get('aliquota')), dove, 'aliquota', E, 100)
    elif stato == 'vuoto' and not bandiere['inversione']:
        E.append('%s: aliquota null senza inversione contabile' % dove)
    if bandiere['inversione'] and bandiere['scissione']:
        E.append('%s: inversione contabile e scissione dei pagamenti insieme' % dove)
    ritenuta_acconto = None
    ra = s.get('ritenuta_acconto')
    if ra is not None and not isinstance(ra, dict):
        E.append('%s, ritenuta_acconto: «%s» non è un oggetto {percentuale, norma} né null' % (dove, _testo(ra)))
    elif isinstance(ra, dict):
        _chiavi(ra, 'ritenuta_acconto', '%s, ritenuta_acconto' % dove, E)
        stato_ra, percentuale = _numero(ra.get('percentuale'))
        if stato_ra == 'vuoto':
            E.append('%s, ritenuta_acconto: manca la percentuale' % dove)
        elif stato_ra == 'no':
            E.append('%s, ritenuta_acconto, percentuale: «%s» non è un numero' % (dove, percentuale))
        elif not 0 < percentuale <= 100:
            E.append('%s, ritenuta_acconto, percentuale: «%s» non è maggiore di 0 e al più 100' % (dove, _testo(ra.get('percentuale'))))
        if not _testo(ra.get('norma')):
            E.append('%s, ritenuta_acconto: manca la norma' % dove)
        ritenuta_acconto = {'percentuale': percentuale if stato_ra == 'ok' else None, 'testo': _testo(ra.get('percentuale')),
                            'norma': _testo(ra.get('norma'))}
    # Gli estremi della fattura che la nota di credito rettifica (campo 2.1.6 del TD04): un dato delle carte, come i certificati
    # precedenti. Solo nella fattura: in un'opzione la chiave non è del formato.
    fattura_rettificata = None
    fr = s.get('fattura_rettificata') if livello == 'fattura' else None
    if fr is not None and not isinstance(fr, dict):
        E.append('%s, fattura_rettificata: «%s» non è un oggetto {numero, data, fonte} né null' % (dove, _testo(fr)))
    elif isinstance(fr, dict):
        _chiavi(fr, 'fattura_rettificata', '%s, fattura_rettificata' % dove, E)
        for campo, nome in (('numero', 'il numero'), ('data', 'la data')):
            if not _testo(fr.get(campo)):
                E.append('%s, fattura_rettificata: manca %s' % (dove, nome))
        fattura_rettificata = {k: _testo(fr.get(k)) for k in CHIAVI['fattura_rettificata']}
    return {'base': base, 'aliquota': aliquota if stato == 'ok' else None,
            'aliquota_testo': _testo(s.get('aliquota')) if stato == 'ok' else None,
            'inversione': bandiere['inversione'], 'scissione': bandiere['scissione'], 'norma': _testo(s.get('norma')),
            'etichetta': _testo(s.get('etichetta')), 'ritenuta_acconto': ritenuta_acconto, 'fattura_rettificata': fattura_rettificata}


def _percentuale(oggetto, campo, dove, E):
    stato, v = _numero(oggetto.get(campo))
    if stato == 'vuoto':
        E.append('%s: manca %s' % (dove, campo))
    elif stato == 'no':
        E.append('%s, %s: «%s» non è un numero' % (dove, campo, v))
    return v if stato == 'ok' else None, _testo(oggetto.get(campo))


def valida(dati):
    """La contabilità letta e controllata, e la lista di tutti gli errori (vuota se l'ingresso è buono)."""
    if not isinstance(dati, dict):
        return None, ['il JSON non è un oggetto con i campi della contabilità']
    E = []
    _chiavi(dati, 'primo livello', 'primo livello', E)
    C = {'appalto': dati.get('appalto'), 'intestazione': []}
    if C['appalto'] not in ('privato', 'pubblico'):
        E.append('appalto: «%s» non è «privato» né «pubblico»' % _testo(C['appalto']))
    n = _intero(dati.get('sal'))
    if n is None or n < 1:
        E.append('sal: «%s» non è il numero di un SAL (1, 2, ...)' % _testo(dati.get('sal')))
        n = 0
    C['sal'] = n
    for i, r in enumerate(dati.get('intestazione') or [], start=1):
        if isinstance(r, list) and len(r) == 2:
            C['intestazione'].append((_testo(r[0]), _testo(r[1])))
        else:
            E.append('intestazione[%d]: non è una coppia [etichetta, valore]' % i)

    C['voci'], C['corpo'], codici = [], [], {}
    for chiave, campo, manca in (('voci', 'prezzo', 'manca il prezzo'), ('corpo', 'importo', "manca l'importo")):
        for i, v in enumerate(dati.get(chiave) or [], start=1):
            if not isinstance(v, dict):
                E.append('%s[%d]: non è un oggetto' % (chiave, i))
                continue
            codice = _testo(v.get('codice'))
            dove = '%s[%d] (%s)' % (chiave, i, codice)
            _chiavi(v, chiave, dove, E)
            if not codice:
                E.append('%s[%d]: manca il codice' % (chiave, i))
            elif codice in codici:
                E.append('%s: il codice è già in %s' % (dove, codici[codice]))
            codici.setdefault(codice, chiave)
            stato, valore = _numero(v.get(campo))
            if stato == 'vuoto':
                E.append('%s: %s' % (dove, manca))
            elif stato == 'no':
                E.append('%s, %s: «%s» non è un numero' % (dove, campo, valore))
            soggetta = v.get('soggetta_a_ribasso', True)
            if not isinstance(soggetta, bool):
                E.append('%s, soggetta_a_ribasso: «%s» non è true né false' % (dove, _testo(soggetta)))
            # La voce a percentuale è un'opzione della voce, come in PriMus: si dice, non si deduce dall'unità.
            percentuale = v.get('percentuale') if chiave == 'voci' else False
            if percentuale is None:
                E.append('%s: manca percentuale (true o false)' % dove)
            elif not isinstance(percentuale, bool):
                E.append('%s, percentuale: «%s» non è true né false' % (dove, _testo(percentuale)))
            C[chiave].append({'codice': codice, 'descrizione': _testo(v.get('descrizione')), 'fonte': _testo(v.get('fonte')),
                              'um': _testo(v.get('um')) if chiave == 'voci' else 'a corpo', 'prezzo': valore if stato == 'ok' else None,
                              'soggetta': soggetta is not False, 'corpo': chiave == 'corpo', 'percentuale': percentuale is True})
    di_voce = {v['codice'] for v in C['voci']}
    di_corpo = {v['codice'] for v in C['corpo']}

    def sal_della_riga(r, dove):
        s = _intero(r.get('sal'))
        if s is None or s < 1:
            E.append('%s: sal «%s» non è il numero di un SAL' % (dove, _testo(r.get('sal'))))
        elif n and s > n:
            E.append('%s: il SAL n. %d è dopo il SAL corrente (n. %d)' % (dove, s, n))
        return s

    C['misure'] = []
    for i, m in enumerate(dati.get('misure') or [], start=1):
        if not isinstance(m, dict):
            E.append('misure[%d]: non è un oggetto' % i)
            continue
        codice = _testo(m.get('codice'))
        dove = 'misure[%d] (%s)' % (i, codice)
        _chiavi(m, 'misure', dove, E)
        if codice not in di_voce:
            E.append('%s: il codice non è fra le voci' % dove)
        s = sal_della_riga(m, dove)
        fattori = []
        for campo in FATTORI:
            t = _testo(m.get(campo))
            if not t:
                fattori.append(None)
            elif campo == 'parti_uguali' and not NUMERO.match(t):
                sorgente = t.replace(' ', '')
                if not ESPRESSIONE.match(sorgente):
                    E.append('%s, parti_uguali: «%s» ha caratteri fuori da cifre, punto decimale, + - * / e parentesi' % (dove, t))
                    fattori.append(None)
                    continue
                try:
                    fattori.append((sorgente, espressione(sorgente)))
                except (ValueError, InvalidOperation):
                    E.append("%s, parti_uguali: «%s» non è un'espressione con numeri, + - * / e parentesi" % (dove, t))
                    fattori.append(None)
            elif NUMERO.match(t):
                fattori.append((t, Decimal(t)))
            else:
                E.append('%s, %s: «%s» non è un numero' % (dove, campo, t))
                fattori.append(None)
        C['misure'].append({'codice': codice, 'sal': s, 'descrizione': _testo(m.get('descrizione')), 'fattori': fattori,
                            'fonte': _testo(m.get('fonte'))})

    C['percentuali'], quote = [], []
    for i, p in enumerate(dati.get('percentuali_corpo') or [], start=1):
        if not isinstance(p, dict):
            E.append('percentuali_corpo[%d]: non è un oggetto' % i)
            continue
        codice = _testo(p.get('codice'))
        dove = 'percentuali_corpo[%d] (%s)' % (i, codice)
        _chiavi(p, 'percentuali_corpo', dove, E)
        if codice not in di_corpo:
            E.append('%s: il codice non è fra le categorie a corpo' % dove)
        s = sal_della_riga(p, dove)
        valore, testo = _percentuale(p, 'percentuale', dove, E)
        C['percentuali'].append({'codice': codice, 'sal': s, 'percentuale': valore, 'fonte': _testo(p.get('fonte'))})
        quote.append((codice, s, valore, testo))
    # Una quota negativa è una rettifica in diminuzione, come la misura a dedurre; la quota eseguita della categoria, a tutto il
    # SAL e a tutto il SAL precedente (le due somme di conta), sta fra 0 e 100.
    for codice in dict.fromkeys(v['codice'] for v in C['corpo']):
        for k in ([n - 1, n] if n else []):
            parti = [(s, valore, testo) for c, s, valore, testo in quote
                     if c == codice and s is not None and s <= k and valore is not None]
            if parti:
                somma = sum(valore for _, valore, _ in parti)
                composta = ' + '.join('«%s» del SAL n. %d' % (testo, s) for s, _, testo in parti)
                _limiti(somma, str(somma), 'percentuali_corpo (%s)' % codice,
                        'somma delle quote a tutto il SAL n. %d (%s)' % (k, composta), E, 100)

    C['ribasso'] = None
    if dati.get('ribasso') is not None:
        r = dati['ribasso']
        if not isinstance(r, dict):
            E.append('ribasso: non è un oggetto {percentuale, fonte} né null')
        else:
            _chiavi(r, 'ribasso', 'ribasso', E)
            valore, testo = _percentuale(r, 'percentuale', 'ribasso', E)
            _limiti(valore, testo, 'ribasso', 'percentuale', E, 100, massimo_compreso=False)
            C['ribasso'] = {'percentuale': valore, 'testo': testo, 'fonte': _testo(r.get('fonte'))}
    r = dati.get('ritenuta')
    C['ritenuta'] = None
    if not isinstance(r, dict):
        E.append('ritenuta: manca (un oggetto {percentuale, fonte})')
    else:
        _chiavi(r, 'ritenuta', 'ritenuta', E)
        valore, testo = _percentuale(r, 'percentuale', 'ritenuta', E)
        _limiti(valore, testo, 'ritenuta', 'percentuale', E, 100)
        C['ritenuta'] = {'percentuale': valore, 'testo': testo, 'fonte': _testo(r.get('fonte'))}
    C['anticipazione'] = None
    if dati.get('anticipazione') is not None:
        a = dati['anticipazione']
        if not isinstance(a, dict):
            E.append('anticipazione: non è un oggetto {importo, recupero_percentuale, fonte} né null')
        else:
            _chiavi(a, 'anticipazione', 'anticipazione', E)
            importo, testo_importo = _percentuale(a, 'importo', 'anticipazione', E)
            _limiti(importo, testo_importo, 'anticipazione', 'importo', E)
            recupero, testo = _percentuale(a, 'recupero_percentuale', 'anticipazione', E)
            _limiti(recupero, testo, 'anticipazione', 'recupero_percentuale', E, 100)
            C['anticipazione'] = {'importo': importo, 'recupero': recupero, 'testo': testo, 'fonte': _testo(a.get('fonte'))}

    C['certificati'] = []
    for i, c in enumerate(dati.get('certificati_precedenti') or [], start=1):
        if not isinstance(c, dict):
            E.append('certificati_precedenti[%d]: non è un oggetto' % i)
            continue
        dove = 'certificati_precedenti[%d] (n. %s)' % (i, _testo(c.get('numero')))
        _chiavi(c, 'certificati_precedenti', dove, E)
        importo, testo = _percentuale(c, 'importo', dove, E)
        _limiti(importo, testo, dove, 'importo', E)
        C['certificati'].append({'numero': _intero(c.get('numero')), 'importo': importo, 'fonte': _testo(c.get('fonte'))})
    numeri = [c['numero'] for c in C['certificati']]
    attesi = list(range(1, n)) if n else None
    if attesi is not None and (None in numeri or sorted(numeri) != attesi):
        E.append('certificati_precedenti: i numeri sono %s, devono essere %s' % (
            ', '.join(_testo(c) for c in numeri) or 'nessuno', ', '.join(str(k) for k in attesi) or 'nessuno'))
    C['certificati'].sort(key=lambda c: c['numero'] or 0)

    C['altre'] = []
    for i, a in enumerate(dati.get('altre_somme') or [], start=1):
        dove = 'altre_somme[%d]' % i
        if not isinstance(a, dict):
            E.append('%s: non è un oggetto' % dove)
            continue
        _chiavi(a, 'altre_somme', dove, E)
        s = sal_della_riga(a, dove)
        # L'importo è quello degli atti, col segno (negativo una detrazione): lo script lo riporta, non lo ricalcola.
        importo, testo = _percentuale(a, 'importo', dove, E)
        if importo is not None and importo == 0:
            E.append('%s, importo: «%s» non è un numero diverso da 0' % (dove, testo))
        if not _testo(a.get('descrizione')):
            E.append('%s: manca la descrizione' % dove)
        if not _testo(a.get('fonte')):
            E.append('%s: manca la fonte' % dove)
        # La natura IVA della somma la scrive l'agente leggendo l'atto: non si deduce dal segno né dalla descrizione.
        nel_corrispettivo = a.get('nel_corrispettivo')
        if nel_corrispettivo is None:
            E.append('%s: manca nel_corrispettivo (true o false)' % dove)
        elif not isinstance(nel_corrispettivo, bool):
            E.append('%s, nel_corrispettivo: «%s» non è true né false' % (dove, _testo(nel_corrispettivo)))
        C['altre'].append({'sal': s, 'descrizione': _testo(a.get('descrizione')), 'importo': importo, 'fonte': _testo(a.get('fonte')),
                           'nel_corrispettivo': nel_corrispettivo is not False})

    # Chi prepara gli atti della contabilità: l'impresa per il direttore dei lavori (senza il suo logo, con la nota della bozza) o lo
    # studio che fa da direttore dei lavori (col suo logo). Senza la chiave: l'impresa, il verso che non mette un logo sull'atto di altri.
    C['prepara'] = 'impresa'
    p = dati.get('prepara')
    if p is not None:
        if not isinstance(p, dict):
            E.append('prepara: non è un oggetto {chi, fonte}')
        else:
            _chiavi(p, 'prepara', 'prepara', E)
            if p.get('chi') not in CHI_PREPARA:
                E.append('prepara, chi: «%s» non è %s' % (_testo(p.get('chi')), ' né '.join('«%s»' % c for c in CHI_PREPARA)))
            else:
                C['prepara'] = p['chi']
            if not _testo(p.get('fonte')):
                E.append('prepara: manca la fonte')

    # Il luogo e la data della firma, come nel computo: solo se le carte o l'utente li dicono; senza, lo spazio resta bianco.
    C['luogo_e_data'] = None
    ld = dati.get('luogo_e_data')
    if ld is not None:
        if not isinstance(ld, dict):
            E.append('luogo_e_data: non è un oggetto {testo, fonte}')
        else:
            _chiavi(ld, 'luogo_e_data', 'luogo_e_data', E)
            if not _testo(ld.get('testo')):
                E.append('luogo_e_data: manca il testo')
            if not _testo(ld.get('fonte')):
                E.append('luogo_e_data: manca la fonte')
            C['luogo_e_data'] = _testo(ld.get('testo')) or None

    C['fattura'] = None if dati.get('fattura') is None else _scelta(dati['fattura'], 'fattura', 'fattura', E)
    C['opzioni'] = [_scelta(o, 'opzioni_fattura',
                            'opzioni_fattura[%d] (%s)' % (i, _testo(o.get('etichetta')) if isinstance(o, dict) else ''), E)
                    for i, o in enumerate(dati.get('opzioni_fattura') or [], start=1)]
    return C, E


def contabilita(dati):
    C, E = valida(dati)
    if E:
        raise ErroreIngresso(E)
    return C


# ── Il conto diretto ───────────────────────────────────────────────────────────────────────────────────────────────────

def quantita(misura):
    """Il prodotto dei fattori presenti arrotondato al centesimo; una riga senza fattori vale 0, come in PriMus."""
    presenti = [f[1] for f in misura['fattori'] if f is not None]
    if not presenti:
        return Decimal(0)
    prodotto = presenti[0]
    for f in presenti[1:]:
        prodotto *= f
    return r2(prodotto)


def eseguite(C):
    """Le voci e le categorie a corpo con una misura o una quota, nell'ordine del registro: con il ribasso prima quelle soggette
    e poi le altre (così ogni gruppo è un intervallo contiguo), in ogni gruppo prima le voci a misura e poi quelle a corpo."""
    misurate = {m['codice'] for m in C['misure']} | {p['codice'] for p in C['percentuali']}
    tutte = [v for v in C['voci'] + C['corpo'] if v['codice'] in misurate]
    if C['ribasso'] is None:
        return [tutte]
    return [[v for v in tutte if v['soggetta']], [v for v in tutte if not v['soggetta']]]


def fattura_da(scelta, certificato, ritenuta_del_periodo, fuori_del_periodo):
    """Gli importi di una fattura, con le regole del foglio Fattura. Le somme del periodo fuori dal corrispettivo (una penale)
    non riducono l'imponibile (art. 15 c. 2 DPR 633/72, Risposta AdE n. 436/2019): l'imponibile è al lordo e quanto si versa
    all'impresa ne tiene conto. Con l'imponibile negativo il documento è una nota di credito (art. 26 DPR 633/72), con imponibile,
    IVA, totale e ritenuta d'acconto positivi come il TD04 (guida AdE alla fattura elettronica, v1.7: il tipo di documento dice la
    diminuzione e il segno lo mette il registro); quanto si versa resta quello del conto."""
    imponibile = certificato + (ritenuta_del_periodo if scelta['base'] == 'lordo' else 0) - fuori_del_periodo
    iva = Decimal('0.00') if scelta['inversione'] else r2(imponibile * scelta['aliquota'] / 100)
    totale = imponibile + iva
    da_versare = (imponibile if (scelta['scissione'] or scelta['inversione']) else totale) + fuori_del_periodo
    ritenuta_acconto = netto = None
    if scelta['ritenuta_acconto']:
        ritenuta_acconto = r2(imponibile * scelta['ritenuta_acconto']['percentuale'] / 100)
        netto = da_versare = da_versare - ritenuta_acconto
    documento = 'nota di credito' if imponibile < 0 else 'fattura'
    if documento == 'nota di credito':
        # r2 arrotonda lontano dallo zero come ROUND: il valore assoluto è quello del conto sull'imponibile positivo.
        imponibile, iva, totale = abs(imponibile), abs(iva), abs(totale)
        ritenuta_acconto = abs(ritenuta_acconto) if ritenuta_acconto is not None else None
    return {'documento': documento, 'imponibile': imponibile, 'iva': iva, 'totale': totale,
            'da_versare_all_impresa': da_versare, 'ritenuta_acconto': ritenuta_acconto, 'netto_a_pagare': netto}


# La norma generale delle somme fuori dal corrispettivo; quella di dettaglio di ogni somma sta negli atti e in norme.md. Non si
# deduce dal segno.
NON_NELL_IMPONIBILE = 'fuori dal corrispettivo (art. 15 DPR 633/72)'


def piu_meno(importo, testo):
    """L'etichetta di una riga, con un segno per riga: «Più» se l'importo si aggiunge, «Meno» se
    si toglie; il valore della riga è positivo."""
    return '%s %s' % ('Più' if importo > 0 else 'Meno', testo)


def col_verso_dell_atto(a):
    """L'etichetta di una somma degli atti col verso dell'atto: nel Certificato e, per una somma del periodo fuori dal corrispettivo,
    nella riga dopo il totale del foglio Fattura, nel riepilogo, in opzioni e negli errori di quanto si versa."""
    return piu_meno(a['importo'], '«%s»' % a['descrizione'])


def prima_dell_imponibile(a):
    """L'etichetta della stessa somma verso l'imponibile, dove l'operazione del certificato si annulla: verso opposto all'atto."""
    return piu_meno(-a['importo'], '«%s», %s nel certificato e %s' % (
        a['descrizione'], 'aggiunta' if a['importo'] > 0 else 'detratta', NON_NELL_IMPONIBILE))


def ritenuta_acconto_in_chiaro(ra, f):
    """L'etichetta della ritenuta d'acconto in quanto si versa: si toglie dalla fattura, si aggiunge con la nota di credito."""
    if f['documento'] == 'nota di credito':
        return "Più la ritenuta d'acconto della nota di credito %s" % percento(ra['testo'])
    return "Meno la ritenuta d'acconto %s" % percento(ra['testo'])


def fattura_rettificata_in_chiaro(fr):
    return 'Fattura rettificata n. %s del %s (campo 2.1.6)' % (fr['numero'], fr['data'])


def somme_fuori_del_periodo(C):
    """Le somme fuori dal corrispettivo contabilizzate in questo SAL, nell'ordine del JSON: quelle dei SAL precedenti sono già
    negli acconti."""
    return [a for a in C['altre'] if not a['nel_corrispettivo'] and a['sal'] == C['sal']]


def conta(dati):
    """Il conto fatto direttamente dal JSON, senza il file: per ogni voce eseguita quantità e importo a tutto il SAL precedente e a
    tutto il SAL, i totali, il certificato, la fattura e le opzioni."""
    C = contabilita(dati)
    n = C['sal']
    voci = {}
    for v in [v for gruppo in eseguite(C) for v in gruppo]:
        if v['corpo']:
            righe = [(p['sal'], p['percentuale']) for p in C['percentuali'] if p['codice'] == v['codice']]
        else:
            righe = [(m['sal'], quantita(m)) for m in C['misure'] if m['codice'] == v['codice']]
        q = {'prec': sum((x for s, x in righe if s <= n - 1), Decimal(0)), 'tot': sum((x for _, x in righe), Decimal(0))}
        imp = {k: r2(v['prezzo'] * q[k] / 100) if v['corpo'] else r2(q[k] * v['prezzo'] / 100) if v['percentuale']
               else r2(q[k] * v['prezzo']) for k in q}
        voci[v['codice']] = {'q': q, 'imp': imp}
    totali = {}
    for k in ('prec', 'tot'):
        t = {'sogg': sum((voci[v['codice']]['imp'][k] for g in eseguite(C) for v in g if v['soggetta']), Decimal(0)),
             'non': sum((voci[v['codice']]['imp'][k] for g in eseguite(C) for v in g if not v['soggetta']), Decimal(0)),
             'tutti': sum((voci[c]['imp'][k] for c in voci), Decimal(0))}
        if C['ribasso'] is None:
            t['ribasso'], t['lavori'] = Decimal(0), t['tutti']
        else:
            t['ribasso'] = r2(t['sogg'] * C['ribasso']['percentuale'] / 100)
            t['lavori'] = t['sogg'] - t['ribasso'] + t['non']
        t['ritenuta'] = r2(t['lavori'] * C['ritenuta']['percentuale'] / 100)
        a = C['anticipazione']
        t['recupero'] = min(r2(t['lavori'] * a['recupero'] / 100), a['importo']) if a else Decimal(0)
        t['corrispettivo'] = t['lavori'] - t['ritenuta'] - t['recupero']
        t['altre'] = sum((s['importo'] for s in C['altre'] if k == 'tot' or s['sal'] <= n - 1), Decimal(0))
        t['fuori'] = sum((s['importo'] for s in C['altre'] if not s['nel_corrispettivo'] and (k == 'tot' or s['sal'] <= n - 1)),
                         Decimal(0))
        totali[k] = t
    acconti = sum((c['importo'] for c in C['certificati']), Decimal(0))
    certificato = totali['tot']['corrispettivo'] + totali['tot']['altre'] - acconti
    ritenuta_del_periodo = totali['tot']['ritenuta'] - totali['prec']['ritenuta']
    # Le somme dei SAL precedenti sono già negli acconti: nella fattura entra solo la parte del periodo.
    fuori_del_periodo = totali['tot']['fuori'] - totali['prec']['fuori']
    fattura = fattura_da(C['fattura'], certificato, ritenuta_del_periodo, fuori_del_periodo) if C['fattura'] else None
    opzioni = [fattura_da(o, certificato, ritenuta_del_periodo, fuori_del_periodo) for o in C['opzioni']]
    E = _negativi(C, totali, certificato, fattura, opzioni)
    if E:
        raise ErroreIngresso(E)
    return {'misure': [quantita(m) for m in C['misure']], 'voci': voci, 'totali': totali, 'acconti': acconti,
            'certificato': certificato, 'fuori_del_periodo': fuori_del_periodo, 'fattura': fattura, 'opzioni': opzioni}


def _negativi(C, totali, certificato, fattura, opzioni):
    """Gli errori di un certificato negativo e di quanto si versa all'impresa negativo, nella fattura e in ogni opzione: il
    certificato è «l'ammontare dell'acconto da corrispondere» (Allegato II.14, art. 12 c. 1 lett. d). Ogni errore dice di quanto
    si supera e quanto regge il SAL; una somma che il SAL non regge la divide l'agente secondo gli atti, non lo script."""
    E = []
    corrispettivo = euro(totali['tot']['corrispettivo'] - totali['prec']['corrispettivo'])
    somme = totali['tot']['altre'] - totali['prec']['altre']
    if certificato < 0:
        E.append("certificato di pagamento n. %d: %s, negativo; il certificato è l'acconto da corrispondere e non è mai negativo "
                 '(Allegato II.14, art. 12 c. 1 lett. d). Il SAL regge %s (corrispettivo maturato del periodo %s), le altre somme '
                 'del periodo sono %s: si supera di %s' % (C['sal'], euro(certificato), euro(certificato - somme), corrispettivo,
                                                           euro(somme), euro(-certificato)))
    scelte = [('fattura', C['fattura'], fattura)] if fattura else []
    scelte += [('opzioni_fattura[%d] (%s)' % (i, s['etichetta']), s, f) for i, (s, f) in enumerate(zip(C['opzioni'], opzioni), start=1)]
    somme_fuori = somme_fuori_del_periodo(C)
    for dove, s, f in scelte:
        versa = f['da_versare_all_impresa']
        if versa >= 0:
            continue
        # Gli importi della nota di credito sono positivi: il totale (o l'imponibile) si toglie e la sua ritenuta d'acconto si
        # aggiunge, così il conto scritto torna.
        nota = f['documento'] == 'nota di credito'
        if s['scissione'] or s['inversione']:
            parti = ["%sl'imponibile %s%s (%s)" % ('− ' if nota else '', 'della nota di credito ' if nota else '', euro(f['imponibile']),
                                                    'scissione dei pagamenti' if s['scissione'] else 'inversione contabile')]
        else:
            parti = ['%sil totale della %s %s' % ('− ' if nota else '', f['documento'], euro(f['totale']))]
        if s['ritenuta_acconto']:
            parti.append("%s la ritenuta d'acconto %s%s %s%s" % (
                '+' if nota else '−', 'della nota di credito ' if nota else '', percento(s['ritenuta_acconto']['testo']),
                euro(f['ritenuta_acconto']),
                ", sull'imponibile, in cui %s %s," % ('non entra' if len(somme_fuori) == 1 else 'non entrano',
                                                      ', '.join('«%s»' % a['descrizione'] for a in somme_fuori))
                if somme_fuori else ''))
        parti += ['%s %s' % (col_verso_dell_atto(a), euro(abs(a['importo']))) for a in somme_fuori]
        E.append("%s: %s %s, negativo; quanto si versa all'impresa non è mai negativo. Si versa %s. Il certificato è %s "
                 '(corrispettivo maturato del periodo %s), le altre somme del periodo sono %s: si supera di %s' % (
                     dove, 'netto a pagare' if s['ritenuta_acconto'] else "da versare all'impresa", euro(versa), ' '.join(parti),
                     euro(certificato), corrispettivo, euro(somme), euro(-versa)))
    return E


# ── Il file ────────────────────────────────────────────────────────────────────────────────────────────────────────────

class F(str):
    """Una formula da scrivere nella cella (il testo comincia con «=»)."""


class _Foglio:
    """Un foglio della catena: la testata e la veste da stampa_sal (la grafica approvata), i valori attesi di ogni cella con un numero
    o una formula, e il ruolo di ogni riga (voce, riga in grassetto, riga della firma, ruolo di chi firma) per la veste."""

    def __init__(self, wb, nome, C, titolo, colonne, attesi, veste):
        self.ws, self.nome, self.attesi, self.r = wb.create_sheet(nome), nome, attesi, 0
        self.C, self.titolo, self.ruoli, self.firmatari = C, titolo, {}, []
        veste.testata(self, colonne)

    def riga(self, celle, grassetto=False):
        """Scrive una riga: per colonna un testo, un numero (Decimal, col valore atteso) o una formula (F, col valore atteso
        come coppia (formula, atteso)). Il formato del numero va nella coppia (valore, formato)."""
        self.r += 1
        for colonna, contenuto in celle.items():
            formato = None
            if isinstance(contenuto, tuple):
                contenuto, formato = contenuto
            if contenuto is None or contenuto == '':
                continue
            cella = self.ws['%s%d' % (colonna, self.r)]
            if isinstance(contenuto, F):
                formula, atteso = contenuto, contenuto.atteso
                cella.value = str(formula)
                self.attesi[(self.nome, cella.coordinate)] = atteso
            elif isinstance(contenuto, Decimal):
                cella.value = contenuto
                self.attesi[(self.nome, cella.coordinate)] = contenuto
            else:
                cella.value = str(contenuto)
                cella.data_type = 's'  # un testo che comincia con «=» resta un testo
            if formato:
                cella.number_format = formato
            cella.alignment = ALTO if isinstance(contenuto, (F, Decimal)) else ALTO_A_CAPO
            if grassetto:
                cella.font = Font(bold=True)
        self.ruoli[self.r] = grassetto
        return self.r

    def firme(self, ruoli):
        """Le firme vuote in fondo al foglio, come nel computo: a sinistra il luogo e la data, a destra per ogni ruolo lo spazio per
        firmare con la sua riga corta; nessuna dichiarazione al posto di chi firma. Le righe le scrive stampa_sal, che conosce le
        larghezze vere delle colonne."""
        self.firmatari = list(ruoli)


class Libri:
    """I due file della contabilità come un solo libro da leggere: gli atti (Libretto, Registro, SAL, Certificato) e, se la fattura è
    decisa, la bozza di fattura (il foglio Fattura). Basta per il valutatore e per il controllo: nomi dei fogli e fogli per nome."""

    def __init__(self, atti, fattura=None):
        self.atti, self.fattura = atti, fattura

    @property
    def sheetnames(self):
        return self.atti.sheetnames + (self.fattura.sheetnames if self.fattura else [])

    def __getitem__(self, nome):
        if self.fattura and nome in self.fattura.sheetnames:
            return self.fattura[nome]
        return self.atti[nome]

    def __contains__(self, nome):
        return nome in self.sheetnames

    def __iter__(self):
        return iter([self[n] for n in self.sheetnames])

    def __delitem__(self, nome):
        if self.fattura and nome in self.fattura.sheetnames:
            self.fattura = None
        else:
            del self.atti[nome]

    def save(self, percorso, percorso_fattura=None):
        """Salva gli atti in `percorso` e la bozza di fattura accanto (o in `percorso_fattura`), con le righe da tenere insieme in
        stampa."""
        pronto_per_salvare(self.atti)
        self.atti.save(percorso)
        if self.fattura is not None:
            pronto_per_salvare(self.fattura)
            self.fattura.save(percorso_fattura or file_della_fattura(percorso))


def pronto_per_salvare(libro):
    """Gli ultimi ritocchi di ogni file prima di salvarlo, dallo script e da Libri.save: le righe da tenere insieme in stampa, l'altezza
    che serve a Excel (che va a capo prima di LibreOffice; il PDF torna a quella di LibreOffice) e il margine a destra nel formato
    del numero (LibreOffice stampa il rientro a destra solo lì)."""
    stile.scrivi_le_righe_da_tenere(libro)
    stile.scrivi_i_ruoli(libro)
    stile.per_excel(libro)
    stile.margine_a_destra(libro)


def marchi(C, marchio=None):
    """Le due vesti: gli atti della contabilità sono del direttore dei lavori (Allegato II.14; lo stesso uso nei privati), la bozza di
    fattura dell'impresa. Chi emette un file mette il suo logo e i suoi dati nel piè; l'altro file esce senza logo, con la nota della
    bozza in testa, e nel piè l'applicazione non mette i dati dell'azienda (proprietà PlintifyEmittente «altro»)."""
    m = marchio or stile.Marchio.dalle_carte()
    if C['prepara'] == 'direttore_dei_lavori':
        return stampa_sal.Veste(m), stampa_sal.Veste(m.senza_logo(), BOZZA_PER_L_IMPRESA)
    return stampa_sal.Veste(m.senza_logo(), BOZZA_DELL_IMPRESA), stampa_sal.Veste(m)


def formula(testo, atteso):
    f = F(testo)
    f.atteso = atteso
    return f


def _somma(colonna, righe, foglio=''):
    """SUM di un intervallo contiguo di righe, la somma delle celle se le righe non sono contigue (le voci del registro e del SAL hanno
    sopra la loro riga d'aria), o 0 se non ce ne sono."""
    if not righe:
        return '=0'
    if list(righe) != list(range(righe[0], righe[-1] + 1)):
        return '=' + '+'.join('%s%s%d' % (foglio, colonna, r) for r in righe)
    return '=SUM(%s%s%d:%s%d)' % (foglio, colonna, righe[0], colonna, righe[-1])


def disponi(dati, marchio=None):
    """I due file della catena (non ancora salvati), come Libri: gli atti (Libretto, Registro, SAL, Certificato) e, se la fattura è
    decisa, la bozza di fattura; e il valore atteso, dal conto diretto, di ogni cella con un numero o una formula:
    {(foglio, cella): Decimal}. La bozza di fattura è un file a sé: riporta come numeri le cifre del certificato e del
    SAL da cui parte, con la nota da dove vengono, e calcola con le formule il resto."""
    C = contabilita(dati)
    conto = conta(dati)
    n = C['sal']
    pubblico = C['appalto'] == 'pubblico'
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    veste, veste_fattura = marchi(C, marchio)
    attesi = {}
    gruppi = eseguite(C)
    ordine = [v for g in gruppi for v in g]
    per_codice = conto['voci']

    # Libretto: le righe di ogni voce raggruppate per SAL, così le quantità del registro sono SUM di intervalli contigui.
    lib = _Foglio(wb, 'Libretto', C, 'Libretto delle misure a tutto il SAL n. %d' % n,
                  [('Codice', 12), ('Descrizione', 60), ('U.M.', 8), ('SAL', 8), ('Parti uguali', 12), ('Lunghezza', 12), ('Larghezza', 12),
                   ('H/peso', 12), ('Quantità', 14), ('Fonte', 45)], attesi, veste)
    righe_lib = {}
    misure = list(zip(C['misure'], conto['misure']))
    for v in [v for v in C['voci'] if v['codice'] in per_codice]:
        # L'unità ha la sua colonna, come nel computo; «Quantità» contiene solo numeri.
        lib.r += 1   # la riga d'aria sopra la voce (come nel computo): vuota, la alza stampa_sal
        lib.riga({'A': v['codice'], 'B': v['descrizione'], 'C': v['um']}, grassetto=True)
        proprie = sorted([(m, q) for m, q in misure if m['codice'] == v['codice']], key=lambda x: x[0]['sal'])
        righe = []
        for m, q in proprie:
            r = lib.r + 1
            celle = {'A': v['codice'], 'B': m['descrizione'], 'D': 'n. %d' % m['sal'], 'J': m['fonte']}
            presenti = []
            for colonna, fattore in zip('EFGH', m['fattori']):
                if fattore is None:
                    continue
                sorgente, valore = fattore
                celle[colonna] = (formula('=' + sorgente, valore) if not NUMERO.match(sorgente) else valore, FORMATO_QUANTITA)
                presenti.append('%s%d' % (colonna, r))
            celle['I'] = (formula('=ROUND(%s,2)' % '*'.join(presenti) if presenti else '=0', q), FORMATO_QUANTITA)
            lib.riga(celle)
            righe.append((m['sal'], r))
        righe_lib[v['codice']] = righe
    categorie = [v for v in C['corpo'] if v['codice'] in per_codice]
    if categorie:
        lib.r += 1
        lib.riga({'A': 'Codice', 'B': 'Categoria a corpo', 'D': 'SAL', 'I': 'Quota eseguita nel periodo', 'J': 'Fonte'}, grassetto=True)
        for v in categorie:
            lib.r += 1   # la riga d'aria sopra la categoria, come sopra ogni voce
            lib.riga({'A': v['codice'], 'B': v['descrizione']}, grassetto=True)
            righe = []
            for p in sorted([p for p in C['percentuali'] if p['codice'] == v['codice']], key=lambda p: p['sal']):
                r = lib.riga({'A': v['codice'], 'B': 'Quota eseguita nel SAL n. %d' % p['sal'], 'D': 'n. %d' % p['sal'],
                              'I': (p['percentuale'], FORMATO_PERCENTO), 'J': p['fonte']})
                righe.append((p['sal'], r))
            righe_lib[v['codice']] = righe
    if pubblico:
        lib.firme(['Il direttore dei lavori', "L'esecutore"])   # nel pubblico il libretto lo firmano il direttore dei lavori e l'esecutore (D.M. 49/2018)

    # Registro: prezzo, quantità e importo a tutto il SAL precedente e a tutto il SAL.
    reg = _Foglio(wb, 'Registro', C, 'Registro di contabilità a tutto il SAL n. %d' % n,
                  [('Codice', 12), ('Descrizione', 60), ('U.M.', 8), ('Prezzo', 13),
                   ('Quantità a tutto il SAL precedente', 14), ('Importo a tutto il SAL precedente', 16),
                   ('Quantità a tutto il SAL n. %d' % n, 14), ('Importo a tutto il SAL n. %d' % n, 16),
                   ('Soggetta a ribasso' if C['ribasso'] else '', 11), ('Fonte', 45)], attesi, veste)
    riga_reg, righe_gruppo = {}, []
    for gruppo in gruppi:
        righe = []
        for v in gruppo:
            reg.r += 1   # la riga d'aria sopra la voce
            r = reg.r + 1
            c = per_codice[v['codice']]
            prec = [x for s, x in righe_lib[v['codice']] if s <= n - 1]
            tutte = [x for _, x in righe_lib[v['codice']]]
            fq = FORMATO_PERCENTO if v['corpo'] else FORMATO_QUANTITA
            importo = ((lambda q: '=ROUND(D%d*%s%d/100,2)' % (r, q, r)) if v['corpo']
                       else (lambda q: '=ROUND(%s%d*D%d/100,2)' % (q, r, r)) if v['percentuale']
                       else (lambda q: '=ROUND(%s%d*D%d,2)' % (q, r, r)))
            reg.riga({'A': v['codice'], 'B': v['descrizione'], 'C': v['um'], 'D': (v['prezzo'], FORMATO_IMPORTO),
                      'E': (formula(_somma('I', prec, 'Libretto!'), c['q']['prec']), fq),
                      'F': (formula(importo('E'), c['imp']['prec']), FORMATO_IMPORTO),
                      'G': (formula(_somma('I', tutte, 'Libretto!'), c['q']['tot']), fq),
                      'H': (formula(importo('G'), c['imp']['tot']), FORMATO_IMPORTO),
                      'I': ('sì' if v['soggetta'] else 'no') if C['ribasso'] else '', 'J': v['fonte']})
            riga_reg[v['codice']] = r
            righe.append(r)
        righe_gruppo.append(righe)
    reg.r += 1
    T = conto['totali']
    totali_reg = {}
    etichette = ([('sogg', 'Lavori soggetti a ribasso'), ('non', 'Lavori non soggetti a ribasso')] if C['ribasso']
                 else [('tutti', 'Importo dei lavori')])
    # Due righe, ognuna col suo nome, perché le due cifre affiancate non dicevano cosa fossero; ogni cifra resta sotto la sua
    # colonna. {chiave: (riga a tutto il SAL precedente, riga a tutto il SAL n)}.
    for (chiave, etichetta), righe in zip(etichette, righe_gruppo):
        r_prec = reg.riga({'B': '%s a tutto il SAL precedente' % etichetta,
                          'F': (formula(_somma('F', righe), T['prec'][chiave]), FORMATO_IMPORTO)}, grassetto=True)
        r_tot = reg.riga({'B': '%s a tutto il SAL n. %d' % (etichetta, n),
                         'H': (formula(_somma('H', righe), T['tot'][chiave]), FORMATO_IMPORTO)}, grassetto=True)
        totali_reg[chiave] = (r_prec, r_tot)
    if C['ribasso']:   # Il riepilogo si chiude sul totale dei lavori, la cifra che il registro porta al SAL
        reg.riga({'B': 'Importo dei lavori a tutto il SAL n. %d' % n,
                  'H': (formula('=H%d+H%d' % (totali_reg['sogg'][1], totali_reg['non'][1]), T['tot']['sogg'] + T['tot']['non']),
                        FORMATO_IMPORTO)}, grassetto=True)
    if pubblico:
        reg.firme(['Il direttore dei lavori', "L'esecutore"])   # Il registro lo firmano il direttore dei lavori e l'esecutore

    # SAL: per ogni voce e per i totali, a tutto il SAL precedente, del periodo e a tutto il SAL.
    sal = _Foglio(wb, 'SAL', C, 'Stato di avanzamento lavori n. %d' % n,
                  [('Codice', 12), ('Descrizione', 50), ('U.M.', 8), ('Prezzo', 13), ('Quantità a tutto il SAL precedente', 13),
                   ('Quantità del periodo', 13), ('Quantità a tutto il SAL n. %d' % n, 13), ('Importo a tutto il SAL precedente', 15),
                   ('Importo del periodo', 15), ('Importo a tutto il SAL n. %d' % n, 15), ('Fonte', 40)], attesi, veste)
    for v in ordine:
        sal.r += 1   # la riga d'aria sopra la voce
        r, g, c = sal.r + 1, riga_reg[v['codice']], per_codice[v['codice']]
        fq = FORMATO_PERCENTO if v['corpo'] else FORMATO_QUANTITA
        sal.riga({'A': v['codice'], 'B': v['descrizione'], 'C': v['um'],
                  'D': (formula('=Registro!D%d' % g, v['prezzo']), FORMATO_IMPORTO),
                  'E': (formula('=Registro!E%d' % g, c['q']['prec']), fq),
                  'F': (formula('=G%d-E%d' % (r, r), c['q']['tot'] - c['q']['prec']), fq),
                  'G': (formula('=Registro!G%d' % g, c['q']['tot']), fq),
                  'H': (formula('=Registro!F%d' % g, c['imp']['prec']), FORMATO_IMPORTO),
                  'I': (formula('=J%d-H%d' % (r, r), c['imp']['tot'] - c['imp']['prec']), FORMATO_IMPORTO),
                  'J': (formula('=Registro!H%d' % g, c['imp']['tot']), FORMATO_IMPORTO)})
    sal.r += 1

    def tre(etichetta, chiave, prec, tot, extra=None):
        """Una riga dei totali: le formule a tutto il SAL precedente (H) e a tutto il SAL (J), il periodo come differenza."""
        r = sal.r + 1
        celle = {'B': etichetta,
                 'H': (formula(prec % {'c': 'H', 'r': r}, T['prec'][chiave]), FORMATO_IMPORTO),
                 'I': (formula('=J%d-H%d' % (r, r), T['tot'][chiave] - T['prec'][chiave]), FORMATO_IMPORTO),
                 'J': (formula(tot % {'c': 'J', 'r': r}, T['tot'][chiave]), FORMATO_IMPORTO)}
        celle.update(extra or {})
        return sal.riga(celle)

    S = {}
    if C['ribasso']:
        S['sogg'] = tre('Lavori soggetti a ribasso', 'sogg', '=Registro!F%d' % totali_reg['sogg'][0], '=Registro!H%d' % totali_reg['sogg'][1])
        S['ribasso'] = tre("Ribasso d'asta", 'ribasso', '=ROUND(%%(c)s%d*D%%(r)d/100,2)' % S['sogg'],
                           '=ROUND(%%(c)s%d*D%%(r)d/100,2)' % S['sogg'],
                           {'D': (C['ribasso']['percentuale'], FORMATO_PERCENTO), 'K': C['ribasso']['fonte']})
        S['non'] = tre('Lavori non soggetti a ribasso', 'non', '=Registro!F%d' % totali_reg['non'][0], '=Registro!H%d' % totali_reg['non'][1])
        netto = '=%%(c)s%d-%%(c)s%d+%%(c)s%d' % (S['sogg'], S['ribasso'], S['non'])
        S['lavori'] = tre('Importo netto dei lavori', 'lavori', netto, netto)
    else:
        S['lavori'] = tre('Importo dei lavori', 'lavori', '=Registro!F%d' % totali_reg['tutti'][0], '=Registro!H%d' % totali_reg['tutti'][1])
    ritenuta = '=ROUND(%%(c)s%d*D%%(r)d/100,2)' % S['lavori']
    S['ritenuta'] = tre('Ritenuta a garanzia', 'ritenuta', ritenuta, ritenuta,
                        {'D': (C['ritenuta']['percentuale'], FORMATO_PERCENTO), 'K': C['ritenuta']['fonte']})
    corrispettivo = '=%%(c)s%d-%%(c)s%d' % (S['lavori'], S['ritenuta'])
    if C['anticipazione']:
        a = C['anticipazione']
        S['anticipazione'] = sal.riga({'B': 'Anticipazione corrisposta', 'D': (a['importo'], FORMATO_IMPORTO), 'K': a['fonte']})
        recupero = '=MIN(ROUND(%%(c)s%d*D%%(r)d/100,2),D%d)' % (S['lavori'], S['anticipazione'])
        S['recupero'] = tre("Recupero dell'anticipazione", 'recupero', recupero, recupero, {'D': (a['recupero'], FORMATO_PERCENTO)})
        corrispettivo += '-%%(c)s%d' % S['recupero']
    S['corrispettivo'] = tre('Corrispettivo maturato', 'corrispettivo', corrispettivo, corrispettivo)
    sal.r += 1
    certificato = '=J%d' % S['corrispettivo']
    riga_altra = []
    if C['altre']:
        # Le altre somme degli atti, come i certificati precedenti: l'importo delle carte in J, a tutto il SAL precedente se è di un
        # SAL prima, il periodo come differenza; poi il totale come le righe di tre().
        righe_altre = []
        for a in C['altre']:
            r = sal.r + 1
            precedente = a['importo'] if a['sal'] <= n - 1 else Decimal(0)
            sal.riga({'B': a['descrizione'],
                      'H': (formula('=J%d' % r if a['sal'] <= n - 1 else '=0', precedente), FORMATO_IMPORTO),
                      'I': (formula('=J%d-H%d' % (r, r), a['importo'] - precedente), FORMATO_IMPORTO),
                      'J': (a['importo'], FORMATO_IMPORTO), 'K': a['fonte']})
            righe_altre.append(r)
            riga_altra.append((a, r))
        S['altre'] = tre('Altre somme', 'altre', _somma('H', righe_altre), _somma('J', righe_altre))
        certificato += '+J%d' % S['altre']
        sal.r += 1
    righe_cert = [sal.riga({'B': 'Certificato di pagamento n. %d' % c['numero'], 'J': (c['importo'], FORMATO_IMPORTO), 'K': c['fonte']})
                  for c in C['certificati']]
    S['acconti'] = sal.riga({'B': 'Acconti già corrisposti', 'J': (formula(_somma('J', righe_cert), conto['acconti']), FORMATO_IMPORTO)},
                            grassetto=True)
    S['certificato'] = sal.riga({'B': 'Acconto da corrispondere: certificato di pagamento n. %d (netto, oltre IVA)' % n,
                                 'J': (formula('%s-J%d' % (certificato, S['acconti']), conto['certificato']), FORMATO_IMPORTO)},
                                grassetto=True)
    sal.firme(['Il direttore dei lavori'] if pubblico else ['Il direttore dei lavori', 'Il committente'])

    # Certificato: riprende per formula le cifre del SAL.
    cer = _Foglio(wb, 'Certificato', C, 'Certificato di pagamento n. %d (SAL n. %d)' % (n, n),
                  [('Voce', 70), ('Importo', 18), ('Note', 50)], attesi, veste)
    tot = T['tot']

    def da_sal(etichetta, chiave, atteso, nota=''):
        return cer.riga({'A': etichetta, 'B': (formula('=SAL!J%d' % S[chiave], atteso), FORMATO_IMPORTO), 'C': nota})
    da_sal('%s a tutto il SAL n. %d' % ('Importo netto dei lavori' if C['ribasso'] else 'Importo dei lavori', n), 'lavori', tot['lavori'])
    da_sal('Meno la ritenuta a garanzia (%s)' % percento(C['ritenuta']['testo']), 'ritenuta', tot['ritenuta'], C['ritenuta']['fonte'])
    if C['anticipazione']:
        da_sal("Meno il recupero dell'anticipazione (%s)" % percento(C['anticipazione']['testo']), 'recupero', tot['recupero'],
               C['anticipazione']['fonte'])
    da_sal('Corrispettivo maturato', 'corrispettivo', tot['corrispettivo'])
    # Una riga per somma degli atti, con la sua descrizione e la fonte: il certificato resta la cella del SAL. Un segno per riga,
    # come le righe «Meno» accanto: l'importo positivo, l'operazione nell'etichetta e il segno nella formula.
    for a, r in riga_altra:
        cer.riga({'A': col_verso_dell_atto(a), 'B': (formula('=%sSAL!J%d' % ('-' if a['importo'] < 0 else '', r), abs(a['importo'])),
                                                FORMATO_IMPORTO), 'C': a['fonte']})
    da_sal('Meno gli acconti già corrisposti' + (' (certificati n. %s)' % ', '.join(str(c['numero']) for c in C['certificati'])
                                                 if C['certificati'] else ''), 'acconti', conto['acconti'])
    riga_certificato = da_sal('Importo del certificato di pagamento n. %d (netto, oltre IVA)' % n, 'certificato', conto['certificato'])
    cer.firme(['Il responsabile unico del progetto (RUP)'] if pubblico else ['Il direttore dei lavori', 'Il committente'])

    # Fattura: solo se la scelta è fatta, in un file a sé (la bozza dell'impresa). Le cifre del certificato e del SAL da cui parte le
    # riporta come numeri, con la nota da dove vengono: una formula fra due file si rompe appena un file cambia nome o cartella.
    wb_fattura = None
    if C['fattura']:
        wb_fattura = openpyxl.Workbook()
        wb_fattura.remove(wb_fattura.active)
        dal_certificato = 'Dal certificato di pagamento n. %d' % n
        dal_sal = 'Dal SAL n. %d' % n
        f, conto_f = C['fattura'], conto['fattura']
        nota_di_credito = conto_f['documento'] == 'nota di credito'
        # La nota di credito porta gli estremi della fattura che rettifica (campo 2.1.6 del TD04): un dato delle carte o dell'utente.
        if nota_di_credito and not f['fattura_rettificata']:
            raise ErroreIngresso(['fattura: il documento è una nota di credito e manca fattura_rettificata {numero, data, fonte}: '
                                  'numero e data della fattura da rettificare (campo 2.1.6 della nota di credito) si chiedono '
                                  "all'utente"])
        titolo = ('Bozza di nota di credito: variazione in diminuzione del SAL n. %d (art. 26 DPR 633/72)' % n if nota_di_credito
                  else 'Bozza di fattura: acconto del SAL n. %d' % n)
        fat = _Foglio(wb_fattura, 'Fattura', C, titolo, [('Voce', 70), ('Importo', 18), ('Note', 60)], attesi, veste_fattura)
        r_cert = fat.riga({'A': 'Importo del certificato di pagamento n. %d' % n, 'B': (conto['certificato'], FORMATO_IMPORTO),
                           'C': dal_certificato})
        imponibile = 'B%d' % r_cert
        if f['base'] == 'lordo':
            r_rit = fat.riga({'A': 'Più la ritenuta a garanzia del periodo',
                              'B': (tot['ritenuta'] - T['prec']['ritenuta'], FORMATO_IMPORTO), 'C': dal_sal})
            imponibile += '+B%d' % r_rit
        # Le somme del periodo fuori dal corrispettivo (art. 15 DPR 633/72), una riga per somma: la colonna I del SAL esce
        # dall'imponibile e, dopo il totale, entra col suo verso in quanto si versa. Ogni riga è positiva: il segno sta nella formula
        # e nella somma («+B» o «-B»).
        del_periodo = somme_fuori_del_periodo(C)
        fuori = [(a, r) for a, r in riga_altra if a in del_periodo]
        for a, r in fuori:
            imponibile += ('-B%d' if a['importo'] > 0 else '+B%d') % fat.riga(
                {'A': prima_dell_imponibile(a), 'B': (abs(a['importo']), FORMATO_IMPORTO), 'C': dal_sal})
        # Con la nota di credito l'imponibile del conto è negativo e il documento lo porta positivo: la formula prende il segno.
        imponibile = '=-(%s)' % imponibile if nota_di_credito else '=' + imponibile
        r_imp = fat.riga({'A': 'Imponibile', 'B': (formula(imponibile, conto_f['imponibile']), FORMATO_IMPORTO)}, grassetto=True)
        if f['inversione']:
            r_iva = fat.riga({'A': 'IVA: inversione contabile', 'B': (formula('=0', conto_f['iva']), FORMATO_IMPORTO)})
        else:
            r_aliq = fat.riga({'A': 'Aliquota IVA', 'B': (f['aliquota'], FORMATO_PERCENTO)})
            r_iva = fat.riga({'A': 'IVA %s' % percento(f['aliquota_testo']),
                              'B': (formula('=ROUND(B%d*B%d/100,2)' % (r_imp, r_aliq), conto_f['iva']), FORMATO_IMPORTO)})
        r_tot = fat.riga({'A': 'Totale della %s' % conto_f['documento'],
                          'B': (formula('=B%d+B%d' % (r_imp, r_iva), conto_f['totale']), FORMATO_IMPORTO)}, grassetto=True)
        nota = ('IVA esposta versata dal committente (scissione dei pagamenti)' if f['scissione']
                else 'Nessuna IVA esposta (inversione contabile)' if f['inversione'] else '')
        dall_imponibile = f['scissione'] or f['inversione']
        r_versa = r_imp if dall_imponibile else r_tot
        versa = '=B%d' % r_versa
        if nota_di_credito:
            # Quanto si versa toglie il totale della nota (l'imponibile con la scissione o l'inversione), positivo nel documento.
            versa = '=-B%d' % fat.riga({'A': 'Meno %s della nota di credito' % ("l'imponibile" if dall_imponibile else 'il totale'),
                                        'B': (formula('=B%d' % r_versa, conto_f['imponibile' if dall_imponibile else 'totale']),
                                              FORMATO_IMPORTO)})
        ra = f['ritenuta_acconto']
        for a, r in fuori:
            versa += ('+B%d' if a['importo'] > 0 else '-B%d') % fat.riga(
                {'A': col_verso_dell_atto(a), 'B': (abs(a['importo']), FORMATO_IMPORTO), 'C': dal_sal})
        if ra:
            # Con la ritenuta d'acconto la riga «Netto a pagare» è quella da versare all'impresa: una cifra in una sola cella. La
            # ritenuta della nota di credito si aggiunge a quanto si versa.
            r_ra = fat.riga({'A': '%s (%s)' % (ritenuta_acconto_in_chiaro(ra, conto_f), ra['norma']),
                             'B': (formula('=ROUND(B%d*%s/100,2)' % (r_imp, format(ra['percentuale'], 'f')), conto_f['ritenuta_acconto']),
                                   FORMATO_IMPORTO)})
            versa += ('+B%d' if nota_di_credito else '-B%d') % r_ra
        if ra:
            fat.riga({'A': 'Netto a pagare',
                      'B': (formula(versa, conto_f['netto_a_pagare']), FORMATO_IMPORTO), 'C': nota},
                     grassetto=True)
        else:
            fat.riga({'A': "Da versare all'impresa",
                      'B': (formula(versa, conto_f['da_versare_all_impresa']), FORMATO_IMPORTO), 'C': nota},
                     grassetto=True)
        fat.r += 1
        if f['fattura_rettificata']:
            fat.riga({'A': fattura_rettificata_in_chiaro(f['fattura_rettificata']), 'C': f['fattura_rettificata']['fonte']})
        # La norma è una nota a tutta larghezza sotto i totali, non un'etichetta staccata dal suo testo.
        fat.riga({'A': 'Norma: %s' % f['norma']})
    veste.rifinisci(attesi)
    veste_fattura.rifinisci(attesi)
    return Libri(wb, wb_fattura), attesi


# ── Il valutatore delle formule ────────────────────────────────────────────────────────────────────────────────────────

_GETTONE = re.compile(r"""
    (?P<spazio>\s+)
  | (?P<numero>(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)
  | (?P<rif>(?:(?P<foglio>'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?(?P<c1>\$?[A-Za-z]{1,3}\$?\d+)(?::(?P<c2>\$?[A-Za-z]{1,3}\$?\d+))?)
    (?![A-Za-z0-9_(])
  | (?P<nome>[A-Za-z_][A-Za-z0-9_.]*)
  | (?P<op>[-+*/(),])
""", re.X)


def _gettoni(testo):
    """I gettoni della formula; un carattere fuori dal vocabolario diventa un gettone d'errore, che il parser segnala quando lo
    raggiunge (così una funzione non ammessa si segnala col suo nome anche se più avanti c'è un testo fra virgolette)."""
    out, i = [], 0
    while i < len(testo):
        m = _GETTONE.match(testo, i)
        if not m:
            out.append(('errore', 'il carattere «%s» non è ammesso' % testo[i]))
            break
        i = m.end()
        tipo = m.lastgroup if m.lastgroup not in ('foglio', 'c1', 'c2') else 'rif'
        if tipo == 'spazio':
            continue
        if tipo == 'rif':
            foglio = m.group('foglio')
            if foglio and foglio.startswith("'"):
                foglio = foglio[1:-1].replace("''", "'")
            out.append(('rif', (foglio, m.group('c1').replace('$', '').upper(),
                                m.group('c2').replace('$', '').upper() if m.group('c2') else None)))
        else:
            out.append((tipo, m.group(tipo)))
    out.append(('fine', None))
    return out


class _Parser:
    def __init__(self, testo):
        self.g, self.i = _gettoni(testo), 0

    def guarda(self):
        return self.g[self.i]

    def prendi(self):
        g = self.g[self.i]
        if g[0] == 'errore':
            raise _Problema(g[1])
        self.i += 1
        return g

    def tutto(self):
        e = self.espressione()
        if self.guarda()[0] != 'fine':
            g = self.prendi()
            raise _Problema('«%s» fuori posto' % (g[1],))
        return e

    def espressione(self):
        e = self.termine()
        while self.guarda() in (('op', '+'), ('op', '-')):
            e = ('bin', self.prendi()[1], e, self.termine())
        return e

    def termine(self):
        e = self.fattore()
        while self.guarda() in (('op', '*'), ('op', '/')):
            e = ('bin', self.prendi()[1], e, self.fattore())
        return e

    def fattore(self):
        tipo, v = self.prendi()
        if (tipo, v) in (('op', '-'), ('op', '+')):
            return ('segno', v, self.fattore())
        if tipo == 'numero':
            return ('num', Decimal(v))
        if tipo == 'rif':
            return ('rif',) + v
        if tipo == 'nome':
            nome = v.upper()
            if self.guarda() != ('op', '('):
                raise _Problema('«%s» non è un riferimento di cella né una funzione' % v)
            if nome not in FUNZIONI:
                raise _Problema('%s non è fra le funzioni ammesse (%s)' % (v, ', '.join(FUNZIONI)))
            self.prendi()
            argomenti = [self.espressione()]
            while self.guarda() == ('op', ','):
                self.prendi()
                argomenti.append(self.espressione())
            if self.prendi() != ('op', ')'):
                raise _Problema('manca la parentesi chiusa di %s' % nome)
            return ('fun', nome, argomenti)
        if (tipo, v) == ('op', '('):
            e = self.espressione()
            if self.prendi() != ('op', ')'):
                raise _Problema('manca una parentesi chiusa')
            return e
        raise _Problema('formula incompleta' if tipo == 'fine' else '«%s» fuori posto' % v)


class Valutatore:
    """Valuta con Decimal le formule di un libro letto da openpyxl (con le formule, non i valori in cache), col solo vocabolario
    del file della catena; tutto il resto è un ErroreFormula col nome della cella."""

    def __init__(self, wb):
        self.wb, self.memo, self.in_corso = wb, {}, set()

    def _foglio(self, nome, dove):
        if nome in self.wb.sheetnames:
            return self.wb[nome]
        for n in self.wb.sheetnames:
            if n.lower() == nome.lower():
                return self.wb[n]
        raise dove(nome)

    def valore(self, foglio, cella):
        chiave = (foglio, cella)
        if chiave in self.memo:
            return self.memo[chiave]
        ws = self._foglio(foglio, lambda n: ErroreFormula(foglio, cella, 'il foglio %s non c\'è' % n))
        v = ws[cella].value
        if isinstance(v, str) and v.startswith('=') and ws[cella].data_type == 'f':
            if chiave in self.in_corso:
                raise ErroreFormula(foglio, cella, 'riferimento circolare')
            self.in_corso.add(chiave)
            try:
                risultato = self._valuta(_Parser(v[1:]).tutto(), ws.title)
            except _Problema as p:
                raise ErroreFormula(ws.title, cella, str(p))
            finally:
                self.in_corso.discard(chiave)
        elif isinstance(v, (int, float)) and not isinstance(v, bool):
            risultato = Decimal(str(v))
        elif v is None:
            raise ErroreFormula(foglio, cella, 'la cella è vuota')
        else:
            raise ErroreFormula(foglio, cella, 'è un testo, non un numero')
        self.memo[chiave] = risultato
        return risultato

    def _cella(self, foglio, cella):
        ws = self._foglio(foglio, lambda n: _Problema('il foglio %s non c\'è' % n))
        v = ws[cella].value
        if v is None:
            raise _Problema('la formula punta a %s!%s, che è vuota' % (ws.title, cella))
        if isinstance(v, bool) or (isinstance(v, str) and ws[cella].data_type != 'f'):
            raise _Problema('la formula punta a %s!%s, che è un testo' % (ws.title, cella))
        return self.valore(ws.title, cella)

    def _valuta(self, e, foglio):
        tipo = e[0]
        if tipo == 'num':
            return e[1]
        if tipo == 'segno':
            x = self._valuta(e[2], foglio)
            return -x if e[1] == '-' else x
        if tipo == 'bin':
            a, b = self._valuta(e[2], foglio), self._valuta(e[3], foglio)
            if e[1] == '/' and b == 0:
                raise _Problema('divisione per zero')
            return {'+': a + b, '-': a - b, '*': a * b}[e[1]] if e[1] != '/' else a / b
        if tipo == 'rif':
            if e[3] is not None:
                raise _Problema('un intervallo sta solo dentro SUM')
            return self._cella(e[1] or foglio, e[2])
        nome, argomenti = e[1], e[2]
        if nome == 'SUM':
            totale = Decimal(0)
            for a in argomenti:
                if a[0] == 'rif' and a[3] is not None:
                    minc, minr, maxc, maxr = range_boundaries('%s:%s' % (a[2], a[3]))
                    for r in range(minr, maxr + 1):
                        for c in range(minc, maxc + 1):
                            totale += self._cella(a[1] or foglio, '%s%d' % (get_column_letter(c), r))
                else:
                    totale += self._valuta(a, foglio)
            return totale
        valori = [self._valuta(a, foglio) for a in argomenti]
        if nome == 'MIN':
            return min(valori)
        if len(valori) != 2 or valori[1] != valori[1].to_integral_value():
            raise _Problema('ROUND vuole due argomenti, il numero e le cifre decimali')
        return valori[0].quantize(Decimal(1).scaleb(-int(valori[1])), rounding=ROUND_HALF_UP)


# ── Il controllo ───────────────────────────────────────────────────────────────────────────────────────────────────────

def _mostra(v):
    return format(v, 'f') if isinstance(v, Decimal) else str(v)


def file_della_fattura(percorso):
    """Il file della bozza di fattura accanto a quello degli atti: «SAL-2.xlsx» → «SAL-2-bozza-di-fattura.xlsx»."""
    radice, estensione = os.path.splitext(percorso)
    return '%s-bozza-di-fattura%s' % (radice, estensione or '.xlsx')


def _apri(percorso):
    """Il file con le formule e quello coi valori in cache, o il messaggio del perché non si apre."""
    try:
        return openpyxl.load_workbook(percorso), openpyxl.load_workbook(percorso, data_only=True), None
    except FileNotFoundError:
        return None, None, 'il file non c\'è'
    except Exception as e:  # un file che openpyxl non apre: lo si dice con l'errore com'è
        return None, None, 'non è un .xlsx leggibile (%s)' % e


def controlla(dati, percorso, percorso_fattura=None):
    """Rilegge i file (gli atti e, se la fattura è decisa, la bozza di fattura) e li confronta con la catena attesa dal JSON.
    Restituisce i problemi, (foglio, cella, testo) con cella None per un foglio o un file che manca, e il numero di celle
    controllate."""
    atteso, attesi = disponi(dati)
    formule = {(ws.title, c.coordinate) for ws in atteso for row in ws.iter_rows() for c in row if c.data_type == 'f'}
    atti, cache_atti, errore = _apri(percorso)
    if errore:
        return [(os.path.basename(percorso), None, errore)], 0
    fattura = cache_fattura = None
    if atteso.fattura is not None:
        percorso_fattura = percorso_fattura or file_della_fattura(percorso)
        fattura, cache_fattura, errore = _apri(percorso_fattura)
        if errore:
            return [(os.path.basename(percorso_fattura), None, errore + ': è la bozza di fattura')], 0
    wb, cache = Libri(atti, fattura), Libri(cache_atti, cache_fattura)
    problemi, visti = [], set()

    def problema(foglio, cella, testo):
        if (foglio, cella, testo) not in visti:
            visti.add((foglio, cella, testo))
            problemi.append((foglio, cella, testo))

    presenti = []
    for nome in atteso.sheetnames:
        if nome in wb.sheetnames:
            presenti.append(nome)
        else:
            problema(nome, None, 'manca il foglio')
    ordine = lambda k: (atteso.sheetnames.index(k[0]),) + tuple(reversed(range_boundaries(k[1])[:2]))
    for foglio, cella in sorted(formule, key=ordine):
        if foglio not in presenti:
            continue
        c = wb[foglio][cella]
        if c.data_type != 'f':
            if c.value is None:
                problema(foglio, cella, 'è vuota, non una formula')
            elif isinstance(c.value, (int, float)) and not isinstance(c.value, bool):
                problema(foglio, cella, 'è un numero scritto (%s), non una formula' % _mostra(Decimal(str(c.value))))
            else:
                problema(foglio, cella, 'è un testo, non una formula')
    valutatore, valutate = Valutatore(wb), {}
    for foglio in presenti:
        for row in wb[foglio].iter_rows():
            for c in row:
                if c.data_type == 'f':
                    try:
                        valutate[(foglio, c.coordinate)] = valutatore.valore(foglio, c.coordinate)
                    except ErroreFormula as e:
                        problema(e.foglio, e.cella, e.testo)
    for (foglio, cella), valore_atteso in sorted(attesi.items(), key=lambda x: ordine(x[0])):
        if foglio not in presenti:
            continue
        c = wb[foglio][cella]
        if c.data_type == 'f':
            if (foglio, cella) not in valutate:
                continue
            v = valutate[(foglio, cella)]
        elif isinstance(c.value, (int, float)) and not isinstance(c.value, bool):
            v = Decimal(str(c.value))
        else:
            if (foglio, cella) not in formule:
                problema(foglio, cella, 'non ha un numero, il conto dal JSON dà %s' % _mostra(valore_atteso))
            continue
        if v != valore_atteso:
            problema(foglio, cella, 'vale %s, il conto dal JSON dà %s' % (_mostra(v), _mostra(valore_atteso)))
    for (foglio, cella), v in valutate.items():
        in_cache = cache[foglio][cella].value
        if isinstance(in_cache, (int, float)) and not isinstance(in_cache, bool):
            if abs(Decimal(str(in_cache)) - v) > Decimal('0.005'):
                problema(foglio, cella, 'il valore in cache è %s, la formula vale %s' % (_mostra(Decimal(str(in_cache))), _mostra(v)))
    return problemi, len(attesi)


# ── Il riepilogo e i comandi ───────────────────────────────────────────────────────────────────────────────────────────

def _scelta_in_chiaro(s):
    parti = [s['base']]
    if s['inversione']:
        parti.append('inversione contabile')
    else:
        parti.append('IVA %s' % percento(s['aliquota_testo']))
    if s['scissione']:
        parti.append('scissione dei pagamenti')
    return ', '.join(parti)


def _importi_in_chiaro(s, f):
    testo = 'imponibile %s; IVA %s; totale della %s %s; ' % (euro(f['imponibile']), euro(f['iva']), f['documento'], euro(f['totale']))
    if s['ritenuta_acconto']:
        # L'etichetta e il valore della riga della ritenuta d'acconto nel foglio Fattura, senza la norma.
        return testo + '%s %s; netto a pagare %s' % (
            ritenuta_acconto_in_chiaro(s['ritenuta_acconto'], f), euro(f['ritenuta_acconto']), euro(f['netto_a_pagare']))
    return testo + "da versare all'impresa %s" % euro(f['da_versare_all_impresa'])


def _fattura_json(s, f):
    return {'base': s['base'], 'aliquota': s['aliquota_testo'], 'inversione': s['inversione'], 'scissione': s['scissione'],
            **{k: v if k == 'documento' or v is None else stringa(v) for k, v in f.items()}}


def _somme_fuori_json(C, conto):
    """Il totale delle somme del periodo fuori dal corrispettivo (la chiave di prima) e l'elenco per somma."""
    return {'somme_fuori_campo_iva_del_periodo': stringa(conto['fuori_del_periodo']),
            'somme_fuori_dal_corrispettivo_del_periodo': [{'descrizione': a['descrizione'], 'importo': stringa(a['importo']),
                                                           'fonte': a['fonte']} for a in somme_fuori_del_periodo(C)]}


def _somme_fuori_in_chiaro(C):
    """Una riga per somma del periodo fuori dal corrispettivo, con l'etichetta e il valore della sua riga dopo il totale nel
    foglio Fattura."""
    return ['%s: %s' % (col_verso_dell_atto(a), euro(abs(a['importo']))) for a in somme_fuori_del_periodo(C)]


def veste_di(C, file):
    """Chi emette il file, per la proprietà PlintifyEmittente: l'azienda che usa Plintify («azienda») o un altro ruolo («altro»)."""
    dell_utente = 'atti' if C['prepara'] == 'direttore_dei_lavori' else 'fattura'
    return 'azienda' if file == dell_utente else 'altro'


def riepilogo(C, conto, fogli, percorso, celle, percorso_fattura=None):
    T, n = conto['totali'], C['sal']
    fuori = any(not a['nel_corrispettivo'] for a in C['altre'])

    def tre(k):
        return {'a_tutto_il_sal_precedente': stringa(T['prec'][k]), 'del_periodo': stringa(T['tot'][k] - T['prec'][k]),
                'a_tutto_il_sal': stringa(T['tot'][k])}
    dati = {'file': os.path.abspath(percorso), 'appalto': C['appalto'], 'sal': n, 'fogli': fogli,
            'lavori_soggetti_a_ribasso': tre('sogg') if C['ribasso'] else None, 'ribasso': tre('ribasso') if C['ribasso'] else None,
            'lavori_non_soggetti_a_ribasso': tre('non') if C['ribasso'] else None, 'lavori': tre('lavori'),
            'ritenuta': tre('ritenuta'), 'recupero_anticipazione': tre('recupero') if C['anticipazione'] else None,
            'corrispettivo_maturato': tre('corrispettivo'), **({'altre_somme': tre('altre')} if C['altre'] else {}),
            **(_somme_fuori_json(C, conto) if fuori else {}),
            'acconti_gia_corrisposti': stringa(conto['acconti']),
            'certificato': stringa(conto['certificato']),
            'fattura': _fattura_json(C['fattura'], conto['fattura']) if C['fattura'] else None, 'celle_controllate': celle}
    if C['fattura'] and C['fattura']['fattura_rettificata']:
        dati['fattura']['fattura_rettificata'] = C['fattura']['fattura_rettificata']
    dati['file_fattura'] = os.path.abspath(percorso_fattura) if percorso_fattura else None
    righe = ['Scritto: %s (gli atti del direttore dei lavori%s)' % (dati['file'], '' if C['prepara'] == 'direttore_dei_lavori'
                                                                     else ", bozza predisposta dall'impresa")]
    if percorso_fattura:
        righe.append("Scritto: %s (la bozza di fattura dell'impresa)" % dati['file_fattura'])
    righe.append('SAL n. %d, appalto %s; fogli: %s' % (n, C['appalto'], ', '.join(fogli)))
    if C['ribasso']:
        righe += ['Lavori soggetti a ribasso a tutto il SAL n. %d: %s' % (n, euro(T['tot']['sogg'])),
                  "Ribasso d'asta %s: %s" % (percento(C['ribasso']['testo']), euro(T['tot']['ribasso'])),
                  'Lavori non soggetti a ribasso a tutto il SAL n. %d: %s' % (n, euro(T['tot']['non']))]
    righe.append('%s a tutto il SAL n. %d: %s (a tutto il SAL precedente %s; del periodo %s)' % (
        'Importo netto dei lavori' if C['ribasso'] else 'Importo dei lavori', n, euro(T['tot']['lavori']),
        euro(T['prec']['lavori']), euro(T['tot']['lavori'] - T['prec']['lavori'])))
    righe.append('Ritenuta a garanzia %s: %s' % (percento(C['ritenuta']['testo']), euro(T['tot']['ritenuta'])))
    if C['anticipazione']:
        righe.append("Recupero dell'anticipazione %s: %s" % (percento(C['anticipazione']['testo']), euro(T['tot']['recupero'])))
    righe.append('Corrispettivo maturato: %s' % euro(T['tot']['corrispettivo']))
    if C['altre']:
        righe.append('Altre somme a tutto il SAL n. %d: %s (a tutto il SAL precedente %s; del periodo %s)' % (
            n, euro(T['tot']['altre']), euro(T['prec']['altre']), euro(T['tot']['altre'] - T['prec']['altre'])))
    righe += _somme_fuori_in_chiaro(C)
    righe += ['Acconti già corrisposti: %s' % euro(conto['acconti']),
              'Certificato di pagamento n. %d (netto, oltre IVA): %s' % (n, euro(conto['certificato']))]
    if C['fattura']:
        righe.append('%s (%s): %s' % (conto['fattura']['documento'].capitalize(), _scelta_in_chiaro(C['fattura']),
                                      _importi_in_chiaro(C['fattura'], conto['fattura'])))
        if C['fattura']['fattura_rettificata']:
            righe.append(fattura_rettificata_in_chiaro(C['fattura']['fattura_rettificata']))
    else:
        righe.append('Nessun foglio Fattura: la fattura non è decisa (gli importi di ogni scelta li dà «sal.py opzioni»).')
    righe.append('Controllo: le formule del file, valutate, coincidono col conto fatto dal JSON (%d celle).' % celle)
    return dati, '\n'.join(righe)


def _leggi_json(percorso):
    try:
        with open(percorso, encoding='utf-8') as f:
            return json.load(f)
    except json.JSONDecodeError as e:
        raise ErroreIngresso(['%s: non è JSON (%s)' % (percorso, e)])
    except OSError as e:
        raise ErroreIngresso(['%s: non si legge (%s)' % (percorso, e.strerror)])


def _errori(errori, dopo):
    return 'Contabilità non valida: %d %s%s.\n%s' % (
        len(errori), 'errore' if len(errori) == 1 else 'errori', dopo, '\n'.join('- ' + e for e in errori))


def main(argv=None):
    ap = argparse.ArgumentParser(prog='sal.py', description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest='comando', required=True)
    sc = sub.add_parser('scrivi')
    sc.add_argument('contabilita')
    sc.add_argument('uscita')
    op = sub.add_parser('opzioni')
    op.add_argument('contabilita')
    co = sub.add_parser('controlla')
    co.add_argument('contabilita')
    co.add_argument('file')
    for p in (sc, co):
        p.add_argument('--fattura', help='il file della bozza di fattura (di norma accanto, «<nome>-bozza-di-fattura.xlsx»)')
    for p in (sc, op, co):
        p.add_argument('--json', action='store_true')
    a = ap.parse_args(argv)
    try:
        dati = _leggi_json(a.contabilita)
        C = contabilita(dati)
        conto = conta(dati)
        # Il foglio Fattura chiede la fattura rettificata di una nota di credito: a chi scrive il file e a chi lo rilegge, non a opzioni.
        wb = disponi(dati)[0] if a.comando in ('scrivi', 'controlla') else None
    except ErroreIngresso as e:
        print(_errori(e.args[0], ', nessun file scritto' if a.comando == 'scrivi' else ''))
        return 1

    if a.comando == 'opzioni':
        # Le somme del periodo fuori dal corrispettivo, come nel riepilogo di scrivi: spiegano perché si versa più o meno del totale.
        fuori = any(not s['nel_corrispettivo'] for s in C['altre'])
        if a.json:
            print(json.dumps([{'etichetta': s['etichetta'], **_fattura_json(s, f),
                               **(_somme_fuori_json(C, conto) if fuori else {})}
                              for s, f in zip(C['opzioni'], conto['opzioni'])], ensure_ascii=False, indent=1))
        elif not C['opzioni']:
            print('Nessuna opzione: opzioni_fattura è vuoto.')
        else:
            for riga in _somme_fuori_in_chiaro(C):
                print(riga)
            for s, f in zip(C['opzioni'], conto['opzioni']):
                print('%s: %s' % (s['etichetta'], _importi_in_chiaro(s, f)))
        return 0

    if a.comando == 'controlla':
        problemi, celle = controlla(dati, a.file, a.fattura)
        if a.json:
            print(json.dumps({'ok': not problemi, 'celle_controllate': celle,
                              'problemi': [{'foglio': f, 'cella': c, 'problema': t} for f, c, t in problemi]},
                             ensure_ascii=False, indent=1))
        elif problemi:
            print('Il file non torna: %d problemi.' % len(problemi))
            for f, c, t in problemi:
                print('- %s: %s' % ('%s!%s' % (f, c) if c else f, t))
        else:
            print('Il file torna: %d celle controllate col conto dal JSON; nessun numero scritto al posto di una formula.' % celle)
        return 1 if problemi else 0

    # I file prendono il nome chiesto solo se tornano col conto: un file sbagliato non resta pronto da consegnare.
    uscite = [(wb.atti, a.uscita, veste_di(C, 'atti'))]
    if wb.fattura is not None:
        uscite.append((wb.fattura, a.fattura or file_della_fattura(a.uscita), veste_di(C, 'fattura')))
    prove = []
    for libro, uscita, emittente in uscite:
        cartella, nome = os.path.split(os.path.abspath(uscita))
        prova = os.path.join(cartella, '.%s.in-prova.xlsx' % nome)
        pronto_per_salvare(libro)
        del_marchio = stile.Marchio.dalle_carte()
        stile.scrivi_il_pie(libro, del_marchio if emittente == 'azienda' else del_marchio.senza_logo())
        libro.save(prova)
        # Chi emette il file lo dice il file (proprietà PlintifyEmittente): l'applicazione all'uscita mette o no i dati dell'azienda.
        stile._scrivi_proprieta(prova, {'PlintifyEmittente': emittente, 'PlintifyPdfA': 'false'}, False)
        stile.ricalcola_o_avvisa(prova, nome)   # e lo dice col nome del file consegnato se non riesce; il risultato accanto a ogni formula: senza, le anteprime mostrano le celle vuote
        prove.append(prova)
    try:
        problemi, celle = controlla(dati, prove[0], prove[1] if len(prove) > 1 else None)
        if problemi:
            print('Errore dello script: il file non torna col conto fatto dal JSON, e non è stato scritto (%s):'
                  % ', '.join(os.path.abspath(u) for _, u, _ in uscite))
            for f, c, t in problemi:
                print('- %s: %s' % ('%s!%s' % (f, c) if c else f, t))
            return 2
        for prova, (_, uscita, _) in zip(prove, uscite):
            os.replace(prova, uscita)
    finally:
        for prova in prove:
            if os.path.exists(prova):
                os.remove(prova)
    riassunto, testo = riepilogo(C, conta(dati), wb.sheetnames, a.uscita, celle,
                                 uscite[1][1] if len(uscite) > 1 else None)
    print(json.dumps(riassunto, ensure_ascii=False, indent=1) if a.json else testo)
    return 0


if __name__ == '__main__':
    sys.exit(main())
