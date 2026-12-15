#!/usr/bin/env python3
"""L'analisi dei nuovi prezzi e la bozza del verbale di concordamento, in un .xlsx con le formule.

    python3 nuovi_prezzi.py scrivi <analisi.json> <uscita.xlsx>
    python3 nuovi_prezzi.py controlla <file.xlsx>

`scrivi` legge il JSON delle analisi e scrive il .xlsx: un foglio per nuovo prezzo (col codice come nome), il foglio «Prezzi
elementari» (ogni risorsa una volta, con la sua fonte) e il foglio «Verbale». Poi rilegge il file, rifà i conti con Decimal dalle celle
scritte e stampa il riepilogo. `controlla` rilegge un file già ricalcolato (recalc.py della skill xlsx, o dopo una modifica
dell'utente): stessi conti e stesso riepilogo, più le celle d'errore e ogni formula il cui valore non è quello rifatto con Decimal.

Chi prepara il file lo dice «prepara»: {"chi": "impresa" o "direttore_dei_lavori", "fonte": …}, con la risposta dell'utente alla
domanda del marchio o la carta che lo dice. Il verbale e le analisi sono del direttore dei lavori: se li prepara l'impresa (anche
senza la chiave) escono senza il suo logo, con in testa «Bozza predisposta dall'impresa per la Direzione dei lavori»; se li prepara
lo studio che fa da direttore dei lavori, col suo logo.

Le formule: importo = ROUND(quantità × prezzo elementare); costo diretto = somma degli importi; spese generali = ROUND(costo diretto ×
percentuale); utile = ROUND((costo diretto + spese generali) × percentuale); prezzo = costo diretto + spese generali + utile; prezzo
dopo il ribasso = ROUND(prezzo × (1 − ribasso)). ROUND ai decimali dell'arrotondamento dichiarato nel foglio, a ogni passo.
Col criterio a il prezzo è la somma degli importi delle voci
del prezzario, senza spese generali e utile aggiunti. Un elemento senza prezzo o senza quantità dà «da definire» per formula
fino al verbale (IF e ISNUMBER), mai 0 né un errore. Solo libreria standard e openpyxl, più lo skill «stile» accanto a questo.

La grafica è quella dei documenti di Plintify (approvata il 22/11): testata come il computo (logo nel primo foglio, tipo a
destra, lavoro, dati), stampa verticale in una pagina di larghezza, colonne di lavoro dopo quelle in stampa. Nel foglio d'analisi gli
elementi stanno sotto il loro gruppo (A costo diretto, B spese generali, C utile, poi il riquadro del prezzo unitario).

Il prezzo elementare è alla data dell'offerta. «data» è la data del prezzo della fonte, o null se la fonte non la dice: il file
scrive «non indicata dalla fonte» e il prezzo è «da definire» fino alla risposta dell'utente, scritta come riporto. Due date sono la
stessa se una è l'inizio dell'altra («2024» e «2024-09»). Un prezzo della fonte con una data diversa da quella dell'offerta e senza
«riporto» dà «da definire» per formula fino al verbale e va nella domanda di fine lavoro. Se la fonte dice come riportarlo, il
riporto è {"fattore": …, "motivo": …, "da": "fonte", "riferimento": …}, con in «riferimento» la carta e la pagina dove lo dice. La
risposta dell'utente si scrive come riporto {"fattore": …, "motivo": "scelta dell'utente: …", "da": "utente", "parole": …}, fattore 1
se sceglie di usare quel prezzo così com'è o il fattore che dà lui, con in «parole» le sue parole esatte in chat, intere: la sua
risposta alla domanda o un suo messaggio che dice cosa fare di quel prezzo senza data o con un'altra data. La cifra che l'utente
detta è il prezzo, non la scelta sulla data, anche quando nomina l'offerta. Un riporto senza «da» non si scrive: se né la fonte né
l'utente l'hanno detto, «riporto» è null. Il file scrive chi ha deciso il riporto e la citazione (colonne M e N dei prezzi elementari,
colonna «Riporti» del verbale).
"""
import argparse
import datetime
import json
import os
import re
import sys
from decimal import ROUND_HALF_UP, Decimal

import openpyxl
from openpyxl.cell.cell import ERROR_CODES
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

# La veste viene dallo skill «stile» (colori, logo e riga del piano dell'azienda), che sta accanto a questo skill.
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', 'stile', 'scripts')))
import stile  # noqa: E402

DA_DEFINIRE = 'da definire'
PREZZI_ELEMENTARI = 'Prezzi elementari'
VERBALE = 'Verbale'
TITOLO_ANALISI = 'Analisi del nuovo prezzo'
TITOLO_VERBALE = 'Verbale di concordamento dei nuovi prezzi'
# Chi prepara il file (come in sal.py): il verbale e le analisi sono del direttore dei lavori. L'impresa che li prepara per lui li manda
# senza il suo logo e con questa riga in testa; lo studio che fa da direttore dei lavori li emette a suo nome, col logo.
CHI_PREPARA = ('impresa', 'direttore_dei_lavori')
BOZZA_DELL_IMPRESA = "Bozza predisposta dall'impresa per la Direzione dei lavori"
FIRME = ('Il direttore dei lavori', "L'esecutore", 'Il responsabile unico del progetto (RUP)')
CRITERI = {
    'a': 'desunto dai prezzari (D.Lgs. 36/2023, Allegato II.14, art. 5 c. 7, lett. a)',
    'b': "nuova analisi sui prezzi elementari alla data dell'offerta (D.Lgs. 36/2023, Allegato II.14, art. 5 c. 7, lett. b)",
}
# Le colonne del foglio «Prezzi elementari» e delle analisi.
# Le colonne in stampa vengono prima (A:J), quelle di lavoro dopo (K:N): in Excel sì, in stampa no (grafica di stampa).
COLONNE_PE = ('N.', 'Tipo', 'Descrizione', 'U.M.', 'Fonte', 'Codice o carta e pagina', 'Data', 'Prezzo della fonte €', 'Riporto',
              'Prezzo elementare €', 'Comprende', 'Motivo del riporto', 'Riporto deciso da',
              "Riferimento del riporto o parole dell'utente")
# Le colonne di un foglio d'analisi: B (il tipo) è nascosta, perché gli elementi stanno sotto il loro gruppo; I è di lavoro.
COLONNE_NP = ('N.', 'Tipo', 'Codice', 'Descrizione', 'U.M.', 'Quantità', 'Costo €', 'Importo €', 'Base della quantità e fonti')
# I passi del calcolo, con la loro lettera (A, B, C come nell'analisi del progettista), a destra accanto alle cifre.
ET_COSTO = 'Costo diretto'
ET_SG = 'Spese generali'
ET_CON_SG = 'Costo più spese generali'
ET_UTILE = "Utile d'impresa"
ET_RIBASSO = "Ribasso d'asta"
ET_PREZZO = 'Prezzo unitario'
ET_DOPO = 'Prezzo ribassato'
LAVORO_NEL_FILE = 'Colonne di lavoro: in Excel sì, in stampa no'
# La base di una quantità per unità di lavoro: la sua fonte, o senza fonte il valore usuale del mestiere come ipotesi dichiarata, col
# marcatore delle ipotesi del computo («IPOTESI, valore plausibile»).
TIPI_DI_BASE = ('fonte', 'ipotesi')
IPOTESI = 'IPOTESI, valore plausibile: '
DI_CUI_PER_IPOTESI = 'Di cui per quantità per ipotesi'
QUOTA = '0.0%'
# Il nome di un foglio di Excel: niente di questi caratteri, al più 31 caratteri.
VIETATI_NEL_FOGLIO = set('[]:*?/\\')
DATA = re.compile(r'^\d{4}(-\d{2}(-\d{2})?)?$')
DATA_NON_INDICATA = 'non indicata dalla fonte'
MANCA_PER_IL_PREZZO = {
    'fonte': "un prezzo della fonte ha la sua fonte (se non c'è, il prezzo della fonte è null)",
    'riferimento': 'scrivi il codice della voce, o la carta e la pagina',
    'comprende': 'scrivi ciò che il prezzo della fonte comprende, come lo dice la fonte',
}
DENARO = '#,##0.00'
# Chi ha deciso il riporto: la fonte, col riferimento alla carta e alla pagina dove dice come riportare, o l'utente, con le sue parole.
CHI_DECIDE_IL_RIPORTO = ('fonte', 'utente')
CHI_HA_DECISO = ('scrivi chi l\'ha deciso: «da» "fonte" con «riferimento» (la carta e la pagina dove la fonte dice come riportare il '
                 'prezzo), o «da» "utente" con «parole» (le parole esatte dell\'utente in chat: la sua '
                 'risposta alla domanda o un suo messaggio che dice cosa fare di quel prezzo senza data o con un\'altra data; la cifra '
                 'che l\'utente detta è il prezzo, non questa scelta, anche quando nomina l\'offerta); se né la fonte né '
                 'l\'utente l\'hanno detto, «riporto» è null e il prezzo resta «%s» per la domanda di fine lavoro' % DA_DEFINIRE)
CHI_HA_DECISO_NEL_FILE = ('scrivi fonte (e in N la carta e la pagina dove la fonte dice come riportare il prezzo) o utente (e in N le '
                          'parole esatte dell\'utente in chat); se nessuno dei due l\'ha detto, I è vuota e il prezzo elementare resta «%s».'
                          % DA_DEFINIRE)


class ErroreAnalisi(Exception):
    pass


# ── Il JSON delle analisi ───────────────────────────────────────────────────────────────────────────────────────────────

def _testo(obj, campo, dove, motivo=None):
    v = obj.get(campo)
    if v is None or (isinstance(v, str) and not v.strip()):
        raise ErroreAnalisi('%s«%s» manca%s.' % (dove, campo, ': ' + motivo if motivo else ''))
    if not isinstance(v, str):
        raise ErroreAnalisi('%s«%s» è «%s»: scrivi un testo.' % (dove, campo, v))
    return v


def _testo_o_null(obj, campo, dove):
    v = obj.get(campo)
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    return _testo(obj, campo, dove)


def _numero(obj, campo, dove, nullo=False):
    v = obj.get(campo)
    if v is None:
        if nullo:
            return None
        raise ErroreAnalisi('%s«%s» manca: scrivi un numero.' % (dove, campo))
    if isinstance(v, bool) or not isinstance(v, (int, Decimal)):
        raise ErroreAnalisi('%s«%s» è «%s»: scrivi un numero JSON, col punto per i decimali.' % (dove, campo, v))
    return Decimal(v)


def _parti_della_data(testo):
    """Le parti di una data ISO 8601 a precisione ridotta (AAAA, AAAA-MM, AAAA-MM-GG), o None se non lo è."""
    if not isinstance(testo, str) or not DATA.match(testo):
        return None
    parti = tuple(int(p) for p in testo.split('-'))
    try:
        datetime.date(parti[0], parti[1] if len(parti) > 1 else 1, parti[2] if len(parti) > 2 else 1)
    except ValueError:
        return None
    return parti


def _stessa_data(data, offerta):
    """Due date ISO a precisione ridotta indicano lo stesso periodo, o uno dentro l'altro, se una è l'inizio dell'altra («2024» e
    «2024-09»); altrimenti, o se una delle due non è una data, sono date diverse."""
    parti, dell_offerta = _parti_della_data(data), _parti_della_data(offerta)
    return parti is not None and dell_offerta is not None and parti[:len(dell_offerta)] == dell_offerta[:len(parti)]


def _data(obj, campo, dove, motivo=None):
    v = _testo(obj, campo, dove, motivo)
    if _parti_della_data(v) is None:
        raise ErroreAnalisi('%s«%s» è «%s»: scrivi la data come AAAA, AAAA-MM o AAAA-MM-GG.' % (dove, campo, v))
    return v


def _percentuale(np, campo, dove, nullo=False):
    v = np.get(campo)
    if v is None and nullo:
        return None
    if not isinstance(v, dict):
        raise ErroreAnalisi('%s«%s» manca: scrivi {"percentuale": …, "fonte": …}.' % (dove, campo))
    dentro = '%s, %s: ' % (dove[:-2], campo)
    return {'percentuale': _numero(v, 'percentuale', dentro), 'fonte': _testo(v, 'fonte', dentro)}


def _elemento(e, dove):
    if not isinstance(e, dict):
        raise ErroreAnalisi('%sscrivi l\'elemento come oggetto JSON.' % dove)
    el = {'tipo': _testo(e, 'tipo', dove), 'descrizione': _testo(e, 'descrizione', dove), 'um': _testo(e, 'um', dove),
          'quantita': _numero(e, 'quantita', dove, nullo=True), 'prezzo_fonte': _numero(e, 'prezzo_fonte', dove, nullo=True)}
    base = e.get('base_quantita')
    if base is None and el['quantita'] is None:
        el['base'], el['per_ipotesi'] = None, False
    elif isinstance(base, dict):
        dentro = '%s, base_quantita: ' % dove[:-2]
        tipo = _testo(base, 'tipo', dentro)
        if tipo not in TIPI_DI_BASE:
            raise ErroreAnalisi('%s«tipo» è «%s»: scrivi fonte o ipotesi.' % (dentro, tipo))
        testo = _testo(base, 'testo', dentro)
        el['per_ipotesi'] = tipo == 'ipotesi'
        # Il marcatore sta una volta sola nella cella, anche se il testo lo porta già.
        if el['per_ipotesi'] and testo.startswith(IPOTESI.rstrip()):
            testo = testo[len(IPOTESI.rstrip()):].lstrip()
            if not testo:
                raise ErroreAnalisi('%s«testo» manca.' % dentro)
        el['base'] = IPOTESI + testo if el['per_ipotesi'] else testo
    else:
        raise ErroreAnalisi('%s«base_quantita» %s: una quantità per unità di lavoro ha la sua base, scrivi {"tipo": "fonte" o "ipotesi", '
                            '"testo": …} (se la quantità è da definire, «quantita» è null).'
                            % (dove, 'manca' if base is None else 'è «%s»' % base))
    for campo in ('fonte', 'riferimento', 'comprende'):
        el[campo] = (_testo(e, campo, dove, MANCA_PER_IL_PREZZO[campo]) if el['prezzo_fonte'] is not None
                     else _testo_o_null(e, campo, dove))
    # La data che la fonte non dice (un preventivo senza data) è null, col prezzo o senza.
    el['data'] = _data(e, 'data', dove) if _testo_o_null(e, 'data', dove) else None
    riporto = e.get('riporto')
    if riporto is None:
        el['fattore'] = el['motivo'] = el['da'] = el['riferimento_del_riporto'] = el['parole'] = None
    elif isinstance(riporto, dict):
        dentro = '%s, riporto: ' % dove[:-2]
        el['fattore'] = _numero(riporto, 'fattore', dentro)
        el['motivo'] = _testo(riporto, 'motivo', dentro)
        el['da'] = _testo(riporto, 'da', dentro, CHI_HA_DECISO)
        if el['da'] not in CHI_DECIDE_IL_RIPORTO:
            raise ErroreAnalisi('%s«da» è «%s»: %s.' % (dentro, el['da'], CHI_HA_DECISO))
        if el['da'] == 'fonte':
            if _testo_o_null(riporto, 'parole', dentro) is not None:
                raise ErroreAnalisi('%scol riporto dalla fonte («da» "fonte") non si scrivono «parole»: la citazione è il «riferimento», la '
                                    'carta e la pagina dove la fonte dice come riportare il prezzo; se l\'ha deciso l\'utente, scrivi «da» '
                                    '"utente" con le sue «parole».' % dentro)
            el['riferimento_del_riporto'] = _testo(riporto, 'riferimento', dentro, 'col riporto dalla fonte scrivi la carta e la pagina '
                                                                                    'dove la fonte dice come riportare il prezzo')
            el['parole'] = None
        else:
            if _testo_o_null(riporto, 'riferimento', dentro) is not None:
                raise ErroreAnalisi('%scol riporto deciso dall\'utente («da» "utente") non si scrive «riferimento»: la citazione sono le '
                                    '«parole» esatte dell\'utente in chat; se lo dice la fonte, scrivi «da» "fonte" col suo «riferimento».'
                                    % dentro)
            el['parole'] = _testo(riporto, 'parole', dentro, 'col riporto deciso dall\'utente scrivi le sue parole esatte in chat, intere')
            el['riferimento_del_riporto'] = None
    else:
        raise ErroreAnalisi('%s«riporto» è «%s»: scrivi null, o {"fattore": …, "motivo": …, "da": "fonte", "riferimento": …}, o '
                            '{"fattore": …, "motivo": …, "da": "utente", "parole": …}.' % (dove, riporto))
    return el


def _nome_del_foglio(codice):
    if any(c in VIETATI_NEL_FOGLIO for c in codice) or len(codice) > 31 or codice.startswith("'") or codice.endswith("'"):
        raise ErroreAnalisi('il codice «%s» è il nome del suo foglio, e un foglio di Excel non ha nel nome i caratteri [ ] : * ? / \\ '
                            'né più di 31 caratteri: scrivi il codice senza.' % codice)
    if codice.lower() in (PREZZI_ELEMENTARI.lower(), VERBALE.lower()):
        raise ErroreAnalisi('il codice «%s» è il nome di un foglio dello script: scrivi un altro codice.' % codice)
    return codice


def _prepara(dati):
    """Chi prepara il file: «impresa» (anche senza la chiave: il verso che non mette un logo sull'atto di un altro) o
    «direttore_dei_lavori», con la fonte (la risposta dell'utente alla domanda del marchio, o la carta che lo dice)."""
    p = dati.get('prepara')
    if p is None:
        return 'impresa'
    if not isinstance(p, dict) or set(p) - {'chi', 'fonte'}:
        raise ErroreAnalisi('«prepara» è {"chi": "impresa" o "direttore_dei_lavori", "fonte": …}.')
    if p.get('chi') not in CHI_PREPARA:
        raise ErroreAnalisi('«prepara», «chi» è «%s»: scrivi «impresa» o «direttore_dei_lavori».' % p.get('chi'))
    if not isinstance(p.get('fonte'), str) or not p['fonte'].strip():
        raise ErroreAnalisi('«prepara»: manca la fonte (la risposta dell\'utente o la carta che dice chi prepara il verbale).')
    return p['chi']


def analisi_dal_json(dati):
    """Il JSON delle analisi controllato: ogni campo che manca o è sbagliato è un ErroreAnalisi che dice cosa correggere."""
    if not isinstance(dati, dict):
        raise ErroreAnalisi('scrivi il JSON come oggetto, con «lavoro», «data_offerta» e «nuovi_prezzi».')
    analisi = {'lavoro': _testo(dati, 'lavoro', ''), 'data_offerta': _data(dati, 'data_offerta', ''), 'prepara': _prepara(dati)}
    nps = dati.get('nuovi_prezzi')
    if not isinstance(nps, list):
        raise ErroreAnalisi('«nuovi_prezzi» manca: scrivi la lista dei nuovi prezzi.')
    if not nps:
        raise ErroreAnalisi('«nuovi_prezzi» è vuoto: serve almeno un nuovo prezzo.')
    analisi['nuovi_prezzi'] = []
    codici = set()
    for i, np in enumerate(nps, start=1):
        if not isinstance(np, dict):
            raise ErroreAnalisi('nuovo prezzo %d: scrivilo come oggetto JSON.' % i)
        codice = _nome_del_foglio(_testo(np, 'codice', 'nuovo prezzo %d: ' % i))
        if codice.lower() in codici:
            raise ErroreAnalisi('il codice «%s» è di due nuovi prezzi: ogni nuovo prezzo ha il suo.' % codice)
        codici.add(codice.lower())
        dove = '%s: ' % codice
        criterio = _testo(np, 'criterio', dove)
        if criterio not in CRITERI:
            raise ErroreAnalisi('%s«criterio» è «%s»: scrivi a o b (Allegato II.14, art. 5 c. 7).' % (dove, criterio))
        decimali = np.get('arrotondamento')
        if isinstance(decimali, bool) or not isinstance(decimali, int) or decimali < 0:
            raise ErroreAnalisi('%s«arrotondamento» è «%s»: scrivi il numero dei decimali (2 per il centesimo).' % (dove, decimali))
        elementi = np.get('elementi')
        if not isinstance(elementi, list):
            raise ErroreAnalisi('%s«elementi» manca: scrivi la lista degli elementi.' % dove)
        if not elementi:
            raise ErroreAnalisi('%s«elementi» è vuoto: serve almeno un elemento.' % dove)
        if criterio == 'a':
            for campo in ('spese_generali', 'utile'):
                if np.get(campo) is not None:
                    raise ErroreAnalisi('%scol criterio a il prezzo è quello della voce del prezzario e il foglio non aggiunge spese '
                                        'generali e utile: scrivi «%s» null; se li aggiungi a un costo è una nuova analisi, criterio b.'
                                        % (dove, campo))
            spese_generali = utile = None
        else:
            spese_generali, utile = _percentuale(np, 'spese_generali', dove), _percentuale(np, 'utile', dove)
        analisi['nuovi_prezzi'].append({
            'codice': codice, 'descrizione': _testo(np, 'descrizione', dove), 'um': _testo(np, 'um', dove), 'criterio': criterio,
            'spese_generali': spese_generali, 'utile': utile,
            'ribasso': _percentuale(np, 'ribasso', dove, nullo=True), 'arrotondamento': decimali,
            'elementi': [_elemento(e, '%s, elemento %d: ' % (codice, j)) for j, e in enumerate(elementi, start=1)],
        })
    return analisi


# ── Scrittura ───────────────────────────────────────────────────────────────────────────────────────────────────────────

def _foglio(nome):
    return "'%s'!" % nome.replace("'", "''")


def _chiave(el):
    """Una risorsa è la stessa in due analisi se tutti i suoi dati sono uguali, quantità a parte."""
    return tuple(el[k] for k in ('tipo', 'descrizione', 'um', 'fonte', 'riferimento', 'data', 'comprende', 'prezzo_fonte', 'fattore',
                                 'motivo', 'da', 'riferimento_del_riporto', 'parole'))


def _citazione_del_riporto(el):
    """La citazione di chi ha deciso il riporto: il riferimento della fonte o le parole dell'utente, intere."""
    return el['parole'] if el['da'] == 'utente' else el['riferimento_del_riporto']


def _virgola(d):
    """Un numero come si scrive nel verbale, con la virgola per i decimali."""
    return format(d.normalize(), 'f').replace('.', ',')


class _Veste:
    """La grafica dei documenti di Plintify (approvata il 22/11) coi colori, il logo e la riga del
    piano dello skill «stile»: testata come il computo, testata delle colonne celeste, fasce chiare, riquadro del prezzo."""
    GRANDE, PIU = stile.GRANDE, stile.PIU

    def __init__(self, marchio, nota=None):
        self.m, self.c, self.nota = marchio, marchio.colori, nota
        self.primo = True

    def corpo(self, punti):
        return round((punti + self.PIU) * self.GRANDE * 2) / 2

    def font(self, punti=9, grassetto=False, colore=None):
        return Font(name=stile.F, size=self.corpo(punti), bold=grassetto, color=colore or self.c.INK)

    def fondo(self, ws, r, da, a, colore):
        for col in range(da, a + 1):
            ws.cell(r, col).fill = PatternFill('solid', fgColor=colore)

    def filo(self, ws, r, da, a, colore=None):
        for col in range(da, a + 1):
            ws.cell(r, col).border = Border(bottom=Side(style='thin', color=colore or self.c.LINE2))

    def alto(self, ws, r, punti):
        ws.row_dimensions[r].height = round(punti * self.GRANDE, 1)

    def scrivi(self, ws, r, col, valore, punti=9, grassetto=False, colore=None, oriz='left', a_capo=False, rientro=0, formato=None):
        # Come nel computo: il grassetto solo sul titolo del lavoro (e sulla cifra del riquadro, scritta a parte); il margine
        # dentro ogni colonna, a destra e a sinistra (a destra lo stampa margine_a_destra, al salvataggio)
        c = ws.cell(r, col, valore)
        c.font = self.font(punti, grassetto and punti >= 11, colore)
        c.alignment = Alignment(vertical='center', horizontal=oriz, wrap_text=a_capo, indent=max(rientro, 0 if oriz == 'center' else 1))
        if formato:
            c.number_format = formato
        return c

    def testata(self, ws, larghezze, stampa, tipo, titolo, dati):
        """Le righe 1-3 (logo nel primo foglio, il tipo a destra, il titolo, i dati) e la riga 4 delle colonne; `stampa` è il numero
        delle colonne in stampa, le altre sono di lavoro."""
        ws.sheet_view.showGridLines = False
        for i, w in enumerate(larghezze, 1):
            ws.column_dimensions[L(i)].width = round(w * self.GRANDE, 1)
        alto = round(24 * self.GRANDE)
        if self.primo and self.m.logo:
            from openpyxl.drawing.image import Image as XLImage
            from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
            from openpyxl.drawing.xdr import XDRPositiveSize2D
            im = XLImage(self.m.logo)
            im.width, im.height = round(im.width * alto / im.height), alto
            im.anchor = OneCellAnchor(_from=AnchorMarker(col=0, colOff=7 * stile.EMU, row=0, rowOff=0),
                                      ext=XDRPositiveSize2D(im.width * stile.EMU, im.height * stile.EMU))
            ws.add_image(im)
        self.primo = False
        ws.row_dimensions[1].height = round(alto * 0.75, 1)
        ws.merge_cells(start_row=1, start_column=stampa - 3, end_row=1, end_column=stampa)
        self.scrivi(ws, 1, stampa - 3, tipo, 8.5, True, oriz='right')
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=stampa)
        c = self.scrivi(ws, 2, 1, titolo, 11, True, a_capo=True, rientro=1)
        c.alignment = Alignment(vertical='bottom', horizontal='left', wrap_text=True, indent=1)
        larga = sum(larghezze[:stampa])
        ws.row_dimensions[2].height = round(max(28, stile.righe_del_testo(titolo, larga * self.GRANDE, self.corpo(11), True, 10)
                                                 * stile.interlinea(self.corpo(11)) / self.GRANDE + 14) * self.GRANDE, 1)
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=stampa)
        testo = '   ·   '.join(d for d in list(dati) + [self.nota] if d)
        c = self.scrivi(ws, 3, 1, testo, 8.5, colore=self.c.MUT, a_capo=True, rientro=1)
        c.alignment = Alignment(vertical='top', horizontal='left', wrap_text=True, indent=1)
        ws.row_dimensions[3].height = round((stile.righe_del_testo(testo, larga * self.GRANDE, self.corpo(8.5), False, 10)
                                             * stile.interlinea(self.corpo(8.5)) / self.GRANDE + 16) * self.GRANDE, 1)
        ws.freeze_panes = 'A5'
        ws.print_title_rows = '4:4'
        ws.page_setup.paperSize = 9
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        stile.margini(ws)
        ws.print_options.horizontalCentered = True
        if len(larghezze) > stampa:
            self.scrivi(ws, 3, stampa + 1, LAVORO_NEL_FILE, 7.5, True, '7A5A00', rientro=1)
        # il ruolo delle righe, per l'editor (come i fogli fatti con stile.foglio): la testata e la riga delle colonne
        for r, ruolo in ((1, 'tipo'), (2, 'titolo'), (3, 'dati'), (4, 'colonne')):
            stile.segna_il_ruolo(ws, r, ruolo)

    def colonne(self, ws, nomi, allinea, stampa):
        for i, (nome, a) in enumerate(zip(nomi, allinea), 1):
            lavoro = i > stampa
            c = self.scrivi(ws, 4, i, nome, 7.5, True, self.c.MUT if lavoro else self.c.INK2, {'l': 'left', 'r': 'right', 'c': 'center'}[a],
                            a_capo=True, rientro=1 if a == 'l' else 0)
            c.fill = PatternFill('solid', fgColor='FFF8E1' if lavoro else self.c.SOFT)
        self.alto(ws, 4, 30)
        for i, nome in enumerate(nomi, 1):
            self.altezza_del_testo(ws, 4, i, nome, 7.5, rientro=10, minimo=30, grassetto=True)

    def altezza_del_testo(self, ws, r, col, testo, punti, larghezza=None, rientro=0, minimo=22, grassetto=False, aria=False):
        """Alza la riga quanto serve al testo; con aria, ARIA sopra e sotto il testo, come le voci del computo."""
        larga = larghezza if larghezza is not None else (ws.column_dimensions[L(col)].width or 8.43) / self.GRANDE
        n = stile.righe_del_testo(str(testo or ''), larga * self.GRANDE, self.corpo(punti), grassetto, rientro or 10)
        h = max(minimo, n * stile.interlinea(self.corpo(punti)) / self.GRANDE + 10)
        if aria:
            h = max(n * stile.interlinea(self.corpo(punti)), stile.interlinea(self.corpo(9))) / self.GRANDE + 2 * stile.ARIA / self.GRANDE
        if (ws.row_dimensions[r].height or 0) < h * self.GRANDE:
            self.alto(ws, r, h)

    def riga_del_piano(self, ws):
        if self.m.riga:
            r = ws.max_row + 2
            stile.segna_il_ruolo(ws, r - 1, 'aria')
            self.scrivi(ws, r, 1, self.m.riga, 7.5, colore=self.c.FAINT, rientro=1).alignment = Alignment(vertical='bottom', indent=1)
            self.alto(ws, r, 30)
            stile.fuori_dalla_stampa(ws, r)   # in stampa la riga la porta solo il piè di pagina
            stile.segna_il_ruolo(ws, r, 'piano')


SOLDI = DENARO


def scrivi(analisi, uscita, marchio=None):
    """Scrive il file: un foglio d'analisi per nuovo prezzo, «Prezzi elementari» e «Verbale», con la grafica dei documenti di Plintify.
    Chi lo emette lo dice `prepara`: lo studio che fa da direttore dei lavori (proprietà PlintifyEmittente «azienda»: il logo in testa al
    primo foglio, i suoi dati nel piè che mette l'applicazione all'uscita) o l'impresa che lo prepara per lui («altro»: niente logo, in
    testa «Bozza predisposta dall'impresa per la Direzione dei lavori», niente dati dell'azienda nel piè). Le firme restano vuote."""
    m = marchio or stile.Marchio.dalle_carte()
    v = _Veste(m) if analisi['prepara'] == 'direttore_dei_lavori' else _Veste(m.senza_logo(), BOZZA_DELL_IMPRESA)
    c = v.c
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    fogli = [wb.create_sheet(np['codice']) for np in analisi['nuovi_prezzi']]
    pe = wb.create_sheet(PREZZI_ELEMENTARI)
    verbale = wb.create_sheet(VERBALE)
    offerta = analisi['data_offerta']

    # ── i prezzi elementari: ogni risorsa una volta, con la sua fonte, la data e il riporto alla data dell'offerta ──
    larghe_pe = [5, 14, 45.5, 7, 13, 19, 9, 11, 8, 12, 40, 40, 17, 60]
    riga_di = {}
    for np in analisi['nuovi_prezzi']:
        for el in np['elementi']:
            if _chiave(el) not in riga_di:
                riga_di[_chiave(el)] = 5 + len(riga_di)
    for ws, np in zip(fogli, analisi['nuovi_prezzi']):
        _scrivi_analisi(v, ws, np, analisi, riga_di)
    v.testata(pe, larghe_pe, 10, PREZZI_ELEMENTARI, analisi['lavoro'],
              ["I costi delle analisi, ognuno con la sua fonte, alla data dell'offerta (%s)" % offerta])
    v.scrivi(pe, 1, 13, "Data dell'offerta", 7.5, True, c.MUT, rientro=1)
    v.scrivi(pe, 1, 14, offerta, 8, colore=c.MUT, rientro=1)
    v.colonne(pe, COLONNE_PE, 'clllllllrrrlll'[:2] + 'llllll' + 'rrr' + 'lll', 10)
    visti = set()
    for np in analisi['nuovi_prezzi']:
        for el in np['elementi']:
            if _chiave(el) in visti:
                continue
            visti.add(_chiave(el))
            r = riga_di[_chiave(el)]
            data = DATA_NON_INDICATA if el['data'] is None and el['prezzo_fonte'] is not None else el['data']
            v.scrivi(pe, r, 1, r - 4, 8, colore=c.FAINT, oriz='center')
            v.scrivi(pe, r, 2, el['tipo'], 8.5, colore=c.MUT, a_capo=True, rientro=1)
            v.scrivi(pe, r, 3, el['descrizione'], 9, a_capo=True, rientro=1)
            v.scrivi(pe, r, 4, el['um'], 8.5, colore=c.MUT, oriz='center')
            v.scrivi(pe, r, 5, el['fonte'], 8.5, colore=c.INK2, a_capo=True, rientro=1)
            v.scrivi(pe, r, 6, el['riferimento'], 8, colore=c.MUT, a_capo=True, rientro=1)
            v.scrivi(pe, r, 7, data, 8, colore=c.MUT, a_capo=True, rientro=1)
            v.scrivi(pe, r, 8, el['prezzo_fonte'], 9, oriz='right', formato='#,##0.00##')
            v.scrivi(pe, r, 9, el['fattore'], 8.5, colore=c.MUT, oriz='right', formato='"×"0.0###')
            # Il prezzo elementare è alla data dell'offerta: con un'altra data o con la data non indicata dalla fonte, senza riporto,
            # resta «da definire» (rileggi rifà la stessa regola dalla data scritta nella cella).
            diversa = data is not None and not _stessa_data(data, offerta)
            senza_riporto = 'H{0}' if not diversa or el['fattore'] is not None else '"{1}"'
            v.scrivi(pe, r, 10, ('=IF(ISNUMBER(H{0}),IF(ISNUMBER(I{0}),H{0}*I{0},' + senza_riporto + '),"{1}")').format(r, DA_DEFINIRE),
                     9, True, oriz='right', formato='#,##0.00##')
            v.scrivi(pe, r, 11, el['comprende'], 8, colore=c.MUT, a_capo=True, rientro=1)
            v.scrivi(pe, r, 12, el['motivo'], 8, colore=c.MUT, a_capo=True, rientro=1)
            v.scrivi(pe, r, 13, el['da'], 8, colore=c.MUT, rientro=1)
            v.scrivi(pe, r, 14, _citazione_del_riporto(el), 8, colore=c.MUT, a_capo=True, rientro=1)
            for col, testo, punti in ((2, el['tipo'], 8.5), (3, el['descrizione'], 9), (5, el['fonte'], 8.5), (6, el['riferimento'], 8), (11, el['comprende'], 8),
                                      (12, el['motivo'], 8), (14, _citazione_del_riporto(el), 8)):
                v.altezza_del_testo(pe, r, col, testo, punti, rientro=10, aria=col <= 10)   # l'aria la danno le colonne stampate
            v.filo(pe, r, 1, 10)
            stile.segna_il_ruolo(pe, r, 'voce')
    ultima_pe = 4 + len(riga_di)
    pe.print_area = 'A1:J%d' % ultima_pe

    # ── il verbale: i nuovi prezzi da concordare, ripresi dalle analisi, e le firme vuote delle tre parti ──
    con_ribasso = any(np['ribasso'] for np in analisi['nuovi_prezzi'])
    # La descrizione sta su quattro colonne unite: la pagina ha così le colonne dove stanno le tre firme affiancate, nei terzi.
    colonne = ('Codice', 'Descrizione', '', '', '', 'U.M.', 'Prezzo €') + (('Ribasso', 'Prezzo dopo il ribasso €') if con_ribasso else ()) + ('Ipotesi', 'Riporti')
    stampa = len(colonne) - 2
    larghe_vb = ([14, 22, 30, 36, 14, 11, 17, 12, 17] if con_ribasso else [14, 20, 28, 32, 30, 12, 20]) + [50, 70]
    v.testata(verbale, larghe_vb, stampa, TITOLO_VERBALE, analisi['lavoro'], ["Offerta del %s" % offerta])
    verbale.merge_cells(start_row=4, start_column=1, end_row=4, end_column=stampa)
    intro = ("Nuovi prezzi da concordare fra il direttore dei lavori, l'esecutore e il responsabile unico del progetto, determinati con le "
             "analisi allegate (un foglio per nuovo prezzo e «Prezzi elementari»), D.Lgs. 36/2023, Allegato II.14, art. 5.")
    v.scrivi(verbale, 4, 1, intro, 9, colore=c.INK2, a_capo=True, rientro=1)
    v.altezza_del_testo(verbale, 4, 1, intro, 9, larghezza=sum(larghe_vb[:stampa]), rientro=10, minimo=36)
    v.alto(verbale, 5, 8)
    stile.segna_il_ruolo(verbale, 4, 'nota')   # l'introduzione: la riga delle colonne è la 6
    stile.segna_il_ruolo(verbale, 5, 'aria')
    stile.segna_il_ruolo(verbale, 6, 'colonne')
    # la riga delle colonne del verbale è la 6: la testata scritta alla riga 4 si sposta sotto l'introduzione
    for i, nome in enumerate(colonne, 1):
        if 3 <= i <= 5:
            verbale.cell(6, i).fill = PatternFill('solid', fgColor=c.SOFT)
            continue
        lavoro = i > stampa
        oriz = 'right' if nome.startswith(('Prezzo', 'Ribasso')) else 'center' if nome == 'U.M.' else 'left'
        cella = v.scrivi(verbale, 6, i, nome, 7.5, True, c.MUT if lavoro else c.INK2, oriz, a_capo=True, rientro=1 if oriz == 'left' else 0)
        cella.fill = PatternFill('solid', fgColor='FFF8E1' if lavoro else c.SOFT)
    verbale.merge_cells(start_row=6, start_column=2, end_row=6, end_column=5)
    v.alto(verbale, 6, 30)
    verbale.freeze_panes = 'A7'
    verbale.print_title_rows = '6:6'
    r = 7
    for ws, np in zip(fogli, analisi['nuovi_prezzi']):
        f = _foglio(ws.title)
        v.scrivi(verbale, r, 1, np['codice'], 8.5, True, rientro=1)
        verbale.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        v.scrivi(verbale, r, 2, '=%sD5' % f, 9, a_capo=True, rientro=1)
        v.altezza_del_testo(verbale, r, 2, np['descrizione'], 9, larghezza=sum(larghe_vb[1:5]), rientro=10, minimo=30, aria=True)
        v.scrivi(verbale, r, 6, '=%sE5' % f, 8.5, colore=c.MUT, oriz='center')
        v.scrivi(verbale, r, 7, '=%sH%d' % (f, ws._riga_prezzo), 9, not np['ribasso'], oriz='right', formato=SOLDI)
        if np['ribasso']:
            v.scrivi(verbale, r, 8, '=%sG%d' % (f, ws._riga_ribasso), 8.5, colore=c.MUT, oriz='right', formato='0.00##"%"')
            v.scrivi(verbale, r, 9, '=%sH%d' % (f, ws._riga_dopo), 9.5, True, oriz='right', formato=SOLDI)
        per_ipotesi = [el['descrizione'] for el in np['elementi'] if el['quantita'] is not None and el['per_ipotesi']]
        if per_ipotesi:
            v.scrivi(verbale, r, colonne.index('Ipotesi') + 1, 'contiene quantità per ipotesi del mestiere: %s' % '; '.join(per_ipotesi),
                     8, colore=c.MUT, a_capo=True, rientro=1)
        riporti = ['%s: ×%s, %s' % (el['descrizione'], _virgola(el['fattore']),
                                    "deciso dall'utente: «%s»" % el['parole'] if el['da'] == 'utente'
                                    else 'dalla fonte: %s' % el['riferimento_del_riporto'])
                   for el in np['elementi'] if el['fattore'] is not None]
        if riporti:
            v.scrivi(verbale, r, colonne.index('Riporti') + 1, '; '.join(riporti), 8, colore=c.MUT, a_capo=True, rientro=1)
        for col in (colonne.index('Ipotesi') + 1, colonne.index('Riporti') + 1):
            v.altezza_del_testo(verbale, r, col, verbale.cell(r, col).value, 8, rientro=10, minimo=30)
        v.filo(verbale, r, 1, stampa)   # il filo chiaro fra le righe, come in ogni documento
        stile.segna_il_ruolo(verbale, r, 'voce')
        r += 1
    stile.segna_il_ruolo(verbale, r, 'aria')   # la riga vuota sopra le firme
    # le firme vuote delle tre parti, come in ogni Excel di Plintify (stile.firme_in_fondo): il ruolo, lo spazio per firmare e
    # la riga corta; il luogo e la data li scrive chi firma
    r = stile.firme_in_fondo(verbale, r + 1, larghe_vb[:stampa], [(firma, None) for firma in FIRME], None, v.font, c.MUT, c.INK)
    verbale.print_area = 'A1:%s%d' % (L(stampa), r)
    stile.tieni_con_la_successiva(verbale, *range(7 + len(fogli) - 1, r))   # le firme non restano sole: stanno con l'ultimo prezzo
    v.riga_del_piano(fogli[0])
    stile.scrivi_le_righe_da_tenere(wb)
    # le intestazioni che la rilettura cerca («N.» dei fogli d'analisi e dei prezzi elementari, «Codice» del verbale) non si cambiano
    # nell'editor, come le etichette dei passi
    for ws in wb.worksheets:
        for etichetta in ('N.', 'Codice'):
            r = _riga(ws, etichetta)
            if r is not None:
                stile.blocca(ws, 'A%d' % r)
    stile.scrivi_i_ruoli(wb)   # i ruoli delle righe e le celle bloccate, per l'editor
    stile.per_excel(wb)   # Excel va a capo prima di LibreOffice: il file tiene l'altezza più alta, il PDF torna a quella di LibreOffice
    stile.margine_a_destra(wb)   # LibreOffice stampa il rientro a destra solo nel formato del numero
    stile.scrivi_il_pie(wb, v.m)
    wb.save(uscita)
    stile._scrivi_proprieta(uscita, {'PlintifyEmittente': v.m.emittente, 'PlintifyPdfA': 'false'}, False)
    stile.ricalcola_o_avvisa(uscita)   # e lo dice se non riesce; il risultato accanto a ogni formula: senza, le anteprime mostrano le celle vuote


def _scrivi_analisi(v, ws, np, analisi, riga_di):
    """Il foglio d'analisi di un nuovo prezzo: la fascia del nuovo prezzo, gli elementi sotto il nome del loro gruppo
    (manodopera, materiali…) col totale del gruppo sotto, poi i passi A costo diretto, B spese generali, C utile e il riquadro del
    prezzo unitario; col ribasso il prezzo unitario e il ribasso sono passi e il riquadro va sul prezzo ribassato."""
    c = v.c
    larghe = [5, 10, 19, 69.5, 9.5, 13.5, 14, 13, 66, 6]   # U.M. e quantità tengono l'etichetta dei passi
    v.testata(ws, larghe, 8, TITOLO_ANALISI, analisi['lavoro'],
              ["Data dell'offerta: %s" % analisi['data_offerta'], 'Criterio: %s' % CRITERI[np['criterio']],
               'importi arrotondati a %d decimali a ogni passo' % np['arrotondamento']])
    ws.column_dimensions['B'].hidden = True   # il tipo: gli elementi stanno sotto il loro gruppo
    v.scrivi(ws, 1, 9, 'Criterio', 7.5, True, c.MUT, rientro=1)
    v.scrivi(ws, 1, 10, np['criterio'], 8, colore=c.MUT, oriz='center')
    v.scrivi(ws, 2, 9, 'Arrotondamento (decimali)', 7.5, True, c.MUT, rientro=1)
    v.scrivi(ws, 2, 10, np['arrotondamento'], 8, colore=c.MUT, oriz='center')
    dec = '$J$2'
    v.colonne(ws, COLONNE_NP, 'clllcrrrl', 8)
    # la fascia del nuovo prezzo, come quella del capitolo nel computo
    v.fondo(ws, 5, 1, 8, c.ACC_T)
    ws.merge_cells('A5:C5')
    v.scrivi(ws, 5, 1, np['codice'], 8.5, True, rientro=1)
    v.scrivi(ws, 5, 4, np['descrizione'], 9.5, True, a_capo=True)
    v.scrivi(ws, 5, 5, np['um'], 8.5, colore=c.MUT, oriz='center')
    v.altezza_del_testo(ws, 5, 4, np['descrizione'], 9.5, minimo=30, grassetto=True)
    stile.segna_il_ruolo(ws, 5, 'capitolo')   # il nuovo prezzo è la testa dei suoi gruppi, come nell'analisi fatta con stile.foglio
    pe_ = _foglio(PREZZI_ELEMENTARI)
    gruppi = []
    for el in np['elementi']:
        if el['tipo'] not in [g for g, _ in gruppi]:
            gruppi.append((el['tipo'], []))
        dict(gruppi)[el['tipo']].append(el)
    r = 6
    righe_gruppi, righe_el = [], {}
    riga_di_testo = stile.interlinea(v.corpo(9)) / v.GRANDE
    for nome, elementi in gruppi:
        # Il nome del gruppo piccolo e grigio sopra i suoi elementi, il totale del gruppo sotto, staccato dal costo diretto
        rg = r
        v.scrivi(ws, rg, 4, nome[:1].upper() + nome[1:], 8.5, colore=c.MUT).alignment = Alignment(vertical='bottom', horizontal='left', indent=1)
        v.alto(ws, rg, stile.interlinea(v.corpo(8.5)) / v.GRANDE + 14)
        stile.segna_il_ruolo(ws, rg, 'gruppo')
        r += 1
        prima = r
        for el in elementi:
            p = riga_di[_chiave(el)]
            righe_el[id(el)] = r
            v.scrivi(ws, r, 1, p - 4, 8, colore=c.FAINT, oriz='center')
            v.scrivi(ws, r, 2, '=%sB%d' % (pe_, p), 8, colore=c.MUT)
            v.scrivi(ws, r, 3, '=T(%sF%d)' % (pe_, p), 8, colore=c.MUT, a_capo=True)
            v.scrivi(ws, r, 4, '=%sC%d' % (pe_, p), 9, a_capo=True)
            v.scrivi(ws, r, 5, '=%sD%d' % (pe_, p), 8.5, colore=c.MUT, oriz='center')
            v.scrivi(ws, r, 6, DA_DEFINIRE if el['quantita'] is None else el['quantita'], 9, oriz='right', formato='#,##0.00####')
            v.scrivi(ws, r, 7, '=%sJ%d' % (pe_, p), 9, oriz='right', formato='#,##0.00####')
            v.scrivi(ws, r, 8, '=IF(ISNUMBER(F{0}),IF(ISNUMBER(G{0}),ROUND(F{0}*G{0},{1}),"{2}"),"{2}")'.format(r, dec, DA_DEFINIRE), 9,
                     oriz='right', formato=SOLDI)
            v.scrivi(ws, r, 9, el['base'], 8, colore=c.MUT, a_capo=True, rientro=1)
            # righe fitte: il testo con 8 punti sopra e sotto, il filo sotto ogni elemento
            v.alto(ws, r, riga_di_testo + 16)
            v.altezza_del_testo(ws, r, 4, el['descrizione'], 9, minimo=riga_di_testo + 16)
            v.altezza_del_testo(ws, r, 3, el['riferimento'], 8, minimo=riga_di_testo + 16)
            v.altezza_del_testo(ws, r, 9, el['base'], 8, rientro=10, minimo=riga_di_testo + 16)
            v.filo(ws, r, 3, 8)
            stile.segna_il_ruolo(ws, r, 'voce')
            r += 1
        importi = 'H%d:H%d' % (prima, r - 1)
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
        v.scrivi(ws, r, 4, 'Totale %s' % nome.lower(), 9, colore=c.INK2, oriz='right')
        v.scrivi(ws, r, 8, '=IF(COUNT({0})=ROWS({0}),ROUND(SUM({0}),{1}),"{2}")'.format(importi, dec, DA_DEFINIRE), 9, colore=c.INK2,
                 oriz='right', formato=SOLDI)
        v.alto(ws, r, riga_di_testo + 16)
        stile.segna_il_ruolo(ws, r, 'totale')
        # In stampa il gruppo resta con i suoi primi elementi e il suo totale con l'ultimo; il primo gruppo anche con la
        # fascia del nuovo prezzo.
        stile.tieni_il_capitolo(ws, rg, list(range(prima, r)))
        stile.tieni_con_la_successiva(ws, r - 1)
        if rg == 6:
            stile.tieni_con_la_successiva(ws, 5)
        righe_gruppi.append(r)
        r += 1
    v.alto(ws, r, 14)
    stile.segna_il_ruolo(ws, r, 'aria')
    r += 1
    primo_passo = r
    celle = ','.join('H%d' % g for g in righe_gruppi)
    somma = '=IF(COUNT({0})={1},ROUND({2},{3}),"{4}")'.format(celle, len(righe_gruppi), '+'.join('H%d' % g for g in righe_gruppi), dec,
                                                             DA_DEFINIRE)

    def passo(lettera, etichetta, formula, base=None, percentuale=None, formato_p=None, filo=False):
        """Un passo del calcolo su una riga, raccolto accanto alle cifre (la versione 2 con le etichette vicine alla base):
        la lettera in fondo alla descrizione, a destra; l'etichetta allineata a sinistra su U.M. e quantità; la base (la percentuale e
        di che cosa) nella colonna del costo, la cifra in quella dell'importo; la fonte della percentuale fuori stampa."""
        nonlocal r
        if lettera:
            v.scrivi(ws, r, 4, lettera, 9, colore=c.INK2, oriz='right')
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        v.scrivi(ws, r, 5, etichetta, 9, colore=c.INK2, a_capo=True, rientro=1)
        stile.blocca(ws, 'E%d' % r)   # la rilettura trova il passo dall'etichetta: nell'editor non si cambia
        if percentuale is not None:
            v.scrivi(ws, r, 7, percentuale['percentuale'], 8.5, colore=c.MUT, oriz='right', formato=formato_p)
            v.scrivi(ws, r, 9, percentuale['fonte'], 8, colore=c.MUT, a_capo=True, rientro=1)
        elif base:
            v.scrivi(ws, r, 7, base, 8.5, colore=c.MUT, oriz='right')
        v.scrivi(ws, r, 8, formula, 9, colore=c.INK2, oriz='right', formato=SOLDI)
        v.alto(ws, r, riga_di_testo + 12)
        if percentuale is not None:
            v.altezza_del_testo(ws, r, 9, percentuale['fonte'], 8, rientro=10, minimo=riga_di_testo + 12)
        if filo:
            for col in range(5, 9):
                ws.cell(r, col).border = Border(top=Side(style='thin', color=c.LINE))
        stile.segna_il_ruolo(ws, r, 'totale')
        r += 1
        return r - 1

    def riquadro(etichetta, formula):
        """Il prezzo finale nel riquadro, sulle ultime tre colonne in stampa: l'etichetta su due, la cifra nell'ultima."""
        nonlocal r
        v.alto(ws, r, 10)
        stile.segna_il_ruolo(ws, r, 'aria')
        r += 1
        v.fondo(ws, r, 6, 8, c.TOT)
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
        v.scrivi(ws, r, 6, '%s, €/%s' % (etichetta, np['um']), 9.5, False, c.TOT_T, a_capo=True)
        stile.blocca(ws, 'F%d' % r)
        v.scrivi(ws, r, 8, formula, 10.5, True, c.TOT_T, oriz='right', formato=SOLDI).font = v.font(10.5, True, c.TOT_T)   # la cifra del riquadro
        v.alto(ws, r, 36)
        stile.segna_il_ruolo(ws, r, 'riquadro')
        r += 1
        return r - 1

    if np['criterio'] == 'a':
        # Criterio a: il prezzo è quello delle voci del prezzario, come lo dà il prezzario; il foglio non aggiunge spese generali e utile.
        prezzo = somma
    else:
        costo = passo('A', ET_COSTO, somma, 'somma dei totali', filo=True)
        sg = passo('B', ET_SG, '=IF(ISNUMBER(H{0}),ROUND(H{0}*G{1}/100,{2}),"{3}")'.format(costo, r, dec, DA_DEFINIRE),
                   percentuale=np['spese_generali'], formato_p='0.0#"% di A"')
        # La base dell'utile scritta su una riga sua: l'utile si calcola sui costi più le spese generali, e chi controlla
        # l'analisi legge quella somma senza farla a mente.
        con_sg = passo('', ET_CON_SG, '=IF(ISNUMBER(H{0}),ROUND(H{1}+H{0},{2}),"{3}")'.format(sg, costo, dec, DA_DEFINIRE), 'A+B')
        ut = passo('C', ET_UTILE, '=IF(ISNUMBER(H{0}),ROUND(H{0}*G{1}/100,{2}),"{3}")'.format(con_sg, r, dec, DA_DEFINIRE),
                   percentuale=np['utile'], formato_p='0.0#"% di A+B"')
        prezzo = '=IF(ISNUMBER(H{0}),ROUND(H{1}+H{0},{2}),"{3}")'.format(ut, con_sg, dec, DA_DEFINIRE)
    if np['ribasso']:
        # Col ribasso il prezzo unitario è un passo come gli altri, il ribasso sotto con la sua cifra in meno, e il riquadro sul prezzo
        # ribassato soltanto.
        ws._riga_prezzo = passo('', '%s, €/%s' % (ET_PREZZO, np['um']), prezzo, None if np['criterio'] == 'a' else 'A+B+C',
                                       filo=True)
        ws._riga_ribasso = passo('', ET_RIBASSO, '=IF(ISNUMBER(H{0}),ROUND(H{0}-H{1},{2}),"{3}")'.format(r + 2, ws._riga_prezzo, dec,
                                                                                                         DA_DEFINIRE),
                                 percentuale=np['ribasso'], formato_p='0.0#"%"')
        ws._riga_dopo = riquadro(ET_DOPO, '=IF(ISNUMBER(H{0}),ROUND(H{0}*(1-G{1}/100),{2}),"{3}")'.format(
            ws._riga_prezzo, ws._riga_ribasso, dec, DA_DEFINIRE))
        assert ws._riga_dopo == ws._riga_ribasso + 2
    else:
        ws._riga_prezzo = riquadro(ET_PREZZO, prezzo)
    if np['criterio'] == 'a':
        base = ws._riga_prezzo
    else:
        base = costo
    ultima = r - 1
    # I passi del calcolo e il riquadro del prezzo stanno insieme; l'ultimo gruppo sta col suo totale, e la pagina può finire fra i due,
    # dove il filo sopra il costo diretto e lo spazio li staccano già: tenerli tutti insieme lasciava mezza pagina vuota.
    stile.tieni_con_la_successiva(ws, *range(primo_passo, ultima))
    # Sotto il prezzo, quanto pesano gli elementi con quantità per ipotesi: l'importo e la quota sul costo diretto (sul prezzo col
    # criterio a); nella colonna di lavoro gli elementi, con «da definire» accanto a quelli senza importo.
    ipotesi = [righe_el[id(el)] for el in np['elementi'] if el['quantita'] is not None and el['per_ipotesi']]
    if ipotesi:
        r += 1
        celle = ','.join('H%d' % i for i in sorted(ipotesi))
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
        v.scrivi(ws, r, 4, DI_CUI_PER_IPOTESI, 8.5, colore=c.MUT, oriz='right')
        stile.blocca(ws, 'D%d' % r)
        v.scrivi(ws, r, 9, '=' + '&"; "&'.join('D{0}&IF(ISNUMBER(H{0}),""," ({1})")'.format(i, DA_DEFINIRE) for i in sorted(ipotesi)),
                 8, colore=c.MUT, a_capo=True, rientro=1)
        v.scrivi(ws, r, 8, '=IF(COUNT({0})={1},ROUND(SUM({0}),{2}),"{3}")'.format(celle, len(ipotesi), dec, DA_DEFINIRE), 8.5,
                 colore=c.MUT, oriz='right', formato=SOLDI)
        v.scrivi(ws, r, 7, '=IF(ISNUMBER(H{0}),IF(ISNUMBER(H{1}),H{0}/H{1},"{2}"),"{2}")'.format(r, base, DA_DEFINIRE), 8.5, colore=c.MUT,
                 oriz='right', formato=QUOTA)
        v.alto(ws, r, 26)
        stile.segna_il_ruolo(ws, r, 'nota')
        stile.tieni_con_la_successiva(ws, *range(ultima, r))
        ultima = r
    ws.print_area = 'A1:H%d' % ultima


# ── Rilettura e conti con Decimal ───────────────────────────────────────────────────────────────────────────────────────

def _riga(ws, etichetta, dopo=1):
    for r in range(dopo, ws.max_row + 1):
        if ws.cell(r, 1).value == etichetta:
            return r
    return None


def _decimale(v):
    """Il valore di una cella come lo vede ISNUMBER: un Decimal, o None se non è un numero."""
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        return None
    return Decimal(repr(v)) if isinstance(v, float) else Decimal(v)


def _arrotonda(d, decimali):
    return d.quantize(Decimal(1).scaleb(-decimali), rounding=ROUND_HALF_UP)


def _scritto(v):
    return 'non calcolabile' if v is None else DA_DEFINIRE if v == DA_DEFINIRE else format(v, 'f')


def _percento(d):
    return 'non numerica' if d is None else format(d.normalize(), 'f') + '%'


def _quota(d):
    """Una quota come la mostra il file (formato QUOTA, un decimale del percento): il valore intero resta nella cella."""
    return _scritto(d) if d is None or d == DA_DEFINIRE else format(_arrotonda(d * 100, 1), 'f') + '%'


def rileggi(percorso):
    """Rilegge il file: le formule, i valori in cache (dopo un ricalcolo), i conti rifatti con Decimal dalle celle d'ingresso, e i
    problemi (formule sostituite da valori, celle d'errore, valori diversi da quelli rifatti, formule senza valore)."""
    try:
        formule = openpyxl.load_workbook(percorso)
        valori = openpyxl.load_workbook(percorso, data_only=True)
    except Exception as e:  # openpyxl solleva eccezioni di tipi diversi su un file che non è un .xlsx
        raise ErroreAnalisi('%s non si apre come .xlsx (%s).' % (percorso, e))
    if PREZZI_ELEMENTARI not in formule.sheetnames:
        raise ErroreAnalisi('%s non ha il foglio «%s»: non è un file scritto da questo script.' % (percorso, PREZZI_ELEMENTARI))

    def ingresso(nome, coord):
        """Il valore di una cella d'ingresso: quello scritto, o quello calcolato se l'utente ci ha messo una formula."""
        v = formule[nome][coord].value
        return valori[nome][coord].value if isinstance(v, str) and v.startswith('=') else v

    attesi = []  # (foglio, cella, valore rifatto con Decimal o «da definire»)
    problemi = []
    pe = formule[PREZZI_ELEMENTARI]
    intestazione = _riga(pe, 'N.')
    if intestazione is None:
        raise ErroreAnalisi('il foglio «%s» non ha la riga d\'intestazione «N.»: riscrivi il file con scrivi.' % PREZZI_ELEMENTARI)
    offerta = pe['N1'].value
    elementari = {}
    date_diverse = []
    r = intestazione + 1
    while pe.cell(r, 1).value is not None:
        prezzo, fattore = _decimale(ingresso(PREZZI_ELEMENTARI, 'H%d' % r)), _decimale(ingresso(PREZZI_ELEMENTARI, 'I%d' % r))
        data = pe.cell(r, 7).value
        # Con una data diversa o con «non indicata dalla fonte» (che non è una data), senza riporto, il prezzo elementare è «da definire».
        diversa = data is not None and not _stessa_data(str(data), str(offerta))
        valore = (DA_DEFINIRE if prezzo is None else prezzo * fattore if fattore is not None else DA_DEFINIRE if diversa
                  else prezzo)
        n = pe.cell(r, 1).value
        elementari[n] = {'riga': r, 'valore': valore, 'usato_in': [], 'senza_quantita_in': [], 'senza_prezzo': prezzo is None,
                         'senza_riporto': prezzo is not None and diversa and fattore is None}
        attesi.append((PREZZI_ELEMENTARI, 'J%d' % r, valore))
        if diversa:
            date_diverse.append((n, r))
        if fattore is not None:
            # Il riporto dice chi l'ha deciso (M) e la citazione (N): il riferimento della fonte o le parole dell'utente.
            da, citazione = pe.cell(r, 13).value, pe.cell(r, 14).value
            if da is None or (isinstance(da, str) and not da.strip()):
                problemi.append("%sM%d: il riporto ×%s non dice chi l'ha deciso: %s" % (_foglio(PREZZI_ELEMENTARI), r, _scritto(fattore),
                                                                                       CHI_HA_DECISO_NEL_FILE))
            elif da not in CHI_DECIDE_IL_RIPORTO:
                problemi.append('%sM%d: «%s» non è fonte né utente: %s' % (_foglio(PREZZI_ELEMENTARI), r, da, CHI_HA_DECISO_NEL_FILE))
            elif not isinstance(citazione, str) or not citazione.strip():
                problemi.append('%sN%d: il riporto ×%s %s' % (
                    _foglio(PREZZI_ELEMENTARI), r, _scritto(fattore),
                    'dalla fonte non ha il riferimento: scrivi la carta e la pagina dove la fonte dice come riportare il prezzo.'
                    if da == 'fonte' else "deciso dall'utente non ha le sue parole: scrivi le parole esatte dell'utente in chat."))
        r += 1

    nuovi = []
    per_ipotesi = []  # (codice, N., quantità, testo della base) delle quantità per ipotesi del mestiere
    for nome in formule.sheetnames:
        ws = formule[nome]
        if TITOLO_ANALISI not in [ws.cell(1, col).value for col in range(1, ws.max_column + 1)]:
            continue
        decimali = ws['J2'].value
        if isinstance(decimali, bool) or not isinstance(decimali, int) or decimali < 0:
            raise ErroreAnalisi("%sJ2: l'arrotondamento è «%s», non un numero di decimali." % (_foglio(nome), decimali))
        criterio = ws['J1'].value
        if criterio not in CRITERI:
            raise ErroreAnalisi('%sJ1: il criterio è «%s», non a o b.' % (_foglio(nome), criterio))
        if ws['A4'].value != 'N.':
            raise ErroreAnalisi('il foglio «%s» non ha la riga d\'intestazione «N.»: riscrivi il file con scrivi.' % nome)
        codice = ws['A5'].value

        def riga_di(etichetta, inizio=False):
            # un passo ha l'etichetta su U.M. e quantità (E), il «di cui» nella descrizione (D), il riquadro del prezzo nella quantità (F)
            for r in range(6, ws.max_row + 1):
                for col in (4, 5, 6):
                    v = ws.cell(r, col).value
                    if v == etichetta or (inizio and isinstance(v, str) and v.startswith(etichetta + ',')):
                        return r
            return None

        # I passi del calcolo stanno sotto gli elementi: il primo è il costo diretto (criterio b) o il prezzo (criterio a).
        r_prezzo = riga_di(ET_PREZZO, True)
        if r_prezzo is None:
            raise ErroreAnalisi('il foglio «%s» non ha il riquadro «%s»: riscrivi il file con scrivi.' % (nome, ET_PREZZO))
        r_costo = riga_di(ET_COSTO) if criterio == 'b' else None
        if criterio == 'b' and r_costo is None:
            raise ErroreAnalisi('il foglio «%s» non ha la riga «%s»: riscrivi il file con scrivi.' % (nome, ET_COSTO))
        sotto = r_costo or r_prezzo
        importi = []
        gruppi = []  # (riga del totale del gruppo, importi dei suoi elementi)
        del_gruppo = []  # gli importi degli elementi sopra, in attesa del totale del loro gruppo
        di_ipotesi = []  # (N., importo) degli elementi con quantità per ipotesi
        basi_per_ipotesi = []  # le righe delle loro celle «Base della quantità»
        for r in range(6, sotto):
            n = ws.cell(r, 1).value
            if n is None or isinstance(n, bool):
                if ws.cell(r, 8).value is not None:   # il totale del gruppo, sotto i suoi elementi
                    gruppi.append((r, del_gruppo))
                    del_gruppo = []
                continue
            if n not in elementari:
                raise ErroreAnalisi('%sA%d: il prezzo elementare N. %s non è nel foglio «%s».' % (_foglio(nome), r, n, PREZZI_ELEMENTARI))
            elementari[n]['usato_in'].append(codice)
            scritta = ingresso(nome, 'F%d' % r)
            quantita = _decimale(scritta)
            g = elementari[n]['valore']
            if scritta == DA_DEFINIRE:
                elementari[n]['senza_quantita_in'].append(codice)
                h = DA_DEFINIRE
            elif quantita is None:
                problemi.append('%sF%d: la quantità non è un numero.' % (_foglio(nome), r))
                h = None
            else:
                h = DA_DEFINIRE if g == DA_DEFINIRE else _arrotonda(quantita * g, decimali)
                base = ingresso(nome, 'I%d' % r)
                if not isinstance(base, str) or not base.strip():
                    problemi.append('%sI%d: la quantità %s non ha la sua base (la fonte, o «%s» e il valore usuale del mestiere).'
                                    % (_foglio(nome), r, _scritto(quantita), IPOTESI))
                elif base.startswith(IPOTESI):
                    per_ipotesi.append((codice, n, quantita, base[len(IPOTESI):]))
                    di_ipotesi.append((n, h))
                    basi_per_ipotesi.append(r)
            attesi += [(nome, 'G%d' % r, g), (nome, 'H%d' % r, h)]
            importi.append(h)
            del_gruppo.append(h)
        if del_gruppo or not gruppi:
            raise ErroreAnalisi('il foglio «%s» ha elementi senza la riga del totale del loro gruppo: riscrivi il file con scrivi.' % nome)

        def somma_di(valori_):
            """La somma come la formula: «da definire» se un addendo non è un numero; None se uno non si può calcolare."""
            return (None if None in valori_ else DA_DEFINIRE if DA_DEFINIRE in valori_
                    else _arrotonda(sum(valori_, Decimal(0)), decimali))

        somme = []
        for rg, hs in gruppi:
            s_g = somma_di(hs)
            attesi.append((nome, 'H%d' % rg, s_g))
            somme.append(s_g)

        def trova(etichetta):
            riga = riga_di(etichetta)
            if riga is None:
                raise ErroreAnalisi('il foglio «%s» non ha la riga «%s»: riscrivi il file con scrivi.' % (nome, etichetta))
            return riga

        def percentuale(etichetta):
            riga = trova(etichetta)
            p = _decimale(ingresso(nome, 'G%d' % riga))
            if p is None:
                problemi.append('%sG%d: la percentuale non è un numero.' % (_foglio(nome), riga))
            return riga, p

        def poi(base, conto):
            """Il passo dopo `base`, come la formula: «da definire» se lo è la base; None se la base non si può calcolare."""
            return None if base is None else DA_DEFINIRE if base == DA_DEFINIRE else conto(base)

        somma = somma_di(somme)
        np = {'codice': codice, 'descrizione': ws['D5'].value, 'um': ws['E5'].value, 'criterio': criterio, 'ribasso': None}
        if criterio == 'a':
            # Il prezzo è quello delle voci del prezzario, senza spese generali e utile aggiunti.
            prezzo = somma
            attesi.append((nome, 'H%d' % r_prezzo, prezzo))
        else:
            costo = somma
            r_sg, p_sg = percentuale(ET_SG)
            sg = None if p_sg is None else poi(costo, lambda b: _arrotonda(b * p_sg / 100, decimali))
            con_sg = poi(sg, lambda s: _arrotonda(costo + s, decimali))
            r_u, p_u = percentuale(ET_UTILE)
            utile = None if p_u is None else poi(con_sg, lambda b: _arrotonda(b * p_u / 100, decimali))
            prezzo = poi(utile, lambda u: _arrotonda(con_sg + u, decimali))
            attesi += [(nome, 'H%d' % r_costo, costo), (nome, 'H%d' % r_sg, sg), (nome, 'H%d' % r_u, utile),
                       (nome, 'H%d' % r_prezzo, prezzo)]
            r_con_sg = riga_di(ET_CON_SG)   # i file scritti fra il 23 e il 28/11 non hanno la riga: l'utile lì porta la somma dentro
            if r_con_sg is not None:
                attesi.append((nome, 'H%d' % r_con_sg, con_sg))
            np.update({'costo': costo, 'p_sg': p_sg, 'sg': sg, 'con_sg': con_sg, 'p_u': p_u, 'utile': utile})
        np['prezzo'] = prezzo
        if riga_di(ET_RIBASSO) is not None:
            r_rib, p_r = percentuale(ET_RIBASSO)
            dopo = None if p_r is None else poi(prezzo, lambda p: _arrotonda(p * (1 - p_r / 100), decimali))
            r_dopo = riga_di(ET_DOPO, True)
            if r_dopo is None:
                raise ErroreAnalisi('il foglio «%s» non ha il riquadro «%s»: riscrivi il file con scrivi.' % (nome, ET_DOPO))
            # la cifra del ribasso, in meno: il prezzo ribassato meno il prezzo unitario, come la formula
            attesi += [(nome, 'H%d' % r_dopo, dopo), (nome, 'H%d' % r_rib, poi(dopo, lambda d: _arrotonda(d - prezzo, decimali)))]
            np['ribasso'], np['dopo'] = p_r, dopo
        # Quanto pesano le quantità per ipotesi: la somma dei loro importi, come la formula, e la quota sul costo diretto (col criterio
        # a sul prezzo, che è la stessa somma degli importi).
        hs = [h for _, h in di_ipotesi]
        di_cui = somma_di(hs)
        quota = None if di_cui is None else DA_DEFINIRE if di_cui == DA_DEFINIRE else poi(somma, lambda b: None if b == 0 else di_cui / b)
        np['ipotesi'] = {'elementi': di_ipotesi, 'importo': di_cui, 'base': somma, 'quota': quota}
        r_di_cui = riga_di(DI_CUI_PER_IPOTESI)
        if r_di_cui is not None:
            attesi += [(nome, 'H%d' % r_di_cui, di_cui), (nome, 'G%d' % r_di_cui, quota)]
        elif di_ipotesi:
            problemi.append('%s%s: la base comincia con «%s» ma il foglio non ha la riga «%s» che dice quanto pesano le quantità per '
                            'ipotesi: nel JSON la base di una quantità per ipotesi è {"tipo": "ipotesi", "testo": …}; riscrivi il file '
                            'con scrivi.' % (_foglio(nome), ', '.join('I%d' % b for b in basi_per_ipotesi), IPOTESI, DI_CUI_PER_IPOTESI))
        nuovi.append(np)

    # Il verbale: il prezzo (e quello dopo il ribasso) di ogni nuovo prezzo, ripreso dalla sua analisi.
    if VERBALE not in formule.sheetnames or _riga(formule[VERBALE], 'Codice') is None:
        raise ErroreAnalisi('%s non ha il foglio «%s» con la riga «Codice»: riscrivi il file con scrivi.' % (percorso, VERBALE))
    verbale = formule[VERBALE]
    per_codice = {np['codice']: np for np in nuovi}
    elencati = set()
    r = _riga(verbale, 'Codice') + 1
    while verbale.cell(r, 1).value is not None:
        np = per_codice.get(verbale.cell(r, 1).value)
        if np is None:
            problemi.append('%sA%d: «%s» non è il codice di un foglio d\'analisi.' % (_foglio(VERBALE), r, verbale.cell(r, 1).value))
        else:
            elencati.add(np['codice'])
            attesi.append((VERBALE, 'G%d' % r, np['prezzo']))
            if np['ribasso'] is not None:
                attesi.append((VERBALE, 'I%d' % r, np['dopo']))
        r += 1
    problemi += ['il verbale non elenca %s.' % np['codice'] for np in nuovi if np['codice'] not in elencati]

    # Le celle d'errore, in tutto il file.
    errori = set()
    for ws in valori.worksheets:
        for riga in ws.iter_rows():
            for cella in riga:
                if isinstance(cella.value, str) and cella.value in ERROR_CODES:
                    errori.add((ws.title, cella.coordinate))
                    problemi.append("%s%s: cella d'errore %s" % (_foglio(ws.title), cella.coordinate, cella.value))
    senza_valore = 0
    for nome, coord, atteso in attesi:
        scritta, calcolata = formule[nome][coord].value, valori[nome][coord].value
        dove = '%s%s' % (_foglio(nome), coord)
        if not (isinstance(scritta, str) and scritta.startswith('=')):
            problemi.append('%s: è un valore scritto, non una formula.' % dove)
            continue
        if (nome, coord) in errori or atteso is None:
            continue
        if calcolata is None:
            senza_valore += 1
            continue
        numero = _decimale(calcolata)
        if atteso == DA_DEFINIRE:
            uguale = calcolata == DA_DEFINIRE
        else:
            # Excel e LibreOffice calcolano in virgola mobile: lo scarto ammesso è quello della rappresentazione, non un centesimo.
            uguale = numero is not None and abs(numero - atteso) <= Decimal('1e-9') * max(1, abs(atteso))
        if not uguale:
            problema = '%s: nel file %s, ricalcolato con Decimal %s' % (dove, calcolata, _scritto(atteso))
            if nome == PREZZI_ELEMENTARI:
                problema += ('; la formula del prezzo elementare è scelta alla scrittura dalla data della fonte e dal riporto: '
                             'riscrivi il file dal JSON con scrivi.')
            problemi.append(problema)

    return {'lavoro': formule[PREZZI_ELEMENTARI]['A2'].value, 'offerta': offerta, 'nuovi': nuovi, 'elementari': elementari,
            'pe': pe, 'date_diverse': date_diverse, 'per_ipotesi': per_ipotesi, 'problemi': problemi, 'senza_valore': senza_valore,
            'formule': len(attesi)}


def riepilogo(letto):
    pe = letto['pe']
    righe = ['Lavoro: %s' % letto['lavoro'], "Data dell'offerta: %s" % letto['offerta'],
             'Nuovi prezzi (conti dello script, con Decimal): %d' % len(letto['nuovi'])]
    for np in letto['nuovi']:
        if np['criterio'] == 'a':
            riga = '- %s | %s | %s | prezzo %s' % (np['codice'], np['descrizione'], np['um'], _scritto(np['prezzo']))
        else:
            riga = ('- %s | %s | %s | costo diretto %s | spese generali %s %s | costo diretto più spese generali %s | utile %s %s | '
                    'prezzo %s' % (np['codice'], np['descrizione'], np['um'], _scritto(np['costo']), _percento(np['p_sg']),
                                   _scritto(np['sg']), _scritto(np['con_sg']), _percento(np['p_u']), _scritto(np['utile']),
                                   _scritto(np['prezzo'])))
        if np['ribasso'] is not None:
            riga += ' | ribasso %s | prezzo dopo il ribasso %s' % (_percento(np['ribasso']), _scritto(np['dopo']))
        righe.append(riga)
    senza = [(n, el) for n, el in letto['elementari'].items() if el['senza_prezzo']]
    righe.append('Prezzi elementari senza prezzo («%s»): %d' % (DA_DEFINIRE, len(senza)))
    for n, el in senza:
        r = el['riga']
        righe.append('- N. %s | %s | %s | %s | in %s' % (n, pe.cell(r, 2).value, pe.cell(r, 3).value, pe.cell(r, 4).value,
                                                        ', '.join(el['usato_in'])))
    senza = [(n, el) for n, el in letto['elementari'].items() if el['senza_quantita_in']]
    righe.append('Elementi senza quantità («%s»): %d' % (DA_DEFINIRE, len(senza)))
    for n, el in senza:
        r = el['riga']
        righe.append('- N. %s | %s | %s | %s | in %s' % (n, pe.cell(r, 2).value, pe.cell(r, 3).value, pe.cell(r, 4).value,
                                                        ', '.join(el['senza_quantita_in'])))
    righe.append('Quantità per ipotesi: %d' % len(letto['per_ipotesi']))
    for codice, n, quantita, testo in letto['per_ipotesi']:
        r = letto['elementari'][n]['riga']
        righe.append('- %s | N. %s | %s | %s | %s | quantità %s | %s' % (codice, n, pe.cell(r, 2).value, pe.cell(r, 3).value,
                                                                       pe.cell(r, 4).value, _scritto(quantita), testo))
    righe.append('%s, per nuovo prezzo (conti dello script, con Decimal):' % DI_CUI_PER_IPOTESI)
    for np in letto['nuovi']:
        ipotesi = np['ipotesi']
        if not ipotesi['elementi']:
            righe.append('- %s | nessuna quantità per ipotesi' % np['codice'])
            continue
        elementi = '; '.join('%s %s' % (pe.cell(letto['elementari'][n]['riga'], 3).value, _scritto(h)) for n, h in ipotesi['elementi'])
        righe.append('- %s | %s su %s %s | quota %s | %s' % (np['codice'], _scritto(ipotesi['importo']),
                                                             'prezzo' if np['criterio'] == 'a' else 'costo diretto',
                                                             _scritto(ipotesi['base']), _quota(ipotesi['quota']), elementi))
    righe.append("Prezzi elementari con una data diversa da quella dell'offerta (%s) o senza data: %d"
                 % (letto['offerta'], len(letto['date_diverse'])))
    for n, r in letto['date_diverse']:
        da, citazione = pe.cell(r, 13).value, pe.cell(r, 14).value
        completo = isinstance(citazione, str) and citazione.strip()
        riporto = ('senza riporto' if pe.cell(r, 9).value is None
                   else "riporto ×%s deciso dall'utente: «%s»" % (pe.cell(r, 9).value, citazione) if da == 'utente' and completo
                   else 'riporto ×%s dalla fonte: %s' % (pe.cell(r, 9).value, citazione) if da == 'fonte' and completo
                   else 'riporto ×%s' % pe.cell(r, 9).value)
        righe.append('- N. %s | %s | %s | %s | data %s | %s, %s | %s' % (n, pe.cell(r, 2).value, pe.cell(r, 3).value, pe.cell(r, 4).value,
                                                                     pe.cell(r, 7).value, pe.cell(r, 5).value, pe.cell(r, 6).value,
                                                                     riporto))
    senza = [(n, el) for n, el in letto['elementari'].items() if el['senza_riporto']]
    righe.append("Prezzi elementari senza riporto alla data dell'offerta (%s): %d" % (letto['offerta'], len(senza))
                 + (" — il prezzo elementare è «%s» e va nella domanda di fine lavoro (chiedi_all_utente: «usalo così alla data "
                    "dell'offerta», «riportalo con un fattore che mi dai», «lascia da definire»); la cifra che l'utente detta è il prezzo, "
                    "non la scelta sulla data, anche quando nomina l'offerta. La risposta dell'utente si scrive nel JSON come riporto, poi "
                    'si riscrive il file: {"fattore": …, "motivo": "scelta dell\'utente: …", "da": "utente", "parole": …} con le parole '
                    "esatte dell'utente in chat, fattore 1 se sceglie di usare quel prezzo così com'è o il fattore che dà lui. Se invece la "
                    'fonte dice come riportarlo: {"fattore": …, "motivo": …, "da": "fonte", "riferimento": …} con la carta e la pagina '
                    'dove lo dice.' % DA_DEFINIRE
                    if senza else ''))
    for n, el in senza:
        r = el['riga']
        righe.append('- N. %s | %s | %s | %s | data %s | %s, %s | in %s' % (n, pe.cell(r, 2).value, pe.cell(r, 3).value, pe.cell(r, 4).value,
                                                                         pe.cell(r, 7).value, pe.cell(r, 5).value, pe.cell(r, 6).value,
                                                                         ', '.join(el['usato_in'])))
    if letto['problemi']:
        righe.append('Da correggere: %d' % len(letto['problemi']))
        righe += ['- ' + p for p in letto['problemi']]
    if letto['senza_valore']:
        righe.append('Le formule non hanno ancora un valore calcolato (%d su %d): ricalcola il file come dice la skill xlsx (recalc.py), '
                     'poi lancia controlla sul file ricalcolato.' % (letto['senza_valore'], letto['formule']))
    elif not letto['problemi']:
        righe.append("Formule: nessuna cella d'errore; ogni formula ha il valore ricalcolato con Decimal.")
    return '\n'.join(righe)


def _leggi_json(percorso):
    try:
        with open(percorso, encoding='utf-8') as f:
            return json.load(f, parse_float=Decimal)
    except json.JSONDecodeError as e:
        raise ErroreAnalisi('%s non è JSON (%s).' % (percorso, e))
    except OSError as e:
        raise ErroreAnalisi('%s non si apre (%s).' % (percorso, e))


def main(argv=None):
    ap = argparse.ArgumentParser(prog='nuovi_prezzi.py', description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest='comando', required=True)
    sc = sub.add_parser('scrivi')
    sc.add_argument('analisi')
    sc.add_argument('uscita')
    co = sub.add_parser('controlla')
    co.add_argument('xlsx')
    a = ap.parse_args(argv)
    if a.comando == 'scrivi':
        try:
            scrivi(analisi_dal_json(_leggi_json(a.analisi)), a.uscita)
        except ErroreAnalisi as e:
            print('Non scritto: %s' % e)
            return 1
        print('Scritto: %s' % os.path.abspath(a.uscita))
        percorso = a.uscita
    else:
        percorso = a.xlsx
    try:
        letto = rileggi(percorso)
    except ErroreAnalisi as e:
        print('Non controllato: %s' % e)
        return 1
    print(riepilogo(letto))
    if letto['problemi']:
        return 1
    if a.comando == 'controlla' and letto['senza_valore']:
        return 1
    return 0


if __name__ == '__main__':
    sys.exit(main())
