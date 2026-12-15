#!/usr/bin/env python3
"""La lista di chiusura del cantiere in un .xlsx, con la grafica dei documenti di Plintify.

    python3 chiusura.py scrivi <lista.json> <uscita.xlsx>
    python3 chiusura.py controlla <file.xlsx>

`scrivi` legge il JSON della lista e scrive il .xlsx: il foglio «Chiusura del cantiere», una riga per documento, e, se ci sono dei
conti (la congruità della manodopera, il consuntivo), il foglio «Conti», coi numeri delle carte e le formule. Il contenuto è tutto nel
JSON: lo script non aggiunge documenti, norme, chi, termini o stati, li impagina. `controlla` rilegge un file già ricalcolato (recalc.py
della skill xlsx, o dopo una modifica dell'utente): gli stati contati e le celle d'errore.

Il JSON:
    {"lavoro": "Ristrutturazione appartamento",
     "dati": ["Via delle Rose 12, Parma", "Committente: …", "Lavoro privato, CILA n. 214/2026"],
     "documenti": [
        {"documento": "Dichiarazione di conformità dell'impianto elettrico",
         "perche": "Rifacimento dell'impianto elettrico: relazione tecnica, p. 6",
         "norma": "DM 37/2008, art. 7, c. 1 (letto il 20/11/2026)",
         "redige": "…", "firma": "…", "termine": "…", "a_chi_va": "…",
         "stato": "c'è" | "manca" | "da verificare",
         "dove": "DiCo impianto elettrico.pdf, pp. 1-4"}],
     "conti": [
        {"titolo": "Congruità della manodopera",
         "righe": [{"chiave": "m", "voce": "Costo della manodopera", "valore": 12400, "formato": "euro", "fonte": "computo, cella H88"},
                   {"chiave": "v", "voce": "Valore dell'opera", "valore": 85000, "formato": "euro", "fonte": "computo, cella H90"},
                   {"voce": "Incidenza della manodopera", "formula": "{m}/{v}", "formato": "percentuale", "fonte": "calcolo"}]}]}

Una cella che il passo letto non dice si scrive «Non indicato» (SKILL.md): nel file è in grigio chiaro. Un conto è un
numero delle carte («valore», con la sua «fonte») o una formula sui numeri sopra («formula», con le chiavi fra graffe e solo + − × ÷ e
parentesi): il conto lo fa il foglio, non chi scrive il JSON. Solo libreria standard e openpyxl, più lo skill «stile» accanto a questo.

La grafica (del 23/11, rivista il 25/11): testata come il computo, senza riepilogo degli stati (
lo stato è già scritto su ogni riga, il conto lo dà «controlla» in chat), il nome del documento scuro col perché sotto, piccolo e grigio, senza grassetti, lo stato col pallino
colorato, la carta e la pagina nella colonna «Dove». Stampa verticale in una pagina di larghezza. Niente firme: è un registro, non un atto.
"""
import argparse
import json
import os
import re
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ERROR_CODES
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

# La veste viene dallo skill «stile» (colori, logo e riga del piano dell'azienda), che sta accanto a questo skill.
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', 'stile', 'scripts')))
import stile  # noqa: E402

FOGLIO = 'Chiusura del cantiere'
CONTI = 'Conti'
TIPO = 'Lista di chiusura del cantiere'
NON_LO_DICE = 'Non indicato'   # Corto, perché si ripete
# Gli stati di SKILL.md, col colore del pallino: calmi, come lo stato del prezzo nel computo.
STATI = {"c'è": '2F9E6E', 'manca': 'C0504D', 'da verificare': 'C99700'}
# Le colonne: (titolo, larghezza, campo del JSON). 143,5 in tutto, come il computo, per la stampa verticale.
COLONNE = (('N.', 5, None), ('Documento', 29, 'documento'), ('Norma', 21, 'norma'), ('Chi lo redige', 15, 'redige'),
           ('Chi lo firma', 16, 'firma'), ('Termine', 14, 'termine'), ('A chi va', 13, 'a_chi_va'), ('Stato', 15, 'stato'),
           ('Dove', 15.5, 'dove'))
CAMPI = ('documento', 'perche', 'norma', 'redige', 'firma', 'termine', 'a_chi_va', 'stato', 'dove')
COL_STATO = next(i for i, c in enumerate(COLONNE, 1) if c[2] == 'stato')
TESTATA = 4              # la testata delle colonne, subito sotto i dati del lavoro
PRIMA_RIGA = 5
FORMATI = {'euro': '#,##0.00', 'percentuale': '0.00%', 'numero': '#,##0.00'}
FORMULA = re.compile(r'^[\s{}a-zA-Z0-9_.,+\-*/()]+$')


class ErroreLista(Exception):
    pass


# ── Il JSON ───────────────────────────────────────────────────────────────────────────────────────────────────────────

def _testo(obj, campo, dove):
    v = obj.get(campo)
    if not isinstance(v, str) or not v.strip():
        raise ErroreLista('%s: «%s» manca o è vuoto (dove il passo letto non lo dice, scrivi «%s»)' % (dove, campo, NON_LO_DICE))
    return v.strip()


def lista_dal_json(dati):
    if not isinstance(dati, dict):
        raise ErroreLista('il JSON è un oggetto con «lavoro», «dati», «documenti» e, se servono, «conti»')
    lista = {'lavoro': _testo(dati, 'lavoro', 'la lista'), 'dati': [str(d).strip() for d in dati.get('dati') or [] if str(d).strip()]}
    docs = dati.get('documenti')
    if not isinstance(docs, list) or not docs:
        raise ErroreLista('«documenti» è un elenco con almeno un documento')
    lista['documenti'] = []
    for k, d in enumerate(docs, 1):
        dove = 'documento %d' % k
        if not isinstance(d, dict):
            raise ErroreLista('%s: è un oggetto coi campi %s' % (dove, ', '.join(CAMPI)))
        riga = {c: _testo(d, c, dove) for c in CAMPI}
        if riga['stato'] not in STATI:
            raise ErroreLista('%s: lo stato è uno di %s, non «%s»' % (dove, ', '.join('«%s»' % s for s in STATI), riga['stato']))
        lista['documenti'].append(riga)
    lista['conti'] = []
    chiavi = set()
    for g, conto in enumerate(dati.get('conti') or [], 1):
        dove = 'conto %d' % g
        if not isinstance(conto, dict) or not isinstance(conto.get('righe'), list) or not conto['righe']:
            raise ErroreLista('%s: è un oggetto con «titolo» e «righe»' % dove)
        righe = []
        for n, r in enumerate(conto['righe'], 1):
            dr = '%s, riga %d' % (dove, n)
            voce, fonte = _testo(r, 'voce', dr), _testo(r, 'fonte', dr)
            formato = r.get('formato', 'euro')
            if formato not in FORMATI:
                raise ErroreLista('%s: il formato è uno di %s' % (dr, ', '.join(FORMATI)))
            chiave = r.get('chiave')
            if chiave is not None and (not isinstance(chiave, str) or not re.fullmatch(r'[a-zA-Z_][a-zA-Z0-9_]*', chiave) or chiave in chiavi):
                raise ErroreLista('%s: la chiave è un nome di lettere, cifre e _, unico in tutti i conti' % dr)
            if ('valore' in r) == ('formula' in r):
                raise ErroreLista('%s: o «valore» (un numero delle carte) o «formula» (un conto sui numeri sopra)' % dr)
            if 'valore' in r:
                v = r['valore']
                if not isinstance(v, (int, float)) or isinstance(v, bool):
                    raise ErroreLista('%s: «valore» è un numero' % dr)
                righe.append({'voce': voce, 'fonte': fonte, 'formato': formato, 'chiave': chiave, 'valore': v})
            else:
                f = r['formula']
                usate = set(re.findall(r'\{([^}]*)\}', f)) if isinstance(f, str) else set()
                if not isinstance(f, str) or not FORMULA.match(f) or not usate or re.search(r'[a-zA-Z_]', re.sub(r'\{[^}]*\}', '', f)):
                    raise ErroreLista('%s: la formula usa le chiavi fra graffe e solo numeri, + - * / e parentesi, come «{m}/{v}»' % dr)
                if usate - chiavi:
                    raise ErroreLista('%s: la formula usa %s, che non è una chiave di una riga sopra' % (dr, ', '.join(sorted(usate - chiavi))))
                righe.append({'voce': voce, 'fonte': fonte, 'formato': formato, 'chiave': chiave, 'formula': f})
            if chiave:
                chiavi.add(chiave)
        lista['conti'].append({'titolo': _testo(conto, 'titolo', dove), 'righe': righe})
    return lista


# ── Il file ───────────────────────────────────────────────────────────────────────────────────────────────────────────

class _Veste:
    def __init__(self, marchio):
        self.m, self.c = marchio, marchio.colori

    def corpo(self, punti):
        return round((punti + stile.PIU) * stile.GRANDE * 2) / 2

    def font(self, punti=9, grassetto=False, colore=None):
        return Font(name=stile.F, size=self.corpo(punti), bold=grassetto, color=colore or self.c.INK)

    def pezzi(self, *parti):
        """Un testo a più pezzi nella stessa cella: (testo, punti, grassetto, colore)."""
        return CellRichText(*[TextBlock(InlineFont(rFont=stile.F, sz=self.corpo(p), b=b, color=col), t) for t, p, b, col in parti])

    def righe(self, testo, larghezza, punti, grassetto=False):
        return stile.righe_del_testo(testo, larghezza * stile.GRANDE, self.corpo(punti), grassetto, 10)


def _testata(v, ws):
    ws.sheet_view.showGridLines = False
    for i, (_, w, _) in enumerate(COLONNE, 1):
        ws.column_dimensions[L(i)].width = round(w * stile.GRANDE, 1)
    n = len(COLONNE)
    alto = round(24 * stile.GRANDE)
    if v.m.logo:
        from openpyxl.drawing.image import Image as XLImage
        from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
        from openpyxl.drawing.xdr import XDRPositiveSize2D
        im = XLImage(v.m.logo)
        im.width, im.height = round(im.width * alto / im.height), alto
        im.anchor = OneCellAnchor(_from=AnchorMarker(col=0, colOff=7 * stile.EMU, row=0, rowOff=0),
                                  ext=XDRPositiveSize2D(im.width * stile.EMU, im.height * stile.EMU))
        ws.add_image(im)
    elif v.m.intestazione:
        ws.cell(1, 1, ' · '.join(v.m.intestazione)).font = v.font(8.5, False, v.c.INK2)
        ws.cell(1, 1).alignment = Alignment(vertical='center', horizontal='left', indent=1)
    ws.row_dimensions[1].height = round(alto * 0.75, 1)
    stile.segna_il_ruolo(ws, 1, 'tipo')
    return n


def scrivi(lista, uscita, marchio=None):
    v = _Veste(marchio or stile.Marchio.dalle_carte())
    wb = Workbook()
    ws = wb.active
    ws.title = FOGLIO
    n = _testata(v, ws)
    larga = sum(w for _, w, _ in COLONNE)
    ws.merge_cells(start_row=1, start_column=n - 3, end_row=1, end_column=n)
    c = ws.cell(1, n - 3, TIPO)
    c.font = v.font(8.5, False)   # grassetto solo sul titolo del lavoro
    c.alignment = Alignment(vertical='center', horizontal='right', indent=1)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n)
    c = ws.cell(2, 1, lista['lavoro'])
    c.font = v.font(11, True)
    c.alignment = Alignment(vertical='bottom', horizontal='left', wrap_text=True, indent=1)
    ws.row_dimensions[2].height = round(max(28, v.righe(lista['lavoro'], larga, 11, True) * stile.interlinea(v.corpo(11)) / stile.GRANDE + 14) * stile.GRANDE, 1)
    stile.segna_il_ruolo(ws, 2, 'titolo')
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=n)
    testo = '   ·   '.join(lista['dati'])
    c = ws.cell(3, 1, testo)
    c.font = v.font(8.5, False, v.c.MUT)
    c.alignment = Alignment(vertical='top', horizontal='left', wrap_text=True, indent=1)
    ws.row_dimensions[3].height = round((max(1, v.righe(testo, larga, 8.5)) * stile.interlinea(v.corpo(8.5)) / stile.GRANDE + 10) * stile.GRANDE, 1)
    stile.segna_il_ruolo(ws, 3, 'dati')

    docs = lista['documenti']
    ultima = PRIMA_RIGA + len(docs) - 1
    for i, (tit, _, _) in enumerate(COLONNE, 1):
        c = ws.cell(TESTATA, i, tit)
        c.font = v.font(7.5, False, v.c.INK2)
        c.fill = PatternFill('solid', fgColor=v.c.SOFT)
        c.alignment = Alignment(vertical='center', horizontal='center' if i == 1 else 'left', indent=0 if i == 1 else 1, wrap_text=True)
    ws.row_dimensions[TESTATA].height = round(30 * stile.GRANDE, 1)
    stile.segna_il_ruolo(ws, TESTATA, 'colonne')
    ws.freeze_panes = 'A%d' % PRIMA_RIGA
    ws.print_title_rows = '%d:%d' % (TESTATA, TESTATA)

    filo = Side(style='thin', color=v.c.LINE2)
    lin = stile.interlinea(v.corpo(8.5)) / stile.GRANDE
    for k, d in enumerate(docs, 1):
        r = PRIMA_RIGA + k - 1
        c = ws.cell(r, 1, k)
        c.font = v.font(8, False, v.c.FAINT)
        c.alignment = Alignment(vertical='top', horizontal='center')
        ws.cell(r, 2).value = v.pezzi((d['documento'], 9, False, v.c.INK), ('\n' + d['perche'], 7.5, False, v.c.MUT))
        alte = [v.righe(d['documento'], COLONNE[1][1], 9) * stile.interlinea(v.corpo(9)) / stile.GRANDE
                + v.righe(d['perche'], COLONNE[1][1], 7.5) * stile.interlinea(v.corpo(7.5)) / stile.GRANDE]
        for i, (_, w, campo) in enumerate(COLONNE, 1):
            if campo in ('documento', 'stato', None):
                continue
            t = d[campo]
            c = ws.cell(r, i, t)
            punti = 7.5 if campo == 'dove' else 8.5
            c.font = v.font(punti, False, v.c.FAINT if t == NON_LO_DICE else (v.c.MUT if campo == 'dove' else v.c.INK2))
            alte.append(v.righe(t, w, punti) * stile.interlinea(v.corpo(punti)) / stile.GRANDE)
        ws.cell(r, COL_STATO).value = v.pezzi(('●', 7, False, STATI[d['stato']]), ('  ' + d['stato'], 8.5, False, v.c.INK))
        alte.append(lin)
        # il testo sta in mezzo alla sua riga, con l'aria sopra e sotto: non tocca i fili
        ws.cell(r, 1).alignment = Alignment(vertical='center', horizontal='center')
        for i in range(2, n + 1):
            ws.cell(r, i).alignment = Alignment(vertical='center', horizontal='left', wrap_text=True, indent=1)   # senza, LibreOffice ignora il margine
        ws.row_dimensions[r].height = round(max(alte) * stile.GRANDE + 2 * stile.ARIA, 1)   # ARIA sopra e sotto il testo, come nel computo
        stile.segna_il_ruolo(ws, r, 'voce')
        if k < len(docs):
            for i in range(1, n + 1):
                ws.cell(r, i).border = Border(bottom=filo)

    ws.print_area = 'A1:%s%d' % (L(n), ultima)
    ws.page_setup.paperSize = 9
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    stile.margini(ws)
    ws.print_options.horizontalCentered = True
    if v.m.riga:
        r = ultima + 2
        stile.segna_il_ruolo(ws, r - 1, 'aria')
        c = ws.cell(r, 1, v.m.riga)
        c.font = v.font(7.5, False, v.c.FAINT)
        c.alignment = Alignment(vertical='bottom', indent=1)
        ws.row_dimensions[r].height = round(30 * stile.GRANDE, 1)
        stile.segna_il_ruolo(ws, r, 'piano')
        stile.fuori_dalla_stampa(ws, r)

    if lista['conti']:
        _conti(v, wb, lista)
    stile.scrivi_le_righe_da_tenere(wb)
    stile.scrivi_i_ruoli(wb)
    stile.per_excel(wb)   # Excel va a capo prima di LibreOffice: il file tiene l'altezza più alta, il PDF torna a quella di LibreOffice
    stile.scrivi_il_pie(wb, v.m)
    wb.save(uscita)
    stile._scrivi_proprieta(uscita, stile._proprieta(v.m), v.m.emittente == 'anonimo')
    stile.ricalcola_o_avvisa(uscita)   # e lo dice se non riesce; il risultato accanto a ogni formula: senza, le anteprime mostrano le celle vuote
    return uscita


def _conti(v, wb, lista):
    """Il foglio dei conti con i pezzi dello stile: un capitolo per conto, una riga per numero con la sua fonte, il valore in fondo come
    l'importo del computo."""
    x = stile.NuovoExcel(v.m)
    x.wb = wb
    f = x.foglio(CONTI, 'Conti della chiusura', lista['lavoro'], lista['dati'],
                 [('Voce', 52, 'l'), ('Fonte', 71.5, 'l'), ('Valore', 20, 'r')], logo=False)
    for conto in lista['conti']:
        f.capitolo(None, conto['titolo'])
        celle = {}
        for r in conto['righe']:
            if 'valore' in r:
                valore = r['valore']
            else:
                valore = '=' + re.sub(r'\{([^}]*)\}', lambda m: celle[m.group(1)], r['formula'])
            riga = f.riga([r['voce'], r['fonte'], valore], formati={3: FORMATI[r['formato']]})
            if r['chiave']:
                celle[r['chiave']] = 'C%d' % riga


# ── Il controllo ──────────────────────────────────────────────────────────────────────────────────────────────────────

def rileggi(percorso):
    if not os.path.exists(percorso):
        raise ErroreLista('il file %s non c\'è' % percorso)
    wb = load_workbook(percorso, data_only=True, rich_text=True)
    if FOGLIO not in wb.sheetnames:
        raise ErroreLista('il file non ha il foglio «%s»' % FOGLIO)
    ws = wb[FOGLIO]
    problemi, conta = [], {s: 0 for s in STATI}
    documenti = 0
    r = PRIMA_RIGA
    while ws.cell(r, 2).value not in (None, ''):
        documenti += 1
        s = str(ws.cell(r, COL_STATO).value or '').replace('●', '').strip()
        if s in conta:
            conta[s] += 1
        else:
            problemi.append('%s%d: lo stato «%s» non è uno di %s' % (L(COL_STATO), r, s, ', '.join(STATI)))
        r += 1
    for foglio in wb.worksheets:
        for riga in foglio.iter_rows():
            for c in riga:
                if isinstance(c.value, str) and c.value in ERROR_CODES:
                    problemi.append('%s!%s: %s' % (foglio.title, c.coordinate, c.value))
    return {'documenti': documenti, 'stati': conta, 'problemi': problemi}


def riepilogo(letto):
    return '%d documenti: %s' % (letto['documenti'], ', '.join('%d %s' % (n, s) for s, n in letto['stati'].items()))


def main(argv=None):
    ap = argparse.ArgumentParser(prog='chiusura.py', description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest='comando', required=True)
    sc = sub.add_parser('scrivi')
    sc.add_argument('lista')
    sc.add_argument('uscita')
    co = sub.add_parser('controlla')
    co.add_argument('xlsx')
    a = ap.parse_args(argv)
    if a.comando == 'scrivi':
        try:
            with open(a.lista, encoding='utf-8') as fh:
                scrivi(lista_dal_json(json.load(fh)), a.uscita)
        except (ErroreLista, json.JSONDecodeError) as e:
            print('Non scritto: %s' % e)
            return 1
        print('Scritto: %s' % os.path.abspath(a.uscita))
        percorso = a.uscita
    else:
        percorso = a.xlsx
    try:
        letto = rileggi(percorso)
    except ErroreLista as e:
        print('Non controllato: %s' % e)
        return 1
    print(riepilogo(letto))
    for p in letto['problemi']:
        print('- ' + p)
    return 1 if letto['problemi'] else 0


if __name__ == '__main__':
    sys.exit(main())
