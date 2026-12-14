"""La veste dei file del SAL: la grafica approvata il 22/11, con i colori e il logo del marchio dello skill
«stile». Cambia solo l'aspetto: testi, numeri e formule li scrive sal.py e non si toccano.

- Testata come il computo: nel primo foglio di ogni file il logo (se chi emette il file è l'azienda), il tipo di foglio a destra; poi il
  titolo dell'opera e la riga dei dati; la testata delle colonne celeste, a due piani nel Registro e nel SAL (il gruppo sopra, le sue
  colonne sotto su un celeste più chiaro), bloccata e ripetuta in stampa.
- Fonte come colonna di lavoro nel Libretto, nel Registro e nel SAL: in Excel sì, in stampa no. Le Note del Certificato e della Fattura
  restano in stampa.
- I risultati in grassetto, il totale finale nel riquadro (acconto da corrispondere, importo del certificato, quanto si versa).
- Firme vuote con la riga e il ruolo staccato sotto. Nessun testo tagliato: ogni riga si alza quanto serve, misurata col carattere.
- Il piè di pagina lo mette l'applicazione all'uscita; la riga del piano sta anche in una cella in fondo al primo foglio.
"""
from __future__ import annotations

from decimal import Decimal

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string as IDX
from openpyxl.utils import get_column_letter as L

import stile

GRANDE, PIU = stile.GRANDE, stile.PIU
# L'orientamento: verticale se il foglio sta nella larghezza del computo con la descrizione ancora leggibile; altrimenti
# orizzontale. Un documento, un orientamento: il foglio più largo decide per tutto il file.
LARGO_VERTICALE = 143.5
LARGO_ORIZZONTALE = round(143.5 * (841.9 - 2 * 0.47 * 72) / (595.3 - 2 * 0.47 * 72), 1)
DESCR_MIN = 38

TESTATE = {
    'Libretto': ['Codice', 'Descrizione', 'U.M.', 'SAL', 'Par.ug.', 'Lung.', 'Larg.', 'H/peso', 'Quantità'],
    'Registro': ['Codice', 'Descrizione', 'U.M.', 'Prezzo €', 'Quantità', 'Importo €', 'Quantità', 'Importo €', 'Ribasso'],
    'SAL': ['Codice', 'Descrizione', 'U.M.', 'Prezzo €', 'Precedente', 'Del periodo', 'A tutto il SAL', 'Precedente', 'Del periodo',
            'A tutto il SAL'],
    'Certificato': ['Voce', 'Importo €', 'Note'],
    'Fattura': ['Voce', 'Importo €', 'Note'],
}
GRUPPI = {'Registro': [('E', 'F', 'A tutto il SAL precedente'), ('G', 'H', 'A tutto il SAL n. %d')],
          'SAL': [('E', 'G', 'Quantità'), ('H', 'J', 'Importo €')]}
FORTI = ('Importo dei lavori', 'Importo netto dei lavori', 'Corrispettivo maturato', 'Acconti già corrisposti',
         'Lavori soggetti a ribasso', 'Lavori non soggetti a ribasso', 'Altre somme')
LAVORO = 'Colonna di lavoro: in Excel sì, in stampa no'


def _numero(c):
    return c.data_type == 'f' or (isinstance(c.value, (int, float, Decimal)) and not isinstance(c.value, bool))


class Veste:
    """La veste di un file: il marchio di chi lo emette, la nota in testa (per esempio la bozza dell'impresa) e i suoi fogli."""

    def __init__(self, marchio: stile.Marchio, nota: str | None = None):
        self.m, self.nota, self.fogli = marchio, nota, []
        c = marchio.colori
        self.INK, self.INK2, self.MUT, self.FAINT, self.LINE2 = c.INK, c.INK2, c.MUT, c.FAINT, c.LINE2
        self.SOFT, self.ACC_T, self.TOT, self.TOT_T = c.SOFT, c.ACC_T, c.TOT, c.TOT_T
        self.SOFT2 = stile._mescola(c.SOFT, 0.55)   # la riga sotto il gruppo: lo stesso celeste, più chiaro

    # ── i pezzi ──
    @staticmethod
    def corpo(size):
        return round((size + PIU) * GRANDE * 2) / 2

    def font(self, size=9, bold=False, color=None):
        return Font(name=stile.F, size=self.corpo(size), bold=bold, color=color or self.INK)

    @staticmethod
    def fill(c):
        return PatternFill('solid', fgColor=c)

    def misura(self, testo, larghezza, size, bold=False, rientro_px=0):
        return stile.righe_del_testo(testo or '', larghezza * GRANDE, self.corpo(size), bold, rientro_px)

    def linea(self, size):
        return stile.interlinea(self.corpo(size)) / GRANDE

    # ── la testata, scritta quando nasce il foglio ──
    def testata(self, fo, colonne):
        ws, nome, C = fo.ws, fo.nome, fo.C
        ws.sheet_view.showGridLines = False
        fo.lavoro = colonne[-1][0] == 'Fonte'
        fo.ncol = len(colonne) - (1 if fo.lavoro else 0)
        fo.ultima = L(fo.ncol)
        primo = not self.fogli
        self.fogli.append(fo)
        alto = round(24 * GRANDE)
        if primo and self.m.logo:
            from openpyxl.drawing.image import Image as XLImage
            from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
            from openpyxl.drawing.xdr import XDRPositiveSize2D
            logo = XLImage(self.m.logo)
            logo.width, logo.height = round(logo.width * alto / logo.height), alto
            logo.anchor = OneCellAnchor(_from=AnchorMarker(col=0, colOff=7 * stile.EMU, row=0, rowOff=0),
                                        ext=XDRPositiveSize2D(logo.width * stile.EMU, logo.height * stile.EMU))
            ws.add_image(logo)
        elif primo and self.m.intestazione:
            c = ws.cell(1, 1, ' · '.join(self.m.intestazione))
            c.font = self.font(8.5, False, self.INK2)
            c.alignment = Alignment(vertical='center', horizontal='left', indent=1)
        ws.row_dimensions[1].height = round(alto * 0.75, 1)
        da = 3 if fo.ncol > 4 else 2
        ws.merge_cells(start_row=1, start_column=da, end_row=1, end_column=fo.ncol)
        c = ws.cell(1, da, fo.titolo)
        c.font = self.font(8.5, False)
        c.alignment = Alignment(vertical='center', horizontal='right', indent=1)
        coppie = list(C['intestazione'])
        opera = coppie.pop(0)[1] if coppie else ''
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=fo.ncol)
        c = ws.cell(2, 1, opera)
        c.font = self.font(11, True)
        c.alignment = Alignment(vertical='bottom', horizontal='left', wrap_text=True, indent=1)
        dati = ['%s: %s' % (e, v) for e, v in coppie] + ([self.nota] if self.nota else [])
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=fo.ncol)
        c = ws.cell(3, 1, '   ·   '.join(dati))
        c.font = self.font(8.5, False, self.MUT)
        c.alignment = Alignment(vertical='top', horizontal='left', wrap_text=True, indent=1)
        fo.r = 3
        gruppi = GRUPPI.get(nome)
        if gruppi:
            fo.r += 1
            for a, b, t in gruppi:
                ws.merge_cells('%s%d:%s%d' % (a, fo.r, b, fo.r))
                c = ws['%s%d' % (a, fo.r)]
                c.value = t % C['sal'] if '%d' in t else t
                c.font = self.font(7.5, False, self.INK2)
                c.alignment = Alignment(vertical='center', horizontal='center')
                for col in range(IDX(a), IDX(b) + 1):   # un filo bianco separa il gruppo dalle sue colonne
                    ws.cell(fo.r, col).border = Border(bottom=Side(style='thin', color='FFFFFF'))
            for col in range(1, fo.ncol + 1):
                ws.cell(fo.r, col).fill = self.fill(self.SOFT)
        fo.r += 1
        fo.testata = fo.r
        fo.ribasso = nome != 'Registro' or bool(colonne[8][0])
        confine = {L(IDX(a) - 1) for a, b, _ in (gruppi or [])} | {b for a, b, _ in (gruppi or [])}
        for i, t in enumerate(TESTATE[nome], 1):
            if i > fo.ncol:
                break
            if nome == 'Registro' and i == 9 and not fo.ribasso:
                t = ''
            c = ws.cell(fo.r, i, t)
            c.font = self.font(7.5, False, self.INK2)
            c.fill = self.fill(self.SOFT)
            numero = (nome in ('Certificato', 'Fattura') and i == 2) or (nome not in ('Certificato', 'Fattura') and i >= 4 and t not in ('Ribasso', 'SAL'))
            c.alignment = Alignment(vertical='center', horizontal='right' if numero else ('center' if t in ('SAL', 'U.M.', 'Ribasso') else 'left'),
                                    indent=0 if t in ('SAL', 'U.M.', 'Ribasso') else 1, wrap_text=True)
        if gruppi:
            # la testata a due piani: il gruppo in alto, le sue colonne sotto su un celeste più chiaro; le colonne fuori dai gruppi
            # occupano i due piani; un filo bianco separa un gruppo dall'altro
            g, s = fo.r - 1, fo.r
            nei_gruppi = {k for a, b, _ in gruppi for k in range(IDX(a), IDX(b) + 1)}
            for col in range(1, fo.ncol + 1):
                c = ws.cell(s, col)
                if col in nei_gruppi:
                    c.fill = self.fill(self.SOFT2)
                    c.font = self.font(7.5, False, self.INK2)
                else:
                    v, al, fm = c.value, c.alignment, c.number_format
                    sopra = ws.cell(g, col)
                    sopra.value, sopra.font, sopra.number_format = v, self.font(7.5, False, self.INK2), fm
                    sopra.alignment = Alignment(vertical='center', horizontal=al.horizontal, indent=al.indent, wrap_text=True)
                    c.value = None
                    ws.merge_cells(start_row=g, start_column=col, end_row=s, end_column=col)
            bianco = Side(style='medium', color='FFFFFF')
            for a, b, _ in gruppi:
                for r in (g, s):
                    c = ws['%s%d' % (a, r)]
                    c.border = Border(left=bianco, bottom=c.border.bottom)
                    if IDX(b) + 1 <= fo.ncol:
                        c = ws.cell(r, IDX(b) + 1)
                        c.border = Border(left=bianco, bottom=c.border.bottom)
        ws.print_title_rows = '%d:%d' % (fo.testata - (1 if gruppi else 0), fo.testata)
        ws.freeze_panes = 'A%d' % (fo.testata + 1)

    # ── la rifinitura, a file finito ──
    def rifinisci(self, attesi):
        if not self.fogli:
            return

        def massimo(foglio, colonne):
            vals = [abs(v) for (f, cella), v in attesi.items() if f == foglio and cella.rstrip('0123456789') in colonne]
            return max(vals) if vals else Decimal(0)

        def numero(valore, size=9.5):   # la colonna di un importo è larga quanto il suo numero più lungo
            return (len(f'{abs(valore):,.2f}') + 3.5) * (size + PIU) / 11 + 0.5

        larghe = {}
        for fo in self.fogli:
            n = fo.nome
            if n == 'Libretto':
                w = {'A': 9.5, 'C': 6, 'D': 6.5, 'E': 7.5, 'F': 8, 'G': 8, 'H': 8, 'I': max(11, numero(massimo(n, 'I')))}
            elif n == 'Registro':
                imp = max(13, numero(massimo(n, 'FH')))
                w = {'A': 9.5, 'C': 6, 'D': max(10, numero(massimo(n, 'D'), 9)), 'E': 11, 'F': imp, 'G': 11, 'H': imp,
                     'I': 8 if fo.ribasso else 0.6}
            elif n == 'SAL':
                imp = max(13, numero(massimo(n, 'HIJ')))
                w = {'A': 9.5, 'C': 6, 'D': max(10, numero(massimo(n, 'D'), 9)), 'E': 11.5, 'F': 11.5, 'G': 11.5, 'H': imp, 'I': imp,
                     'J': imp}
            else:
                w = {'A': 72, 'B': max(14, numero(massimo(n, 'B')))}
            larghe[n] = w
        minime = [sum(larghe[fo.nome].values()) + (30 if fo.nome in ('Certificato', 'Fattura') else DESCR_MIN) for fo in self.fogli]
        orizzontale = any(m > LARGO_VERTICALE for m in minime)
        totale = LARGO_ORIZZONTALE if orizzontale else LARGO_VERTICALE
        for fo in self.fogli:
            w = dict(larghe[fo.nome])
            libera = 'C' if fo.nome in ('Certificato', 'Fattura') else 'B'
            w[libera] = totale - sum(w.values())
            fo.larghe = w
            for c, x in w.items():
                fo.ws.column_dimensions[c].width = round(x * GRANDE, 1)
            if fo.nome == 'Registro' and not fo.ribasso:   # senza ribasso la colonna non serve: nascosta, né in Excel né in stampa
                fo.ws.column_dimensions['I'].hidden = True
            if fo.lavoro:
                self._lavoro(fo)
            if orizzontale:
                fo.ws.page_setup.orientation = 'landscape'
            self._righe(fo)
            self._stampa(fo)
        if self.m.riga:
            self._riga_del_piano(self.fogli[0])

    def _lavoro(self, fo):
        """La fonte nel file: colonna larga, piccola e grigia, staccata dai numeri; fuori dall'area di stampa."""
        ws, cl = fo.ws, L(fo.ncol + 1)
        ws.column_dimensions[cl].width = round(95 * GRANDE, 1)
        for r in range(fo.testata + 1, fo.r + 1):
            c = ws['%s%d' % (cl, r)]
            if c.value:
                c.font = self.font(8, False, self.MUT)
                c.alignment = Alignment(vertical='center', horizontal='left', wrap_text=True, indent=2)
        c = ws['%s%d' % (cl, fo.testata)]
        c.value = 'Fonte'
        c.font = self.font(7.5, False, self.MUT)
        c.fill = self.fill('FFF8E1')
        c.alignment = Alignment(vertical='center', horizontal='left', indent=2)
        c = ws['%s%d' % (cl, fo.testata - 1 if fo.nome in GRUPPI else 2)]
        c.value = LAVORO
        c.font = self.font(7.5, False, '7A5A00')
        c.alignment = Alignment(vertical='bottom', horizontal='left', indent=2)

    def _righe(self, fo):
        ws, n, w = fo.ws, fo.nome, fo.larghe
        tutta = sum(w.values())
        ws.row_dimensions[2].height = round(max(28, self.misura(ws['A2'].value, tutta, 11, True, 7) * self.linea(11) + 14) * GRANDE, 1)
        ws.row_dimensions[3].height = round((self.misura(ws['A3'].value, tutta, 8.5, False, 7) * self.linea(8.5) + 16) * GRANDE, 1)
        if n in GRUPPI:
            ws.row_dimensions[fo.testata - 1].height = round(22 * GRANDE, 1)
            ws.row_dimensions[fo.testata].height = round(26 * GRANDE, 1)
        else:
            ws.row_dimensions[fo.testata].height = round(30 * GRANDE, 1)
        ultima_num = {'Libretto': 'I', 'Registro': 'H', 'SAL': 'J', 'Certificato': 'B', 'Fattura': 'B'}[n]
        confine = ({L(IDX(a) - 1) for a, b, _ in GRUPPI.get(n, [])}
                   | {L(k) for a, b, _ in GRUPPI.get(n, []) for k in range(IDX(a), IDX(b) + 1)})
        corpo_rows = [r for r in range(fo.testata + 1, fo.r + 1) if r in fo.ruoli and fo.ruoli[r] not in ('linea', 'ruolo')]
        fo.ultima_stampa = fo.r

        def numeri(r, bold=False, colore=None, size=9, verticale='center'):
            for col in range(1, fo.ncol + 1):
                c = ws.cell(r, col)
                if _numero(c):
                    c.font = self.font(size, bold, colore)
                    c.alignment = Alignment(vertical=verticale, horizontal='right', indent=1)   # il margine dentro la colonna

        def testo(r, col, size=9, bold=False, colore=None, **al):
            c = ws['%s%d' % (col, r)]
            c.font = self.font(size, bold, colore)
            if al.get('indent') and 'horizontal' not in al:
                al['horizontal'] = 'left'   # senza, LibreOffice ignora il rientro
            c.alignment = Alignment(vertical=al.pop('vertical', 'center'), wrap_text=True, **al)
            return c

        def alto(r, h):
            ws.row_dimensions[r].height = round(h * GRANDE, 1)

        def filetto(r):
            for col in range(1, fo.ncol + 1):
                ws.cell(r, col).border = Border(bottom=Side(style='thin', color=self.LINE2))

        def box(r, da, a, etichetta_col):
            for col in range(IDX(da), IDX(a) + 1):
                ws.cell(r, col).fill = self.fill(self.TOT)
            c = ws['%s%d' % (etichetta_col, r)]
            c.font = self.font(9, False, self.TOT_T)
            c.alignment = Alignment(vertical='center', horizontal='left', wrap_text=True, indent=1)
            numeri(r, True, self.TOT_T, 9.5)

        if n == 'Libretto':
            # In stampa la voce resta con le sue prime righe del libretto: i salti li mette l'uscita.
            for r in corpo_rows:
                if fo.ruoli[r] and ws['B%d' % r].value != 'Categoria a corpo':
                    righe = []
                    for x in corpo_rows[corpo_rows.index(r) + 1:]:
                        if fo.ruoli[x]:
                            break
                        righe.append(x)
                    stile.tieni_il_capitolo(ws, r, righe)
            # L'aria come nel computo: una riga vuota di ARIA sopra la voce (la scrive sal.py), la voce in alto con codice e
            # unità alla prima riga della descrizione, le misure STACCO sotto e a passo fisso, ARIA sotto l'ultima misura e lì il filo.
            def misura_di(r):
                return r + 1 in corpo_rows and not fo.ruoli.get(r + 1)
            for r in corpo_rows:
                b = ws['B%d' % r].value
                if fo.ruoli[r] and b == 'Categoria a corpo':      # la sotto-testata delle categorie a corpo
                    for col in range(1, fo.ncol + 1):
                        ws.cell(r, col).font = self.font(7.5, False, self.INK2)
                        ws.cell(r, col).fill = self.fill(self.SOFT)
                        if ws.cell(r, col).value is not None:
                            a = ws.cell(r, col).alignment
                            ws.cell(r, col).alignment = Alignment(vertical='center', horizontal=a.horizontal or 'left', indent=1, wrap_text=True)
                    alto(r, 26)
                    continue
                if fo.ruoli[r]:                                     # la voce: codice, descrizione, unità sopra le quantità
                    if r - 1 not in fo.ruoli and r - 1 > fo.testata:
                        ws.row_dimensions[r - 1].height = stile.ARIA
                        stile.tieni_con_la_successiva(ws, r - 1)
                    testo(r, 'A', 8, False, self.MUT, vertical='top', indent=1)
                    testo(r, 'B', 9, vertical='top', indent=1)
                    testo(r, 'C', 8.5, False, self.MUT, horizontal='center', vertical='top')   # L'unità nella sua colonna
                    seguono = misura_di(r)
                    ws.row_dimensions[r].height = round(self.misura(b, w['B'], 9, False, 10) * stile.interlinea(self.corpo(9))
                                                        + (stile.STACCO if seguono else stile.ARIA), 1)
                    if not seguono:
                        filetto(r)
                else:                                               # una riga del libretto
                    testo(r, 'A', 7.5, False, self.FAINT, vertical='top', indent=1)
                    testo(r, 'B', 8, False, self.MUT, vertical='top', indent=2)
                    testo(r, 'D', 8, False, self.MUT, horizontal='center', vertical='top')
                    for col in 'EFGH':
                        c = ws['%s%d' % (col, r)]
                        if c.value is not None:
                            c.font = self.font(9, False, self.MUT)
                            c.alignment = Alignment(vertical='top', horizontal='right', indent=1)
                    h = ws['I%d' % r]
                    h.font = self.font(9)
                    h.alignment = Alignment(vertical='top', horizontal='right', indent=1)
                    ultima = not misura_di(r)
                    righe_testo = max(self.misura(b, w['B'], 8, False, 20) * stile.interlinea(self.corpo(8)), stile.interlinea(self.corpo(9)))
                    ws.row_dimensions[r].height = round(righe_testo + (stile.ARIA if ultima else stile.PASSO), 1)
                    if ultima:
                        filetto(r)
        elif n in ('Registro', 'SAL'):
            voci = [r for r in corpo_rows if ws['A%d' % r].value]
            dopo = [r for r in corpo_rows if not ws['A%d' % r].value]
            if voci and dopo:   # i totali stanno insieme, con l'ultima voce sopra
                stile.tieni_con_la_successiva(ws, *range(voci[-1], dopo[-1]))
            for k, r in enumerate(voci):
                if r - 1 not in fo.ruoli and r - 1 > fo.testata:   # la riga d'aria sopra la voce, come nel computo
                    ws.row_dimensions[r - 1].height = stile.ARIA
                    stile.tieni_con_la_successiva(ws, r - 1)
                testo(r, 'A', 8, False, self.MUT, vertical='top', indent=1)
                testo(r, 'B', 9, vertical='top', indent=1)
                testo(r, 'C', 8.5, False, self.MUT, horizontal='center', vertical='top')
                if n == 'Registro':
                    testo(r, 'I', 8.5, False, self.MUT, horizontal='center', vertical='top')
                numeri(r, verticale='top')
                ws.row_dimensions[r].height = round(self.misura(ws['B%d' % r].value, w['B'], 9, False, 10) * stile.interlinea(self.corpo(9))
                                                    + stile.ARIA, 1)
                if k < len(voci) - 1:
                    filetto(r)
            for i, r in enumerate(dopo):
                etichetta = ws['B%d' % r].value or ''
                if i == len(dopo) - 1:
                    if n == 'SAL':
                        ws.merge_cells('B%d:I%d' % (r, r))
                    box(r, 'B', ultima_num, 'B')
                    alto(r, max(32, self.misura(etichetta, sum(w[k] for k in 'BCDEFGHI' if k in w), 9, True, 14) * self.linea(9) + 12))
                    fo.ultima_stampa = r
                    continue
                if n == 'Registro':   # Il riepilogo del registro in un riquadro celeste chiaro, un filo bianco fra le righe
                    for col in range(2, IDX(ultima_num) + 1):
                        ws.cell(r, col).fill = self.fill(self.ACC_T)
                        ws.cell(r, col).border = Border(bottom=Side(style='thin', color='FFFFFF'))
                    testo(r, 'B', 9, False, self.INK2, horizontal='left', indent=1)
                    numeri(r, False, self.INK2)
                    alto(r, 26)
                    continue
                forte = etichetta in FORTI
                testo(r, 'B', 9, False, self.INK2 if forte else None, horizontal='right', indent=1)
                numeri(r, False, self.INK2 if forte else None)
                if ws['D%d' % r].value is not None:
                    ws['D%d' % r].font = self.font(8.5, False, self.MUT)
                alto(r, max(24, self.misura(etichetta, w['B'], 9, forte, 14) * self.linea(9) + 12))
                if forte and n == 'SAL' and etichetta in ('Importo dei lavori', 'Importo netto dei lavori', 'Corrispettivo maturato'):
                    for col in range(2, fo.ncol + 1):
                        ws.cell(r, col).fill = self.fill(self.ACC_T)
                if i == 0:
                    # Sotto l'ultima voce il filo chiaro solo se la riga che segue è bianca: un totale col fondo celeste si stacca già
                    # da sé (regola del filo sopra i totali).
                    if ws.cell(r, 2).fill.fgColor.rgb in (None, '00000000'):
                        for col in range(1, fo.ncol + 1):
                            ws.cell(r, col).border = Border(top=Side(style='thin', color=self.FAINT))
                    alto(r, max(30, (ws.row_dimensions[r].height or 0) / GRANDE))
        else:   # Certificato, Fattura
            for r in corpo_rows:
                etichetta = ws['A%d' % r].value or ''
                if n == 'Certificato':   # l'ultima riga è l'importo del certificato; il corrispettivo maturato è un passo forte
                    ultima_forte = r == corpo_rows[-1]
                    fo.ruoli[r] = fo.ruoli[r] or etichetta == 'Corrispettivo maturato'
                else:
                    ultima_forte = fo.ruoli[r] and not any(fo.ruoli.get(x) is True for x in corpo_rows if x > r)
                note = ws['C%d' % r].value
                if n == 'Fattura' and etichetta.startswith('Norma: '):   # la nota della norma: tutta la larghezza, piccola e grigia
                    ws.merge_cells('A%d:C%d' % (r, r))
                    testo(r, 'A', 8, False, self.MUT, indent=1)
                    alto(r, max(24, self.misura(etichetta, w['A'] + w['B'] + w['C'], 8, False, 20) * self.linea(8) + 12))
                    fo.ultima_stampa = max(fo.ultima_stampa, r)
                    continue
                if ultima_forte:
                    box(r, 'A', 'B', 'A')
                    testo(r, 'C', 8, False, self.MUT, indent=1)
                    h = max(self.misura(etichetta, w['A'], 9, True, 14) * self.linea(9), self.misura(note, w['C'], 8, False, 40) * self.linea(8))
                    alto(r, max(32, h + 12))
                    fo.ultima_stampa = max(fo.ultima_stampa, r)
                    continue
                forte = bool(fo.ruoli[r])
                testo(r, 'A', 9, False, self.INK2 if forte else None, indent=1)
                testo(r, 'C', 8, False, self.MUT, indent=1)
                numeri(r, False, self.INK2 if forte else None)
                h = max(self.misura(etichetta, w['A'], 9, forte, 20) * self.linea(9), self.misura(note, w['C'], 8, False, 40) * self.linea(8))
                alto(r, max(26, h + 12))
                if forte:
                    for col in range(1, fo.ncol + 1):
                        ws.cell(r, col).fill = self.fill(self.ACC_T)
                else:
                    filetto(r)
        self._firme(fo, corpo_rows, testo, alto)
        self._nessun_testo_tagliato(fo)
        self._ruoli(fo, corpo_rows)

    def _ruoli(self, fo, corpo_rows):
        """Il ruolo di ogni riga del foglio nel file (stile.segna_il_ruolo), come nel computo: l'editor mostra il foglio dai ruoli e chiude
        le celle vuote che non servono. Le righe vuote fra le voci, sopra i totali e sopra le firme sono aria."""
        ws, n = fo.ws, fo.nome
        for r, ruolo in ((1, 'tipo'), (2, 'titolo'), (3, 'dati')):
            stile.segna_il_ruolo(ws, r, ruolo)
        for r in range(4, fo.testata + 1):
            stile.segna_il_ruolo(ws, r, 'colonne')
        firme = set(getattr(fo, 'righe_delle_firme', ()))
        forti = [r for r in corpo_rows if fo.ruoli[r] is True]
        ultimo_forte = corpo_rows[-1] if n == 'Certificato' and corpo_rows else forti[-1] if forti else None
        for r in range(fo.testata + 1, fo.r + 1):
            if r in firme:
                ruolo = 'firme'
            elif r not in corpo_rows:
                ruolo = 'aria'
            elif n == 'Libretto':
                ruolo = 'voce' if fo.ruoli[r] else 'misura'
            elif n in ('Registro', 'SAL'):   # le voci, poi il riepilogo dei totali, che l'editor mostra come il riquadro
                ruolo = 'voce' if ws['A%d' % r].value else 'riquadro'
            elif n == 'Fattura' and str(ws['A%d' % r].value or '').startswith('Norma: '):
                ruolo = 'nota'
            elif r == ultimo_forte:
                ruolo = 'riquadro'
            else:   # Certificato, Fattura: le righe dei conti
                ruolo = 'voce'
            stile.segna_il_ruolo(ws, r, ruolo)

    def _firme(self, fo, corpo_rows, testo, alto):
        """Le firme come in ogni Excel di Plintify (stile.firme_in_fondo): sopra, il luogo e la data se il JSON li ha; a
        destra, per ogni ruolo, lo spazio per firmare con la riga corta. Nel Certificato, con tre colonne, una sotto l'altra."""
        ruoli = fo.firmatari
        if not ruoli:
            return
        ws, w = fo.ws, fo.larghe
        larghezze = [0 if ws.column_dimensions[L(k)].hidden else w.get(L(k), 0) for k in range(1, fo.ncol + 1)]
        r = stile.firme_in_fondo(ws, fo.r + 2, larghezze, [(ruolo, None) for ruolo in ruoli], fo.C.get('luogo_e_data'), self.font,
                                 self.MUT, self.INK, segna=False)
        for k in range(fo.r + 2, r + 1):
            fo.ruoli[k] = 'ruolo'   # fuori dal corpo del foglio
        fo.righe_delle_firme = range(fo.r + 2, r + 1)
        fo.r = fo.ultima_stampa = r
        # in stampa le firme non restano sole su una pagina: stanno con l'ultima riga sopra di loro
        if corpo_rows:
            stile.tieni_con_la_successiva(ws, *range(corpo_rows[-1], r))

    def _nessun_testo_tagliato(self, fo):
        """Ogni testo che va a capo sta nella sua riga, anche nella colonna di lavoro: misura ogni cella col carattere vero, alla
        larghezza vera (anche delle celle unite), col rientro, e alza la riga che non basta."""
        ws = fo.ws
        unite = {(m.min_row, m.min_col): m for m in ws.merged_cells.ranges}
        coperte = {(r, c) for m in ws.merged_cells.ranges for r in range(m.min_row, m.max_row + 1) for c in range(m.min_col, m.max_col + 1)
                   if (r, c) != (m.min_row, m.min_col)}
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=fo.ncol + (1 if fo.lavoro else 0)):
            for c in row:
                if not isinstance(c.value, str) or c.data_type == 'f' or (c.row, c.column) in coperte or not c.alignment.wrap_text:
                    continue
                m = unite.get((c.row, c.column))
                if m and m.max_row > m.min_row:
                    continue
                larghezza = sum((ws.column_dimensions[L(k)].width or 8.43) for k in range(c.column, (m.max_col if m else c.column) + 1))
                rientro = (c.alignment.indent or 0) * 10   # 10 px per livello, come lo stampa LibreOffice (stile.righe_del_testo)
                n = stile.righe_del_testo(c.value, larghezza, c.font.sz or 10, bool(c.font.b), rientro)
                serve = n * stile.interlinea(c.font.sz or 10) + 10
                if (ws.row_dimensions[c.row].height or 15) < serve:
                    ws.row_dimensions[c.row].height = round(serve + 4, 1)

    def _stampa(self, fo):
        ws = fo.ws
        ws.print_area = 'A1:%s%d' % (fo.ultima, max(fo.ultima_stampa, fo.r))
        ws.page_setup.paperSize = 9
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        stile.margini(ws)
        ws.print_options.horizontalCentered = True

    def _riga_del_piano(self, fo):
        """La riga del piano in fondo al primo foglio, piccola e grigia: l'utente la può cancellare. In stampa la porta il piè."""
        r = fo.ws.max_row + 2
        stile.segna_il_ruolo(fo.ws, r - 1, 'aria')
        c = fo.ws.cell(r, 1, self.m.riga)
        c.font = self.font(7.5, False, self.FAINT)
        c.alignment = Alignment(vertical='bottom', horizontal='left', indent=1)
        fo.ws.row_dimensions[r].height = round(30 * GRANDE, 1)
        stile.fuori_dalla_stampa(fo.ws, r)
        stile.segna_il_ruolo(fo.ws, r, 'piano')
