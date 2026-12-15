"""I mattoni dei documenti di Plintify: lo stesso stile in ogni Word, in ogni Excel e in ogni presentazione scritti da zero.

Grafica di stampa approvata (novembre 2026): Arial, testo a bandiera, testata solo sulla prima pagina (logo a sinistra, tipo di
documento a destra, poi titolo del lavoro e riga dei dati), tabelle con la testata celeste e i fili chiari, totali su fascia chiara, il
totale finale in un riquadro, firme con la riga e il nome sotto. Il piè di pagina lo scrive `salva`, uguale in ogni Word e in ogni
foglio: a sinistra chi emette il documento (`Marchio.azienda`, se c'è), a destra la riga del piano e la pagina «N / M». Negli Excel la riga
del piano sta anche in una cella in fondo al primo foglio.

Uso da python, con lo script accanto:

    import sys; sys.path.insert(0, '<cartella dello skill>/scripts')
    from stile import Marchio, NuovoWord, NuovoExcel, NuovaPresentazione
    m = Marchio.dalle_carte()                     # logo, colori e riga dell'azienda, dalle carte della sessione

Da riga di comando:

    python3 stile.py controlla <file.xlsx> [--sistema]   # testo tagliato, parole più larghe della colonna, formule senza valore
    python3 stile.py pdf <file> [--pdfa]                  # il PDF accanto al file; in PDF/A-2b per un documento di gara, o con --pdfa
    python3 stile.py prova <cartella>                     # un Word e un Excel d'esempio, da guardare in PDF
"""
from __future__ import annotations

import json
import math
import os
import re
import sys
from dataclasses import dataclass, field

QUI = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(os.path.dirname(QUI), 'assets')
CARTE_DEL_MARCHIO = '/mnt/session/uploads/azienda/marchio'
F = 'Arial'   # c'è su ogni Windows e Mac; il server che stampa ha Liberation Sans, con le stesse misure


# ── i colori ────────────────────────────────────────────────────────────────

def _mescola(colore: str, quanto: float, con: str = 'FFFFFF') -> str:
    """Il colore mescolato con `con` (bianco: una tinta chiara; nero: più scuro); quanto = la parte del colore."""
    a = [int(colore[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(con[i:i + 2], 16) for i in (0, 2, 4)]
    return ''.join(f'{round(x * quanto + y * (1 - quanto)):02X}' for x, y in zip(a, b))


@dataclass
class Colori:
    """Le tinte dei documenti. INK il testo, INK2 titoli e testate, MUT il testo secondario, FAINT numeri e fili forti, LINE e LINE2 i fili,
    SOFT la testata delle tabelle, ACC il colore del marchio, ACC_T la fascia chiara (capitoli, totali), TOT e TOT_T il riquadro del totale."""
    INK: str = '071F3F'
    INK2: str = '2B3D5E'
    MUT: str = '59677B'
    FAINT: str = '8A97A8'
    LINE: str = 'DCE5F1'
    LINE2: str = 'EEF2F7'
    SOFT: str = 'DCE8F8'
    ACC: str = '0364E1'
    ACC_T: str = 'F4F8FE'
    TOT: str = 'E3ECF8'
    TOT_T: str = '2B3D5E'

    @staticmethod
    def plintify() -> 'Colori':
        return Colori()

    @staticmethod
    def neutro() -> 'Colori':
        """«Neutro»: le stesse tinte, in grigio."""
        return Colori('1F2328', '3A3F45', '5F656D', '9AA0A6', 'DDE0E4', 'EEEFF1', 'E3E5E8', '4A4F57', 'F6F7F8', 'E6E8EB', '3A3F45')

    @staticmethod
    def dal_primario(primario: str, secondario: str | None = None) -> 'Colori':
        """I colori dello studio: le stesse tinte del marchio Plintify, nel suo colore; il testo resta scuro e leggibile."""
        p = primario.lstrip('#').upper()
        c = Colori()
        c.ACC, c.ACC_T, c.SOFT, c.TOT = p, _mescola(p, 0.06), _mescola(p, 0.18), _mescola(p, 0.14)
        c.TOT_T = (secondario or _mescola(p, 0.55, '000000')).lstrip('#').upper()
        return c


@dataclass
class Marchio:
    """Chi emette il documento e come appare. `logo` è il file del logo (None: nessun logo, per esempio un atto di un altro ruolo, che
    porta in testa `intestazione` come testo); `riga` è la riga del piano («Generato con Plintify» o None se il Business l'ha tolta).
    `emittente` dice all'applicazione chi emette il file: «azienda» (i suoi dati nel piè), «altro» (un atto di un altro ruolo: niente dati
    dell'azienda nel piè), «anonimo» (concorso anonimo: né dati né riga). `gara`: firma digitale al posto della firma a mano e PDF/A."""
    colori: Colori = field(default_factory=Colori.plintify)
    logo: str | None = os.path.join(ASSETS, 'logo-plintify.png')
    riga: str | None = 'Generato con Plintify'
    intestazione: list[str] = field(default_factory=list)
    emittente: str = 'azienda'
    gara: bool = False
    # Chi emette il documento, per il piè di pagina: il nome (in grassetto), poi sede e partita IVA su una riga, poi REA e capitale
    # sociale se servono. Solo ciò che l'utente o le sue carte dicono; vuoto, il piè porta la riga del piano e la pagina.
    azienda: list[str] = field(default_factory=list)

    @staticmethod
    def dalle_carte(cartella: str = CARTE_DEL_MARCHIO) -> 'Marchio':
        """Il marchio della sessione: `stile.json` fra le carte del marchio, se c'è; altrimenti quello di Plintify (logo, colori e riga)."""
        m = Marchio()
        percorso = os.path.join(cartella, 'stile.json')
        if not os.path.exists(percorso):
            return m
        with open(percorso, encoding='utf-8') as f:
            d = json.load(f)
        colori = d.get('colori', 'plintify')
        if colori == 'neutro':
            m.colori = Colori.neutro()
        elif isinstance(colori, dict) and colori.get('primario'):
            m.colori = Colori.dal_primario(colori['primario'], colori.get('secondario'))
        if 'logo' in d:
            m.logo = os.path.join(cartella, d['logo']) if d['logo'] else None
        if 'riga' in d:
            m.riga = d['riga'] or None
        if isinstance(d.get('azienda'), list):
            m.azienda = [str(r) for r in d['azienda']]
        return m

    def senza_logo(self, *righe: str) -> 'Marchio':
        """Lo stesso marchio per un atto che l'azienda non emette a suo nome: niente logo, in testa chi lo emette, come testo; nel piè
        l'applicazione non mette i dati dell'azienda."""
        return Marchio(self.colori, None, self.riga, list(righe), 'altro', self.gara)

    def anonimo(self) -> 'Marchio':
        """Per un concorso di progettazione anonimo: niente logo, niente intestazione, niente riga del piano, nessun nome nel file."""
        return Marchio(self.colori, None, None, [], 'anonimo', self.gara)

    def per_la_gara(self) -> 'Marchio':
        """Per un documento di gara: firme «Documento firmato digitalmente ai sensi del D.Lgs. 82/2005» al posto della riga a mano, e il
        PDF che l'applicazione ne fa esce in PDF/A."""
        return Marchio(self.colori, self.logo, self.riga, list(self.intestazione), self.emittente, True, list(self.azienda))


FIRMA_DIGITALE = 'Documento firmato digitalmente ai sensi del D.Lgs. 82/2005'
# Il colore dell'etichetta «Proposta da confermare» (marrone scuro, l'unico colore nel testo oltre al grigio).
PROPOSTA = '7A5300'


def _proprieta(m: Marchio) -> dict:
    """Le proprietà personalizzate che l'applicazione legge all'uscita."""
    return {'PlintifyEmittente': m.emittente, 'PlintifyPdfA': 'true' if m.gara else 'false'}


# ── il piè di pagina ────────────────────────────────────────────────────────
# A sinistra chi emette il documento, a destra la riga del piano e la pagina «N / M»: il nome a 7,5 punti in grassetto, il resto a 7.
PIEDE_NOME, PIEDE_TESTO = '2B3D5E', '59677B'
PIEDE_CORPO_NOME, PIEDE_CORPO = 7.5, 7
PIEDE_SEPARATORE = '  ·  '
_CARTA = {8: (11.69, 16.54), 9: (8.27, 11.69)}   # A3 e A4, in pollici


def _piede(m: 'Marchio') -> tuple[list[str], str | None]:
    """Le righe di chi emette e la riga del piano, per chi emette il file: i dati dell'azienda solo se l'azienda lo emette a suo nome
    (dove il logo non c'è non ci sono nemmeno loro); un documento anonimo non ha nemmeno la riga del piano. La pagina resta sempre."""
    if m.emittente == 'anonimo':
        return [], None
    if m.emittente != 'azienda':
        return [], m.riga
    return [r.strip() for r in m.azienda if r and r.strip()], m.riga


def codice_del_pie(m: 'Marchio', scala: float = 1.0) -> str:
    """Il codice del piè di un foglio di Excel stampato a `scala`. Excel e LibreOffice rimpiccioliscono il piè insieme al foglio, quindi
    il corpo scritto è quello stampato diviso la scala. Oltre i 255 caratteri di Excel si tolgono prima i colori, poi i caratteri: il
    testo resta intero, anche quando l'ultimo ripiego supera ancora i 255 (lo dice `scrivi_il_pie`, con un avviso)."""
    s = min(1.0, scala) if scala > 0 else 1.0
    corpo = lambda punti: max(1, min(72, round(punti / s)))   # noqa: E731
    # Un testo che comincia con una cifra, subito dopo il codice della dimensione, verrebbe letto come parte del numero («&8» + «2B
    # Costruzioni» = corpo 82): lo stacca uno spazio.
    testo = lambda t: (' ' if t[:1].isdigit() else '') + t.replace('&', '&&')   # noqa: E731
    azienda, riga = _piede(m)

    def scrivi(colori: bool, caratteri: bool) -> str:
        def stile(grassetto, punti, colore):
            return ('&"Arial,%s"' % ('Bold' if grassetto else 'Regular') if caratteri else '') + '&%d' % corpo(punti) + ('&K' + colore if colori else '')
        testo_ = (lambda t: t.replace('&', '&&')) if colori else testo   # dopo il colore (sei cifre fisse) la cifra non si confonde

        normale = stile(False, PIEDE_CORPO, PIEDE_TESTO)
        codice = ''
        if azienda:
            codice += '&L' + stile(True, PIEDE_CORPO_NOME, PIEDE_NOME) + testo_(azienda[0])
            for r in azienda[1:]:
                codice += '\n' + normale + testo_(r)
        return codice + '&R' + normale + (testo_(riga + PIEDE_SEPARATORE) if riga else '') + '&P / &N'

    prove = [scrivi(True, True), scrivi(False, True), scrivi(False, False)]
    return next((c for c in prove if len(c) <= 255), prove[-1])


def _scala_di_stampa(ws) -> float:
    """La scala con cui il foglio va in stampa: quella scritta, o quella di «adatta alla larghezza» (larghezza utile della pagina sulla
    larghezza delle colonne stampate, mai sopra 1)."""
    from openpyxl.utils import get_column_letter, range_boundaries
    adatta = ws.sheet_properties.pageSetUpPr is not None and ws.sheet_properties.pageSetUpPr.fitToPage
    if not adatta:
        return max(0.1, min(1.0, (ws.page_setup.scale or 100) / 100))
    largo, alto = _CARTA.get(ws.page_setup.paperSize or 9, _CARTA[9])
    if ws.page_setup.orientation == 'landscape':
        largo = alto
    utile = largo - (ws.page_margins.left or 0) - (ws.page_margins.right or 0)
    prima, ultima = 1, ws.max_column
    area = ws.print_area
    if area:
        area = area[0] if isinstance(area, (list, tuple)) else area.split(',')[0]
        prima, _, ultima, _ = range_boundaries(area.split('!')[-1].replace('$', ''))
    contenuto = 0.0
    for k in range(prima, ultima + 1):
        d = ws.column_dimensions.get(get_column_letter(k))
        if d is not None and d.hidden:
            continue
        caratteri = d.width if d is not None and d.width else 8.43
        contenuto += math.floor(caratteri * 7 + 5) / 96
    return max(0.1, min(1.0, utile / contenuto)) if contenuto > 0 else 1.0


def scrivi_il_pie(wb, m: 'Marchio'):
    """Il piè di pagina in ogni foglio del libro, col corpo calcolato sulla scala di stampa del foglio. Lo chiama `NuovoExcel.salva`; gli
    script che salvano da sé lo chiamano prima di salvare."""
    for ws in wb.worksheets:
        codice = codice_del_pie(m, _scala_di_stampa(ws))
        if len(codice) > 255:
            print('Attenzione: il piè di pagina del foglio «%s» è di %d caratteri, oltre i 255 che Excel accetta: i dati di chi emette sono '
                  'troppo lunghi per il piè. Accorcia le righe di `Marchio(azienda=[…])` e risalva.' % (ws.title, len(codice)), file=sys.stderr)
        sinistra, _, destra = codice.partition('&R')
        for pagina in (ws.oddFooter, ws.evenFooter, ws.firstFooter):
            pagina.left.text = sinistra[2:] if sinistra.startswith('&L') else None
            pagina.center.text = None
            pagina.right.text = destra


def _la_fonte(fonte: str) -> str:
    """«Fonte: …» una volta sola, anche quando il testo arriva già con «Fonte:» davanti."""
    return 'Fonte: ' + re.sub(r'^\s*(fonte\s*:\s*)+', '', str(fonte), flags=re.I)


def note_di_lavoro(percorso: str) -> list[str]:
    """I commenti di un Word (le fonti, le proposte da confermare, «Da completare»), col loro testo: nel PDF non compaiono."""
    import zipfile
    from xml.etree import ElementTree as ET
    W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    try:
        with zipfile.ZipFile(percorso) as z:
            if 'word/comments.xml' not in z.namelist():
                return []
            radice = ET.fromstring(z.read('word/comments.xml'))
    except (OSError, zipfile.BadZipFile, ET.ParseError):
        return []
    return [t for t in (''.join(x.text or '' for x in c.iter(W + 't')).strip() for c in radice.iter(W + 'comment')) if t]


def in_pdf(percorso: str, pdfa: bool | None = None) -> str | None:
    """Il PDF del Word o dell'Excel, accanto al file, fatto da LibreOffice; None se LibreOffice non c'è o non riesce. Un documento di gara
    (`per_la_gara`, proprietà PlintifyPdfA del file) esce in PDF/A-2b, il formato per la conservazione che chiedono le piattaforme di
    gara e la firma digitale; `pdfa` lo forza o lo toglie."""
    import shutil, subprocess, tempfile, zipfile
    soffice = shutil.which('soffice') or shutil.which('libreoffice')
    if not soffice:
        return None
    if pdfa is None:
        try:
            with zipfile.ZipFile(percorso) as z:
                custom = z.read('docProps/custom.xml').decode('utf-8') if 'docProps/custom.xml' in z.namelist() else ''
        except (OSError, zipfile.BadZipFile):
            custom = ''
        pdfa = bool(re.search(r'name="PlintifyPdfA"[^>]*>\s*<vt:lpwstr\b[^>]*>true<', custom))
    filtro = {'.docx': 'writer_pdf_Export', '.xlsx': 'calc_pdf_Export', '.pptx': 'impress_pdf_Export'}.get(os.path.splitext(percorso)[1].lower())
    if not filtro:
        return None
    come = 'pdf:%s:{"SelectPdfVersion":{"type":"long","value":"2"}}' % filtro if pdfa else 'pdf:' + filtro
    uscita = os.path.splitext(os.path.abspath(percorso))[0] + '.pdf'
    with tempfile.TemporaryDirectory() as cartella:
        # I numeri all'italiana (1.260,00) anche dove LibreOffice parte in inglese: il profilo usa e getta nasce con la lingua italiana.
        os.makedirs(os.path.join(cartella, 'profilo', 'user'), exist_ok=True)
        with open(os.path.join(cartella, 'profilo', 'user', 'registrymodifications.xcu'), 'w', encoding='utf-8') as xcu:
            xcu.write('<?xml version="1.0" encoding="UTF-8"?>\n<oor:items xmlns:oor="http://openoffice.org/2001/registry" '
                      'xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">\n'
                      + ''.join(f'<item oor:path="/org.openoffice.Setup/L10N"><prop oor:name="{nome}" oor:op="fuse"><value>it-IT</value></prop></item>\n'
                                for nome in ('ooSetupSystemLocale', 'ooLocale'))
                      + '<item oor:path="/org.openoffice.Office.Linguistic/General"><prop oor:name="DefaultLocale" oor:op="fuse">'
                        '<value>it-IT</value></prop></item>\n</oor:items>\n')
        try:
            _lancia([soffice, '--headless', f'-env:UserInstallation=file://{cartella}/profilo', '--convert-to', come,
                     '--outdir', cartella, os.path.abspath(percorso)])
        except (subprocess.SubprocessError, OSError):
            return None
        fatto = os.path.join(cartella, os.path.basename(uscita))
        if not os.path.exists(fatto):
            return None
        if pdfa:   # le opzioni del PDF/A le capisce LibreOffice dalla 7.4: una versione più vecchia fa un PDF normale senza dirlo
            with open(fatto, 'rb') as f:
                if b'pdfaid:part' not in f.read():
                    print('Attenzione: %s non è uscito in PDF/A (questa versione di LibreOffice non lo fa con le opzioni date). Per una '
                          'gara o per la firma digitale va rifatto in PDF/A con un altro strumento.' % os.path.basename(uscita), file=sys.stderr)
        shutil.move(fatto, uscita)
    return uscita


def _scrivi_proprieta(percorso: str, proprieta: dict, anonimo: bool):
    """Scrive docProps/custom.xml nel pacchetto (Word o Excel) e, per un documento anonimo, svuota autore e ultimo autore."""
    import zipfile, shutil, tempfile, re, json
    from xml.sax.saxutils import escape
    proprieta = dict(proprieta)
    if percorso.lower().endswith('.xlsx'):
        piedi = _piedi_del_pacchetto(percorso)
        if piedi:
            proprieta['PlintifyPie'] = json.dumps(piedi, ensure_ascii=False)
    voci = ''.join(
        f'<property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="{i + 2}" name="{escape(k)}"><vt:lpwstr>{escape(v)}</vt:lpwstr></property>'
        for i, (k, v) in enumerate(proprieta.items()))
    custom = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
              '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
              'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' + voci + '</Properties>')
    tmp = tempfile.mktemp(suffix='.zip')
    with zipfile.ZipFile(percorso) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename == 'docProps/custom.xml':
                continue
            dati = zin.read(item.filename)
            if item.filename == '[Content_Types].xml' and b'/docProps/custom.xml' not in dati:
                dati = dati.replace(b'</Types>', b'<Override PartName="/docProps/custom.xml" '
                                    b'ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/></Types>')
            if item.filename == '_rels/.rels' and b'docProps/custom.xml' not in dati:
                dati = dati.replace(b'</Relationships>', b'<Relationship Id="rIdPlintify" '
                                    b'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" '
                                    b'Target="docProps/custom.xml"/></Relationships>')
            if anonimo and item.filename == 'docProps/core.xml':
                t = dati.decode('utf-8')
                for tag in ('dc:creator', 'cp:lastModifiedBy'):
                    t = re.sub(rf'(<{tag}\b[^>]*>).*?(</{tag}>)', r'\1\2', t, flags=re.S)
                dati = t.encode('utf-8')
            zout.writestr(item, _a_capo_nel_pie(item.filename, dati))
        zout.writestr('docProps/custom.xml', custom)
    shutil.move(tmp, percorso)


def _a_capo_nel_pie(nome: str, dati: bytes) -> bytes:
    """openpyxl scrive l'a capo del piè di un foglio come «_x000a_», che LibreOffice stampa così com'è: nel piè torna un a capo vero."""
    if not nome.startswith('xl/worksheets/') or b'_x000a_' not in dati:
        return dati
    t = dati.decode('utf-8')
    return re.sub(r'<headerFooter\b.*?</headerFooter>', lambda h: h.group(0).replace('_x000a_', '\n'), t, flags=re.S).encode('utf-8')


def _piedi_del_pacchetto(percorso: str) -> dict:
    """Foglio → l'elemento <headerFooter> del suo piè, com'è nel file (con l'a capo vero). È il piè scritto da `scrivi_il_pie`: lo tiene
    la proprietà PlintifyPie, perché openpyxl, quando rilegge e risalva il file, lo riscrive male (la & di un nome letta come cambio di
    sezione, un solo carattere, corpo e colore per sezione)."""
    import zipfile
    with zipfile.ZipFile(percorso) as z:
        piedi = {}
        for nome, parte in _fogli_del_pacchetto(z).items():
            t = _a_capo_nel_pie(parte, z.read(parte)).decode('utf-8')
            h = re.search(r'<headerFooter\b.*?</headerFooter>', t, re.S)
            if h:
                piedi[nome] = h.group(0)
        return piedi


def _piedi_attesi(percorso: str) -> dict:
    """Il piè di ogni foglio com'era quando lo ha scritto `scrivi_il_pie` (la proprietà PlintifyPie); {} se il file non l'ha."""
    import json, zipfile
    from xml.sax.saxutils import unescape
    try:
        with zipfile.ZipFile(percorso) as z:
            custom = z.read('docProps/custom.xml').decode('utf-8') if 'docProps/custom.xml' in z.namelist() else ''
    except (OSError, zipfile.BadZipFile):
        return {}
    v = re.search(r'name="PlintifyPie"[^>]*>\s*<vt:lpwstr\b[^>]*>(.*?)</vt:lpwstr>', custom, re.S)
    if not v:
        return {}
    try:
        return json.loads(unescape(v.group(1), {'&quot;': '"', '&apos;': "'"}))
    except ValueError:
        return {}


def piedi_cambiati(percorso: str) -> list[str]:
    """I fogli il cui piè non è più quello scritto da `scrivi_il_pie` (per esempio dopo un risalvataggio con openpyxl)."""
    attesi = _piedi_attesi(percorso)
    if not attesi:
        return []
    ora = _piedi_del_pacchetto(percorso)
    return [nome for nome, pie in attesi.items() if nome in ora and _testo_del_pie(ora[nome]) != _testo_del_pie(pie)]


def _testo_del_pie(elemento: str) -> str:
    """Il codice del piè (oddFooter) com'è letto da Excel: lo stesso piè riscritto da LibreOffice cambia solo la forma dell'XML (entità,
    colori in minuscolo, attributi), e non è un piè cambiato."""
    from xml.sax.saxutils import unescape
    m = re.search(r'<oddFooter\b[^>]*>(.*?)</oddFooter>', elemento, re.S)
    testo = unescape(m.group(1), {'&quot;': '"', '&apos;': "'", '&#10;': '\n', '&#183;': '·'}) if m else ''
    return re.sub(r'&K([0-9A-Fa-f]{6})', lambda k: '&K' + k.group(1).upper(), testo.replace('\r\n', '\n'))


def rimetti_il_pie(percorso: str) -> bool:
    """Rimette byte per byte il piè scritto da `scrivi_il_pie` in ogni foglio dove openpyxl, risalvando, lo ha cambiato. Va chiamata dopo
    ogni risalvataggio con openpyxl di un Excel fatto con stile (lo fa `controlla --sistema`). False se il file non ha il piè atteso."""
    import shutil, tempfile, zipfile
    attesi = _piedi_attesi(percorso)
    if not attesi:
        _sistema_il_pie(percorso)
        return False
    tmp = tempfile.mktemp(suffix=os.path.splitext(percorso)[1])
    with zipfile.ZipFile(percorso) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        nome_di = {parte: nome for nome, parte in _fogli_del_pacchetto(zin).items()}
        for item in zin.infolist():
            dati = zin.read(item.filename)
            pie = attesi.get(nome_di.get(item.filename, ''))
            if pie is not None:
                t = _a_capo_nel_pie(item.filename, dati).decode('utf-8')
                dati = re.sub(r'<headerFooter\b.*?</headerFooter>', lambda _m: pie, t, count=1, flags=re.S).encode('utf-8')
            zout.writestr(item, dati)
    shutil.move(tmp, percorso)
    return True


def _sistema_il_pie(percorso: str):
    """Dopo ogni salvataggio con openpyxl: rimette l'a capo vero nel piè dei fogli."""
    import shutil, tempfile, zipfile
    with zipfile.ZipFile(percorso) as z:
        if not any(n.startswith('xl/worksheets/') and b'_x000a_' in z.read(n) for n in z.namelist()):
            return
    tmp = tempfile.mktemp(suffix=os.path.splitext(percorso)[1])
    with zipfile.ZipFile(percorso) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            zout.writestr(item, _a_capo_nel_pie(item.filename, zin.read(item.filename)))
    shutil.move(tmp, percorso)


def _lancia(comando: list, secondi: int = 180):
    """Lancia LibreOffice in un gruppo di processi suo: allo scadere del tempo si ferma tutto il gruppo, non solo il lanciatore (soffice.bin
    resterebbe vivo)."""
    import signal, subprocess
    p = subprocess.Popen(comando, stdout=subprocess.PIPE, stderr=subprocess.PIPE, start_new_session=True)
    try:
        p.communicate(timeout=secondi)
    except subprocess.TimeoutExpired:
        try:
            os.killpg(p.pid, signal.SIGKILL)
        except (OSError, AttributeError):
            p.kill()
        p.communicate()
        raise
    if p.returncode:
        raise subprocess.CalledProcessError(p.returncode, comando)


_CELLA_CON_FORMULA = re.compile(r'<c\b([^>]*)>\s*(<f\b[^>]*/>|<f\b[^>]*>.*?</f>)\s*(?:<v\s*/>|<v>[^<]*</v>)?\s*</c>', re.S)


def _fogli_del_pacchetto(zin) -> dict:
    """Nome del foglio → parte del pacchetto (xl/worksheets/sheetN.xml), da xl/workbook.xml e dalle sue relazioni."""
    from xml.sax.saxutils import unescape
    libro = zin.read('xl/workbook.xml').decode('utf-8')
    rel = zin.read('xl/_rels/workbook.xml.rels').decode('utf-8')
    parti = {}
    for r in re.findall(r'<Relationship\b[^>]*>', rel):
        i, t = re.search(r'\bId="([^"]+)"', r), re.search(r'\bTarget="([^"]+)"', r)
        if i and t:
            parti[i.group(1)] = t.group(1).lstrip('/') if t.group(1).startswith('/') else 'xl/' + t.group(1)
    fogli = {}
    for f in re.findall(r'<sheet\b[^>]*>', libro):
        n, i = re.search(r'\bname="([^"]*)"', f), re.search(r'\br:id="([^"]+)"', f)
        if n and i and i.group(1) in parti:
            fogli[unescape(n.group(1), {'&quot;': '"', '&apos;': "'"})] = parti[i.group(1)]
    return fogli


def ricalcola(percorso: str) -> bool:
    """Scrive accanto a ogni formula dell'Excel il suo risultato. openpyxl salva le formule senza valore: Excel e LibreOffice le
    ricalcolano all'apertura, ma le anteprime e molti visualizzatori mostrano la cella vuota. I risultati li calcola LibreOffice su una
    copia; nel file entra solo il valore di ogni cella con una formula, e tutto il resto (altezze, area di stampa, intestazioni, stili)
    resta byte per byte com'era. False se LibreOffice non c'è o non riesce: il file resta com'è e `controlla` lo dice. Chi salva un
    file usa `ricalcola_o_avvisa`, che lo dice subito."""
    import shutil
    import subprocess
    import tempfile
    import zipfile
    from xml.sax.saxutils import escape
    soffice = shutil.which('soffice') or shutil.which('libreoffice')
    if not soffice:
        return False
    with tempfile.TemporaryDirectory() as cartella:
        copia = os.path.join(cartella, 'libro.xlsx')
        shutil.copyfile(percorso, copia)
        try:
            _lancia([soffice, '--headless', f'-env:UserInstallation=file://{cartella}/profilo', '--convert-to', 'xlsx',
                     '--outdir', os.path.join(cartella, 'calcolato'), copia])
            from openpyxl import load_workbook
            from openpyxl.utils.datetime import to_excel
            calcolato = load_workbook(os.path.join(cartella, 'calcolato', 'libro.xlsx'), data_only=True)
            # le celle il cui risultato è un testo (anche vuoto): lì un valore vuoto è il risultato, non un calcolo mancato
            testi = {}
            with zipfile.ZipFile(os.path.join(cartella, 'calcolato', 'libro.xlsx')) as zc:
                for nome_foglio, parte in _fogli_del_pacchetto(zc).items():
                    testi[nome_foglio] = set(re.findall(r'<c\b[^>]*\br="([A-Z]+[0-9]+)"[^>]*\bt="str"', zc.read(parte).decode('utf-8')))
        except Exception:
            return False
        import datetime
        tmp = os.path.join(cartella, 'nuovo.xlsx')
        with zipfile.ZipFile(percorso) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
            parte_di = {parte: nome for nome, parte in _fogli_del_pacchetto(zin).items()}
            for item in zin.infolist():
                dati = zin.read(item.filename)
                nome = parte_di.get(item.filename)
                if nome is not None and nome in calcolato.sheetnames:
                    ws = calcolato[nome]

                    def con_il_valore(m, ws=ws, nome=nome):
                        attributi, formula = m.group(1), m.group(2)
                        cella = re.search(r'\br="([A-Z]+[0-9]+)"', attributi)
                        if not cella:
                            return m.group(0)
                        v = ws[cella.group(1)].value
                        attributi = re.sub(r'\s+t="[^"]*"', '', attributi)
                        if isinstance(v, bool):
                            return f'<c{attributi} t="b">{formula}<v>{int(v)}</v></c>'
                        if isinstance(v, (datetime.datetime, datetime.date, datetime.time, datetime.timedelta)):
                            v = to_excel(v)
                        if isinstance(v, (int, float)):
                            return f'<c{attributi}>{formula}<v>{v!r}</v></c>'
                        if isinstance(v, str) and ws[cella.group(1)].data_type == 'e':
                            return f'<c{attributi} t="e">{formula}<v>{escape(v)}</v></c>'
                        if v is None and cella.group(1) not in testi.get(nome, ()):
                            return m.group(0)   # LibreOffice non ha dato un valore: la cella resta senza, e `controlla` lo dice
                        return f'<c{attributi} t="str">{formula}<v>{escape(v or "")}</v></c>'

                    dati = _CELLA_CON_FORMULA.sub(con_il_valore, dati.decode('utf-8')).encode('utf-8')
                zout.writestr(item, dati)
        shutil.move(tmp, percorso)
    return True


def ricalcola_o_avvisa(percorso: str, nome: str | None = None) -> bool:
    """`ricalcola`, e se dopo restano formule senza valore lo dice su stderr: è l'avviso di ogni script che salva un Excel (stile, sal,
    nuovi_prezzi, chiusura). `nome` è il file come lo vede l'utente, quando si salva su una copia di prova. True se ogni formula ha il
    suo valore."""
    ricalcola(percorso)
    senza = sum(p['quante'] for p in formule_senza_valore(percorso) if p['tipo'] == 'formule senza valore')
    if senza:
        print('Attenzione: %d formule di %s non hanno il loro valore (LibreOffice non c\'è o non ha ricalcolato): nelle anteprime importi e '
              'totali sono vuoti. Ricalcola il file prima di consegnarlo, poi lancia `stile.py controlla`.' % (senza, nome or os.path.basename(percorso)),
              file=sys.stderr)
    return not senza


def formule_senza_valore(percorso: str) -> list[dict]:
    """Le formule dell'Excel che non hanno un risultato scritto nel file (vuote nelle anteprime) o che danno un errore."""
    import zipfile
    from xml.sax.saxutils import unescape
    problemi = []
    with zipfile.ZipFile(percorso) as z:
        for nome, parte in _fogli_del_pacchetto(z).items():
            vuote = []
            for m in re.finditer(r'<c\b([^>]*)>\s*(?:<f\b[^>]*/>|<f\b[^>]*>.*?</f>)\s*(?:<v\s*/>|<v>([^<]*)</v>)?\s*</c>', z.read(parte).decode('utf-8'), re.S):
                cella = re.search(r'\br="([A-Z]+[0-9]+)"', m.group(1))
                tipo = re.search(r'\bt="([^"]*)"', m.group(1))
                tipo = tipo.group(1) if tipo else 'n'
                if tipo == 'e':
                    problemi.append({'foglio': nome, 'cella': cella.group(1) if cella else '?', 'tipo': 'formula con un errore',
                                     'testo': unescape(m.group(2) or ''), 'rimedio': 'correggi la formula o le celle che legge'})
                elif not m.group(2) and tipo != 'str':
                    vuote.append(cella.group(1) if cella else '?')
            if vuote:
                problemi.append({'foglio': nome, 'tipo': 'formule senza valore', 'quante': len(vuote), 'celle': vuote,
                                 'rimedio': 'ricalcola il file (stile.ricalcola, serve LibreOffice): nelle anteprime queste celle sono vuote'})
    return problemi


# ── Word ────────────────────────────────────────────────────────────────────

class NuovoWord:
    """Un Word nuovo con lo stile dei documenti. A4, margini 20 mm, testata sulla prima pagina; spazio in fondo per il piè dell'uscita.

        w = NuovoWord(m, 'Verbale di consegna dei lavori')
        w.titolo('Ristrutturazione del bagno', ['Via delle Rose 12, Fermo', 'Committente: Marco Bianchi', '23 novembre 2026'])
        w.sezione('1', 'Premesse'); w.testo('…')
        w.tabella([('Voce', .6, 'l'), ('Importo €', .4, 'r')], [['Demolizioni', '1.850,00']], totali=[('Totale', '1.850,00', True)])
        w.firme([('Il direttore dei lavori', 'Ing. Rossi'), ("L'impresa", 'Edil Sole Srl')], luogo='Fermo, 23 novembre 2026')
        w.salva('/mnt/session/outputs/verbale.docx')
    """

    # Capitolato: i corpi nella scala della stampa degli Excel. Testo 9,5; titolo 12,5; capitolo 10,5 in grassetto; sottotitolo 10
    # in grassetto; testate delle tabelle 8 normali; note ed etichette 7,5-8 in grigio. Il grassetto su titoli, importi, riquadro e firme.
    CORPO = 9.5

    def __init__(self, marchio: Marchio, tipo: str, orizzontale: bool = False):
        from docx import Document
        from docx.shared import Mm
        self.m, self.c = marchio, marchio.colori
        self.doc = Document()
        s = self.doc.sections[0]
        if orizzontale:
            from docx.enum.section import WD_ORIENT
            s.orientation = WD_ORIENT.LANDSCAPE
            s.page_width, s.page_height = Mm(297), Mm(210)
        else:
            s.page_width, s.page_height = Mm(210), Mm(297)
        s.left_margin = s.right_margin = Mm(20)
        s.top_margin = Mm(20)    # Sopra come ai lati, così dalla pagina 2 il testo non parte attaccato al bordo
        s.bottom_margin = Mm(22)   # il piè dell'uscita (due righe) sta qui
        s.header_distance = s.footer_distance = Mm(8)
        s.different_first_page_header_footer = True
        self.larghezza = s.page_width - s.left_margin - s.right_margin
        self._stili()
        self._testata(tipo)

    # pezzi di basso livello
    def _q(self, nome):
        from docx.oxml.ns import qn
        return qn(nome)

    def _el(self, nome, **attr):
        from docx.oxml import OxmlElement
        e = OxmlElement(nome)
        for k, v in attr.items():
            e.set(self._q(k.replace('_', ':', 1)), str(v))
        return e

    def scrivi(self, p, testo, corpo=None, grassetto=False, colore=None, corsivo=False):
        from docx.shared import Pt, RGBColor
        r = p.add_run(testo)
        r.font.name = F
        r.font.size = Pt(corpo or self.CORPO)
        r.font.bold = grassetto
        r.font.italic = corsivo
        r.font.color.rgb = RGBColor.from_string(colore or self.c.INK)
        r._r.get_or_add_rPr().get_or_add_rFonts().set(self._q('w:eastAsia'), F)
        return r

    def para(self, testo='', corpo=None, grassetto=False, colore=None, prima=0, dopo=8, allinea=None, interlinea=1.35, insieme=False, dove=None):
        from docx.shared import Pt
        p = (dove or self.doc).add_paragraph()
        pf = p.paragraph_format
        pf.space_before, pf.space_after, pf.line_spacing = Pt(prima), Pt(dopo), interlinea
        if insieme:
            pf.keep_with_next = True
        if allinea is not None:
            p.alignment = allinea
        if testo:
            self.scrivi(p, testo, corpo, grassetto, colore)
        return p

    def _ombra(self, cella, colore):
        cella._tc.get_or_add_tcPr().append(self._el('w:shd', w_val='clear', w_color='auto', w_fill=colore))

    def _bordo(self, cella, lato, colore, sz=6):
        tcPr = cella._tc.get_or_add_tcPr()
        b = tcPr.find(self._q('w:tcBorders'))
        if b is None:
            b = self._el('w:tcBorders')
            tcPr.append(b)
        b.append(self._el(f'w:{lato}', w_val='single', w_sz=sz, w_color=colore))

    def _senza_bordi(self, t, alto=70, basso=70, sx=110, dx=110):
        tblPr = t._tbl.tblPr
        b = self._el('w:tblBorders')
        for lato in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
            b.append(self._el(f'w:{lato}', w_val='nil'))
        tblPr.append(b)
        m = self._el('w:tblCellMar')
        for lato, v in (('top', alto), ('bottom', basso), ('left', sx), ('right', dx)):
            m.append(self._el(f'w:{lato}', w_w=v, w_type='dxa'))
        tblPr.append(m)

    def _larghezze(self, t, misure):
        t.autofit = False
        tblPr = t._tbl.tblPr
        tblPr.append(self._el('w:tblLayout', w_type='fixed'))
        w = tblPr.find(self._q('w:tblW'))
        if w is None:
            w = self._el('w:tblW')
            tblPr.append(w)
        w.set(self._q('w:w'), str(int(sum(misure) / 635)))
        w.set(self._q('w:type'), 'dxa')
        for i, mis in enumerate(misure):
            t.columns[i].width = int(mis)
            for c in t.columns[i].cells:
                c.width = int(mis)

    def _riga_ferma(self, riga, ripeti=False):
        trPr = riga._tr.get_or_add_trPr()
        trPr.append(self._el('w:cantSplit'))
        if ripeti:
            trPr.append(self._el('w:tblHeader', w_val='true'))

    def _stili(self):
        from docx.shared import Pt, RGBColor
        st = self.doc.styles['Normal']
        st.font.name, st.font.size, st.font.color.rgb = F, Pt(self.CORPO), RGBColor.from_string(self.c.INK)
        st.element.rPr.rFonts.set(self._q('w:eastAsia'), F)
        st.paragraph_format.space_after, st.paragraph_format.line_spacing = Pt(8), 1.35
        # Il carattere di base del file è Arial anche dove nessuno stile lo dice: i commenti,
        # il loro riquadro e gli stili che Word crea da sé non ricadono sul Cambria del tema.
        rpr = self.doc.styles.element.find(self._q('w:docDefaults')).find(self._q('w:rPrDefault')).find(self._q('w:rPr'))
        rf = rpr.find(self._q('w:rFonts'))
        for k in ('w:asciiTheme', 'w:hAnsiTheme', 'w:eastAsiaTheme', 'w:cstheme'):
            if rf.get(self._q(k)) is not None:
                del rf.attrib[self._q(k)]
        for k in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
            rf.set(self._q(k), F)
        from docx.enum.style import WD_STYLE_TYPE
        for nome, tipo in (('annotation text', WD_STYLE_TYPE.PARAGRAPH), ('annotation reference', WD_STYLE_TYPE.CHARACTER)):
            try:
                c = self.doc.styles[nome]
            except KeyError:
                c = self.doc.styles.add_style(nome, tipo)
                c.element.set(self._q('w:styleId'), 'CommentText' if tipo == WD_STYLE_TYPE.PARAGRAPH else 'CommentReference')
                c.element.attrib.pop(self._q('w:customStyle'), None)
            c.font.name = F
            c.font.size = Pt(9 if tipo == WD_STYLE_TYPE.PARAGRAPH else 8)
        for nome, corpo, colore, prima, dopo in (('Heading 1', 12, self.c.INK, 18, 6), ('Heading 2', 10.5, self.c.INK2, 14, 6), ('Heading 3', 10, self.c.INK2, 14, 4)):
            h = self.doc.styles[nome]
            h.font.name, h.font.size, h.font.bold, h.font.italic = F, Pt(corpo), True, False
            h.font.color.rgb = RGBColor.from_string(colore)
            rf = h.element.rPr.rFonts
            for k in ('w:ascii', 'w:hAnsi', 'w:eastAsia'):
                rf.set(self._q(k), F)
            for k in ('w:asciiTheme', 'w:hAnsiTheme', 'w:eastAsiaTheme', 'w:cstheme'):
                if rf.get(self._q(k)) is not None:
                    del rf.attrib[self._q(k)]
            pf = h.paragraph_format
            pf.space_before, pf.space_after, pf.keep_with_next, pf.line_spacing = Pt(prima), Pt(dopo), True, 1.15

    def _testata(self, tipo):
        """Solo sulla prima pagina: il logo (o chi emette l'atto, come testo) a sinistra, il tipo di documento a destra."""
        from docx.shared import Mm, Pt
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
        s = self.doc.sections[0]
        t = s.first_page_header.add_table(1, 2, self.larghezza)
        self._senza_bordi(t, 0, 0, 0, 0)
        a, b = t.rows[0].cells
        p = a.paragraphs[0]
        if self.m.logo:
            from PIL import Image
            w, h = Image.open(self.m.logo).size
            alto = Mm(7) if w / h >= 3.5 else Mm(10)   # un logo largo più basso, uno quadrato più alto: lo stesso peso
            p.add_run().add_picture(self.m.logo, height=alto)
        else:
            for k, riga in enumerate(self.m.intestazione):
                if k:
                    p = a.add_paragraph()
                p.paragraph_format.space_after = Pt(0)
                self.scrivi(p, riga, 8.5 if k else 9, k == 0, self.c.INK2 if k == 0 else self.c.MUT)
        p = b.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        self.scrivi(p, tipo, 8.5, True, self.c.INK)
        b.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        self._larghezze(t, [self.larghezza / 2, self.larghezza / 2])
        s.first_page_header.paragraphs[0].paragraph_format.space_after = Pt(0)

    # i pezzi del documento
    def titolo(self, titolo: str, dati: list[str] = ()):
        """Il titolo del lavoro e, sotto, la riga dei dati (luogo, committente, data) in grigio."""
        # una testata di testo su due righe scende sul corpo: il titolo ne resta distante quanto da una testata su una riga
        due_righe = not self.m.logo and len(self.m.intestazione) > 1
        self._titolo_del_documento = self.para(titolo, 12.5, True, self.c.INK, prima=15 if due_righe else 6, dopo=3, interlinea=1.15)
        if dati:
            self.para('  ·  '.join(dati), 9, False, self.c.INK2, dopo=20)

    def destinatario(self, righe: list[str]):
        """Il destinatario in alto a destra, come in una lettera a un ente: la prima riga piccola e grigia («Spett.le»)."""
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        for i, r in enumerate(righe):
            self.para(r, 9.5 if i else 9, i > 0, self.c.INK if i else self.c.MUT, dopo=0 if i < len(righe) - 1 else 14,
                      allinea=WD_ALIGN_PARAGRAPH.RIGHT, interlinea=1.25)

    def testa_della_lettera(self, destinatario: list[str], luogo_e_data: str | None = None, riferimenti=(), per_conoscenza=()):
        """La testa di una lettera, come la scrive una segreteria: a sinistra i riferimenti (Prot., Vs. rif.: etichetta piccola e grigia,
        valore), in alto a destra, ogni riga a filo del margine destro, il destinatario («Spett.le»
        piccolo e grigio, il nome in grassetto, poi indirizzo e PEC) e gli eventuali «p.c.»; sotto, a sinistra, il luogo e la data. Poi
        `oggetto`, il testo, la chiusa con `testo`, `firme` con una firma (la metà destra) e `allegati` (lettera).
        riferimenti: [(etichetta, valore)]; per_conoscenza: [righe]. Senza luogo e data è la testa di un documento indirizzato (il
        preventivo), che continua con `titolo`."""
        from docx.shared import Pt
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        t = self.doc.add_table(1, 2)
        self._senza_bordi(t, 0, 0, 0, 0)
        a, b = t.rows[0].cells
        prima = True
        for etichetta, valore in riferimenti:
            p = a.paragraphs[0] if prima else a.add_paragraph()
            prima = False
            p.paragraph_format.space_after, p.paragraph_format.line_spacing = Pt(3), 1.25
            self.scrivi(p, etichetta + '  ', 8, False, self.c.MUT)
            self.scrivi(p, valore, 9)
        righe = []   # niente «Via PEC» o «Via e-mail»: come spedirla lo sa l'utente, non il documento (preventivo)
        for k, r in enumerate(destinatario):
            if k == 0 and r.lower().startswith(('spett', 'gent', 'egr', 'al ', 'alla ', 'all', 'ai ')):
                righe.append((r, 9.5, False, self.c.INK, 0))
            elif not any(x[1] == 9.5 and x[2] for x in righe):
                righe.append((r, 9.5, True, self.c.INK, 0))
            else:
                righe.append((r, 9.5, False, self.c.INK, 0))
        if per_conoscenza:
            righe.append(('p.c.', 8, False, self.c.MUT, 0))
            righe += [(r, 9, False, self.c.INK2, 0) for r in per_conoscenza]
        for k, (testo, corpo, forte, colore, dopo) in enumerate(righe):
            p = b.paragraphs[0] if k == 0 else b.add_paragraph()
            if testo == 'p.c.':
                p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after, p.paragraph_format.line_spacing = Pt(dopo), 1.25
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT   # ogni riga a filo del margine destro (preventivo)
            self.scrivi(p, testo, corpo, forte, colore)
        self._larghezze(t, [self.larghezza / 2, self.larghezza / 2])
        self._riga_ferma(t.rows[0])
        if luogo_e_data:
            self.para(luogo_e_data, 9.5, False, self.c.INK, prima=22, dopo=14)
        else:   # un documento col destinatario (il preventivo): sotto viene il titolo, con la sua aria
            self.para('', dopo=10)

    def oggetto(self, testo: str):
        """L'oggetto di una lettera: «Oggetto:» piccolo e grigio, il testo in grassetto rientrato sotto di sé quando va a capo."""
        from docx.shared import Pt, Mm
        p = self.para(dopo=14, interlinea=1.25, insieme=True)
        p.paragraph_format.left_indent = Mm(17)
        p.paragraph_format.first_line_indent = -Mm(17)
        p.paragraph_format.tab_stops.add_tab_stop(Mm(17))
        self.scrivi(p, 'Oggetto:\t', 8.5, False, self.c.MUT)
        self.scrivi(p, testo, 9.5, True, self.c.INK)
        return p

    def allegati(self, voci: list[str], titolo: str = 'Allegati'):
        """In fondo a una lettera, dopo le firme: «Allegati» piccolo e grigio e i documenti numerati, piccoli."""
        from docx.shared import Pt, Mm
        self.para(titolo, 8, True, self.c.MUT, prima=18, dopo=2, insieme=True)
        for k, v in enumerate(voci, 1):
            p = self.para(dopo=1, interlinea=1.2, insieme=k < len(voci))
            p.paragraph_format.left_indent = Mm(5)
            p.paragraph_format.first_line_indent = -Mm(5)
            p.paragraph_format.tab_stops.add_tab_stop(Mm(5))
            self.scrivi(p, f'{k}.\t', 8.5, False, self.c.MUT)
            self.scrivi(p, v, 8.5, False, self.c.INK2)

    def sezione(self, numero: str | None, titolo: str, livello: int = 2, nell_indice: bool = False):
        """Un capitolo: il numero in grigio, il titolo, un filo sottile sotto (livello 2); il livello 3 senza filo. nell_indice: entra
        nell'indice come una parte (per esempio «Da completare e da verificare» in fondo al capitolato)."""
        from docx.shared import Pt
        h = self.doc.add_heading('', livello)
        corpo = 12 if livello == 2 else 10   # prova 29/11: il livello 2 come la parte del capitolato
        if numero:
            self.scrivi(h, f'{numero}   ', corpo, True, self.c.INK2)
        self.scrivi(h, titolo, corpo, True, self.c.INK if livello == 2 else self.c.INK2)
        if livello == 2:   # prova 29/11: niente filo, a separare bastano lo spazio e il titolo
            h.paragraph_format.space_before, h.paragraph_format.space_after = Pt(28), Pt(6)
        if nell_indice:   # col numero, come nel testo; un livello 3 sta sotto il suo capitolo (relazione)
            self._segna(h, f'{numero}   {titolo}' if numero else titolo, livello=0 if livello == 2 else 1)
        return h

    def criterio(self, codice: str, titolo: str, punti=None, livello: int = 2):
        """Un criterio dell'offerta tecnica: il codice del disciplinare (A, A.1) al posto del numero del capitolo, il titolo
        con le parole del disciplinare e a destra, piccoli e grigi, i punti massimi («max 25 punti»), così la commissione trova ogni
        criterio dove se l'aspetta. Entra nell'indice col codice; il livello 3 è un sub-criterio."""
        from docx.enum.text import WD_TAB_ALIGNMENT
        h = self.sezione(codice, titolo, livello)
        if punti is not None:
            h.paragraph_format.tab_stops.add_tab_stop(self.larghezza, WD_TAB_ALIGNMENT.RIGHT)
            self.scrivi(h, f'\tmax {punti} punti', 8.5, False, self.c.MUT)
        self._segna(h, f'{codice}   {titolo}', livello=0 if livello == 2 else 1)
        return h

    def verbo(self, testo: str):
        """La parola che regge un atto, a sé, in grassetto, a sinistra e al corpo del testo: «Premesso che:», «Si dà atto che:», «Dichiara:»
        (atti liberi: niente maiuscolo né centrato). Resta sulla pagina dei punti che regge."""
        testo = testo[0].upper() + testo[1:]
        return self.para(testo if testo.endswith(':') else testo + ':', None, True, self.c.INK, prima=18, dopo=6, insieme=True)   # prova 29/11 (verbale: «tutto troppo vicino»)

    def testo(self, testo: str, **k):
        """Un paragrafo del corpo, a bandiera."""
        return self.para(testo, **k)

    def elenco(self, voci: list[str], numerato: bool = False):
        """Un elenco puntato o numerato. Un elenco corto (fino a 12 voci) resta su una pagina, col titolo sopra (POS: gli allegati
        andavano a metà sulla pagina dopo)."""
        from docx.shared import Pt
        self._tieni_il_precedente(solo_se_due_punti=True)
        num = self._numerazione_nuova() if numerato else None
        for k, v in enumerate(voci):
            p = self.doc.add_paragraph(style='List Number' if numerato else 'List Bullet')
            if num is not None:   # ogni elenco numerato riparte da 1 (verbale: «premesso che» 1-3, «si dà atto che» 4-6)
                pr = p._p.get_or_add_pPr()
                n = self._el('w:numPr')
                n.append(self._el('w:ilvl', w_val=0))
                n.append(self._el('w:numId', w_val=num))
                pr.append(n)
            self.scrivi(p, v)
            # prova 29/11 (verbale): un punto dall'altro staccato, e aria dopo l'elenco come dopo un paragrafo
            p.paragraph_format.space_after = Pt(8 if k == len(voci) - 1 else 4)
            p.paragraph_format.line_spacing = 1.3
            for c in p._p.get_or_add_pPr().findall(self._q('w:contextualSpacing')):   # lo stile dell'elenco ignorava lo spazio fra i punti
                c.set(self._q('w:val'), '0')
            if p._p.pPr.find(self._q('w:contextualSpacing')) is None:
                p._p.pPr.append(self._el('w:contextualSpacing', w_val=0))
            if len(voci) <= 12 and k < len(voci) - 1:
                p.paragraph_format.keep_with_next = True

    def _numerazione_nuova(self):
        """Una numerazione nuova sullo stesso elenco dello stile «List Number», che riparte da 1."""
        st = self.doc.styles['List Number']._element
        num_id = st.find('.//' + self._q('w:numId'))
        numbering = self.doc.part.numbering_part.element
        if num_id is None:
            return None
        astratto = None
        for n in numbering.findall(self._q('w:num')):
            if n.get(self._q('w:numId')) == num_id.get(self._q('w:val')):
                astratto = n.find(self._q('w:abstractNumId')).get(self._q('w:val'))
        if astratto is None:
            return None
        nuovo = max(int(n.get(self._q('w:numId'))) for n in numbering.findall(self._q('w:num'))) + 1
        n = self._el('w:num', w_numId=nuovo)
        n.append(self._el('w:abstractNumId', w_val=astratto))
        o = self._el('w:lvlOverride', w_ilvl=0)
        o.append(self._el('w:startOverride', w_val=1))
        n.append(o)
        numbering.append(n)
        return nuovo

    def nota(self, testo: str, di_lavoro: bool = False):
        """Una nota piccola e grigia (un'avvertenza, la norma sotto una parte). Una nota per l'utente e non per chi legge il documento (la
        fonte, «Bozza da confermare…», dove va la pratica, cosa manca fra le carte; `di_lavoro=True`, e da sole quelle che cominciano con
        «Fonte» o «Bozza da») è una nota di lavoro: diventa il commento del paragrafo prima, non una riga stampata («più chiaro»)."""
        if testo.lower().startswith(('fonte', 'bozza da')):
            return self.fonte(testo)
        if di_lavoro:   # sull'ultimo paragrafo con del testo: lo spazio dopo una tabella resta com'è
            return self.fonte(testo, dove=next((q for q in reversed(self.doc.paragraphs) if q.text.strip()), None))
        p = self.para(testo, 8, False, self.c.MUT, dopo=8)
        if getattr(self, '_dopo_la_parte', False):   # la norma sotto la parte resta col primo articolo
            p.paragraph_format.keep_with_next = True
        self._dopo_la_parte = False
        return p

    def fonte(self, testo: str, dove=None):
        """La fonte di un dato o di un paragrafo («più chiaro»): un commento sul paragrafo `dove` (di solito l'ultimo scritto), non
        una riga stampata. Resta nel Word di lavoro e si toglie all'uscita, come le altre note di lavoro."""
        p = dove if dove is not None else self.doc.paragraphs[-1]
        if not p.runs:
            self.scrivi(p, '')
        self.doc.add_comment(p.runs, text=testo, author='Plintify', initials='P')
        return p

    def nota_di_lavoro(self, cerca: str, testo: str):
        """Una nota di lavoro («da completare», «da verificare», una proposta da confermare): un commento sul paragrafo che contiene `cerca`,
        che l'utente ritrova in «In sospeso»; all'uscita si toglie, come le altre note di lavoro."""
        for p in self.doc.paragraphs:
            if cerca in p.text:
                return self.fonte(testo, dove=p)
        raise ValueError(f'nessun paragrafo contiene «{cerca}»')

    def tabella(self, colonne, righe, totali=(), box=None, forte=None, voci: bool = False):
        """colonne: [(titolo, frazione della larghezza, 'l'|'r'|'c')]; righe: liste di testi; totali: [(etichetta, valore, forte)];
        box: (etichetta, valore), il totale finale nel riquadro. La testata si ripete su ogni pagina, una riga non si spezza. Un'ultima
        colonna «Fonte» esce piccola e grigia, come le note. voci: le voci di un preventivo o di un computo, con l'aria sopra e sotto e
        numero, unità e cifre in alto, alla prima riga della descrizione, come nella stampa degli Excel (preventivo)."""
        from docx.shared import Pt
        from docx.enum.text import WD_ALIGN_PARAGRAPH as A
        from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT as V
        allinea = {'l': A.LEFT, 'r': A.RIGHT, 'c': A.CENTER}
        n = len(colonne)
        if forte is None:
            ultima = colonne[-1][0].lower() if colonne else ''
            forte = n - 1 if ('€' in ultima or 'importo' in ultima or 'euro' in ultima) else -1
        misure = self._parole_intere(colonne, righe, forte)
        t = self.doc.add_table(rows=1, cols=n)
        self._senza_bordi(t, 50, 50)   # prova 29/11: le righe di ogni tabella come quelle dei lavori del preventivo
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        for i, (tit, _, a) in enumerate(colonne):
            c = t.rows[0].cells[i]
            self._ombra(c, self.c.SOFT)
            # POS: la fascia celeste della testata è una sola, senza i filini chiari fra le celle che LibreOffice lascia fra
            # due ombre vicine: un bordo dello stesso celeste ai lati delle celle li copre.
            for lato in ('left', 'right'):
                self._bordo(c, lato, self.c.SOFT, 4)
            c.vertical_alignment = V.CENTER
            p = c.paragraphs[0]
            p.alignment, p.paragraph_format.space_after = allinea[a], Pt(0)
            self.scrivi(p, tit, 8, False, self.c.INK2)
        self._fascia(t.rows[0])
        self._riga_ferma(t.rows[0], ripeti=True)
        # POS, relazione: il grassetto delle righe sta sull'ultima colonna solo se è una colonna di importi («Importo €»,
        # «Totale €»): «Misure» o «Altezza m» restano normali. Una colonna diversa si dice con `forte` (il suo indice; -1 nessuna).
        fonte = n - 1 if colonne and colonne[-1][0].strip().lower() == 'fonte' else -1
        for k, riga in enumerate(righe):
            cells = t.add_row().cells
            for i, ((_, _, a), v) in enumerate(zip(colonne, riga)):
                c = cells[i]
                c.vertical_alignment = V.TOP if voci else V.CENTER
                p = c.paragraphs[0]
                p.alignment, p.paragraph_format.space_after, p.paragraph_format.line_spacing = allinea[a], Pt(0), 1.2
                p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(4), Pt(4)
                if i == fonte:   # la colonna «Fonte»: piccola e grigia, come le note (POS)
                    self.scrivi(p, str(v), 8, False, self.c.MUT)
                else:
                    self.scrivi(p, str(v), self.CORPO, i == forte, self.c.INK)
                if k < len(righe) - 1:
                    self._bordo(c, 'bottom', self.c.LINE2)
            self._riga_ferma(t.rows[-1])
        if righe and totali and not totali[0][2]:   # il filo sopra i totali: chiaro, appena più del filo fra le righe
            for c in t.rows[-1].cells:
                self._bordo(c, 'bottom', self.c.LINE)
        for etichetta, valore, f in totali:
            cells = t.add_row().cells
            unita = cells[0].merge(cells[n - 2]) if n > 2 else cells[0]
            for c, testo in ((unita, etichetta), (cells[-1], valore)):
                p = c.paragraphs[0]
                p.alignment = A.RIGHT
                p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(4), Pt(4)
                self.scrivi(p, testo, self.CORPO, f, self.c.INK2 if f else self.c.INK)
                # prova 29/11: un totale «forte» (l'imponibile) è in grassetto, senza fascia: le fasce sono la testata e il riquadro
            self._riga_ferma(t.rows[-1])
        # In stampa: il titolo che precede la tabella (già «mantieni con il successivo») resta con la testata e le prime
        # VOCI_COL_CAPITOLO righe; i totali e il riquadro restano con l'ultima riga. In Word è «mantieni con il successivo» sulle righe.
        tieni = set(range(0, min(VOCI_COL_CAPITOLO, len(righe)))) | (set(range(len(righe), len(t.rows))) if totali or box else set())
        for k in tieni:
            for c in t.rows[k].cells:
                for p in c.paragraphs:
                    p.paragraph_format.keep_with_next = True
        self._larghezze(t, misure)
        if box:
            self._riquadro(box, misure[-1])
        self._dopo_la_tabella()
        return t

    FASCIA = 400   # prova 29/11: l'altezza di ogni fascia celeste (testata delle tabelle e riquadro del totale), in twip (20 pt)

    def tabella_dei_lavori(self, colonne, capitoli):
        """Le voci del preventivo in una tabella sola («più chiaro»): la testata una volta, i capitoli come righe dentro, il totale
        di ogni capitolo sotto le sue voci. colonne come in `tabella`; capitoli: [(titolo, righe, totale)], ogni riga con l'importo
        nell'ultima colonna; un capitolo senza titolo (un preventivo a voci sole) non ha riga né totale."""
        from docx.shared import Pt
        from docx.enum.text import WD_ALIGN_PARAGRAPH as A
        from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT as V
        allinea = {'l': A.LEFT, 'r': A.RIGHT, 'c': A.CENTER}
        n = len(colonne)
        tutte = [r for _, rr, _ in capitoli for r in rr]
        misure = self._parole_intere(colonne, tutte, n - 1)
        t = self.doc.add_table(rows=1, cols=n)
        self._senza_bordi(t, 50, 50)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        for i, (tit, _, a) in enumerate(colonne):
            c = t.rows[0].cells[i]
            self._ombra(c, self.c.SOFT)
            for lato in ('left', 'right'):
                self._bordo(c, lato, self.c.SOFT, 4)
            c.vertical_alignment = V.CENTER
            p = c.paragraphs[0]
            p.alignment, p.paragraph_format.space_after = allinea[a], Pt(0)
            self.scrivi(p, tit, 8, False, self.c.INK2)
        self._fascia(t.rows[0])
        self._riga_ferma(t.rows[0], ripeti=True)

        def tieni(riga):
            for c in riga.cells:
                for p in c.paragraphs:
                    p.paragraph_format.keep_with_next = True

        for titolo, righe, totale in capitoli:
            if titolo:
                cells = t.add_row().cells
                u = cells[0].merge(cells[n - 1])
                p = u.paragraphs[0]
                p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(12), Pt(2)
                self.scrivi(p, titolo, self.CORPO, True, self.c.INK)
                self._riga_ferma(t.rows[-1])
                tieni(t.rows[-1])
            for k, riga in enumerate(righe):
                cells = t.add_row().cells
                for i, ((_, _, a), v) in enumerate(zip(colonne, riga)):
                    c = cells[i]
                    c.vertical_alignment = V.TOP
                    p = c.paragraphs[0]
                    p.alignment, p.paragraph_format.line_spacing = allinea[a], 1.2
                    p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(4), Pt(4)
                    self.scrivi(p, str(v), self.CORPO, False, self.c.INK)
                    if k < len(righe) - 1:
                        self._bordo(c, 'bottom', self.c.LINE2)
                self._riga_ferma(t.rows[-1])
                if k == 0:
                    tieni(t.rows[-1])
            if totale is not None and titolo:
                tieni(t.rows[-1])
                cells = t.add_row().cells
                u = cells[0].merge(cells[n - 2])
                for c, testo in ((u, f'Totale {titolo[0].lower() + titolo[1:]}'), (cells[-1], totale)):
                    self._bordo(c, 'top', self.c.LINE)
                    p = c.paragraphs[0]
                    p.alignment = A.RIGHT
                    p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(3), Pt(4)
                    self.scrivi(p, testo, self.CORPO, True, self.c.INK2)
                self._riga_ferma(t.rows[-1])
        self._larghezze(t, misure)
        self._dopo_la_tabella()
        return t

    def _fascia(self, riga):
        """Una fascia celeste: alta FASCIA, il testo al centro in altezza (interlinea 1, nessuno spazio sopra e sotto)."""
        from docx.shared import Pt
        from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT as V
        trPr = riga._tr.get_or_add_trPr()
        trPr.append(self._el('w:trHeight', w_val=self.FASCIA, w_hRule='exact'))
        for c in riga.cells:
            c.vertical_alignment = V.CENTER
            for p in c.paragraphs:
                pf = p.paragraph_format
                pf.space_before, pf.space_after, pf.line_spacing = Pt(0), Pt(0), 1.0

    def _riquadro(self, box, larga_valore):
        """Il totale finale (prova 29/11): sotto i totali, stretto a destra; l'etichetta allineata a destra come «IVA 10%», il valore
        nella colonna degli importi. Il riquadro è largo quanto l'etichetta più il valore, non tutta la riga."""
        from docx.shared import Pt, Mm
        from docx.enum.text import WD_ALIGN_PARAGRAPH as A
        from docx.enum.table import WD_TABLE_ALIGNMENT
        sep = self.para('', dopo=0, insieme=True)
        sep.paragraph_format.line_spacing = Pt(1)
        t = self.doc.add_table(rows=1, cols=2)
        self._senza_bordi(t)
        t.alignment = WD_TABLE_ALIGNMENT.RIGHT
        etic, val = t.rows[0].cells
        for c in (etic, val):
            self._ombra(c, self.c.TOT)
            for lato in ('left', 'right'):
                self._bordo(c, lato, self.c.TOT, 4)
        p = etic.paragraphs[0]
        p.alignment = A.RIGHT
        self.scrivi(p, box[0], self.CORPO, True, self.c.TOT_T)
        p = val.paragraphs[0]
        p.alignment = A.RIGHT
        self.scrivi(p, box[1], self.CORPO, True, self.c.TOT_T)
        self._fascia(t.rows[0])
        self._riga_ferma(t.rows[0])
        larga = int(max(Mm(28), (_lunghezza(box[0], self.CORPO, True) / 4 * 0.75 + 16) * 12700))
        self._larghezze(t, [larga, larga_valore])
        return t

    def _parole_intere(self, colonne, righe, forte):
        """Le larghezze delle colonne (EMU), con ogni parola senza spazi su una riga: un codice come «NP.03» in una colonna stretta si
        spezzava a metà (analisi del 28/11, come negli Excel dal 27/11). La colonna si allarga quanto serve e lo prende dalla colonna di
        testo più larga, che va a capo; se non c'è spazio da prendere le larghezze restano quelle date."""
        misure = [self.larghezza * fr for _, fr, _ in colonne]
        margine = (110 + 110) / 20 + 3   # i margini della cella (dxa) e un filo, in punti
        def serve(i):
            parole = [(w, 8, False) for w in str(colonne[i][0]).split()]
            for riga in righe:
                if i < len(riga):
                    parole += [(w, self.CORPO, i == forte) for w in str(riga[i]).split()]
            return max((_lunghezza(w, c, g) / 4 * 0.75 + margine for w, c, g in parole), default=0) * 12700
        for i in range(len(colonne)):
            manca = serve(i) - misure[i]
            if manca <= 0:
                continue
            testo = [j for j, (_, _, a) in enumerate(colonne) if j != i and a == 'l']
            if not testo:
                continue
            j = max(testo, key=lambda k: misure[k])
            if misure[j] - manca < serve(j):
                continue
            misure[i] += manca
            misure[j] -= manca
        return [int(m) for m in misure]

    def _tieni_il_precedente(self, solo_se_due_punti: bool = False):
        """Prova 29/11 (SCIA e CILA): il paragrafo appena prima di un elenco o di un blocco di dati resta sulla loro pagina («Dichiara:
        consapevole…» non resta solo in fondo alla pagina coi punti sulla pagina dopo, i dati del tecnico non restano soli sulla pagina dopo
        la sua asseverazione). Con `solo_se_due_punti` solo se il paragrafo annuncia quello che segue."""
        from docx.oxml.ns import qn
        from docx.text.paragraph import Paragraph
        corpo = [e for e in self.doc.element.body if e.tag in (qn('w:p'), qn('w:tbl'))]
        if not corpo or corpo[-1].tag != qn('w:p'):
            return
        p = Paragraph(corpo[-1], self.doc._body)
        testo = p.text.strip()
        if testo and (not solo_se_due_punti or testo.endswith(':')):
            p.paragraph_format.keep_with_next = True

    def _dopo_la_tabella(self):
        """Il paragrafo che Word vuole dopo una tabella, alto 1 punto: lo spazio fra una tabella (o i campi, o le caselle) e il titolo dopo
        è quello che c'è dopo un testo (POS: prima un titolo dopo una tabella stava il doppio più in basso che dopo un testo)."""
        from docx.shared import Pt
        p = self.para('', dopo=0)
        p.paragraph_format.line_spacing = Pt(1)
        return p

    def campi(self, coppie, colonne: int = 1):
        """I dati «etichetta  valore», uno per riga e senza fili (prova 29/11: «nell'offerta economica il ribasso con la linea di
        separazione non si capisce»): l'etichetta in grassetto a sinistra, il valore accanto, tutti allineati alla stessa colonna. Un valore
        che manca («da …», o None) è «da completare» in grigio chiaro; la fonte, se c'è, è il commento del valore.
        `colonne` resta per compatibilità: i dati vanno sempre uno per riga, così l'occhio legge etichetta e valore insieme."""
        from docx.shared import Pt, Mm
        self._tieni_il_precedente()
        t = self.doc.add_table(len(coppie), 2)
        self._senza_bordi(t, 0, 0, 0, 160)
        for k, campo in enumerate(coppie):
            etichetta, valore = campo[0], campo[1]
            fonte = campo[2] if len(campo) > 2 else None
            a, b = t.rows[k].cells
            p = a.paragraphs[0]
            p.paragraph_format.space_before, p.paragraph_format.space_after, p.paragraph_format.line_spacing = Pt(4), Pt(4), 1.2
            self.scrivi(p, etichetta, self.CORPO, True, self.c.INK2)
            p = b.paragraphs[0]
            p.paragraph_format.space_before, p.paragraph_format.space_after, p.paragraph_format.line_spacing = Pt(4), Pt(4), 1.2
            # «più chiaro»: il dato che manca è «da completare» in grigio chiaro; la linea a penna resta solo per luogo, data e firme
            valore = 'da completare' if valore is None else valore
            self.scrivi(p, valore, self.CORPO, False, self.c.FAINT if str(valore).startswith('da ') else self.c.INK)
            if fonte:   # la carta da cui viene il dato: il commento del valore, non una riga stampata («più chiaro»)
                self.fonte(_la_fonte(fonte), dove=p)
            self._riga_ferma(t.rows[k])
            if k < len(coppie) - 1:
                for c in t.rows[k].cells:
                    for p in c.paragraphs:
                        p.paragraph_format.keep_with_next = True
        mm = max(_lunghezza(c[0], self.CORPO, True) / 4 * 0.75 * 0.3528 for c in coppie) + 8
        lab = min(Mm(mm), int(self.larghezza * 0.45))
        self._larghezze(t, [lab, self.larghezza - lab])
        self._dopo_la_tabella()
        return t

    def caselle(self, voci, note_di_lavoro: bool = False):
        """Le caselle: [(spuntata, testo, nota o None)]; il testo appeso accanto al segno, la nota (la norma della voce) piccola e grigia
        sotto. note_di_lavoro: le note sono per l'utente e non per chi legge (gli allegati della chiusura: «Relazione tecnica.pdf», «Manca
        fra le carte») e diventano il commento della voce, non una riga stampata («più chiaro»)."""
        from docx.shared import Pt, Mm
        t = self.doc.add_table(len(voci), 2)
        self._senza_bordi(t, 40, 40, 0, 80)
        for k, (si, testo, nota) in enumerate(voci):
            a, b = t.rows[k].cells
            p = a.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            self.scrivi(p, '☒' if si else '☐', 11, False, self.c.INK if si else self.c.FAINT)
            p = b.paragraphs[0]
            p.paragraph_format.space_after, p.paragraph_format.line_spacing = Pt(0), 1.3
            self.scrivi(p, testo, self.CORPO, False, self.c.INK if si else self.c.INK2)
            if nota and note_di_lavoro:
                self.fonte(nota, dove=p)
            elif nota:
                p = b.add_paragraph()
                p.paragraph_format.space_after = Pt(0)
                self.scrivi(p, nota, 8, False, self.c.MUT)
            self._riga_ferma(t.rows[k])
            if k < len(voci) - 1:   # le caselle stanno insieme, col titolo sopra (POS: «Elmetto» restava solo in fondo a una pagina)
                for p in a.paragraphs + b.paragraphs:
                    p.paragraph_format.keep_with_next = True
        self._larghezze(t, [Mm(7), self.larghezza - Mm(7)])
        self._dopo_la_tabella()
        return t

    def firme(self, firmatari, luogo: str | None = None, luogo_e_data_a_mano: bool = False):
        """Le firme come in ogni documento di Plintify: sopra, a sinistra, il luogo e la data se ci sono; poi la fascia delle
        firme, con la pagina in parti uguali (una firma: la metà destra; due: le metà; tre: i terzi) e per ognuna il ruolo, lo spazio per
        firmare (circa 2 cm), la riga e il nome staccato sotto. I ruoli stanno su una riga loro, così le righe delle firme sono allineate
        anche con un ruolo su due righe. firmatari: [(ruolo, nome)] o [(ruolo, nome, nota)]. Con il marchio di gara (`per_la_gara`) niente riga a
        mano: sotto il nome «Documento firmato digitalmente ai sensi del D.Lgs. 82/2005». `luogo_e_data_a_mano` (le bozze che firma un
        altro: «sono tutte linee, non si capisce»): una riga sola sopra le firme, a sinistra, «Luogo e data» e accanto la riga
        da scrivere, larga come una firma."""
        if len(firmatari) > 3:   # Atti liberi: più di tre firme vanno a righe, due per riga con quattro, al più tre per riga
            per_riga = 2 if len(firmatari) == 4 else 3
            gruppi = [firmatari[i:i + per_riga] for i in range(0, len(firmatari), per_riga)]
            t = self.firme(gruppi[0], luogo, luogo_e_data_a_mano)
            for g in gruppi[1:]:   # prova 29/11: fra una riga di firme e l'altra solo l'aria del ruolo, non un altro stacco
                t = self._fascia_delle_firme(g, seguito=True)
            return t
        return self._fascia_delle_firme(firmatari, luogo, luogo_e_data_a_mano, tieni=True)

    def _fascia_delle_firme(self, firmatari, luogo=None, luogo_e_data_a_mano=False, tieni=False, seguito=False):
        from docx.shared import Pt, Mm
        from docx.enum.text import WD_ALIGN_PARAGRAPH as A
        if tieni:
            self._tieni_con_le_firme()
        p = self.para('', dopo=20 if seguito else 18, insieme=True)
        if seguito:
            p.paragraph_format.line_spacing = Pt(1)
        n = len(firmatari)
        if luogo:   # insieme: il luogo e la data non restano soli in fondo a una pagina
            self.para(luogo, 9, False, self.c.INK, dopo=14, insieme=True)
        spazio = Mm(12)
        colonna = int((self.larghezza - spazio) / 2) if n == 1 else int((self.larghezza - spazio * (n - 1)) / n)
        resto = int(self.larghezza - colonna) if n == 1 else 0

        sinistra = 1 if n == 1 else 0     # con una firma, la metà sinistra vuota
        # con il luogo e la data a mano, la prima colonna si divide in due («Luogo e data» e la sua riga, larghe insieme come una firma)
        # e con una firma sola c'è una colonna in più per lo spazio fra le due metà; nelle righe delle firme le colonne si riuniscono
        extra = (2 if n == 1 else 1) if luogo_e_data_a_mano else 0
        t = self.doc.add_table(3 if luogo_e_data_a_mano else 2, sinistra + 2 * n - 1 + extra)
        self._senza_bordi(t, 0, 0, 0, 0)
        if luogo_e_data_a_mano:
            # una riga sola sopra le firme, a sinistra: «Luogo e data» e la riga accanto, larga come una firma. È la prima riga della
            # tabella delle firme: LibreOffice non tiene una tabella con la tabella dopo, e la riga del luogo restava sola in fondo alla
            # pagina (preventivo)
            a, b = t.rows[0].cells[0], t.rows[0].cells[1]
            a.vertical_alignment = b.vertical_alignment = 3
            p = a.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            self.scrivi(p, 'Luogo e data', 8, False, self.c.MUT)
            p = b.paragraphs[0]
            p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(16), Pt(0)
            self._filo_sotto(p, self.c.FAINT, 4)
            for c in t.rows[0].cells:   # lo spazio fra la riga del luogo e i ruoli, sotto la riga
                c.paragraphs[0].paragraph_format.space_after = Pt(30)
            for r in t.rows[1:]:
                r.cells[0].merge(r.cells[extra])
            self._riga_ferma(t.rows[0])
            ruoli = t.rows[1]
        else:
            ruoli = t.rows[0]
        self._riga_ferma(ruoli)
        riga = t.rows[-1]
        for i, f in enumerate(firmatari):
            ruolo, nome = f[0], f[1]
            nota = f[2] if len(f) > 2 else None
            c = ruoli.cells[extra + sinistra + 2 * i]
            c.vertical_alignment = 3   # in basso
            p = c.paragraphs[0]
            p.alignment, p.paragraph_format.space_after = A.CENTER, Pt(0)
            p.paragraph_format.keep_with_next = True   # il ruolo sta sulla pagina della sua riga
            self.scrivi(p, ruolo, 8, False, self.c.MUT)
            c = riga.cells[extra + sinistra + 2 * i]
            p = c.paragraphs[0]
            p.paragraph_format.space_before = Pt(34)
            p.paragraph_format.space_after, p.paragraph_format.line_spacing = Pt(0), 1.0
            if self.m.gara:
                nota = nota or FIRMA_DIGITALE
            else:
                b = self._el('w:pBdr')
                b.append(self._el('w:bottom', w_val='single', w_sz=4, w_color=self.c.FAINT, w_space=1))
                p._p.get_or_add_pPr().append(b)
                p.paragraph_format.left_indent = p.paragraph_format.right_indent = Mm(10)   # prova 29/11: la riga più corta, al centro
            if nome:
                p = c.add_paragraph()
                p.alignment, p.paragraph_format.space_before, p.paragraph_format.space_after = A.CENTER, Pt(4), Pt(0)
                self.scrivi(p, nome, 8, False, self.c.INK2)
            if nota:
                p = c.add_paragraph()
                p.alignment = A.CENTER
                self.scrivi(p, nota, 8, False, self.c.MUT)
        self._riga_ferma(riga)
        # il ruolo non resta solo in fondo a una pagina con la riga e il nome sulla pagina dopo: LibreOffice tiene insieme le righe di una
        # tabella solo se ogni paragrafo di ogni riga dice «mantieni con il successivo» (relazione di sopralluogo)
        from docx.text.paragraph import Paragraph
        for el in t._tbl.iter(self._q('w:p')):   # anche i paragrafi della riga del luogo, che sta in una tabella nella cella
            Paragraph(el, None).paragraph_format.keep_with_next = True
        misure = [resto] if sinistra else []
        for i in range(n):
            misure.append(colonna)
            if i < n - 1:
                misure.append(spazio)
        if extra:   # la prima colonna divisa: «Luogo e data» 24 mm, la riga fino alla larghezza di una firma, poi lo spazio
            misure = [Mm(24), colonna - Mm(24)] + ([resto - colonna] if n == 1 else []) + misure[1:]
        self._larghezze(t, misure)
        return t

    def _tieni_con_le_firme(self):
        """Capitolato e POS: le firme non restano sole in cima a una pagina. L'ultima riga del contenuto prima delle firme (un
        paragrafo, o l'ultima riga di una tabella o dei campi) e i paragrafi vuoti dopo di lei restano sulla pagina delle firme."""
        from docx.oxml.ns import qn
        from docx.text.paragraph import Paragraph
        tieni = lambda el: setattr(Paragraph(el, self.doc._body).paragraph_format, 'keep_with_next', True)
        for el in reversed([e for e in self.doc.element.body if e.tag in (qn('w:p'), qn('w:tbl'))]):
            if el.tag == qn('w:tbl'):
                # LibreOffice tiene una tabella col paragrafo dopo solo se lo dicono tutte le sue righe: una tabella corta (i campi, un
                # totale) va con le firme intera; di una lunga restano con le firme le ultime righe.
                righe = el.findall(qn('w:tr'))
                for tr in righe[-4:]:
                    for p in tr.iter(qn('w:p')):
                        tieni(p)
                return
            tieni(el)
            if ''.join(t.text or '' for t in el.iter(qn('w:t'))).strip():
                return

    # ── pezzi dei documenti lunghi (capitolato) ──────────────────

    def copertina(self, titolo: str, dati, ente: list[str] = (), firmatari=None, nota: str | None = None, compatta: bool = False):
        """La prima pagina di un documento lungo (un capitolato pubblico): sopra l'ente che appalta (righe di testo, la prima più scura; vuoto se
        l'ente è già in testata, con `senza_logo`), il titolo grande, i dati in due colonne (`campi`), le firme in basso, poi a capo pagina. Il
        tipo di documento sta solo in testata, in alto a destra: non si ripete sopra il titolo. dati: [(etichetta, valore)]. nota: una riga
        piccola e grigia sotto i dati (la norma che il documento segue, per esempio nel POS). compatta: in cima alla prima pagina, col testo
        subito sotto, per l'offerta tecnica quando il disciplinare conta anche la copertina nelle facciate."""
        # prova 29/11 (capitolato): l'ente in alto a destra come il destinatario di una lettera, il titolo a 13 punti
        if ente:
            self.testa_della_lettera(list(ente))
        else:
            self.para('', dopo=4 if compatta else 30)
        self._titolo_del_documento = self.para(titolo, 13, True, self.c.INK, prima=12 if compatta else 24, dopo=12 if compatta else 20, interlinea=1.2)
        if dati:
            self.campi(list(dati), colonne=2)
        if nota:
            self.para('', dopo=4)
            self.nota(nota)
        if firmatari and not compatta:
            self.para('', dopo=90 if nota else 110)
            self.firme(firmatari)
        if compatta:
            self.para('', dopo=6)
        else:
            self.a_capo_pagina()

    def parte(self, quale: str, titolo: str):
        """Una parte del documento sopra i capitoli («Parte prima», «Schema di contratto»): l'etichetta piccola e grigia, il titolo in grassetto
        e un filo chiaro sotto (niente filo scuro). La numerazione dei capitoli non riparte: «Art. 1…» in una serie sola."""
        # prova 29/11: la parte su una riga, 12 punti, senza filo: a separarla bastano lo spazio sopra e il titolo più grande
        p = self.para('', prima=28, dopo=6, insieme=True, interlinea=1.15)
        self._segna(p, f'{quale}. {titolo}', livello=0)
        self.scrivi(p, f'{quale}. {titolo}', 12, True, self.c.INK)
        self._dopo_la_parte = True
        return p

    def articolo(self, titolo: str):
        """Un capitolo numerato «Art. N» in una serie sola per tutto il documento (capitolato, POS); entra nell'indice."""
        self._articoli = getattr(self, '_articoli', 0) + 1
        h = self.sezione(f'Art. {self._articoli}', titolo, livello=3)   # L'articolo senza filo, con aria sopra
        h.paragraph_format.space_before, h.paragraph_format.space_after = self._pt(16), self._pt(4)
        self._segna(h, f'Art. {self._articoli}  {titolo}', livello=1)
        return self._articoli

    def voce(self, codice: str, titolo: str, unita: str | None = None, testi=(), fonte: str | None = None):
        """Una voce col suo testo («più chiaro»): il codice, il titolo in grassetto e l'unità fra parentesi su una riga; ogni testo
        con la sua etichetta in grassetto all'inizio della riga («Esecuzione. …», «Misurazione. …»; testi: [(etichetta, testo)]); la fonte è
        il commento della riga del titolo (`fonte`). La voce non si spezza fra due pagine."""
        h = self.para('', prima=16, dopo=4, insieme=True, interlinea=1.2)
        self.scrivi(h, f'{codice}   ', self.CORPO, False, self.c.INK2)
        self.scrivi(h, titolo, self.CORPO, True, self.c.INK)
        if unita:
            self.scrivi(h, f'  ({unita})', self.CORPO, False, self.c.INK2)
        for k, (etichetta, testo) in enumerate(testi):
            p = self.para('', dopo=4, insieme=k < len(testi) - 1)
            self.scrivi(p, etichetta.rstrip('.:') + '. ', self.CORPO, True, self.c.INK2)
            self.scrivi(p, testo)
        if not testi:
            h.paragraph_format.keep_with_next = False
        if fonte:
            self.fonte(_la_fonte(fonte), dove=h)
        return h

    def categoria(self, titolo: str):
        """Il titolo di un gruppo di voci (una categoria, una lavorazione) fra un capitolo e le sue voci, come il capitolo grigio del computo."""
        p = self.para(titolo.upper(), 8.5, True, self.c.INK2, prima=12, dopo=2, insieme=True)
        p._p.get_or_add_pPr().append(self._el('w:shd', w_val='clear', w_color='auto', w_fill=self.c.ACC_T))
        return p

    def proposta(self, testo: str, chi: str | None = None):
        """Una proposta da confermare (una scelta che l'utente ha chiesto come bozza): una nota di lavoro, il commento del testo che propone
        («più chiaro»), che l'utente ritrova in «In sospeso». chi: chi la conferma («dal datore di lavoro», nel POS)."""
        p = self.doc.paragraphs[-1]
        self.fonte((f'Proposta da confermare {chi}. ' if chi else 'Proposta da confermare. ') + testo, dove=p)
        return p

    def lettera(self, lettera: str, titolo: str):
        """Una sezione che segue una lettera della norma («a)  Dati identificativi dell'impresa esecutrice», nel POS le lettere del § 3.2.1):
        la lettera in grigio, il titolo col filo sottile; entra nell'indice sotto le parti."""
        h = self.sezione(f'{lettera})', titolo)
        self._segna(h, f'{lettera})  {titolo}', livello=1)
        return h

    def misura(self, titolo: str, testo: str, fonte: str | None = None, proposta: str | None = None, chi: str | None = None):
        """Una misura o una procedura (nel POS le lettere g e h): il rischio o il nome in grassetto piccolo, il testo su tutta la larghezza, la
        fonte in grigio; se è una bozza chiesta dall'utente, `proposta` (il perché) esce accanto con l'etichetta in marrone scuro. Non si
        spezza fra due pagine."""
        self.para(titolo, self.CORPO, True, self.c.INK2, prima=16, dopo=3, insieme=True)
        self.para(testo, dopo=3 if (fonte or proposta) else 6, insieme=bool(fonte or proposta))
        if proposta:
            p = self.proposta(proposta, chi)
            p.paragraph_format.space_after = self._pt(1 if fonte else 6)
            p.paragraph_format.keep_with_next = bool(fonte)
        if fonte:
            self.para(_la_fonte(fonte), 8, False, self.c.MUT, dopo=6)

    def _pt(self, n):
        from docx.shared import Pt
        return Pt(n)

    def revisioni(self, righe):
        """Le revisioni del documento (Rev. 1 e dopo; alla Rev. 0 non si scrive): [(revisione, data, cosa è cambiato)], in una tabella."""
        return self.tabella([('Revisione', .15, 'l'), ('Data', .2, 'l'), ('Cosa è cambiato', .65, 'l')], [list(r) for r in righe])

    def immagine(self, percorso: str, didascalia: str | None = None, larghezza_mm: float | None = None, fonte: str | None = None):
        """Un'immagine (una planimetria, una foto, uno stralcio di tavola) su tutta la larghezza o larga `larghezza_mm`, centrata, con la
        didascalia piccola e grigia sotto e la fonte; immagine e didascalia stanno sulla stessa pagina."""
        from docx.shared import Mm
        from docx.enum.text import WD_ALIGN_PARAGRAPH as A
        larga = min(Mm(larghezza_mm), self.larghezza) if larghezza_mm else self.larghezza
        p = self.para(prima=4, dopo=3, allinea=A.CENTER, interlinea=1.0, insieme=bool(didascalia or fonte))
        p.add_run().add_picture(percorso, width=int(larga))
        if didascalia:
            self.para(didascalia, 8, False, self.c.MUT, dopo=1 if fonte else 8, allinea=A.CENTER, insieme=bool(fonte))
        if fonte:
            self.para(_la_fonte(fonte), 8, False, self.c.MUT, dopo=8, allinea=A.CENTER)
        return p

    def foto(self, voci, per_riga: int = 2):
        """Le foto di un sopralluogo o dello stato dei luoghi: `per_riga` per riga, alte uguali, ognuna col suo numero e la didascalia
        sotto, piccola e grigia («Foto 1 – Il prospetto sud»). voci: [(percorso, didascalia)] o [(percorso, didascalia, fonte)]. Una riga di
        foto non si spezza fra due pagine; la numerazione continua fra una chiamata e l'altra (relazione)."""
        from docx.shared import Mm, Pt
        from docx.enum.text import WD_ALIGN_PARAGRAPH as A
        from PIL import Image
        spazio = Mm(6)
        larga = int((self.larghezza - spazio * (per_riga - 1)) / per_riga)
        alta = int(larga * 3 / 4)
        righe = [voci[i:i + per_riga] for i in range(0, len(voci), per_riga)]
        t = self.doc.add_table(len(righe), 2 * per_riga - 1)
        self._senza_bordi(t, 0, 160, 0, 0)
        for r, riga in enumerate(righe):
            for k, v in enumerate(riga):
                percorso, didascalia = v[0], v[1]
                fonte = v[2] if len(v) > 2 else None
                self._n_foto = self.__dict__.get('_n_foto', 0) + 1
                c = t.rows[r].cells[2 * k]
                p = c.paragraphs[0]
                p.alignment, p.paragraph_format.space_after = A.LEFT, Pt(3)
                w, h = Image.open(percorso).size
                if w / h >= larga / alta:
                    p.add_run().add_picture(percorso, width=larga)
                else:
                    p.add_run().add_picture(percorso, height=alta)
                p.paragraph_format.keep_with_next = True
                q = c.add_paragraph()
                q.paragraph_format.space_after, q.paragraph_format.line_spacing = Pt(0), 1.2
                self.scrivi(q, f'Foto {self._n_foto}', 8, True, self.c.INK2)
                self.scrivi(q, f' – {didascalia}', 8, False, self.c.MUT)
                if fonte:
                    q = c.add_paragraph()
                    q.paragraph_format.space_after = Pt(0)
                    self.scrivi(q, _la_fonte(fonte), 7.5, False, self.c.MUT)
            self._riga_ferma(t.rows[r])
        misure = []
        for k in range(per_riga):
            misure.append(larga)
            if k < per_riga - 1:
                misure.append(spazio)
        self._larghezze(t, misure)
        self._dopo_la_tabella()
        return t

    def _filo_sotto(self, p, colore, sz=4):
        """La riga da scrivere a mano: il filo sotto il paragrafo."""
        pPr = p._p.get_or_add_pPr()
        bdr = self._el('w:pBdr')
        bdr.append(self._el('w:bottom', w_val='single', w_sz=sz, w_space=1, w_color=colore))
        pPr.append(bdr)

    def formula(self, testo: str, norma: str | None = None):
        """La formula di una dichiarazione o di un'asseverazione che rende chi firma (le bozze della chiusura del cantiere:
        «Formula della norma, firma sua»): il testo con le parole del passo letto, la norma sotto, piccola e grigia. Chi firma la rende sua
        firmando: la formula non aggiunge giudizi che il passo non ha."""
        if not norma:
            return self.para(testo, dopo=8)
        self.para(testo, insieme=True, dopo=2)
        return self.para(norma, 8, False, self.c.MUT, dopo=8)

    def aperti(self, titolo: str, voci: list[str]):
        """Un elenco di cose aperte («Da completare», «Da verificare»): una nota di lavoro sul titolo del documento, con le voci, non una
        sezione stampata («più chiaro»); i dati che mancano restano «da completare» nel testo."""
        if not voci:
            return
        dove = getattr(self, '_titolo_del_documento', None) or next((p for p in self.doc.paragraphs if p.text.strip()), None)
        self.fonte(f'{titolo}: ' + '; '.join(v.rstrip('.;') for v in voci) + '.', dove=dove)

    def indice(self, titolo: str = 'Indice'):
        """L'indice, al punto in cui lo chiami (dopo la copertina): le parti e gli articoli scritti dopo, coi numeri di pagina. Si compila a
        `salva`: i numeri sono campi PAGEREF, e `salva` ci scrive già le pagine calcolate da LibreOffice, così Word le mostra senza chiedere di
        aggiornare i campi; se l'utente cambia il testo, in Word li aggiorna come in ogni indice. Va a capo pagina da solo."""
        self.para(titolo, 12, True, self.c.INK, prima=4, dopo=16)
        self._titolo_indice = titolo
        self._indice = self.para('', dopo=0)
        self.a_capo_pagina()

    def _segna(self, p, testo: str, livello: int):
        """Un segnalibro sul titolo, per l'indice."""
        voci = self.__dict__.setdefault('_voci_indice', [])
        nome = f'_Plintify{len(voci) + 1}'
        p._p.insert(1 if p._p.pPr is not None else 0, self._el('w:bookmarkStart', w_id=len(voci) + 1, w_name=nome))
        p._p.append(self._el('w:bookmarkEnd', w_id=len(voci) + 1))
        voci.append((livello, testo, nome))

    def _scrivi_l_indice(self):
        from docx.shared import Mm
        from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
        segnaposto = self.__dict__.get('_indice')
        if segnaposto is None:
            return
        self._numeri_indice = []
        for livello, testo, nome in self.__dict__.get('_voci_indice', []):
            p = self.para(dopo=6, prima=14 if livello == 0 else 0, interlinea=1.3)  # prova 29/11: indice più arioso
            p.paragraph_format.tab_stops.add_tab_stop(self.larghezza, WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
            if livello:
                p.paragraph_format.left_indent = Mm(4)
            self.scrivi(p, testo, 9.5, livello == 0, self.c.INK2 if livello == 0 else self.c.INK)
            self.scrivi(p, '\t', 9.5, False, self.c.MUT)
            for tipo in ('begin', None, 'separate', 'numero', 'end'):
                r = self.scrivi(p, '', 9.5, False, self.c.MUT)
                if tipo == 'numero':
                    self._numeri_indice.append(r)
                elif tipo is None:
                    t = self._el('w:instrText')
                    t.text = f' PAGEREF {nome} \\h '
                    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
                    r._r.append(t)
                else:
                    r._r.append(self._el('w:fldChar', w_fldCharType=tipo))
            segnaposto._p.addprevious(p._p)
        segnaposto._p.getparent().remove(segnaposto._p)

    def _pagine_dell_indice(self, percorso: str):
        """Le pagine delle voci dell'indice, come le calcola LibreOffice: converte il file in PDF e legge i numeri in fondo alle righe
        dell'indice, nell'ordine. None se LibreOffice o la lettura del PDF non ci sono, o se i numeri non tornano col numero di voci."""
        import shutil
        import subprocess
        import tempfile
        soffice = shutil.which('soffice') or shutil.which('libreoffice')
        if not soffice:
            return None
        with tempfile.TemporaryDirectory() as cartella:
            try:
                subprocess.run([soffice, '--headless', f'-env:UserInstallation=file://{cartella}/profilo', '--convert-to', 'pdf',
                                '--outdir', cartella, percorso], check=True, capture_output=True, timeout=180)
            except (OSError, subprocess.SubprocessError):
                return None
            pdf = os.path.join(cartella, os.path.splitext(os.path.basename(percorso))[0] + '.pdf')
            testo = None
            if shutil.which('pdftotext'):
                r = subprocess.run(['pdftotext', '-layout', pdf, '-'], capture_output=True, text=True)
                testo = r.stdout if r.returncode == 0 else None
            if testo is None:
                try:
                    from pypdf import PdfReader
                    testo = '\n'.join(pg.extract_text() or '' for pg in PdfReader(pdf).pages)
                except Exception:
                    return None
        righe = testo.splitlines()
        inizio = next((k for k, r in enumerate(righe) if r.strip() == self._titolo_indice), None)
        if inizio is None:
            return None
        quante = len(self._numeri_indice)
        numeri = []
        for r in righe[inizio + 1:]:
            m = re.search(r'\.{3,}\s*(\d+)\s*$', r)
            if m:
                numeri.append(int(m.group(1)))
                if len(numeri) == quante:
                    return numeri
        return None

    def a_capo_pagina(self):
        from docx.enum.text import WD_BREAK
        self.doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    def _immagini_a_filo(self):
        """Il logo parte più a destra del testo: python-docx scrive le immagini in linea senza distL/distR, e LibreOffice ci
        mette allora 3,2 mm di distanza dal testo per lato. Il logo in testata partiva così a 23,2 mm invece che a 20, e le foto rientravano
        nelle celle. Distanza zero su ogni immagine in linea, in corpo, testate e piè: l'immagine sta a filo del margine, come il testo."""
        wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
        for parte in self.doc.part.package.iter_parts():
            radice = getattr(parte, '_element', None)
            if radice is None:
                continue
            for inline in radice.iter(f'{{{wp}}}inline'):
                for lato in ('distT', 'distB', 'distL', 'distR'):
                    inline.set(lato, '0')

    # L'ordine dei figli che lo schema di Word (ECMA-376) chiede dentro le proprietà: python-docx e i pezzi di questo script li
    # aggiungono in coda, Word e LibreOffice li leggono lo stesso, ma un controllo dello schema boccia il file.
    _ORDINE = {
        'pPr': ('pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens '
                'kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind '
                'contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle '
                'rPr sectPr pPrChange'),
        'rPr': ('rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden '
                'color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout '
                'specVanish oMath rPrChange'),
        'tblPr': ('tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders '
                  'shd tblLayout tblCellMar tblLook tblCaption tblDescription tblPrChange'),
        'tcPr': ('cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark headers cellIns '
                 'cellDel cellMerge tcPrChange'),
        'tblBorders': 'top left start bottom right end insideH insideV',
        'tcBorders': 'top left start bottom right end insideH insideV tl2br tr2bl',
        'tblCellMar': 'top left start bottom right end',
        'tcMar': 'top left start bottom right end',
        'pBdr': 'top left bottom right between bar',
    }

    def _in_ordine(self):
        """Rimette nell'ordine dello schema i figli delle proprietà di paragrafi, testi, tabelle e celle, nel corpo, nelle testate e nei
        piè; di due proprietà uguali nello stesso posto resta l'ultima scritta. Il contenuto e l'aspetto non cambiano."""
        W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
        radici = [self.doc.element]
        for sezione in self.doc.sections:
            for parte in (sezione.header, sezione.first_page_header, sezione.even_page_header,
                          sezione.footer, sezione.first_page_footer, sezione.even_page_footer):
                if not parte.is_linked_to_previous:
                    radici.append(parte._element)
        for radice in radici:
            for nome, ordine in self._ORDINE.items():
                posto = {W + n: k for k, n in enumerate(ordine.split())}
                for e in list(radice.iter(W + nome)):
                    figli = list(e)
                    ultimo = {f.tag: f for f in figli}
                    tenuti = [f for f in figli if f.tag not in posto or ultimo[f.tag] is f]
                    ordinati = sorted(tenuti, key=lambda f: posto.get(f.tag, len(posto)))
                    if ordinati != figli:
                        for f in figli:
                            e.remove(f)
                        e.extend(ordinati)
        zoom = self.doc.settings.element.find(W + 'zoom')
        if zoom is not None and zoom.get(W + 'percent') is None:
            zoom.set(W + 'percent', '100')

    def _scrivi_il_pie(self):
        """Il piè di ogni pagina, anche della prima: a sinistra chi emette il documento (il nome in grassetto, sotto le altre righe), a
        destra sulla prima riga la riga del piano e la pagina «N / M», coi campi che Word e LibreOffice calcolano da sé."""
        from docx.enum.text import WD_TAB_ALIGNMENT
        from docx.shared import Pt
        azienda, riga = _piede(self.m)
        for sezione in self.doc.sections:
            for pie in (sezione.footer, sezione.first_page_footer):
                pie.is_linked_to_previous = False
                for vecchio in list(pie.paragraphs)[1:]:
                    vecchio._p.getparent().remove(vecchio._p)
                p = pie.paragraphs[0]
                for figlio in list(p._p):
                    if figlio.tag != self._q('w:pPr'):
                        p._p.remove(figlio)
                # lo stile «Normale», non «Piè di pagina»: quello porta una tabulazione al centro, e la riga a destra si fermerebbe lì
                p.style = self.doc.styles['Normal']
                p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing = 1
                p.paragraph_format.tab_stops.add_tab_stop(sezione.page_width - sezione.left_margin - sezione.right_margin, WD_TAB_ALIGNMENT.RIGHT)
                if azienda:
                    self.scrivi(p, azienda[0], PIEDE_CORPO_NOME, True, PIEDE_NOME)
                self.scrivi(p, '\t' + (riga + PIEDE_SEPARATORE if riga else ''), PIEDE_CORPO, False, PIEDE_TESTO)
                for campo in ('PAGE', None, 'NUMPAGES'):
                    if campo is None:
                        self.scrivi(p, ' / ', PIEDE_CORPO, False, PIEDE_TESTO)
                        continue
                    for tipo in ('begin', None, 'separate', 'numero', 'end'):
                        r = self.scrivi(p, '1' if tipo == 'numero' else '', PIEDE_CORPO, False, PIEDE_TESTO)
                        if tipo is None:
                            t = self._el('w:instrText')
                            t.text = f' {campo} '
                            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
                            r._r.append(t)
                        elif tipo != 'numero':
                            r._r.append(self._el('w:fldChar', w_fldCharType=tipo))
                for altra in azienda[1:]:
                    q = pie.add_paragraph(style=self.doc.styles['Normal'])
                    q.paragraph_format.space_before = q.paragraph_format.space_after = Pt(0)
                    q.paragraph_format.line_spacing = 1
                    self.scrivi(q, altra, PIEDE_CORPO, False, PIEDE_TESTO)

    def salva(self, percorso: str):
        self._scrivi_l_indice()
        self._immagini_a_filo()
        self._scrivi_il_pie()
        if self.m.emittente == 'anonimo':
            self.doc.core_properties.author = ''
            self.doc.core_properties.last_modified_by = ''
        self._in_ordine()
        self.doc.save(percorso)
        if self.__dict__.get('_numeri_indice'):
            pagine = self._pagine_dell_indice(percorso)
            if pagine:
                for r, n in zip(self._numeri_indice, pagine):
                    r.text = str(n)
            else:
                # senza LibreOffice i numeri restano da calcolare: Word li calcola all'apertura, chiedendo di aggiornare i campi
                impostazioni = self.doc.settings.element
                if impostazioni.find(self._q('w:updateFields')) is None:
                    # al suo posto nello schema: prima delle impostazioni che lo seguono, non in fondo
                    dopo = {self._q('w:' + n) for n in ('hdrShapeDefaults', 'footnotePr', 'endnotePr', 'compat', 'docVars', 'rsids',
                                                        'attachedSchema', 'themeFontLang', 'clrSchemeMapping', 'doNotIncludeSubdocsInStats',
                                                        'doNotAutoCompressPictures', 'forceUpgrade', 'captions', 'readModeInkLockDown',
                                                        'smartTagType', 'schemaLibrary', 'shapeDefaults', 'doNotEmbedSmartTags',
                                                        'decimalSymbol', 'listSeparator')}
                    campo = self._el('w:updateFields', w_val='true')
                    seguente = next((f for f in impostazioni if f.tag in dopo or not f.tag.startswith(self._q('w:x')[:-1])), None)
                    if seguente is not None:
                        seguente.addprevious(campo)
                    else:
                        impostazioni.append(campo)
            self.doc.save(percorso)
        _scrivi_proprieta(percorso, _proprieta(self.m), self.m.emittente == 'anonimo')
        return percorso


# ── Excel ───────────────────────────────────────────────────────────────────

GRANDE = 1.2   # il foglio è più grande del 20%: al 100% si legge bene; in stampa, adattato alla larghezza, non cambia
PIU = 1.5      # i corpi crescono di 1,5 pt: in stampa il foglio si rimpicciolisce per stare in larghezza
EMU = 9525
# I margini dei fogli, in pollici (sinistra e destra, sopra, sotto, intestazione, piè). Sotto c'è aria fra l'ultima riga e il piè che
# l'applicazione mette all'uscita (fino a tre righe: azienda, sede e P.IVA, REA): con 0,71 il piè toccava l'ultima riga.
MARGINI = (0.47, 0.59, 0.98, 0.28, 0.31)


# Le righe da tenere sulla stessa pagina della riga sotto (decisione del 23/11): il titolo di un capitolo con almeno due sue
# voci, la riga «Sommano» con l'ultima voce. Le scrive chi fa il foglio, nel nome nascosto del foglio; i salti di pagina li mette
# l'applicazione all'uscita, che sa dove finisce la pagina.
NOME_TIENI = 'Plintify_TieniConLaSuccessiva'
VOCI_COL_CAPITOLO = 2


def tieni_con_la_successiva(ws, *righe: int):
    """Le righe `righe` del foglio stanno sulla stessa pagina della riga sotto."""
    ws.__dict__.setdefault('_plintify_tieni', set()).update(r for r in righe if r)


def firme_in_fondo(ws, r: int, larghezze, firmatari, luogo_e_data, font, muto: str, inchiostro: str, segna: bool = True) -> int:
    """Le firme in fondo a un foglio, uguali in ogni Excel: una fascia che non dipende dalla tabella sopra. La pagina si
    divide in parti uguali (una firma: la metà destra; due: le due metà; tre: i terzi) e ogni firma prende le colonne che stanno per intero
    nella sua parte, con un margine: il ruolo centrato, lo spazio per firmare (circa 2 cm) con la riga sotto e, se c'è, il nome. Se una
    parte resta troppo stretta (una descrizione che prende quasi tutta la pagina) le firme vanno una sotto l'altra nella metà destra. Il
    luogo e la data, solo se ci sono, stanno sulla riga sopra, a sinistra. larghezze: la larghezza di ogni colonna stampata (0 se
    nascosta); firmatari: [(ruolo, nome o None)]; font(punti, grassetto, colore). Comincia alla riga r e torna l'ultima riga scritta."""
    from openpyxl.styles import Alignment, Border, Side
    n = len(larghezze)
    totale = sum(larghezze)
    k = len(firmatari)
    # la fascia delle firme: la pagina in parti uguali (una firma: la metà destra; due: le due metà; tre: i terzi), e in ogni parte le
    # colonne che ci stanno per intero con un margine: le firme non dipendono dalla tabella sopra e le righe non si toccano
    parti = [(totale / 2, totale)] if k == 1 else [(totale * i / k, totale * (i + 1) / k) for i in range(k)]
    margine = totale * 0.04
    bordi = [0]
    for w in larghezze:
        bordi.append(bordi[-1] + w)
    largo = lambda b: sum(larghezze[b[0] - 1:b[1]])

    def scegli(ai_bordi):
        # ai_bordi=False: il margine separa le firme fra loro ma non dal bordo della pagina, così l'ultima firma può prendere anche
        # l'ultima colonna (il prezzo, nel verbale). Si prova solo se col margine pieno le firme non stanno affiancate.
        scelti = []
        for x0, x1 in parti:
            m0 = margine if ai_bordi or x0 > 0.01 else 0
            m1 = margine if ai_bordi or x1 < totale - 0.01 else 0
            dentro = [j for j in range(1, n + 1) if larghezze[j - 1] > 0 and bordi[j - 1] >= x0 + m0 - 0.01 and bordi[j] <= x1 - m1 + 0.01]
            if not dentro:
                centro = (x0 + x1) / 2
                dentro = [min(range(1, n + 1), key=lambda j: abs((bordi[j - 1] + bordi[j]) / 2 - centro))]
            scelti.append((dentro[0], dentro[-1]))
        ok = all(largo(b) >= totale * 0.2 for b in scelti) and all(b2[0] > b1[1] + 1 for b1, b2 in zip(scelti, scelti[1:]))
        return scelti, ok

    blocchi, affiancate = scegli(True)
    if not affiancate:
        blocchi2, affiancate = scegli(False)
        if affiancate:
            blocchi = blocchi2
    if not affiancate:
        da = min(blocchi[-1][0], n)
        while da > 3 and sum(larghezze[da - 1:blocchi[-1][1]]) < totale * 0.25:
            da -= 1
        blocchi = [(da, blocchi[-1][1])] * k
    con_nomi = any(f[1] for f in firmatari)
    filo = Side(style='thin', color=muto)
    righe = []

    def alto(riga, h):
        ws.row_dimensions[riga].height = round(h * GRANDE, 1)

    def scrivi(riga, da, a, testo, punti, colore, orizzontale='center'):
        if a > da:
            ws.merge_cells(start_row=riga, start_column=da, end_row=riga, end_column=a)
        c = ws.cell(riga, da, testo)
        c.font = font(punti, False, colore)
        c.alignment = Alignment(vertical='bottom', horizontal=orizzontale, wrap_text=True, indent=1 if orizzontale == 'left' else 0)
        return righe_del_testo(testo, sum(larghezze[da - 1:a]), c.font.sz, False, 7) * interlinea(c.font.sz) + 8 if testo else 0

    if luogo_e_data:
        ws.row_dimensions[r].height = round(max(22 * GRANDE, scrivi(r, 1, max(1, blocchi[0][0] - 1) if k == 1 else n, luogo_e_data, 9, inchiostro, 'left')), 1)
        righe.append(r)
        r += 1

    def firma(riga, ruolo, nome, da, a):
        serve = scrivi(riga, da, a, ruolo, 8.5, muto)
        ws.row_dimensions[riga].height = round(max(32 * GRANDE, serve, ws.row_dimensions[riga].height or 0), 1)
        alto(riga + 1, 56)
        for k in range(da, a + 1):
            ws.cell(riga + 1, k).border = Border(bottom=filo)
        if con_nomi:
            serve = scrivi(riga + 2, da, a, nome or '', 9, inchiostro)
            ws.row_dimensions[riga + 2].height = round(max(20 * GRANDE, serve, ws.row_dimensions[riga + 2].height or 0), 1)

    passo = 3 if con_nomi else 2
    if affiancate:
        for (ruolo, nome), (da, a) in zip(firmatari, blocchi):
            firma(r, ruolo, nome, da, a)
        righe += list(range(r, r + passo))
        r += passo
    else:
        for i, (ruolo, nome) in enumerate(firmatari):
            firma(r, ruolo, nome, *blocchi[i])
            righe += list(range(r, r + passo))
            r += passo
            if i < len(firmatari) - 1:
                alto(r, 14)
                righe.append(r)
                r += 1
    if segna:
        for riga in righe:
            segna_il_ruolo(ws, riga, 'firme')
    tieni_con_la_successiva(ws, *righe[:-1])
    return r - 1


def tieni_il_capitolo(ws, capitolo: int, voci: list[int]):
    """Il titolo del capitolo `capitolo` sta con le sue prime voci (VOCI_COL_CAPITOLO, o tutte se sono meno): righe contigue."""
    if voci:
        ultima = voci[min(VOCI_COL_CAPITOLO, len(voci)) - 1]
        tieni_con_la_successiva(ws, *range(capitolo, ultima))


def _scrivi_il_nome(ws, nome: str, righe):
    """Il nome nascosto del foglio `nome` con le righe `righe`, a intervalli (`'F'!$5:$6,'F'!$9:$9`); senza righe il nome non c'è."""
    from openpyxl.workbook.defined_name import DefinedName
    righe = sorted(set(righe))
    if nome in ws.defined_names:
        del ws.defined_names[nome]
    if not righe:
        return
    intervalli, da = [], righe[0]
    for a, b in zip(righe, righe[1:] + [None]):
        if b != a + 1:
            intervalli.append((da, a))
            da = b
    foglio = "'%s'" % ws.title.replace("'", "''")
    testo = ','.join('%s!$%d:$%d' % (foglio, x, y) for x, y in intervalli)
    ws.defined_names[nome] = DefinedName(nome, attr_text=testo, hidden=True)


def righe_del_ruolo(ws, ruolo: str) -> set:
    """Le righe col ruolo `ruolo`, lette dal nome nascosto del foglio (un file già salvato) o dai ruoli segnati dai pezzi."""
    import re as _re
    righe = set(ws.__dict__.get('_plintify_ruoli', {}).get(ruolo, ()))
    nome = ws.defined_names.get(NOME_RUOLO + ruolo) if hasattr(ws.defined_names, 'get') else None
    if nome is not None:
        for a, b in _re.findall(r'\$(\d+):\$(\d+)', nome.attr_text or ''):
            righe.update(range(int(a), int(b) + 1))
    return righe


def scrivi_le_righe_da_tenere(wb):
    """Il nome nascosto di ogni foglio con le righe da tenere con la successiva."""
    for ws in wb.worksheets:
        righe = ws.__dict__.get('_plintify_tieni', ())
        if righe:
            _scrivi_il_nome(ws, NOME_TIENI, righe)


# Il ruolo di ogni riga scritta coi pezzi (testata, capitolo, voce, misura, totale, riquadro, nota, firme, piano), in un nome nascosto per
# ruolo e per foglio (`Plintify_Ruolo_capitolo` = `'Computo'!$5:$5,'Computo'!$20:$20`), come le righe da tenere. L'editor dell'applicazione
# mostra il foglio dai ruoli e non indovina più dalla forma delle righe. In Excel non si vedono e il
# file non cambia: se l'utente inserisce una riga, Excel sposta i nomi con le righe.
NOME_RUOLO = 'Plintify_Ruolo_'
RUOLI = ('tipo', 'titolo', 'dati', 'colonne', 'capitolo', 'voce', 'misura', 'totale', 'riquadro', 'nota', 'firme', 'piano', 'aria',
         'gruppo', 'dato')


# Gli stati col puntino colorato, come c'è, manca e da verificare nella chiusura del cantiere: verde a posto, giallo da
# controllare, blu stimato, rosso mancante. La chiave è lo stato scritto in minuscolo.
VERDE, GIALLO, BLU, ROSSO = '2F9E6E', 'C99700', '0364E1', 'C0504D'
COLORI_DEGLI_STATI = {"c'è": VERDE, 'ok': VERDE, 'confermato': VERDE, 'ipotesi': GIALLO, 'da verificare': GIALLO, 'stima': BLU,
                      'stimato': BLU, 'da definire': ROSSO, 'manca': ROSSO, 'mancante': ROSSO}


def stato_col_puntino(cella, testo: str, corpo: float, inchiostro: str, colore: str | None = None):
    """Scrive nella cella lo stato col puntino del suo colore davanti («●  Ipotesi»), in alto a sinistra come la riga della voce."""
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    from openpyxl.styles import Alignment
    colore = colore or COLORI_DEGLI_STATI.get(testo.strip().lower(), '7C8AA0')
    cella.value = CellRichText(TextBlock(InlineFont(rFont=F, sz=round(corpo * 7 / 9 * 2) / 2, color=colore), '●'),
                               TextBlock(InlineFont(rFont=F, sz=corpo, color=inchiostro), '  ' + testo))
    cella.alignment = Alignment(horizontal='left', vertical='top', indent=1)


def segna_il_ruolo(ws, r: int, ruolo: str):
    """La riga r del foglio ha il ruolo `ruolo` (uno di RUOLI)."""
    if ruolo not in RUOLI:
        raise ValueError(f'ruolo sconosciuto: {ruolo}')
    ruoli = ws.__dict__.setdefault('_plintify_ruoli', {})
    for righe in ruoli.values():
        righe.discard(r)
    ruoli.setdefault(ruolo, set()).add(r)


def ruolo_della_riga(ws, r: int):
    """Il ruolo segnato sulla riga r, o None."""
    for ruolo, righe in ws.__dict__.get('_plintify_ruoli', {}).items():
        if r in righe:
            return ruolo
    return None


NOME_BLOCCATE = 'Plintify_Bloccate'


def blocca(ws, *celle: str):
    """Le celle (`'E14'`) che nell'editor non si scrivono, come le formule, anche se sono testo: l'etichetta di una riga del calcolo
    che lo script rilegge per trovare la riga («Costo diretto», «Ribasso d'asta»). Il nome nascosto `Plintify_Bloccate` le porta nel file
    (lo scrive `scrivi_i_ruoli`); in Excel la cella resta libera."""
    ws.__dict__.setdefault('_plintify_bloccate', set()).update(c.upper() for c in celle)


def celle_bloccate(ws):
    """Le celle bloccate del foglio, dal nome nascosto (anche di un file riletto)."""
    return _celle_del_nome(ws, NOME_BLOCCATE, '_plintify_bloccate')


NOME_DA_COMPILARE = 'Plintify_DaCompilare'


def da_compilare(ws, *celle: str):
    """Le celle vuote (`'G14'`) che l'utente deve compilare: una misura ancora da prendere, un nome previsto sotto una firma, un dato che
    manca nella testata, una colonna di note ancora vuota. Nell'editor una cella vuota si scrive solo se è segnata così o se sta in una
    riga di voce, di misura o di nota, in una colonna che un'altra riga dello stesso ruolo usa; le altre celle vuote sono spazi del
    documento e si chiudono. Il nome nascosto `Plintify_DaCompilare` le porta nel file; in Excel la cella resta libera."""
    ws.__dict__.setdefault('_plintify_da_compilare', set()).update(c.upper() for c in celle)


def celle_da_compilare(ws):
    """Le celle da compilare del foglio, dal nome nascosto (anche di un file riletto)."""
    return _celle_del_nome(ws, NOME_DA_COMPILARE, '_plintify_da_compilare')


def _celle_del_nome(ws, nome, attributo):
    from openpyxl.utils import range_boundaries, get_column_letter
    d = ws.defined_names.get(nome)
    if d is None:
        return set(ws.__dict__.get(attributo, ()))
    out = set()
    for pezzo in d.attr_text.split(','):
        c1, r1, c2, r2 = range_boundaries(pezzo.split('!')[-1].replace('$', ''))
        out |= {'%s%d' % (get_column_letter(c), r) for c in range(c1, c2 + 1) for r in range(r1, r2 + 1)}
    return out


def _scrivi_le_celle(ws, nome, celle):
    """Il nome nascosto `nome` del foglio con le celle `celle` (`'Foglio'!$E$14,…`); senza celle il nome resta com'era."""
    from openpyxl.workbook.defined_name import DefinedName
    if not celle:
        return
    if nome in ws.defined_names:
        del ws.defined_names[nome]
    foglio = "'%s'" % ws.title.replace("'", "''")
    ordine = lambda c: (int(''.join(ch for ch in c if ch.isdigit())), len(c), c)
    testo = ','.join('%s!$%s$%s' % (foglio, ''.join(ch for ch in c if ch.isalpha()), ''.join(ch for ch in c if ch.isdigit()))
                     for c in sorted(celle, key=ordine))
    ws.defined_names[nome] = DefinedName(nome, attr_text=testo, hidden=True)


def scrivi_i_ruoli(wb):
    """I nomi nascosti dei ruoli di ogni foglio, delle sue celle bloccate e delle celle da compilare."""
    for ws in wb.worksheets:
        _scrivi_le_celle(ws, NOME_BLOCCATE, ws.__dict__.get('_plintify_bloccate'))
        _scrivi_le_celle(ws, NOME_DA_COMPILARE, ws.__dict__.get('_plintify_da_compilare'))
        ruoli = ws.__dict__.get('_plintify_ruoli')
        if not ruoli:
            continue
        # una riga tutta vuota senza ruolo, in un foglio coi ruoli, è uno spazio: aria (l'editor la salta e non ci si scrive)
        segnate = set().union(*ruoli.values())
        for r in range(1, ws.max_row + 1):
            if r not in segnate and all(c.value is None for c in ws[r]):
                ruoli.setdefault('aria', set()).add(r)
        for ruolo in RUOLI:
            _scrivi_il_nome(ws, NOME_RUOLO + ruolo, ruoli.get(ruolo, ()))


def fuori_dalla_stampa(ws, r: int):
    """La riga r (la riga del piano in fondo al foglio) si vede nel foglio ma non si stampa: l'area di stampa finisce sopra. In stampa e
    nel PDF «Generato con Plintify» sta solo nel piè di pagina."""
    from openpyxl.utils import get_column_letter, range_boundaries
    area = ws.print_area
    if area:
        rif = str(area).split(',')[0].split('!')[-1].replace('$', '')
        c1, r1, c2, r2 = range_boundaries(rif)
        if r2 >= r:
            ws.print_area = '%s%d:%s%d' % (get_column_letter(c1), r1, get_column_letter(c2), r - 1)
        return
    # conta anche una cella senza testo ma con un bordo: la riga per firmare senza nome sotto è solo un bordo, e senza di lei la firma
    # si stampava senza la riga (computo, 27/11)
    def piena(c):
        b = c.border
        return c.value is not None or (b is not None and any(s is not None and s.style for s in (b.top, b.bottom, b.left, b.right)))
    ultima = max((c.row for riga in ws.iter_rows(max_row=r - 1) for c in riga if piena(c)), default=1)
    colonne = max((c.column for riga in ws.iter_rows(max_row=r - 1) for c in riga if c.value is not None), default=1)
    for m in ws.merged_cells.ranges:
        if m.max_row < r:
            colonne = max(colonne, m.max_col)
    ws.print_area = 'A1:%s%d' % (get_column_letter(colonne), ultima)


def margini(ws):
    m = ws.page_margins
    m.left = m.right = MARGINI[0]
    m.top, m.bottom, m.header, m.footer = MARGINI[1:]


class NuovoExcel:
    """Un Excel nuovo con lo stile dei documenti. Ogni foglio: riga 1 il logo (solo nel primo) e il tipo di foglio a destra, riga 2 il
    titolo del lavoro, riga 3 i dati, poi la testata delle colonne (celeste, bloccata e ripetuta in stampa) e le righe.

        x = NuovoExcel(m)
        f = x.foglio('Computo', 'Computo metrico estimativo', 'Ristrutturazione del bagno', ['Via delle Rose 12', '23 novembre 2026'],
                     [('N.', 5, 'c'), ('Descrizione', 50, 'l'), ('Importo €', 14, 'r')])
        f.capitolo('01', 'Demolizioni')
        f.riga([1, 'Demolizione del pavimento', 1850], formati={3: f.EURO})
        f.totale('Totale demolizioni', '=SUM(C6:C9)')
        f.riquadro('Totale dei lavori', '=C10')
        x.salva('/mnt/session/outputs/computo.xlsx')

    I numeri si scrivono come numeri (o formule), mai come testo: il formato li mostra all'italiana. La riga del piano va in fondo al primo
    foglio da sola, al salvataggio.
    """

    def __init__(self, marchio: Marchio):
        from openpyxl import Workbook
        self.m, self.c = marchio, marchio.colori
        self.wb = Workbook()
        self.wb.remove(self.wb.active)
        self.fogli: list['Foglio'] = []

    def foglio(self, nome: str, tipo: str, titolo: str, dati: list[str], colonne, logo: bool | None = None) -> 'Foglio':
        f = Foglio(self, self.wb.create_sheet(nome[:31]), tipo, titolo, dati, colonne, logo=(not self.fogli) if logo is None else logo)
        self.fogli.append(f)
        return f

    def cronoprogramma(self, titolo: str, dati: list[str], lavorazioni: list[str], giorni_lavorativi: float, inizio=None,
                       settimana: int = 5, nome: str = 'Cronoprogramma', tipo: str = 'Cronoprogramma dei lavori',
                       festivi=None) -> 'Cronoprogramma':
        """Il foglio del cronoprogramma con la sua grafica (vedi `Cronoprogramma`): va scritto come primo foglio."""
        g = Cronoprogramma(self, titolo, dati, lavorazioni, giorni_lavorativi, inizio, settimana, nome, tipo, festivi)
        self.__dict__.setdefault('_cronoprogrammi', []).append(g)
        return g

    def salva(self, percorso: str):
        for g in self.__dict__.get('_cronoprogrammi', []):
            g.chiudi()
        for f in self.fogli:
            f._chiudi_il_capitolo()
        if self.m.riga and self.fogli:
            self.fogli[0].riga_del_piano(self.m.riga)
        if self.m.emittente == 'anonimo':
            self.wb.properties.creator = ''
            self.wb.properties.lastModifiedBy = ''
        scrivi_le_righe_da_tenere(self.wb)
        scrivi_i_ruoli(self.wb)
        per_excel(self.wb)
        margine_a_destra(self.wb)
        scrivi_il_pie(self.wb, self.m)
        self.wb.save(percorso)
        _scrivi_proprieta(percorso, _proprieta(self.m), self.m.emittente == 'anonimo')
        ricalcola_o_avvisa(percorso)   # il risultato accanto a ogni formula: senza, le anteprime mostrano le celle vuote, e lo dice
        return percorso


class Foglio:
    EURO = '#,##0.00'
    QUANTITA = '#,##0.00'
    INTERO = '0'
    PERCENTUALE = '0.00%'
    DATA = 'DD/MM/YYYY'

    def __init__(self, x: NuovoExcel, ws, tipo, titolo, dati, colonne, logo: bool):
        from openpyxl.styles import Alignment
        from openpyxl.utils import get_column_letter
        self.x, self.ws, self.c = x, ws, x.c
        self.colonne = colonne
        self.n = len(colonne)
        ws.sheet_view.showGridLines = False
        for i, (_, w, _) in enumerate(colonne, 1):
            ws.column_dimensions[get_column_letter(i)].width = round(w * GRANDE, 1)
        # riga 1: il logo e il tipo di foglio, alta uguale con e senza logo, così ogni foglio parte alla stessa altezza
        alto = round(24 * GRANDE)
        if logo and x.m.logo:
            from openpyxl.drawing.image import Image as XLImage
            from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
            from openpyxl.drawing.xdr import XDRPositiveSize2D
            im = XLImage(x.m.logo)
            im.width, im.height = round(im.width * alto / im.height), alto
            im.anchor = OneCellAnchor(_from=AnchorMarker(col=0, colOff=7 * EMU, row=0, rowOff=0), ext=XDRPositiveSize2D(im.width * EMU, im.height * EMU))
            ws.add_image(im)
        elif logo and x.m.intestazione:
            ws.cell(1, 1, ' · '.join(x.m.intestazione)).font = self.font(8.5, True, self.c.INK2)
            ws.cell(1, 1).alignment = Alignment(horizontal='left', vertical='center', indent=1)
        ws.row_dimensions[1].height = round(alto * 0.75, 1)
        da = max(1, self.n - 3)
        if self.n > 1:
            ws.merge_cells(start_row=1, start_column=da, end_row=1, end_column=self.n)
        c = ws.cell(1, da, tipo)
        c.font = self.font(8.5, False, self.c.INK)
        c.alignment = Alignment(vertical='center', horizontal='right')
        ws.cell(2, 1, titolo).font = self.font(11, True, self.c.INK)
        # il titolo del lavoro va a capo nella larghezza del foglio: uno lungo non esce dalla pagina (ripasso 27/11)
        ws.cell(2, 1).alignment = Alignment(horizontal='left', vertical='bottom', wrap_text=True, indent=1)
        if self.n > 1:
            ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=self.n)
        self._alza_il_titolo(self.n)
        segna_il_ruolo(ws, 1, 'tipo')
        segna_il_ruolo(ws, 2, 'titolo')
        self.r = 3
        if dati:
            testo = '   ·   '.join(dati)
            if self.n > 1:
                ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=self.n)
            c = ws.cell(3, 1, testo)
            c.font = self.font(8.5, False, self.c.MUT)
            c.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True, indent=1)
            righe = righe_del_testo(testo, self.larghezza_di(1, self.n), self.corpo(8.5), False, 7)
            ws.row_dimensions[3].height = round((righe * interlinea(self.corpo(8.5)) + 14), 1)
            segna_il_ruolo(ws, 3, 'dati')
            self.r = 4
        # la testata delle colonne
        self.testata = self.r
        segna_il_ruolo(ws, self.r, 'colonne')
        for i, (tit, _, a) in enumerate(colonne, 1):
            c = ws.cell(self.r, i, tit)
            c.font = self.font(7.5, False, self.c.INK2)
            c.fill = self.fondo(self.c.SOFT)
            c.alignment = Alignment(vertical='center', horizontal={'l': 'left', 'r': 'right', 'c': 'center'}[a], wrap_text='\n' in tit, indent=1 if a != 'c' else 0)
        ws.row_dimensions[self.r].height = round(30 * GRANDE, 1)
        ws.freeze_panes = f'A{self.r + 1}'
        ws.page_setup.paperSize = 9
        margini(ws)
        ws.print_options.horizontalCentered = True
        # come all'uscita: tutte le colonne in una pagina di larghezza, le righe su quante pagine servono, la testata ripetuta.
        # L'orientamento lo decide l'uscita (verticale se il testo stampato resta leggibile come nel computo).
        from openpyxl.worksheet.properties import PageSetupProperties
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.print_title_rows = f'{self.r}:{self.r}'
        self.r += 1

    def parola_intera(self, colonna: int, testo: str, corpo: float, grassetto: bool = False, rientro_px: float = 0):
        """Allarga la colonna quanto serve perché la parola più lunga del testo (un codice come «VEN24-RU.01.03.a.bis», una parola
        senza spazi) stia su una riga, in LibreOffice e in Excel, senza spezzarsi dentro né dopo un trattino («il codice
        si deve leggere bene»). Non tocca le colonne di testo lungo: una parola più larga di PAROLA_AL_PIU caratteri (un indirizzo web)
        va a capo come prima."""
        from openpyxl.utils import get_column_letter
        parole = [x for x in str(testo).split() if x]
        if not parole:
            return
        parola = max(parole, key=lambda x: _lunghezza(x, corpo, grassetto))
        serve = larghezza_per_una_riga(parola, corpo, grassetto, rientro_px)
        d = self.ws.column_dimensions[get_column_letter(colonna)]
        if (d.width or 8.43) < serve <= PAROLA_AL_PIU:
            d.width = serve

    def _alza_il_titolo(self, a: int):
        """L'altezza della riga del titolo, scritto a capo nelle colonne 1..a: alta come sempre con una riga, di più con un titolo lungo."""
        corpo = self.corpo(11)
        righe = righe_del_testo(self.ws.cell(2, 1).value or '', self.larghezza_di(1, a), corpo, True, 7)
        base = round(28 * GRANDE, 1)
        self.ws.row_dimensions[2].height = max(base, round(base + (righe - 1) * interlinea(corpo), 1))

    # stili
    def corpo(self, punti):
        return round((punti + PIU) * GRANDE * 2) / 2

    def font(self, punti=9, grassetto=False, colore=None):
        from openpyxl.styles import Font
        return Font(name=F, size=self.corpo(punti), bold=grassetto, color=colore or self.c.INK)

    def fondo(self, colore):
        from openpyxl.styles import PatternFill
        return PatternFill('solid', fgColor=colore)

    def larghezza_di(self, da, a):
        from openpyxl.utils import get_column_letter
        return sum((self.ws.column_dimensions[get_column_letter(k)].width or 8.43) for k in range(da, a + 1))

    def _filo(self, r, colore):
        from openpyxl.styles import Border, Side
        for col in range(1, self.n + 1):
            self.ws.cell(r, col).border = Border(bottom=Side(style='thin', color=colore))

    # le righe
    def _chiudi_il_capitolo(self):
        """Scrive la somma del capitolo aperto con importo='somma': le voci del capitolo, nella sua colonna."""
        from openpyxl.utils import get_column_letter
        aperto = getattr(self, '_somma_del_capitolo', None)
        if aperto:
            r, col = aperto
            lettera = get_column_letter(col)
            righe = [q for q in getattr(self, '_righe_voce', []) if self.ws.cell(q, col).value is not None]
            # SUM e non «+»: una voce «da definire» (un testo) resta fuori dalla somma, come nel totale del computo, invece di fare #VALUE!
            # (al più 255 argomenti per funzione: un capitolo con più voci somma pezzi da 250)
            celle = [f'{lettera}{q}' for q in righe]
            pezzi = ['SUM(' + ','.join(celle[k:k + 250]) + ')' for k in range(0, len(celle), 250)]
            self.ws.cell(r, col).value = ('=' + (pezzi[0] if len(pezzi) == 1 else 'SUM(' + ','.join(pezzi) + ')')) if righe else 0
        self._somma_del_capitolo = None

    def capitolo(self, numero: str | None, titolo: str, importo=None, colonna: int | None = None, formato: str | None = None):
        """La fascia chiara del capitolo, col numero e il titolo; con `importo` il totale del capitolo sulla fascia, nella colonna
        `colonna` (da 1; l'ultima se manca): 'somma' (la somma delle sue voci, la scrive il foglio quando il capitolo finisce), un numero
        o una formula."""
        from openpyxl.styles import Alignment
        self._chiudi_il_capitolo()
        self._righe_voce = []
        for col in range(1, self.n + 1):
            self.ws.cell(self.r, col).fill = self.fondo(self.c.ACC_T)
        # il numero del capitolo nella colonna dei numeri delle voci, allineato con loro; il titolo nella colonna dopo
        sta = numero and _lunghezza(str(numero), self.corpo(9), False) <= ((self.ws.column_dimensions['A'].width or 8.43) * 7.37 - 1.8 - 10) * 4
        if numero and self.n > 2 and sta:
            nc = self.ws.cell(self.r, 1, numero)
            nc.font = self.font(9, False, self.c.INK)
            nc.alignment = Alignment(horizontal=self.ws.cell(self.testata, 1).alignment.horizontal or 'center', vertical='center')
            c = self.ws.cell(self.r, 2, titolo)
        else:
            c = self.ws.cell(self.r, 1, f'{numero}   {titolo}' if numero else titolo)   # un numero più largo della colonna (NP.01) sta col titolo
        c.font = self.font(9, False, self.c.INK)
        c.alignment = Alignment(horizontal='left', vertical='center', indent=1)
        self._somma_del_capitolo = None
        if importo == 'somma':   # la somma delle sue voci, scritta quando il capitolo finisce: le righe non si contano in anticipo
            self._somma_del_capitolo = (self.r, colonna or self.n)
            importo = 0
        if importo is not None:
            v = self.ws.cell(self.r, colonna or self.n, importo)
            v.font = self.font(9, False, self.c.INK)
            v.alignment = Alignment(vertical='center', horizontal='right', indent=1)
            v.number_format = formato or self.EURO
        self.ws.row_dimensions[self.r].height = round(30 * GRANDE, 1)
        segna_il_ruolo(self.ws, self.r, 'capitolo')
        self._capitolo, self._voci = self.r, []
        self.r += 1
        return self.r - 1

    def riga(self, valori, formati: dict | None = None, grassetto: bool = False, filo: bool = True, ruolo: str = 'voce', fitta: bool = False):
        """Una riga di dati, allineata in alto; formati: {colonna (da 1): formato numerico}. Il testo lungo va a capo e la riga si alza
        quanto serve, misurata col carattere vero. ruolo: 'voce', oppure 'misura' per le righe di misura sotto una voce (`misura`), oppure
        'dato' per un dato d'ingresso del calcolo (il costo dell'operaio, la data d'inizio, una festività: etichetta, valore e fonte), che
        nell'editor apre solo le celle scritte, non quelle vuote delle colonne delle voci.
        fitta: senza l'aria sopra, il testo al centro con 8 punti sopra e sotto (gli elementi dell'analisi di un prezzo, sotto `gruppo`)."""
        from openpyxl.styles import Alignment
        formati = formati or {}
        servono = 1
        if ruolo == 'voce' and not fitta:
            # L'aria sopra la voce è una riga vuota bassa: così la voce sta in alto nella sua riga e codice, numero, unità e
            # cifre partono alla prima riga della descrizione, come nei computi. In stampa è solo spazio.
            self.ws.row_dimensions[self.r].height = ARIA
            tieni_con_la_successiva(self.ws, self.r)
            segna_il_ruolo(self.ws, self.r, 'aria')   # l'editor la salta: lo spazio fra le voci lo dà la vista
            if getattr(self, '_capitolo', None):
                self._voci.append(self.r)
            # chi scrive il foglio legge f.r prima di chiamare riga (f'=D{f.r}*E{f.r}'): la voce scende di una riga, e con lei i
            # riferimenti delle sue formule a quella riga e alle successive (le sue misure)
            valori = [sposta_le_righe(v, self.r) for v in valori]
            self.r += 1
        for i, v in enumerate(valori, 1):
            if v is None:
                continue
            c = self.ws.cell(self.r, i, v)
            a = self.colonne[i - 1][2]
            numero = isinstance(v, (int, float)) or (isinstance(v, str) and v.startswith('='))
            c.font = self.font(9, grassetto, self.c.INK if numero or i > 1 else self.c.MUT)
            c.alignment = Alignment(vertical='top' if ruolo == 'voce' and not fitta else 'center', horizontal={'l': 'left', 'r': 'right', 'c': 'center'}[a],
                                    wrap_text=not numero, indent=0 if a == 'c' else 1)
            if i in formati:
                c.number_format = formati[i]
            elif numero and not isinstance(v, int):
                c.number_format = self.EURO
            if isinstance(v, str) and not numero:
                rientro = 0 if a == 'c' else 10
                # Un codice (e ogni parola senza spazi) si legge su una riga, mai spezzato a metà: la colonna si allarga
                self.parola_intera(i, v, self.corpo(9), grassetto, rientro)
                n = righe_del_testo(v, self.larghezza_di(i, i), self.corpo(9), grassetto, rientro)
                if n == 2 and '\n' not in v and righe_del_testo(v, self.larghezza_di(i, i), self.corpo(9), grassetto, rientro, 1.02) == 1:
                    # al filo della cella (entro il 2%) LibreOffice a volte va a capo e a volte no: il testo resta su una riga e, se
                    # serve, il carattere si stringe di quel filo (riduci per adattare). Così la riga è sempre quella che misuriamo.
                    c.alignment = Alignment(vertical=c.alignment.vertical, horizontal=c.alignment.horizontal, wrap_text=False,
                                            shrink_to_fit=True, indent=c.alignment.indent)
                    n = 1
                servono = max(servono, n)
        self.ws.row_dimensions[self.r].height = round(servono * interlinea(self.corpo(9)) + (16 if fitta else ARIA if ruolo == 'voce' else 2 * ARIA), 1)
        self._testo_della_voce = servono * interlinea(self.corpo(9))
        if filo:
            self._filo(self.r, self.c.LINE2)
        segna_il_ruolo(self.ws, self.r, ruolo)
        if getattr(self, '_capitolo', None):
            self._voci.append(self.r)
            tieni_il_capitolo(self.ws, self._capitolo, self._voci)
        self._ultima_voce = self.r
        if ruolo == 'voce':
            self._righe_voce = getattr(self, '_righe_voce', []) + [self.r]
        self.r += 1
        return self.r - 1

    def misura(self, valori, formati: dict | None = None):
        """Una riga di misura sotto la sua voce (la descrizione del locale o della parte, i fattori, il prodotto): piccola, grigia, senza
        filo; la voce sopra ne somma i prodotti. valori e formati come in `riga`."""
        from openpyxl.styles import Alignment
        formati = formati or {}
        for i, v in enumerate(valori, 1):
            if v is None:
                continue
            c = self.ws.cell(self.r, i, v)
            numero = isinstance(v, (int, float)) or (isinstance(v, str) and v.startswith('='))
            c.font = self.font(9 if numero else 8, False, self.c.MUT)
            c.alignment = Alignment(vertical='center', horizontal='right' if numero else 'left', indent=1 if numero else 2, wrap_text=not numero)
            if i in formati:
                c.number_format = formati[i]
            elif numero and not isinstance(v, int):
                c.number_format = self.QUANTITA
        # L'aria: la voce ha ARIA sopra il testo, le misure le stanno sotto a passo fisso e l'ultima misura ha ARIA sotto,
        # prima della riga di separazione. La voce tiene il testo in basso, le misure in alto: l'aria sta solo dove serve.
        from openpyxl.styles import Border, Side
        riga_testo = interlinea(self.corpo(9))
        prima = self.ws.cell(self.r - 1, 1)
        def allinea(r, verticale):
            for col in range(1, self.n + 1):
                a = self.ws.cell(r, col).alignment
                self.ws.cell(r, col).alignment = Alignment(horizontal=a.horizontal, vertical=verticale, wrap_text=a.wrap_text, indent=a.indent,
                                                           shrink_to_fit=a.shrink_to_fit)
        if ruolo_della_riga(self.ws, self.r - 1) == 'voce':
            self.ws.row_dimensions[self.r - 1].height = round(getattr(self, '_testo_della_voce', riga_testo) + STACCO, 1)
        else:
            self.ws.row_dimensions[self.r - 1].height = round(riga_testo + PASSO, 1)
        allinea(self.r, 'top')
        self.ws.row_dimensions[self.r].height = round(riga_testo + ARIA, 1)
        # la riga di separazione chiude la voce con le sue misure: passa dalla riga sopra (la voce o la misura prima) a questa
        sopra = prima.border.bottom
        if sopra is not None and sopra.style:
            colore = sopra.color
            for col in range(1, self.n + 1):
                self.ws.cell(self.r - 1, col).border = Border()
            for col in range(1, self.n + 1):
                self.ws.cell(self.r, col).border = Border(bottom=Side(style='thin', color=colore))
        segna_il_ruolo(self.ws, self.r, 'misura')
        if getattr(self, '_capitolo', None):
            self._voci.append(self.r)
        self.r += 1
        return self.r - 1

    def firme(self, luogo_e_data: str | None, firmatari):
        """Le firme in fondo al foglio, nella fascia di firme_in_fondo: il luogo e la data sopra, a sinistra, se ci sono; per ogni firma il
        ruolo, lo spazio per firmare con la riga e il nome sotto. firmatari: [(ruolo, nome)]. Torna la prima riga delle firme."""
        from openpyxl.utils import get_column_letter
        self.r += 1
        da = self.r
        larghezze = [0 if self.ws.column_dimensions[get_column_letter(k)].hidden else (self.ws.column_dimensions[get_column_letter(k)].width or 8.43)
                     for k in range(1, self.n + 1)]
        ultima = firme_in_fondo(self.ws, self.r, larghezze, [(f[0], f[1] if len(f) > 1 else None) for f in firmatari], luogo_e_data,
                                self.font, self.c.MUT, self.c.INK)
        self.r = ultima + 1
        return da

    def totale(self, etichetta: str, valore, forte: bool = True, formato: str | None = None, colonna: int | None = None):
        """Una riga di totale: l'etichetta a destra prima dell'ultima colonna, il valore nell'ultima; forte: sulla fascia chiara. Non
        finisce da sola in cima a una pagina: sta con la riga sopra. `colonna` (da 1, come in `capitolo`): la colonna del valore, quando
        dopo l'importo ci sono altre colonne (Provenienza, Stato della riga); l'etichetta sta alla sua sinistra."""
        from openpyxl.styles import Alignment
        tieni_con_la_successiva(self.ws, self.r - 1)
        self._chiudi_il_capitolo()
        self._capitolo = None
        n = colonna or self.n
        if n > 2:
            self.ws.merge_cells(start_row=self.r, start_column=1, end_row=self.r, end_column=n - 1)
        e = self.ws.cell(self.r, 1, etichetta)
        e.font = self.font(9, False, self.c.INK2 if forte else self.c.INK)
        e.alignment = Alignment(vertical='center', horizontal='right')
        v = self.ws.cell(self.r, n, valore)
        v.font = self.font(9, False, self.c.INK2 if forte else self.c.INK)
        v.alignment = Alignment(vertical='center', horizontal='right', indent=1)
        v.number_format = formato or self.EURO
        if forte:
            for col in range(1, self.n + 1):
                self.ws.cell(self.r, col).fill = self.fondo(self.c.ACC_T)
        self.ws.row_dimensions[self.r].height = round(24 * GRANDE, 1)
        segna_il_ruolo(self.ws, self.r, 'totale')
        self.r += 1
        return self.r - 1

    # l'analisi di un prezzo: il gruppo piccolo sopra i suoi elementi, il suo totale sotto staccato, i passi A, B, C allineati
    # con la lettera a destra accanto alle cifre, il riquadro solo sul prezzo finale
    def _descrizione(self) -> int:
        """La colonna della descrizione: la più larga fra quelle allineate a sinistra."""
        sinistre = [i for i, c in enumerate(self.colonne, 1) if c[2] == 'l'] or [1]
        return max(sinistre, key=lambda i: self.colonne[i - 1][1])

    def spazio(self, punti: float = 14):
        """Una riga vuota alta `punti`: stacca i totali dai passi del calcolo, un'analisi dalla successiva."""
        self.ws.row_dimensions[self.r].height = round(punti, 1)
        segna_il_ruolo(self.ws, self.r, 'aria')
        self.r += 1
        return self.r - 1

    def gruppo(self, nome: str, colonna: int | None = None):
        """Il nome di un gruppo di elementi (Manodopera, Materiali, Noli…): piccolo e grigio nella colonna della descrizione, sopra i suoi
        elementi. Le righe che seguono, fino al suo `subtotale`, sono i suoi elementi (`riga(..., fitta=True)`)."""
        from openpyxl.styles import Alignment
        self._chiudi_il_capitolo()
        col = colonna or self._descrizione()
        c = self.ws.cell(self.r, col, nome)
        c.font = self.font(8, False, self.c.MUT)
        c.alignment = Alignment(horizontal='left', vertical='bottom', indent=1)
        self.ws.row_dimensions[self.r].height = round(interlinea(self.corpo(8)) + 14, 1)
        segna_il_ruolo(self.ws, self.r, 'gruppo')
        self._capitolo, self._voci = self.r, []
        self.r += 1
        return self.r - 1

    def subtotale(self, etichetta: str, valore, formato: str | None = None, colonna: int | None = None):
        """Il totale di un gruppo, sotto il suo ultimo elemento: l'etichetta a destra dalla descrizione alla penultima colonna, la cifra
        nell'ultima, senza fascia."""
        from openpyxl.styles import Alignment
        tieni_con_la_successiva(self.ws, self.r - 1)
        self._chiudi_il_capitolo()
        self._capitolo = None
        col = colonna or self._descrizione()
        if self.n - 1 > col:
            self.ws.merge_cells(start_row=self.r, start_column=col, end_row=self.r, end_column=self.n - 1)
        e = self.ws.cell(self.r, col, etichetta)
        e.font = self.font(9, False, self.c.INK2)
        e.alignment = Alignment(vertical='center', horizontal='right', indent=1)
        v = self.ws.cell(self.r, self.n, valore)
        v.font = self.font(9, False, self.c.INK2)
        v.alignment = Alignment(vertical='center', horizontal='right', indent=1)
        v.number_format = formato or self.EURO
        self.ws.row_dimensions[self.r].height = round(interlinea(self.corpo(9)) + 16, 1)
        segna_il_ruolo(self.ws, self.r, 'totale')
        self.r += 1
        return self.r - 1

    def passo(self, lettera: str, etichetta: str, base, valore, filo: bool = False, formato: str | None = None,
              colonna: int | None = None, formato_base: str | None = None):
        """Un passo del calcolo del prezzo, raccolto accanto alle cifre: la lettera (A, B, C, o niente) in fondo alla
        descrizione, a destra; l'etichetta («Costo diretto») allineata a sinistra dalla colonna dopo la descrizione alla terzultima; la
        base («somma dei totali», «15% di A») piccola nella penultima, la cifra nell'ultima. Le etichette partono tutte dallo stesso
        punto e restano vicine alla base. filo: una riga sottile sopra (il primo passo, e il prezzo prima del ribasso).
        Una percentuale va come numero (15) col suo formato (formato_base='0.##"% di A"'), e la formula della cifra la usa dalla sua
        cella, nella penultima colonna di questa riga (self.r prima della chiamata): chi corregge 15 in 12 cambia anche il conto."""
        from openpyxl.styles import Alignment, Border, Side
        tieni_con_la_successiva(self.ws, self.r - 1)
        self._chiudi_il_capitolo()
        self._capitolo = None
        col = colonna or self._descrizione()
        et = col + 1 if self.n - 2 > col else col
        if lettera and et > col:
            l = self.ws.cell(self.r, col, lettera)
            l.font = self.font(9, False, self.c.INK2)
            l.alignment = Alignment(horizontal='right', vertical='center', indent=1)
        if self.n - 2 > et:
            self.ws.merge_cells(start_row=self.r, start_column=et, end_row=self.r, end_column=self.n - 2)
        e = self.ws.cell(self.r, et, etichetta if et > col or not lettera else f'{lettera}   {etichetta}')
        e.font = self.font(9, False, self.c.INK2)
        e.alignment = Alignment(horizontal='left', vertical='center', indent=1, wrap_text=True)
        if base is not None and base != '':
            b = self.ws.cell(self.r, self.n - 1, base)
            b.font = self.font(8, False, self.c.MUT)
            b.alignment = Alignment(horizontal='right', vertical='center', indent=1, wrap_text=True)
            if isinstance(base, (int, float)) and not isinstance(base, bool):
                b.number_format = formato_base or '0.##"%"'
        v = self.ws.cell(self.r, self.n, valore)
        v.font = self.font(9, False, self.c.INK2)
        v.alignment = Alignment(vertical='center', horizontal='right', indent=1)
        v.number_format = formato or self.EURO
        if filo:
            for k in range(et, self.n + 1):
                self.ws.cell(self.r, k).border = Border(top=Side(style='thin', color=self.c.LINE))
        self.ws.row_dimensions[self.r].height = round(interlinea(self.corpo(9)) + 12, 1)
        segna_il_ruolo(self.ws, self.r, 'totale')
        self.r += 1
        return self.r - 1

    def stato(self, r: int, col: int, testo: str, colore: str | None = None):
        """Lo stato di una riga col puntino del suo colore (Ipotesi, Stima, Da definire…), come c'è, manca e da verificare nella chiusura
        del cantiere: il colore viene da COLORI_DEGLI_STATI se non lo dai."""
        stato_col_puntino(self.ws.cell(r, col), testo, self.corpo(9), self.c.INK, colore)
        return self.ws.cell(r, col)

    def riquadro(self, etichetta: str, valore, formato: str | None = None, colonna: int | None = None):
        """Il totale finale nel riquadro: fondo chiaro del marchio, scritta scura, sulle ultime tre colonne (l'etichetta su due). `colonna` (da 1, come
        in `capitolo` e `totale`): la colonna della cifra, quando dopo l'importo ci sono altre colonne; il riquadro finisce lì."""
        from openpyxl.styles import Alignment
        if ruolo_della_riga(self.ws, self.r - 1) == 'totale' and str(self.ws.cell(self.r - 1, 1).value or '').strip() == str(etichetta).strip():
            raise ValueError(f'«{etichetta}» è già scritto nella riga sopra con `totale`: il totale finale va una volta sola, nel riquadro. '
                             'Togli `totale` e dai al riquadro la sua formula')
        tieni_con_la_successiva(self.ws, self.r - 1)
        self._chiudi_il_capitolo()
        self._capitolo = None
        n = colonna or self.n
        da = max(1, n - 2)
        for col in range(da, n + 1):
            self.ws.cell(self.r, col).fill = self.fondo(self.c.TOT)
        if n - 1 > da:
            self.ws.merge_cells(start_row=self.r, start_column=da, end_row=self.r, end_column=n - 1)
        e = self.ws.cell(self.r, da, etichetta)
        e.font = self.font(9.5, False, self.c.TOT_T)
        e.alignment = Alignment(horizontal='left', vertical='center', indent=1, wrap_text=True)
        v = self.ws.cell(self.r, n, valore)
        v.font = self.font(10.5, True, self.c.TOT_T)
        v.alignment = Alignment(vertical='center', horizontal='right', indent=1)
        v.number_format = formato or self.EURO
        self.ws.row_dimensions[self.r].height = round(36 * GRANDE, 1)
        segna_il_ruolo(self.ws, self.r, 'riquadro')
        self.r += 1
        return self.r - 1

    def nota(self, testo: str):
        """Una nota in grigio su tutta la larghezza (fonti, avvertenze). La prima di un gruppo, sotto un totale o una voce, ha sopra una riga
        d'aria di 20 punti, così in stampa non sta attaccata alla riga sopra; fra una nota e l'altra niente aria."""
        from openpyxl.styles import Alignment
        if ruolo_della_riga(self.ws, self.r - 1) not in (None, 'nota', 'aria'):
            self.spazio(20)
        if self.n > 1:
            self.ws.merge_cells(start_row=self.r, start_column=1, end_row=self.r, end_column=self.n)
        c = self.ws.cell(self.r, 1, testo)
        c.font = self.font(8, False, self.c.MUT)
        c.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True, indent=1)
        n = righe_del_testo(testo, self.larghezza_di(1, self.n), self.corpo(8), False, 7)
        self.ws.row_dimensions[self.r].height = round(n * interlinea(self.corpo(8)) + 10, 1)
        segna_il_ruolo(self.ws, self.r, 'nota')
        self.r += 1
        return self.r - 1

    def riga_del_piano(self, testo: str):
        """La riga del piano in fondo al foglio, piccola e grigia, staccata dall'ultima riga: l'utente la può cancellare. Fuori dalla stampa:
        lì la porta il piè di pagina."""
        from openpyxl.styles import Alignment
        r = self.ws.max_row + 1
        c = self.ws.cell(r, 1, testo)
        c.font = self.font(7.5, False, self.c.FAINT)
        c.alignment = Alignment(horizontal='left', vertical='bottom', indent=1)
        self.ws.row_dimensions[r].height = round(30 * GRANDE, 1)
        segna_il_ruolo(self.ws, r, 'piano')
        fuori_dalla_stampa(self.ws, r)


# ── il cronoprogramma ───────────────────────────────────────────────────────
# La grafica approvata il 22/11 e il contenuto dello skill «cronoprogramma» (25/11): una riga per lavorazione
# con Dopo, Giorni, Inizio, Fine e Importo, le barre per periodo, in fondo i lavori del periodo e l'avanzamento, il riquadro del totale.
# Le soglie (confermate il 27/11): settimane fino a 15, poi mesi; A4 orizzontale fino a 8 periodi, A3 orizzontale fino a
# 15; oltre, in Excel un foglio solo col tempo in fila e in stampa blocchi affiancati su A3, con le colonne della lavorazione ripetute.
SETTIMANE_AL_PIU = 15
PERIODI_IN_A4 = 8
PERIODI_IN_A3 = 15
LARGA_AL_PIU = 66          # la colonna Lavorazione: larga quanto la riga più lunga, fino a 66 caratteri (22/11 a 60; 27/11 a 66: i nomi di un
                           # capitolato superano 60 di poco, e un nome a capo in Excel fa la sua riga e la sua barra più alte delle altre)
LARGHEZZA_DEL_PERIODO = 7.6
_MESI3 = ['Gen', 'Feb', 'Mar', 'Apr', 'Mag', 'Giu', 'Lug', 'Ago', 'Set', 'Ott', 'Nov', 'Dic']
_SENZA_IMPORTO = '·'       # la quota di una lavorazione «da definire» che cade nel periodo: la barra c'è, la somma lo dice


def pasqua(anno: int):
    """La domenica di Pasqua dell'anno (calendario gregoriano, algoritmo di Meeus/Jones/Butcher)."""
    import datetime
    a, b, c = anno % 19, anno // 100, anno % 100
    d, e = b // 4, b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = c // 4, c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    mese = (h + l - 7 * m + 114) // 31
    giorno = (h + l - 7 * m + 114) % 31 + 1
    return datetime.date(anno, mese, giorno)


def festivita_nazionali(anni) -> list:
    """Le festività nazionali italiane degli anni dati, come [(data, nome)] in ordine di data: le calcola il codice, Pasqua e il Lunedì
    dell'Angelo compresi, così il modello non le scrive a memoria. Il patrono del comune e le
    chiusure dell'impresa non ci sono: vengono dalle carte, dall'impresa o dalla domanda all'utente."""
    import datetime
    fisse = [((1, 1), 'Capodanno'), ((1, 6), 'Epifania'), ((4, 25), 'Festa della Liberazione'), ((5, 1), 'Festa del lavoro'),
             ((6, 2), 'Festa della Repubblica'), ((8, 15), 'Assunzione (Ferragosto)'), ((11, 1), 'Ognissanti'),
             ((12, 8), 'Immacolata Concezione'), ((12, 25), 'Natale'), ((12, 26), 'Santo Stefano')]
    fuori = []
    for anno in sorted(set(int(a) for a in anni)):
        p = pasqua(anno)
        fuori += [(datetime.date(anno, m, g), nome) for (m, g), nome in fisse]
        fuori += [(p, 'Pasqua'), (p + datetime.timedelta(days=1), "Lunedì dell'Angelo")]
        if anno >= 2026:   # San Francesco d'Assisi, di nuovo festa nazionale dal 2026
            fuori.append((datetime.date(anno, 10, 4), "San Francesco d'Assisi"))
    return sorted(fuori)


def _lavorativo(giorno, n: int, settimana: int, festivi=()):
    """Il giorno lavorativo n giorni dopo `giorno` (WORKDAY), con 5 o 6 giorni lavorativi alla settimana e senza i giorni `festivi`."""
    import datetime
    festivi = set(festivi)
    passo = 1 if n >= 0 else -1
    while n:
        giorno += datetime.timedelta(days=passo)
        if giorno.weekday() < settimana and giorno not in festivi:
            n -= passo
    return giorno


class Cronoprogramma:
    """Il foglio del cronoprogramma: la grafica è sempre questa, il contenuto (durate, precedenze, importi) lo calcoli tu nel foglio delle
    durate e qui lo richiami con formule. Va scritto come primo foglio (porta il logo), prima del foglio delle durate.

        x = NuovoExcel(m)
        g = x.cronoprogramma('Ristrutturazione appartamento', ['Via delle Rose 12, Parma', 'Committente: …'],
                             lavorazioni=[nomi di tutte le lavorazioni], giorni_lavorativi=46,
                             inizio=("'Durate'!$C$6", datetime.date(2027, 1, 11)))   # oppure inizio=None: si contano i giorni
        d = x.foglio('Durate', 'Durate e precedenze', …)                             # il calcolo: importo, incidenza, uomini-giorno…
        g.capitolo('01', 'Demolizioni e rimozioni')
        g.lavorazione(1, 'Demolizione dei pavimenti', giorni="='Durate'!G9", importo="='Durate'!C9")
        g.lavorazione(2, 'Rimozione dei rivestimenti', giorni="='Durate'!G10", importo="='Durate'!C10", dopo=[(1, -2)])
        g.numeri_e_nomi_in(d, {1: 9, 2: 10})   # numero e nome si scrivono qui; nelle Durate sono formule su questo foglio
        g.chiudi(nota='Bozza dell'impresa da sottoporre al direttore dei lavori.')
        x.salva('/mnt/session/outputs/cronoprogramma.xlsx')

    giorni_lavorativi: la durata dei lavori che hai calcolato col codice (la fine più tarda), per la scala e il numero dei periodi.
    inizio: (la cella con la data d'inizio, la stessa data) se le carte o l'utente la danno; None, e Inizio e Fine sono il giorno
    lavorativo («g. 12») contato dall'inizio dei lavori. settimana: i giorni lavorativi alla settimana (5 o 6).
    dopo: [(numero della lavorazione, scarto)]: comincia il giorno lavorativo dopo la fine di quella; +7 sono 7 giorni di attesa, −1 un
    giorno di sovrapposizione. Giorni e importo sono formule sul foglio delle durate, o «da definire»: le celle che ne dipendono lo dicono.
    numero e nome: (la formula sulla cella del foglio delle durate, il valore), così si scrivono in un posto solo; un valore semplice resta
    scrivibile anche qui. festivi: (l'intervallo delle date delle festività e chiusure nel foglio delle durate, le stesse date), e Inizio,
    Fine e le quote dei periodi le saltano. Il margine (i giorni lavorativi che una lavorazione può slittare senza spostare la fine dei
    lavori) e le barre più scure del percorso critico (margine 0) li scrive il pezzo.
    """

    def __init__(self, x: 'NuovoExcel', titolo: str, dati: list[str], lavorazioni: list[str], giorni_lavorativi: float, inizio=None,
                 settimana: int = 5, nome: str = 'Cronoprogramma', tipo: str = 'Cronoprogramma dei lavori', festivi=None):
        import datetime
        if settimana not in (5, 6):
            raise ValueError('settimana: 5 o 6 giorni lavorativi')
        self.x, self.c = x, x.c
        self.settimana = settimana
        self.inizio = inizio
        self.festivi = festivi
        if festivi:
            # Una festività scritta come testo («da definire») Excel non la conta e le date del calcolo escono sbagliate senza un errore.
            storte = [g for g in festivi[1] if not isinstance(g, datetime.date)]
            if storte:
                raise ValueError(f'festivi: ogni festività è una data, non {storte[0]!r}. Una chiusura senza data non entra '
                                 "nell'intervallo delle festività: resta fuori dal calcolo e va detta all'utente come dato da completare")
        self.chiuso = False
        giorni = max(1, math.ceil(giorni_lavorativi))
        # ── i periodi: settimane fino a 15, poi mesi (con la data) o gruppi di 4 settimane (senza) ──
        if inizio:
            cella, data = inizio
            chiusi = set(festivi[1]) if festivi else set()
            aperto = data.weekday() < settimana and data not in chiusi
            fine = _lavorativo(data, giorni - 1 if aperto else giorni, settimana, chiusi)
            settimane = math.ceil(((fine - data).days + 1) / 7)
        else:
            settimane = math.ceil(giorni / settimana)
        self.periodi = []   # (etichetta, sotto, inizio del periodo, fine del periodo): le ultime due sono pezzi di formula
        if settimane <= SETTIMANE_AL_PIU:
            self.scala = 'settimane'
            for k in range(settimane):
                if inizio:
                    d = data + datetime.timedelta(weeks=k)
                    self.periodi.append((f'Sett. {k + 1}', f'{d:%d/%m}', f'({cella}+{7 * k})', f'({cella}+{7 * k + 6})'))
                else:
                    a, b = k * settimana + 1, (k + 1) * settimana
                    self.periodi.append((f'Sett. {k + 1}', f'g. {a}-{b}', str(a), str(b)))
        elif inizio:
            self.scala = 'mesi'
            mesi = (fine.year - data.year) * 12 + fine.month - data.month + 1
            for k in range(mesi):
                anno, mese = data.year + (data.month - 1 + k) // 12, (data.month - 1 + k) % 12 + 1
                a = cella if k == 0 else f'DATE(YEAR({cella}),MONTH({cella})+{k},1)'
                self.periodi.append((_MESI3[mese - 1], str(anno), a, f'EOMONTH({cella},{k})'))
        else:
            self.scala = 'quattro settimane'
            for k in range(math.ceil(settimane / 4)):
                a, b = 4 * k * settimana + 1, 4 * (k + 1) * settimana
                self.periodi.append((f'Sett. {4 * k + 1}-{4 * k + 4}', f'g. {a}-{b}', str(a), str(b)))
        # ── le colonne: la lavorazione larga quanto la riga più lunga, fino a LARGA_AL_PIU caratteri ──
        corpo = round((9 + PIU) * GRANDE * 2) / 2
        px = max([_lunghezza(n, corpo, False) / 4 for n in lavorazioni] + [0])
        # In Excel la riga di un nome lungo andava a capo e la riga, con la sua barra, era più alta delle altre. La colonna si
        # misura anche come la disegna Excel (righe_in_excel: lettere al pixel, 5 pixel di margine, 10 di rientro, la riserva), così fino a
        # LARGA_AL_PIU ogni nome sta su una riga e le barre sono tutte alte uguali
        fe = _carattere_excel(False, max(1, round(corpo * 96 / 72)))
        px_ex = max([fe.getlength(n) for n in lavorazioni] + [0]) if fe is not None else px
        in_excel = (px_ex / RISERVA_EXCEL + 5 + 10 + 2) / 7 / GRANDE
        larga = min(LARGA_AL_PIU, max(28, (px + 1.8 + 10 + 12) / 7.37 / GRANDE, in_excel))
        colonne = [('N.', 5, 'c'), ('Lavorazione', round(larga, 1), 'l'), ('Dopo', 8, 'c'), ('Giorni', 7.5, 'r'),
                   ('Inizio', 9.5, 'c'), ('Fine', 9.5, 'c'), ('Importo €', 14, 'r'), ('Margine', 8, 'c')]
        colonne += [(f'{e}\n{s}', LARGHEZZA_DEL_PERIODO, 'c') for e, s, _, _ in self.periodi]
        self.f = x.foglio(nome, tipo, titolo, dati, colonne)
        self.ws = self.f.ws
        self.S0 = 9     # i periodi dopo N., Lavorazione, Dopo, Giorni, Inizio, Fine, Importo e Margine
        self.n = len(colonne)
        self._dati()
        self.righe = {}     # numero della lavorazione → riga
        self.voci = []
        self._dopo = {}      # numero della lavorazione → [(precedente, scarto)]
        self._capitoli = []  # (riga del capitolo, righe delle sue lavorazioni)

    def _dati(self):
        """La riga dei dati dentro le colonne bloccate (A:G), su più righe se serve: in Excel resta ferma mentre il tempo scorre, e in
        stampa sta nel primo blocco."""
        from openpyxl.styles import Alignment
        ws, f = self.ws, self.f
        if ruolo_della_riga(ws, 3) != 'dati':
            return
        for m in list(ws.merged_cells.ranges):
            if m.min_row == 3:
                ws.unmerge_cells(str(m))
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=self.S0 - 1)
        testo = ws.cell(3, 1).value
        righe = righe_del_testo(testo, f.larghezza_di(1, self.S0 - 1), f.corpo(8.5), False, 7)
        ws.row_dimensions[3].height = round(righe * interlinea(f.corpo(8.5)) + 14, 1)

    def _festivi_solo_date(self):
        """Le celle dell'intervallo delle festività, nel foglio delle durate: ognuna è una data o è vuota. Un testo lì dentro («da
        definire») rompe WORKDAY e NETWORKDAYS in Excel e in LibreOffice, e il file esce con le date sbagliate o in errore."""
        import datetime
        from openpyxl.utils import range_boundaries
        if not self.festivi:
            return
        foglio, _, celle = str(self.festivi[0]).rpartition('!')
        foglio = foglio.strip("'").replace("''", "'")
        wb = self.ws.parent
        if not foglio or foglio not in wb.sheetnames:
            return
        try:
            c0, r0, c1, r1 = range_boundaries(celle.replace('$', ''))
        except ValueError:
            return
        for riga in wb[foglio].iter_rows(min_row=r0, max_row=r1, min_col=c0, max_col=c1):
            for c in riga:
                v = c.value
                if v is None or isinstance(v, datetime.date):
                    continue
                if isinstance(v, str) and v.startswith('='):
                    raise ValueError(f"festivi: la cella {c.coordinate} del foglio «{foglio}» contiene una formula ({v}). Nell'intervallo "
                                     'delle festività ogni data si scrive come data (le nazionali le dà `festivita_nazionali`): il '
                                     'risultato di una formula qui non si può controllare prima di salvare')
                raise ValueError(f"festivi: la cella {c.coordinate} del foglio «{foglio}» contiene {v!r}, non una data. L'intervallo delle "
                                 'festività tiene solo date: una chiusura ancora da definire si scrive fuori da quell\'intervallo e si dice '
                                 "all'utente")

    # le formule del tempo: WORKDAY e NETWORKDAYS con sabato e domenica liberi, le versioni .INTL con la sola domenica
    # Le festività e le chiusure dell'impresa, se ci sono, vengono dall'intervallo del foglio delle durate.
    def _wd(self, giorno, n):
        f = f',{self.festivi[0]}' if self.festivi else ''
        return f'WORKDAY({giorno},{n}{f})' if self.settimana == 5 else f'_xlfn.WORKDAY.INTL({giorno},{n},11{f})'

    def _nwd(self, a, b):
        f = f',{self.festivi[0]}' if self.festivi else ''
        return f'NETWORKDAYS({a},{b}{f})' if self.settimana == 5 else f'_xlfn.NETWORKDAYS.INTL({a},{b},11{f})'

    def capitolo(self, numero: str | None, titolo: str):
        """La fascia del capitolo, col suo importo (la somma delle sue lavorazioni, «da definire» se una lo è)."""
        r = self.f.capitolo(numero, titolo)
        self._capitoli.append((r, []))
        return r

    def lavorazione(self, numero, nome, giorni, importo, dopo=()):
        """Una lavorazione: giorni (lavorativi) e importo sono formule sul foglio delle durate, o «da definire». numero e nome: il valore,
        o (la formula sul foglio delle durate, il valore)."""
        from openpyxl.styles import Alignment, Border, Side
        ws, f, c = self.ws, self.f, self.c
        cella_numero, numero = numero if isinstance(numero, tuple) else (numero, numero)
        cella_nome, nome = nome if isinstance(nome, tuple) else (nome, nome)
        if numero in self.righe:
            raise ValueError(f'lavorazione {numero} già scritta')
        for p, _ in dopo:
            if p not in self.righe:
                raise ValueError(f'lavorazione {numero}: «dopo {p}», ma la {p} non è ancora scritta (le precedenti vanno prima)')
        r = f.r
        self.righe[numero] = r
        da_definire = lambda v: '"da definire"' if not (isinstance(v, str) and v.startswith('=')) and not isinstance(v, (int, float)) else None
        if dopo:
            pezzi = [self._wd(f'$F{self.righe[p]}', 1 + s) if self.inizio else f'$F{self.righe[p]}+{1 + s}' for p, s in dopo]
            inizio = f'=IFERROR({pezzi[0] if len(pezzi) == 1 else "MAX(" + ",".join(pezzi) + ")"},"da definire")'
        else:
            inizio = f'={self.inizio[0]}' if self.inizio else 1
        fine = f'=IFERROR({self._wd(f"$E{r}", f"$D{r}-1")},"da definire")' if self.inizio else f'=IFERROR($E{r}+$D{r}-1,"da definire")'
        # «Dopo» legge i numeri delle precedenti: se un numero cambia, cambia anche qui
        regola = '&", "&'.join(f'$A${self.righe[p]}' + ('' if s == 0 else f'&" {"+" if s > 0 else "−"}{abs(s)} g"') for p, s in dopo)
        self._dopo[numero] = list(dopo)
        valori = [cella_numero, cella_nome, f'={regola}' if regola else '="—"', giorni, inizio, fine, importo]
        for i, v in enumerate(valori, 1):
            cella = ws.cell(r, i, v)
            a = f.colonne[i - 1][2]
            cella.font = f.font(9, False, c.INK if i in (2, 4, 7) else c.MUT)
            cella.alignment = Alignment(vertical='center', horizontal={'l': 'left', 'r': 'right', 'c': 'center'}[a],
                                        indent=0 if a == 'c' else 1, wrap_text=i == 2, shrink_to_fit=i > 2)
        ws.cell(r, 4).number_format = '0'
        for i in (5, 6):
            ws.cell(r, i).number_format = 'DD/MM' if self.inizio else '"g. "0'
        ws.cell(r, 7).number_format = f.EURO
        # il margine lo scrive chiudi, quando conosce le lavorazioni che vengono dopo
        m = ws.cell(r, 8)
        m.font = f.font(9, False, c.MUT)
        m.alignment = Alignment(vertical='center', horizontal='center', shrink_to_fit=True)
        m.number_format = '0'
        filo = Side(style='thin', color=c.LINE2)
        for k, (_, _, a, b) in enumerate(self.periodi):
            if self.inizio:
                dentro, giorni_qui, tutti = f'AND(ISNUMBER($E{r}),ISNUMBER($F{r}),$E{r}<={b},$F{r}>={a})', self._nwd(f'MAX($E{r},{a})', f'MIN($F{r},{b})'), self._nwd(f'$E{r}', f'$F{r}')
            else:
                dentro, giorni_qui, tutti = f'AND(ISNUMBER($E{r}),ISNUMBER($F{r}),$E{r}<={b},$F{r}>={a})', f'(MIN($F{r},{b})-MAX($E{r},{a})+1)', f'($F{r}-$E{r}+1)'
            # la quota dell'importo che cade nel periodo, nascosta: le righe in fondo la sommano; la barra è la cella non vuota
            cella = ws.cell(r, self.S0 + k, f'=IFERROR(IF({dentro},IF(ISNUMBER($G{r}),$G{r}*{giorni_qui}/{tutti},"{_SENZA_IMPORTO}"),""),"")')
            cella.number_format = ';;;'
            # Le barre non si toccano, né fra le righe né fra i periodi: un filo bianco spesso a sinistra e sotto ogni cella del
            # Gantt le stacca nei due versi (sul bianco non si vede; le colonne dei periodi le dicono la testata e le righe in fondo)
            cella.border = Border(left=Side(style='thick', color='FFFFFF'), bottom=Side(style='thick', color='FFFFFF'))
        for col in range(1, self.S0):
            ws.cell(r, col).border = Border(bottom=filo)
        righe = righe_del_testo(nome, f.larghezza_di(2, 2), f.corpo(9), False, 10)
        ws.row_dimensions[r].height = round(righe * interlinea(f.corpo(9)) + 2 * 9, 1)
        segna_il_ruolo(ws, r, 'voce')
        if self._capitoli:
            self._capitoli[-1][1].append(r)
            f._voci.append(r)
            tieni_il_capitolo(ws, f._capitolo, f._voci)
        self.voci.append(r)
        f.r += 1
        return r

    def numeri_e_nomi_in(self, foglio, righe: dict, colonne=(1, 2)):
        """Numero e nome di ogni lavorazione si scrivono una volta sola, qui nel cronoprogramma, il primo foglio che si apre e
        quello che si corregge; il foglio del calcolo li legge con una formula, così i due fogli dicono sempre lo stesso nome.
        righe: {numero della lavorazione: riga del foglio del calcolo}; colonne: le colonne del numero e del nome in quel foglio."""
        nome = self.ws.title.replace("'", "''")
        for numero, r in righe.items():
            if numero not in self.righe:
                raise ValueError(f'lavorazione {numero}: non è scritta nel cronoprogramma')
            for col, lettera in zip(colonne, 'AB'):
                foglio.ws.cell(r, col).value = f"='{nome}'!${lettera}${self.righe[numero]}"

    def chiudi(self, totali=(), nota: str | None = None, firme=None, luogo_e_data: str | None = None):
        """In fondo: i lavori del periodo e l'avanzamento, poi i giorni lavorativi, la fine, la durata in giorni naturali e consecutivi,
        i `totali` in più [(etichetta, formula, formato)] (la durata contrattuale, i giorni di andamento stagionale sfavorevole…), il
        riquadro del totale, la nota e le firme [(ruolo, nome o None)]. Nelle formule dei `totali` {lavorativi}, {naturali} e {fine} sono
        le celle dei giorni lavorativi, della durata in giorni naturali e della fine dei lavori ({fine} solo con la data d'inizio).
        Poi l'impaginazione. Se non la chiami la chiama `salva`."""
        from openpyxl.formatting.rule import FormulaRule
        from openpyxl.styles import Alignment, Border, PatternFill, Side
        from openpyxl.utils import get_column_letter as L
        from openpyxl.worksheet.pagebreak import Break, ColBreak
        from openpyxl.worksheet.properties import PageSetupProperties
        if self.chiuso:
            return
        self.chiuso = True
        ws, f, c = self.ws, self.f, self.c
        f._capitolo = None
        if not self.voci:
            raise ValueError('il cronoprogramma non ha lavorazioni')
        self._festivi_solo_date()
        prima, ultima = self.voci[0], self.voci[-1]
        definire = lambda rif: f'COUNTIF({rif},"da definire")'
        for rc, righe in self._capitoli:
            if righe:
                rng = f'G{righe[0]}:G{righe[-1]}'
                v = ws.cell(rc, 7, f'=IF({definire(rng)}>0,"da definire",SUM({rng}))')
                v.font = f.font(9, False, c.INK)
                v.alignment = Alignment(vertical='center', horizontal='right', indent=1)
                v.number_format = f.EURO
        # ── il margine: i giorni lavorativi che la lavorazione può slittare senza spostare la fine dei lavori (il calcolo all'indietro dalla
        # fine: la fine più tarda è la più presto fra gli inizi più tardi di quelle che vengono dopo, col loro scarto) ──
        fine_lavori = f'MAX($F${prima}:$F${ultima})'
        incerta = f'COUNTIF($F${prima}:$F${ultima},"da definire")>0'
        for n, r in self.righe.items():
            dopo_di_me = [(self.righe[j], s) for j, pp in self._dopo.items() for p, s in pp if p == n]
            if self.inizio:
                tardi = [self._wd(self._wd(f'$E{rj}', f'$H{rj}'), -(1 + s)) for rj, s in dopo_di_me]
                fine_tarda = (f'MIN({",".join(tardi)})' if len(tardi) > 1 else tardi[0]) if tardi else fine_lavori
                margine = f'{self._nwd(f"$F{r}", fine_tarda)}-1'
            else:
                tardi = [f'$E{rj}+$H{rj}-{1 + s}' for rj, s in dopo_di_me]
                fine_tarda = (f'MIN({",".join(tardi)})' if len(tardi) > 1 else tardi[0]) if tardi else fine_lavori
                margine = f'{fine_tarda}-$F{r}'
            ws.cell(r, 8, f'=IF({incerta},"da definire",IFERROR({margine},"da definire"))')
        ultima_col = self.S0 + len(self.periodi) - 1
        barra = _mescola(c.ACC, 0.45)
        critica = _mescola(c.ACC, 0.85)
        zona = f'{L(self.S0)}{prima}:{L(ultima_col)}{ultima}'
        # la barra di una lavorazione col margine 0 (percorso critico) è più scura: la regola prima vince sull'altra
        ws.conditional_formatting.add(zona, FormulaRule(formula=[f'AND({L(self.S0)}{prima}<>"",$H{prima}=0)'],
                                                        fill=PatternFill('solid', fgColor=critica, bgColor=critica), stopIfTrue=True))
        ws.conditional_formatting.add(zona, FormulaRule(formula=[f'{L(self.S0)}{prima}<>""'], fill=PatternFill('solid', fgColor=barra, bgColor=barra)))
        self._critica = critica
        self._barra = barra
        filo = Side(style='thin', color=c.LINE2)
        # gli importi delle sole lavorazioni: fra la prima e l'ultima ci sono le fasce dei capitoli, col loro totale nella stessa colonna
        tratti = []
        for r in self.voci:
            if tratti and tratti[-1][1] == r - 1:
                tratti[-1][1] = r
            else:
                tratti.append([r, r])
        importi = ','.join(f'$G${a}:$G${b}' for a, b in tratti)
        senza_importo = '+'.join(definire(f'$G${a}:$G${b}') for a, b in tratti)

        def in_fondo(etichetta, formula, formato, colore):
            r = f.r
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=self.S0 - 1)
            e = ws.cell(r, 1, etichetta)
            e.font = f.font(8.5, False, c.INK2)
            e.alignment = Alignment(horizontal='right', vertical='center', indent=1)
            for k in range(len(self.periodi)):
                col = self.S0 + k
                cella = ws.cell(r, col, formula(L(col)))
                cella.font = f.font(8, False, colore)
                cella.number_format = formato
                cella.alignment = Alignment(horizontal='center', vertical='center', shrink_to_fit=True)
                cella.border = Border(left=filo)
            ws.row_dimensions[r].height = round(interlinea(f.corpo(9)) + 2 * 6, 1)
            segna_il_ruolo(ws, r, 'totale')
            f.r += 1
            return r

        etichetta = {'settimane': 'Lavori della settimana, €', 'mesi': 'Lavori del mese, €'}.get(self.scala, 'Lavori del periodo, €')
        # una lavorazione senza date o senza importo può cadere in ogni periodo: finché c'è, ogni somma è «da definire»
        incerte = f'COUNTIF($D${prima}:$G${ultima},"da definire")'
        rs = in_fondo(etichetta, lambda Lc: f'=IF({incerte}>0,"da definire",SUM({Lc}{prima}:{Lc}{ultima}))',
                      '#,##0;;"—"', c.INK)
        in_fondo('Avanzamento dei lavori', lambda Lc: f'=IFERROR(IF(COUNTIF(${L(self.S0)}{rs}:{Lc}{rs},"da definire")+{senza_importo}>0,'
                                                         f'"da definire",SUM(${L(self.S0)}{rs}:{Lc}{rs})/SUM({importi})),"")', '0%', c.INK2)
        tieni_con_la_successiva(ws, ultima, rs)
        for col in range(1, ultima_col + 1):
            ws.cell(rs, col).border = Border(top=Side(style='thin', color=c.LINE), left=filo if col >= self.S0 else None)
        f.spazio(10)
        tutte = f'IF(COUNTIF(F{prima}:F{ultima},"da definire")>0,"da definire",{{}})'
        if self.inizio:
            ini = self.inizio[0]
            r_lav = self.totale('Giorni lavorativi', '=' + tutte.format(self._nwd(ini, fine_lavori)), formato='0')
            r_fine = self.totale('Fine dei lavori', '=' + tutte.format(fine_lavori), formato='DD/MM/YYYY')
            r_nat = self.totale('Durata dei lavori, giorni naturali e consecutivi', '=' + tutte.format(f'{fine_lavori}-{ini}+1'), forte=True,
                                formato='0')
        else:
            r_lav = self.totale('Giorni lavorativi', '=' + tutte.format(fine_lavori), formato='0')
            r_fine = None
            # giorni naturali = giorni lavorativi × 7 ÷ giorni lavorativi alla settimana (skill cronoprogramma, «Il tempo»)
            r_nat = self.totale('Durata dei lavori, giorni naturali e consecutivi', f'=IFERROR(ROUNDUP(G{r_lav}*7/{self.settimana},0),"da definire")',
                                forte=True, formato='0')
        celle = {'{lavorativi}': f'G{r_lav}', '{naturali}': f'G{r_nat}', '{fine}': f'G{r_fine}' if r_fine else None}
        for etichetta, formula, formato in totali:
            if isinstance(formula, str):
                for segno, cella in celle.items():
                    if segno in formula:
                        if cella is None:
                            raise ValueError(f'{segno}: il cronoprogramma senza data d\'inizio non ha la fine dei lavori')
                        formula = formula.replace(segno, cella)
            self.totale(etichetta, formula, formato=formato)
        self._riquadro(f'=IF({senza_importo}>0,"da definire",SUM({importi}))')
        self._legenda()
        if nota:
            f.spazio(20)   # La nota non si attacca al riquadro del totale; 20 punti come le note degli altri fogli
            self._nota(nota)
        if firme:
            self._firme(firme, luogo_e_data)
        # ── l'impaginazione: A4 fino a 8 periodi, A3 fino a 15, oltre blocchi affiancati su A3 ──
        ws.freeze_panes = ws.cell(f.testata + 1, self.S0)
        ws.print_title_cols = f'A:{L(self.S0 - 1)}'
        ws.page_setup.orientation = 'landscape'
        periodi = len(self.periodi)
        if periodi <= PERIODI_IN_A3:
            ws.page_setup.paperSize = 9 if periodi <= PERIODI_IN_A4 else 8
            return
        ws.page_setup.paperSize = 8
        blocchi = math.ceil(periodi / PERIODI_IN_A3)
        per_blocco = math.ceil(periodi / blocchi)   # bilanciati: 20 mesi → 10 + 10, non 15 + 5
        for b in range(1, blocchi):
            ws.col_breaks.append(Break(id=self.S0 - 1 + b * per_blocco))
        # la scala fissa: il blocco più largo sta nella larghezza dell'A3, e le pagine hanno tutte lo stesso testo
        pt = lambda w: (w * 7 + 5) * 0.75
        fisse = sum(pt(f.colonne[i][1] * GRANDE) for i in range(self.S0 - 1))
        largo = fisse + per_blocco * pt(LARGHEZZA_DEL_PERIODO * GRANDE)
        utile = 1190.6 - 2 * MARGINI[0] * 72
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=False)
        ws.page_setup.fitToWidth = ws.page_setup.fitToHeight = None
        ws.page_setup.scale = max(10, min(100, math.floor(100 * utile / largo)))

    def totale(self, etichetta: str, valore, forte: bool = False, formato: str | None = None):
        """Una riga di totale nelle colonne della lavorazione: l'etichetta a destra fino a Fine, il valore sotto l'importo; forte: sulla
        fascia chiara."""
        from openpyxl.styles import Alignment
        ws, f, c = self.ws, self.f, self.c
        r = f.r
        tieni_con_la_successiva(ws, r - 1)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        e = ws.cell(r, 1, etichetta)
        e.font = f.font(9, False, c.INK2 if forte else c.INK)
        e.alignment = Alignment(vertical='center', horizontal='right', indent=1)
        v = ws.cell(r, 7, valore)
        v.font = f.font(9, False, c.INK2 if forte else c.INK)
        v.alignment = Alignment(vertical='center', horizontal='right', indent=1)
        v.number_format = formato or f.EURO
        if forte:
            for col in range(1, 8):   # La fascia finisce sotto l'importo, dove sta il numero, non sulla colonna vuota del margine
                ws.cell(r, col).fill = f.fondo(c.ACC_T)
        ws.row_dimensions[r].height = round(24 * GRANDE, 1)
        segna_il_ruolo(ws, r, 'totale')
        f.r += 1
        return r

    def _riquadro(self, valore):
        """Il riquadro del totale sotto la colonna dell'importo: l'etichetta su Inizio e Fine, la cifra nell'importo (come nel computo)."""
        from openpyxl.styles import Alignment
        ws, f, c = self.ws, self.f, self.c
        r = f.r
        tieni_con_la_successiva(ws, r - 1)
        for col in (5, 6, 7):
            ws.cell(r, col).fill = f.fondo(c.TOT)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        e = ws.cell(r, 5, 'Totale dei lavori')
        e.font = f.font(9.5, False, c.TOT_T)
        e.alignment = Alignment(horizontal='left', vertical='center', indent=1)
        v = ws.cell(r, 7, valore)
        v.font = f.font(10.5, True, c.TOT_T)
        v.alignment = Alignment(vertical='center', horizontal='right', indent=1, shrink_to_fit=True)   # un totale da milioni resta intero
        v.number_format = f.EURO
        ws.row_dimensions[r].height = round(36 * GRANDE, 1)
        segna_il_ruolo(ws, r, 'riquadro')
        f.r += 1
        return r

    def _firme(self, firmatari, luogo_e_data):
        """Le firme in fondo, come negli altri fogli (firme_in_fondo): sulla larghezza della pagina; con i blocchi di stampa sulle colonne
        della lavorazione, che stanno sulla prima pagina."""
        from openpyxl.utils import get_column_letter as L
        f = self.f
        f.r += 1
        n = self.S0 - 1 if len(self.periodi) > PERIODI_IN_A3 else self.S0 - 1 + len(self.periodi)
        larghezze = [self.ws.column_dimensions[L(k)].width or 8.43 for k in range(1, n + 1)]
        ultima = firme_in_fondo(self.ws, f.r, larghezze, [(x[0], x[1] if len(x) > 1 else None) for x in firmatari], luogo_e_data, f.font,
                                self.c.MUT, self.c.INK)
        f.r = ultima + 1

    def _legenda(self):
        """La legenda dei colori in testata, sulla riga dei dati e in linea con lei, sopra le colonne del tempo del primo
        blocco: «■ Percorso critico (margine 0)   ■ Con margine», piccola, coi quadratini dei due colori delle barre. Se le colonne del tempo
        sono poche va a capo e la riga dei dati si alza quanto serve; i dati restano nelle colonne della lavorazione."""
        from openpyxl.styles import Alignment
        from openpyxl.cell.rich_text import CellRichText, TextBlock
        from openpyxl.cell.text import InlineFont
        ws, f, c = self.ws, self.f, self.c
        r = 3 if ruolo_della_riga(ws, 3) == 'dati' else 2
        periodi = len(self.periodi)
        primo = periodi if periodi <= PERIODI_IN_A3 else math.ceil(periodi / math.ceil(periodi / PERIODI_IN_A3))
        da, a = self.S0, self.S0 - 1 + primo
        corpo = f.corpo(8.5)
        quadro = lambda colore: InlineFont(rFont=F, sz=corpo, color='FF' + colore)
        scritta = InlineFont(rFont=F, sz=corpo, color='FF' + c.MUT)
        testo = '■ Percorso critico (margine 0)     ■ Con margine'
        # con poche colonne del tempo la legenda prende posto anche dalle ultime colonne della lavorazione (Margine, Importo…), su una riga
        # sola; i dati restano a sinistra, nelle colonne che avanzano, e vanno a capo se serve
        while da > 4 and righe_del_testo(testo, f.larghezza_di(da, a), corpo, False, 0) > 1:
            da -= 1
        if r == 2:
            # senza dati la legenda sta sulla riga del titolo: il titolo resta nelle colonne a sinistra della legenda
            for m in list(ws.merged_cells.ranges):
                if m.min_row == 2:
                    ws.unmerge_cells(str(m))
            if da > 2:
                ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=da - 1)
            f._alza_il_titolo(da - 1)
        if da < self.S0 and r == 3:
            for m in list(ws.merged_cells.ranges):
                if m.min_row == 3:
                    ws.unmerge_cells(str(m))
            ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=da - 1)
            righe = righe_del_testo(ws.cell(3, 1).value, f.larghezza_di(1, da - 1), corpo, False, 7)
            ws.row_dimensions[3].height = round(righe * interlinea(corpo) + 14, 1)
        cella = ws.cell(r, da)
        cella.value = CellRichText([TextBlock(quadro(self._critica), '■'), TextBlock(scritta, ' Percorso critico (margine 0)     '),
                                    TextBlock(quadro(self._barra), '■'), TextBlock(scritta, ' Con margine')])
        cella.font = f.font(8.5, False, c.MUT)
        cella.alignment = Alignment(horizontal='right', vertical='top', wrap_text=True)
        if a > da:
            ws.merge_cells(start_row=r, start_column=da, end_row=r, end_column=a)
        n = righe_del_testo(testo, f.larghezza_di(da, a), corpo, False, 0)
        ws.row_dimensions[r].height = max(ws.row_dimensions[r].height or 0, round(n * interlinea(corpo) + 14, 1))
        # nell'editor non si scrive: è la legenda dei colori, la scrive il pezzo
        from openpyxl.utils import get_column_letter
        blocca(ws, f'{get_column_letter(da)}{r}')
        return r

    def _nota(self, testo):
        """La nota sotto il totale, nelle colonne della lavorazione (A:G): resta sulla prima pagina di ogni blocco."""
        from openpyxl.styles import Alignment
        ws, f, c = self.ws, self.f, self.c
        r = f.r
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=self.S0 - 1)
        cella = ws.cell(r, 1, testo)
        cella.font = f.font(8, False, c.MUT)
        cella.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True, indent=1)
        n = righe_del_testo(testo, f.larghezza_di(1, self.S0 - 1), f.corpo(8), False, 7)
        ws.row_dimensions[r].height = round(n * interlinea(f.corpo(8)) + 10, 1)
        segna_il_ruolo(ws, r, 'nota')
        f.r += 1
        return r



# ── la misura del testo e il controllo del testo tagliato ───────────────────

_cache: dict = {}


def _carattere(grassetto: bool = False):
    """Liberation Sans (le misure di Arial, il carattere con cui il server stampa); senza, DejaVu Sans, un filo più largo: verso sicuro."""
    from PIL import ImageFont
    k = grassetto
    if k not in _cache:
        nomi = (['LiberationSans-Bold.ttf', 'Arial Bold.ttf', 'arialbd.ttf', 'DejaVuSans-Bold.ttf'] if grassetto
                else ['LiberationSans-Regular.ttf', 'Arial.ttf', 'arial.ttf', 'DejaVuSans.ttf'])
        trovato = None
        for radice in ('/usr/share/fonts', '/usr/local/share/fonts', os.path.expanduser('~/.fonts'), '/Library/Fonts'):
            for dirpath, _, files in os.walk(radice):
                for nome in nomi:
                    if nome in files:
                        trovato = os.path.join(dirpath, nome)
                        break
                if trovato:
                    break
            if trovato:
                break
        _cache[k] = ImageFont.truetype(trovato, size=2048) if trovato else None   # grande e poi in scala: il corpo non si arrotonda
    return _cache[k]


def _lunghezza(testo: str, corpo: float, grassetto: bool) -> float:
    """La lunghezza in pixel a 96 dpi (×4)."""
    f = _carattere(grassetto)
    if f is None:
        return len(testo) * corpo * 96 / 72 * 4 * (0.62 if grassetto else 0.58)
    return f.getlength(testo) / 2048 * corpo * 96 / 72 * 4


ARIA = 20         # i punti d'aria sopra e sotto il testo di una voce, fino alla riga di separazione
STACCO = 7        # i punti fra la descrizione di una voce e la sua prima misura
PASSO = 4         # i punti fra il testo di una voce e la sua prima misura, e fra una misura e l'altra


def margine_a_destra(wb):
    """Il margine delle celle allineate a destra (intestazioni, numeri) come spazio nel formato («_0» per ogni rientro) invece del rientro:
    LibreOffice, che stampa i PDF, in certe celle di numeri ignora il rientro e le cifre finiscono più a destra della loro intestazione.
    Lo spazio nel formato lo rispettano Excel e LibreOffice allo stesso modo."""
    from openpyxl.styles import Alignment
    for ws in wb.worksheets:
        for riga in ws.iter_rows():
            for c in riga:
                a = c.alignment
                if a.horizontal != 'right' or not a.indent or c.value is None:
                    continue
                spazio = '_0' * int(a.indent)
                if isinstance(c.value, str) and not c.value.startswith('=') and a.wrap_text:
                    continue   # un testo che va a capo il rientro a destra lo tiene
                if isinstance(c.value, str) and not c.value.startswith('='):
                    c.number_format = '@' + spazio
                else:
                    f = '0' if c.number_format == 'General' else c.number_format
                    # con la sezione del testo: una formula che scrive «da definire» resta col suo margine come le cifre
                    c.number_format = (f'{f}{spazio};-{f}{spazio};{f}{spazio};@{spazio}' if ';' not in f and '@' not in f
                                       else f + spazio)
                c.alignment = Alignment(horizontal='right', vertical=a.vertical, wrap_text=a.wrap_text, indent=0, shrink_to_fit=a.shrink_to_fit)


_A_CAPO = re.compile(r'(?<=[A-Za-zÀ-ÿ0-9][-–])(?=[A-Za-zÀ-ÿ0-9])')   # LibreOffice va a capo anche dopo un trattino dentro la parola


_RIF = re.compile(r"(?<![A-Za-z0-9_.!$'])(\$?[A-Z]{1,3}\$?)(\d+)(?![\d(])")


def sposta_le_righe(valore, da: int):
    """Una formula con i riferimenti alle righe dalla `da` in giù spostati di una riga (fuori dai testi fra virgolette)."""
    if not (isinstance(valore, str) and valore.startswith('=')):
        return valore
    pezzi = valore.split('"')
    for k in range(0, len(pezzi), 2):
        pezzi[k] = _RIF.sub(lambda m: m.group(1) + str(int(m.group(2)) + (1 if int(m.group(2)) >= da else 0)), pezzi[k])
    return '"'.join(pezzi)


def righe_del_testo(testo, larghezza_colonna: float, corpo: float, grassetto: bool = False, rientro_px: float = 0, riserva: float = 0.995) -> int:
    """Quante righe occupa un testo a capo in una cella larga `larghezza_colonna`, come le stampa LibreOffice: la larghezza vera di ogni
    lettera (Liberation Sans, le misure di Arial), la larghezza utile della cella che usa LibreOffice (w × 7,37 − 1,8 pixel, meno il
    rientro: 10 pixel per livello) e gli a capo fra le parole e dopo un trattino. Tarata il 25/11 su 840 testi stampati: 0 tagliati,
    il 98% con le righe esatte, gli altri con una riga in più; lo 0,5% di riserva toglie i casi al filo, dove si taglierebbe."""
    utile = (larghezza_colonna * riserva * 7.37 - 1.8 - rientro_px) * 4
    spazio = _lunghezza(' ', corpo, grassetto)
    n = 0
    for paragrafo in str(testo).split('\n'):
        n += 1
        riga = None
        for parola in paragrafo.split(' '):
            for k, pezzo in enumerate(_A_CAPO.split(parola)):
                lungo = _lunghezza(pezzo, corpo, grassetto)
                stacco = spazio if k == 0 else 0
                if riga is None:
                    riga = lungo
                elif riga + stacco + lungo <= utile:
                    riga += stacco + lungo
                else:
                    n += 1
                    riga = lungo
                while riga > utile > 0:   # una parola più lunga della cella va a capo dentro la parola (una cella senza spazio utile: niente)
                    n += 1
                    riga -= utile
    return n


PAROLA_AL_PIU = 40   # la colonna si allarga per una parola intera fino a questa larghezza (caratteri di Excel)


def larghezza_per_una_riga(parola: str, corpo: float, grassetto: bool = False, rientro_px: float = 0) -> float:
    """La larghezza di colonna più piccola (a decimi) in cui la parola sta su una riga intera, sia come la stampa LibreOffice (la
    misura di righe_del_testo, ma senza andare a capo dopo un trattino) sia come la mostra Excel (righe_in_excel, con RISERVA_EXCEL)."""
    lo = _lunghezza(parola, corpo, grassetto) / 4
    w_lo = (lo + 1.8 + rientro_px) / 7.37 / 0.995
    ppem = max(1, round(corpo * 96 / 72))
    fe = _carattere_excel(grassetto, ppem)
    ex = fe.getlength(parola) if fe is not None else len(parola) * ppem * (0.62 if grassetto else 0.58)
    w_ex = (ex / RISERVA_EXCEL + 5 + rientro_px - 0.5) / 7
    return math.ceil(max(w_lo, w_ex) * 10 + 1) / 10


def interlinea(corpo: float) -> float:
    """L'altezza di una riga di testo in punti: Liberation Sans e Arial hanno ascendente + discendente = 1,117 em, più un filo."""
    return corpo * 1.15


# ── Excel va a capo prima di LibreOffice ────────────────────────────────────
# Il PDF lo stampa LibreOffice, e le righe sono misurate su di lui (righe_del_testo). Excel su Windows disegna Arial con le lettere
# arrotondate al pixel e un corpo arrotondato al pixel: le righe sono un filo più larghe e un testo lungo va a capo prima (
# «non ci possiamo permettere di tagliare su Excel la riga che non mostra tutta la descrizione lunga»). Il file tiene quindi
# l'altezza più alta delle due, e il PDF torna a quella di LibreOffice: le righe che in stampa sono più basse stanno nei nomi nascosti
# `Plintify_InStampa_meno_<decimi di punto>` del foglio, che l'uscita del PDF legge. Così in
# Excel il testo non si taglia mai e il PDF non ha righe vuote in più.
NOME_IN_STAMPA = 'Plintify_InStampa_meno_'
RISERVA_EXCEL = 0.94   # la stima non è tarata su Excel vero, ed Excel per Mac va a capo un po' diversamente da Windows (aperto sul
# Mac il 25/11): 6% di margine, verso sicuro. Il prezzo è una riga d'aria in più in Excel, mai nel PDF; mai il testo tagliato.
_cache_excel: dict = {}


def _carattere_excel(grassetto: bool, ppem: int):
    from PIL import ImageFont
    k = (grassetto, ppem)
    if k not in _cache_excel:
        base = _carattere(grassetto)
        _cache_excel[k] = ImageFont.truetype(base.path, size=ppem, layout_engine=ImageFont.Layout.BASIC) if base is not None else None
    return _cache_excel[k]


def righe_in_excel(testo, larghezza_colonna: float, corpo: float, grassetto: bool = False, livelli: float = 0) -> int:
    """Quante righe occupa il testo in Excel su Windows: il corpo arrotondato al pixel (96 dpi), le lettere al pixel, la colonna in
    pixel come la calcola Excel (w × 7 + ½), 5 pixel di margine, 10 per livello di rientro, e RISERVA_EXCEL."""
    ppem = max(1, round(corpo * 96 / 72))
    f = _carattere_excel(grassetto, ppem)
    lunghezza = (lambda t: f.getlength(t)) if f is not None else (lambda t: len(t) * ppem * (0.62 if grassetto else 0.58))
    utile = (int(larghezza_colonna * 7 + 0.5) - 5 - 10 * livelli) * RISERVA_EXCEL
    spazio = lunghezza(' ')
    n = 0
    for paragrafo in str(testo).split('\n'):
        n += 1
        riga = None
        for parola in paragrafo.split(' '):
            for k, pezzo in enumerate(_A_CAPO.split(parola)):
                lungo = lunghezza(pezzo)
                stacco = spazio if k == 0 else 0
                if riga is None:
                    riga = lungo
                elif riga + stacco + lungo <= utile:
                    riga += stacco + lungo
                else:
                    n += 1
                    riga = lungo
                while riga > utile > 0:
                    n += 1
                    riga -= utile
    return n


def interlinea_in_excel(corpo: float) -> float:
    """L'altezza di una riga di testo in Excel, in punti: la riga di Arial (1,15 em) arrotondata per eccesso al pixel."""
    return math.ceil(round(corpo * 96 / 72) * 1.15) * 0.75


def _celle_a_capo(ws):
    """Le celle con testo a capo dei fogli, con la loro larghezza: (cella, larghezza in unità di colonna)."""
    from openpyxl.utils import get_column_letter
    unite = {(m.min_row, m.min_col): m for m in ws.merged_cells.ranges}
    coperte = {(r, c) for m in ws.merged_cells.ranges for r in range(m.min_row, m.max_row + 1) for c in range(m.min_col, m.max_col + 1)
               if (r, c) != (m.min_row, m.min_col)}
    for row in ws.iter_rows():
        for c in row:
            if c.value is None or (c.row, c.column) in coperte or not c.alignment.wrap_text or c.alignment.text_rotation:
                continue
            testo = str(c.value)
            if testo.startswith('=') or not testo.strip():
                continue
            m = unite.get((c.row, c.column))
            if m and m.max_row > m.min_row:
                continue
            ultima = m.max_col if m else c.column
            larghezza = sum(0 if ws.column_dimensions[get_column_letter(k)].hidden else (ws.column_dimensions[get_column_letter(k)].width or 8.43)
                            for k in range(c.column, ultima + 1))
            yield c, testo, larghezza


def _in_piu_per_excel(c, testo, larghezza) -> float:
    """I punti che il testo della cella chiede in più in Excel rispetto a LibreOffice (0 se nessuno)."""
    corpo = c.font.sz or 11
    grassetto = bool(c.font.b)
    livelli = c.alignment.indent or 0
    n_lo = righe_del_testo(testo, larghezza, corpo, grassetto, livelli * 10)
    n_ex = righe_in_excel(testo, larghezza, corpo, grassetto, livelli)
    in_piu = n_ex * interlinea_in_excel(corpo) - n_lo * interlinea(corpo)
    # con le stesse righe la differenza è la riga di Excel un filo più alta (mezzo punto per riga): la prende l'aria della cella
    return max(0.0, in_piu) if n_ex > n_lo or in_piu > 3 else 0.0


def _righe_in_stampa(ws) -> dict:
    """Le righe già alzate per Excel, dai nomi nascosti del foglio: {riga: punti in meno in stampa}."""
    fatte = {}
    for nome, dn in list(ws.defined_names.items()):
        if nome.startswith(NOME_IN_STAMPA):
            meno = int(nome[len(NOME_IN_STAMPA):]) / 10
            for pezzo in str(dn.attr_text).split(','):
                rif = pezzo.split('!')[-1].replace('$', '')
                if ':' in rif:
                    a, b = rif.split(':')
                    a, b = re.sub(r'[A-Z]', '', a), re.sub(r'[A-Z]', '', b)
                    for r in range(int(a), int(b) + 1):
                        fatte[r] = meno
    return fatte


_NUM_RIF = re.compile(r"(?:'((?:[^']|'')+)'|([A-Za-z_][\w.]*))?(!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?(?![\w(])")
_NUM_FUNZIONI = {'SUM': 'somma_', 'ROUND': 'arrotonda_', 'ABS': 'abs', 'MAX': 'massimo_', 'MIN': 'minimo_'}


def _valori_dei_numeri(wb):
    """I valori numerici delle celle, con le formule semplici calcolate (riferimenti, + - * /, SUM, ROUND, ABS, MAX, MIN, anche fra
    fogli): servono a sapere quanto è largo un numero prima che Excel o LibreOffice lo calcolino. Una formula con altro (IF, testi…)
    resta senza valore. Torna una funzione (foglio, cella) -> numero o None."""
    from openpyxl.utils import column_index_from_string, get_column_letter
    memo: dict = {}
    in_corso: set = set()

    def piatti(xs):
        for x in xs:
            if isinstance(x, list):
                yield from piatti(x)
            else:
                yield x

    def numeri(xs):
        return [x for x in piatti(xs) if isinstance(x, (int, float)) and not isinstance(x, bool)]

    def somma_(*xs):
        return sum(numeri(xs))

    def massimo_(*xs):
        n = numeri(xs)
        return max(n) if n else 0

    def minimo_(*xs):
        n = numeri(xs)
        return min(n) if n else 0

    def arrotonda_(x, k=0):
        return round(x, int(k))

    def valore(foglio, cella):
        k = (foglio, cella)
        if k in memo:
            return memo[k]
        if k in in_corso or foglio not in wb.sheetnames:
            return None
        in_corso.add(k)
        try:
            v = wb[foglio][cella].value
            if isinstance(v, str) and v.startswith('='):
                v = calcola(foglio, v[1:])
            elif not isinstance(v, (int, float)) or isinstance(v, bool):
                v = None if v is not None else 0
        finally:
            in_corso.discard(k)
        memo[k] = v
        return v

    def calcola(foglio, f):
        if '"' in f or '{' in f:
            return None
        pezzi = []
        pos = 0
        for m in _NUM_RIF.finditer(f):
            sheet = (m.group(1) or '').replace("''", "'") or m.group(2)
            if m.group(2) and not m.group(3):
                continue   # un nome senza «!»: una funzione o un nome, lo giudica il controllo sotto
            pezzi.append(f[pos:m.start()])
            dove = sheet if m.group(3) else foglio
            a = m.group(4) + m.group(5)
            if m.group(6):
                c1, c2 = column_index_from_string(m.group(4)), column_index_from_string(m.group(6))
                r1, r2 = int(m.group(5)), int(m.group(7))
                if (c2 - c1 + 1) * (r2 - r1 + 1) > 20000:
                    return None
                celle = [f'{get_column_letter(c)}{r}' for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]
                pezzi.append('[' + ','.join(f'v({dove!r},{x!r})' for x in celle) + ']')
            else:
                pezzi.append(f'v({dove!r},{a!r})')
            pos = m.end()
        pezzi.append(f[pos:])
        espr = ''.join(pezzi)
        for nome, py in _NUM_FUNZIONI.items():
            espr = re.sub(r'\b' + nome + r'\(', py + '(', espr)
        resto = re.sub(r"v\('(?:[^'\\]|\\.)*','[A-Z]+\d+'\)", '', espr)
        if re.search(r'[A-Za-z]', re.sub(r'\b(?:' + '|'.join(_NUM_FUNZIONI.values()) + r')\(', '(', resto)) or '^' in espr or '&' in espr:
            return None
        try:
            r = eval(espr.replace('%', '/100'), {'__builtins__': {}}, {'v': valore, 'somma_': somma_, 'arrotonda_': arrotonda_,
                                                                    'abs': abs, 'massimo_': massimo_, 'minimo_': minimo_})
        except Exception:
            return None
        return r if isinstance(r, (int, float)) and not isinstance(r, bool) else None

    return valore


def _numero_come_si_legge(v: float, formato: str) -> str | None:
    """Il numero come lo scrive il formato (in italiano: punto per le migliaia, virgola per i decimali), per misurarne la larghezza; None
    per un formato che non si sa leggere (date, ore, testo)."""
    f = (formato or 'General').split(';')[0]
    if f == 'General':
        t = ('%.10g' % v)
        return t.replace('.', ',')
    if any(x in f.lower() for x in ('d', 'm', 'y', 'h', 's')) and not any(x in f for x in ('€', '"')):
        return None
    pulito = re.sub(r'"[^"]*"', lambda m: m.group(0)[1:-1], f)
    pulito = re.sub(r'_.', '\x01', pulito)   # «_0» è lo spazio di una cifra, fuori dal numero
    num = re.search(r'[#0][#0,.]*', pulito)
    if not num:
        return None
    corpo = num.group(0)
    # Le cifre decimali: gli «0» sempre, i «#» solo quando il numero le ha («#,##0.00####» scrive 190 come «190,00» e 1,125 come
    # «1,125»), come Excel. Contarli tutti allargava la colonna per cifre che non si scrivono (SAL, 28/11).
    decimale = corpo.split('.')[1] if '.' in corpo else ''
    obbligate, facoltative = decimale.count('0'), decimale.count('#')
    perc = '%' in re.sub(r'"[^"]*"', '', f)   # «0.00" %"» è un simbolo scritto, non una percentuale
    x = abs(v) * (100 if perc else 1)
    scritte = f'{x:.{obbligate + facoltative}f}'.rstrip('0').split('.')
    decimali = max(obbligate, len(scritte[1]) if len(scritte) > 1 else 0)
    t = f'{x:,.{decimali}f}' if ',' in corpo.split('.')[0] else f'{x:.{decimali}f}'
    t = t.replace(',', '\x00').replace('.', ',').replace('\x00', '.')
    return (('-' if v < 0 else '') + pulito[:num.start()].replace('-', '') + t + pulito[num.end():]).replace('\x01', '0')


def numeri_che_stanno(wb):
    """Allarga le colonne dove un numero non ci sta (Excel e il PDF lo scriverebbero «###»): un importo, una misura o un totale grandi
    che il modello scrive in una colonna pensata per numeri più corti (ripasso 27/11). Misura il numero come lo scrive il suo formato,
    con il suo carattere, come Excel (w × 7 + ½ pixel, 5 di margine, 10 per rientro, e RISERVA_EXCEL). Le celle unite non le tocca."""
    from openpyxl.utils import get_column_letter
    valore = _valori_dei_numeri(wb)
    for ws in wb.worksheets:
        unite = set()
        for m in ws.merged_cells.ranges:
            if m.max_col > m.min_col:
                for r in range(m.min_row, m.max_row + 1):
                    for c in range(m.min_col, m.max_col + 1):
                        unite.add((r, c))
        serve: dict = {}
        for riga in ws.iter_rows():
            for c in riga:
                if c.value is None or (c.row, c.column) in unite:
                    continue
                if not (isinstance(c.value, (int, float)) or (isinstance(c.value, str) and c.value.startswith('='))):
                    continue
                v = valore(ws.title, c.coordinate)
                if v is None:
                    continue
                t = _numero_come_si_legge(v, c.number_format)
                if not t:
                    continue
                sz = (c.font.sz if c.font is not None and c.font.sz else 11)
                ppem = max(1, round(sz * 96 / 72))
                fe = _carattere_excel(bool(c.font is not None and c.font.b), ppem)
                px = fe.getlength(t) if fe is not None else len(t) * ppem * 0.6
                rientro = (c.alignment.indent or 0) if c.alignment is not None else 0
                w = (px / RISERVA_EXCEL + 5 + 10 * rientro + 2) / 7
                serve[c.column] = max(serve.get(c.column, 0), w)
        for col, w in serve.items():
            d = ws.column_dimensions[get_column_letter(col)]
            if (d.width or 8.43) < w:
                d.width = round(w + 0.05, 1)


RIGHE_DELLA_TABELLA = ('voce', 'misura', 'dato', 'gruppo')
ETICHETTA_AL_PIU = 8   # un testo con spazi fino a questi caratteri è un'etichetta corta («a corpo», «SAL n. 2», «N. 3»)


def _e_un_numero(v) -> bool:
    import numbers
    return isinstance(v, numbers.Number) and not isinstance(v, bool)   # anche i Decimal con cui sal.py e nuovi_prezzi.py fanno i conti


def _e_una_data(c) -> bool:
    import datetime
    if isinstance(c.value, (datetime.date, datetime.datetime)):
        return True
    f = (c.number_format or '').lower()
    return _e_un_numero(c.value) and ('yy' in f or 'dd' in f) and '#' not in f


_RIMANDO = re.compile(r"^=(T\()?(?:'([^']+)'|([A-Za-z0-9_]+))!\$?([A-Z]{1,3})\$?(\d+)(?(1)\))$")


def _cosa_scrive(ws, c, giro=0):
    """Cosa mostra una cella per allinearla: 'numero', 'testo' (col valore) o None se non si sa. Una formula che riporta un'altra cella
    («='Prezzi elementari'!B5», «=T(...)») mostra ciò che mostra quella; un'altra formula è un numero se il formato è di numeri."""
    v = c.value
    if _e_una_data(c) or _e_un_numero(v):
        return ('numero', v)
    if not isinstance(v, str):
        return None
    if not v.startswith('='):
        return ('testo', v)
    m = _RIMANDO.match(v)
    if m and giro < 3:
        nome = m.group(2) or m.group(3)
        if nome in ws.parent.sheetnames:
            altro = ws.parent[nome]
            x = _cosa_scrive(altro, altro[m.group(4) + m.group(5)], giro + 1)
            if x is not None and not (m.group(1) and x[0] == 'numero'):
                return x
            return None
    f = c.number_format or ''
    return ('numero', v) if ('0' in f or '#' in f) and not m else None


def allinea_le_colonne(wb):
    """La stessa regola d'allineamento in ogni foglio di ogni skill (ripasso), colonna per colonna, guardando cosa c'è
    scritto nelle righe della tabella (voci, misure, dati, gruppi):
    - al centro le etichette corte: numero d'ordine, codice, unità di misura, lettere del quadro, «SAL n. 2», date. Un testo è
      un'etichetta se non ha spazi o se è lungo al più ETICHETTA_AL_PIU caratteri; una colonna di numeri resta al centro solo se chi
      scrive il foglio l'aveva già centrata (il numero d'ordine) o se sono date;
    - a destra i numeri che si leggono in colonna: quantità, misure, prezzi, importi, percentuali (anche con qualche «da definire»);
    - a sinistra i testi, anche brevi come «5 cm» quando nella colonna c'è un testo più lungo.
    L'intestazione della colonna prende lo stesso allineamento. Le celle unite su più colonne (descrizioni delle misure, firme,
    note, titoli dei capitoli) e le righe fuori dalla tabella tengono il loro. Un foglio senza ruoli (non scritto con lo stile) non si
    tocca. Se il nuovo rientro manda a capo un testo una volta in più, la riga si alza di quella riga."""
    from openpyxl.styles import Alignment
    for ws in wb.worksheets:
        ruoli = ws.__dict__.get('_plintify_ruoli')
        if not ruoli:
            continue
        tabella = sorted(set().union(*[ruoli.get(x, set()) for x in RIGHE_DELLA_TABELLA]))
        testate = sorted(ruoli.get('colonne', set()))
        if not tabella or not testate:
            continue
        unite = set()
        for m in ws.merged_cells.ranges:
            if m.max_col > m.min_col or m.max_row > m.min_row:
                for r in range(m.min_row, m.max_row + 1):
                    for k in range(m.min_col, m.max_col + 1):
                        unite.add((r, k))
        for k in range(1, ws.max_column + 1):
            celle = [ws.cell(r, k) for r in tabella if (r, k) not in unite and ws.cell(r, k).value not in (None, '')]
            if not celle:
                continue
            letti = [(c, _cosa_scrive(ws, c)) for c in celle]
            numeri = [c for c, x in letti if x is not None and x[0] == 'numero']
            testi = [(c, x[1]) for c, x in letti if x is not None and x[0] == 'testo']
            celle = [c for c, x in letti if x is not None]   # una formula che non si sa cosa scrive tiene il suo allineamento
            if not celle:
                continue
            if numeri and len(numeri) >= len(testi):
                if all(_e_una_data(c) for c in numeri):
                    verso = 'center'
                elif all(c.alignment is not None and c.alignment.horizontal == 'center' for c in numeri):
                    verso = 'center'
                else:
                    verso = 'right'
            else:
                etichetta = lambda t: not any(x.isspace() for x in t.strip()) or len(t.strip()) <= ETICHETTA_AL_PIU
                verso = 'center' if all(etichetta(str(t)) for c, t in testi) else 'left'
            rientro = 0 if verso == 'center' else 1
            for r in testate:
                if (r, k) not in unite:
                    celle.append(ws.cell(r, k))
            for c in celle:
                a = c.alignment
                if a.horizontal == verso:
                    continue
                prima = 10 * (a.indent or 0)
                c.alignment = Alignment(horizontal=verso, vertical=a.vertical, wrap_text=a.wrap_text, shrink_to_fit=a.shrink_to_fit,
                                        indent=rientro, text_rotation=a.text_rotation)
                v = c.value
                if isinstance(v, str) and not v.startswith('=') and a.wrap_text and 10 * rientro > prima:
                    from openpyxl.utils import get_column_letter
                    w = ws.column_dimensions[get_column_letter(k)].width or 8.43
                    corpo = c.font.sz if c.font is not None and c.font.sz else 11
                    grassetto = bool(c.font is not None and c.font.b)
                    in_piu = righe_del_testo(v, w, corpo, grassetto, 10 * rientro) - righe_del_testo(v, w, corpo, grassetto, prima)
                    if in_piu > 0 and ws.row_dimensions[c.row].height:
                        ws.row_dimensions[c.row].height = round(ws.row_dimensions[c.row].height + in_piu * interlinea(corpo), 1)


def codici_interi(wb):
    """Allarga la colonna dove una cella che è una parola sola (un codice come «VEN24-RU.01.03.a.bis», scritto da qualunque skill)
    andrebbe a capo dentro la parola, fino a PAROLA_AL_PIU: «il codice si deve leggere bene», su una riga. Le celle unite
    non le tocca."""
    from openpyxl.utils import get_column_letter
    for ws in wb.worksheets:
        unite = set()
        for m in ws.merged_cells.ranges:
            if m.max_col > m.min_col:
                for r in range(m.min_row, m.max_row + 1):
                    for c in range(m.min_col, m.max_col + 1):
                        unite.add((r, c))
        for riga in ws.iter_rows():
            for c in riga:
                v = c.value
                if not isinstance(v, str) or v.startswith('=') or (c.row, c.column) in unite:
                    continue
                v = v.strip()
                if not v or any(x.isspace() for x in v):
                    continue
                corpo = c.font.sz if c.font is not None and c.font.sz else 11
                a = c.alignment
                rientro = 10 * (a.indent or 0) if a is not None else 0
                serve = larghezza_per_una_riga(v, corpo, bool(c.font is not None and c.font.b), rientro)
                d = ws.column_dimensions[get_column_letter(c.column)]
                if (d.width or 8.43) < serve <= PAROLA_AL_PIU:
                    d.width = serve


def per_excel(wb):
    """Alza le righe che in Excel andrebbero a capo una o più volte in più che in LibreOffice, e scrive nei nomi nascosti di quanto
    tornano più basse nel PDF. Si chiama una volta prima di salvare (lo fanno NuovoExcel.salva e gli script degli skill); una riga già
    alzata non si alza di nuovo. Prima allarga le colonne dove un numero non ci starebbe (numeri_che_stanno) o un codice si
    spezzerebbe (codici_interi). Ancora prima allinea le colonne con la stessa regola in ogni foglio (allinea_le_colonne)."""
    allinea_le_colonne(wb)
    numeri_che_stanno(wb)
    codici_interi(wb)
    for ws in wb.worksheets:
        fatte = _righe_in_stampa(ws)
        in_piu: dict = {}
        for c, testo, larghezza in _celle_a_capo(ws):
            if c.row in fatte or ws.row_dimensions[c.row].height is None:
                continue
            p = _in_piu_per_excel(c, testo, larghezza)
            if p > 0.05:
                in_piu[c.row] = max(in_piu.get(c.row, 0), p)
        if not in_piu:
            continue
        for r, p in in_piu.items():
            p = round(p, 1)
            ws.row_dimensions[r].height = round(ws.row_dimensions[r].height + p, 1)
            fatte[r] = p
        for nome in [n for n in ws.defined_names if n.startswith(NOME_IN_STAMPA)]:
            del ws.defined_names[nome]
        gruppi: dict = {}
        for r, p in fatte.items():
            gruppi.setdefault(int(round(p * 10)), []).append(r)
        for decimi, righe in gruppi.items():
            _scrivi_il_nome(ws, f'{NOME_IN_STAMPA}{decimi}', righe)


ARIA_FRA_TESTI = 10 * 4   # l'aria minima, in quarti di pixel, fra un testo centrato e il bordo della sua colonna quando la colonna prima ha un testo


def controlla(percorso: str, sistema: bool = False) -> list[dict]:
    """Ogni cella con testo dei fogli visibili: il testo a capo che non sta nell'altezza della riga (tagliato in stampa e in Excel), il
    testo senza a capo che esce dalla cella su una cella piena, la parola più larga della sua colonna (si spezzerebbe a metà). Con
    `sistema` alza le righe basse e salva; il resto (colonna stretta, a capo mancante) lo decide chi scrive il file. In più, in ogni
    foglio, le formule senza un risultato scritto nel file (vuote nelle anteprime) e quelle che danno un errore."""
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
    wb = load_workbook(percorso, rich_text=True)   # con --sistema il file si risalva: i puntini colorati degli stati restano
    problemi = []
    misure = {ws.title: righe_del_ruolo(ws, 'misura') for ws in wb.worksheets}
    voci = {ws.title: righe_del_ruolo(ws, 'voce') for ws in wb.worksheets}
    for ws in wb.worksheets:
        if ws.sheet_state != 'visible':
            continue
        unite = {(m.min_row, m.min_col): m for m in ws.merged_cells.ranges}
        coperte = {(r, c) for m in ws.merged_cells.ranges for r in range(m.min_row, m.max_row + 1) for c in range(m.min_col, m.max_col + 1)
                   if (r, c) != (m.min_row, m.min_col)}
        alzate = {}
        for row in ws.iter_rows():
            for c in row:
                if not isinstance(c.value, str) or c.value.startswith('=') or (c.row, c.column) in coperte:
                    continue
                m = unite.get((c.row, c.column))
                if m and m.max_row > m.min_row:
                    continue
                ultima = m.max_col if m else c.column
                larghezza = sum((ws.column_dimensions[get_column_letter(k)].width or 8.43) for k in range(c.column, ultima + 1))
                corpo = c.font.sz or 11
                grassetto = bool(c.font.b)
                rientro = (c.alignment.indent or 0) * 10   # un livello di rientro: 10 px, misurato su LibreOffice (righe_del_testo)
                utile_px = (larghezza * 0.995 * 7.37 - 1.8 - rientro) * 4
                if (c.alignment.horizontal == 'center' and not m and c.column > 1 and (utile_px - _lunghezza(c.value, corpo, grassetto)) / 2 < ARIA_FRA_TESTI
                      and _lunghezza(c.value, corpo, grassetto) <= utile_px and isinstance(ws.cell(c.row, c.column - 1).value, str)
                      and ws.cell(c.row, c.column - 1).alignment.horizontal in (None, 'left', 'general')
                      and not ws.cell(c.row, c.column - 1).value.startswith('=')):
                    # Sta nella cella, ma arriva quasi al bordo: col testo della colonna prima, allineato a sinistra, in stampa si legge una
                    # frase sola («Quantità e prezzo dati a corpo»).
                    problemi.append({'foglio': ws.title, 'cella': c.coordinate, 'tipo': 'testo attaccato alla colonna prima', 'testo': c.value[:60],
                                     'rimedio': 'allarga la colonna di almeno %s: in stampa il testo si legge di seguito a quello della colonna prima'
                                                % (math.ceil((2 * ARIA_FRA_TESTI - (utile_px - _lunghezza(c.value, corpo, grassetto))) / 4 / 7.37 * 10) / 10)})
                if c.alignment.wrap_text:
                    for parola in c.value.split():
                        if _lunghezza(parola, corpo, grassetto) > utile_px:
                            problemi.append({'foglio': ws.title, 'cella': c.coordinate, 'tipo': 'parola più larga della colonna', 'testo': parola,
                                             'rimedio': 'allarga la colonna: la parola si spezzerebbe a metà'})
                    n = righe_del_testo(c.value, larghezza, corpo, grassetto, rientro)
                    # Una voce o una misura con una misura sotto sta a passo stretto (STACCO, PASSO): il testo è alto quanto serve e l'aria
                    # sta sotto l'ultima misura. Lì basta il margine del passo; altrove 8 punti (analisi del 28/11: i computi dei pezzi
                    # risultavano «tagliati» di 1-3 punti, in stampa giusti).
                    stretta = c.row + 1 in misure.get(ws.title, set()) and (c.row in misure[ws.title] or c.row in voci.get(ws.title, set()))
                    serve = round(n * interlinea(corpo) + (PASSO if stretta else 8), 1)
                    h = ws.row_dimensions[c.row].height or 15
                    if h + 0.5 < serve:
                        alzate[c.row] = max(alzate.get(c.row, 0), serve)
                        problemi.append({'foglio': ws.title, 'cella': c.coordinate, 'tipo': 'testo tagliato in altezza', 'righe': n,
                                         'altezza': h, 'serve': serve, 'rimedio': 'alza la riga (--sistema) o allarga la colonna'})
                elif _lunghezza(c.value, corpo, grassetto) > utile_px:
                    vicina = ws.cell(c.row, ultima + 1).value
                    if vicina not in (None, '') or c.alignment.horizontal in ('right', 'center'):
                        problemi.append({'foglio': ws.title, 'cella': c.coordinate, 'tipo': 'testo tagliato in larghezza', 'testo': c.value[:60],
                                         'rimedio': 'manda a capo (wrap_text) o allarga la colonna'})
        if sistema:
            for r, h in alzate.items():
                ws.row_dimensions[r].height = h
        else:
            fatte = _righe_in_stampa(ws)
            for c, testo, larghezza in _celle_a_capo(ws):
                p = _in_piu_per_excel(c, testo, larghezza)
                h = ws.row_dimensions[c.row].height or 15
                serve = round(righe_del_testo(testo, larghezza, c.font.sz or 11, bool(c.font.b), (c.alignment.indent or 0) * 10)
                              * interlinea(c.font.sz or 11) + 8 + p, 1)
                if p > 0.05 and c.row not in fatte and h + 0.5 < serve:
                    problemi.append({'foglio': ws.title, 'cella': c.coordinate, 'tipo': 'testo tagliato in Excel', 'altezza': h, 'serve': serve,
                                     'rimedio': 'alza la riga per Excel (--sistema): il PDF resta com\'è'})
    if sistema:
        per_excel(wb)
        wb.save(percorso)
        rimetti_il_pie(percorso)   # openpyxl ha riscritto il piè a modo suo: torna byte per byte quello di `scrivi_il_pie`
        ricalcola(percorso)   # openpyxl ha risalvato le formule senza valore; se non riesce lo dice l'elenco qui sotto
    for nome in piedi_cambiati(percorso):
        problemi.append({'foglio': nome, 'tipo': 'piè di pagina cambiato',
                         'rimedio': 'il file è stato risalvato con openpyxl e il piè (chi emette, pagina) non è più quello scritto da stile: '
                                    '`stile.py controlla <file> --sistema` lo rimette'})
    return problemi + formule_senza_valore(percorso)


# ── riga di comando ─────────────────────────────────────────────────────────

class NuovaPresentazione:
    """Una presentazione: diapositive 16:9 su una griglia fissa, come i Word. Arial, i colori del marchio, il logo sulla
    copertina e sulla chiusura; i riquadri con gli angoli arrotondati e nessuna ombra; il blu solo sugli accenti (la riga sopra il titolo
    della diapositiva, il filo di 1,5 punti della copertina, i trattini dei punti); i numeri grandi in inchiostro; le tabelle senza fili fra
    le colonne, con il filo leggero dei Word fra le righe del corpo e nessun filo sopra il totale. Il piè (`piede`, le parole a sinistra) e
    il numero «N / M» stanno su ogni diapositiva tranne la copertina e la chiusura. Serve python-pptx (la skill pptx)."""

    W, H, M = 12192000, 6858000, 640080   # 13,333 × 7,5 pollici; margini laterali di 0,7 pollici
    CORPO, TITOLO = 18, 28                # il testo non scende sotto i 14 punti, le note e il piè sotto gli 11
    ACCENTO = 19050                       # il filo blu della copertina e della chiusura: 1,5 punti
    RAGGIO = 109728                       # il raggio degli angoli dei riquadri: 0,12 pollici

    def __init__(self, marchio: 'Marchio', piede: str = ''):
        from pptx import Presentation
        self.m, self.c, self.piede = marchio, marchio.colori, piede
        self.p = Presentation()
        self.p.slide_width, self.p.slide_height = self.W, self.H
        self._numeri = []

    # ── i pezzi di base ──
    def _rgb(self, k: str):
        from pptx.dml.color import RGBColor
        return RGBColor.from_string(getattr(self.c, k, k))

    def _testo(self, s, x, y, w, h, righe, corpo=None, col='INK', gr=False, al='l', anc='t', spazio=6):
        """Un riquadro di testo senza margini; ogni riga è un testo o una tupla di pezzi (testo, colore, grassetto, corpo)."""
        from pptx.util import Pt
        from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
        tb = s.shapes.add_textbox(int(x), int(y), int(w), int(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = {'t': MSO_ANCHOR.TOP, 'm': MSO_ANCHOR.MIDDLE}[anc]
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        for i, r in enumerate(righe if isinstance(righe, list) else [righe]):
            par = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            par.alignment = {'l': PP_ALIGN.LEFT, 'r': PP_ALIGN.RIGHT, 'c': PP_ALIGN.CENTER}[al]
            par.space_after = Pt(spazio)
            for t, cc, g, k in (r if isinstance(r, tuple) else ((r, col, gr, corpo or self.CORPO),)):
                run = par.add_run()
                run.text = t
                run.font.name, run.font.size, run.font.bold = F, Pt(k), g
                run.font.color.rgb = self._rgb(cc)
        return tb

    def _riquadro(self, s, x, y, w, h, col, tondo=False):
        """Un rettangolo pieno, senza bordo e senza ombra (nemmeno quella del tema); `tondo`: angoli arrotondati di `RAGGIO`."""
        from lxml import etree
        from pptx.enum.shapes import MSO_SHAPE
        from pptx.oxml.ns import qn
        r = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if tondo else MSO_SHAPE.RECTANGLE, int(x), int(y), int(w), int(h))
        if tondo:
            r.adjustments[0] = min(.5, self.RAGGIO / min(w, h))
        r.fill.solid()
        r.fill.fore_color.rgb = self._rgb(col)
        r.line.fill.background()
        sp = r._element.spPr
        for e in sp.findall(qn('a:effectLst')):
            sp.remove(e)
        sp.append(etree.Element(qn('a:effectLst')))
        stile_del_tema = r._element.find(qn('p:style'))
        if stile_del_tema is not None:
            r._element.remove(stile_del_tema)
        return r

    def _nuova(self, fondo=None, numerata=True):
        s = self.p.slides.add_slide(self.p.slide_layouts[6])
        if fondo:
            self._riquadro(s, 0, 0, self.W, self.H, fondo)
        if numerata:
            W, H, M = self.W, self.H, self.M
            self._riquadro(s, M, H - 566928, W - 2 * M, EMU, 'LINE')
            self._testo(s, M, H - 457200, 7315200, 274320, self.piede, 10, 'MUT')
            self._numeri.append(self._testo(s, W - M - 1828800, H - 457200, 1828800, 274320, '', 10, 'MUT', al='r'))
        return s

    def _testa(self, s, titolo, sopra=None):
        y = 502920
        if sopra:
            self._testo(s, self.M, y, self.W - 2 * self.M, 274320, sopra.upper(), 11, 'ACC', True)
            y += 320040
        self._testo(s, self.M, y, self.W - 2 * self.M, 548640, titolo, self.TITOLO, 'INK2', True)

    def _logo(self, s):
        if self.m.logo:
            s.shapes.add_picture(self.m.logo, self.M, 548640, height=384048)

    # ── le diapositive ──
    def copertina(self, titolo: str, sotto: str, dati: list, tipo: str = 'Presentazione del progetto'):
        """Il logo, il tipo a destra, il filo blu, il titolo grande, la riga sotto e i dati [(etichetta, valore)] in un riquadro chiaro."""
        W, H, M = self.W, self.H, self.M
        s = self._nuova(numerata=False)
        self._logo(s)
        self._testo(s, W - M - 4572000, 603504, 4572000, 274320, tipo, 12, 'MUT', al='r')
        self._riquadro(s, M, 2331720, 822960, self.ACCENTO, 'ACC')
        self._testo(s, M, 2560320, 9601200, 1463040, titolo, 40, 'INK', True)
        self._testo(s, M, 3429000, 9601200, 548640, sotto, 22, 'INK2')
        if dati:
            self._riquadro(s, M - 274320, H - 1691640, W - 2 * M + 548640, 1417320, 'ACC_T', tondo=True)
            larga = (W - 2 * M) // len(dati)
            for i, (k, v) in enumerate(dati):
                self._testo(s, M + larga * i, H - 1097280, larga - 182880, 731520, [((k, 'MUT', False, 11),), ((v, 'INK', True, 16),)], spazio=2)

    def capitolo(self, numero: str, titolo: str, sotto: str | None = None):
        """La diapositiva che apre un capitolo, su fondo chiaro: il numero grande e il titolo."""
        s = self._nuova('ACC_T')
        self._testo(s, self.M, 2377440, 2194560, 1280160, numero, 72, 'INK', True)
        self._testo(s, self.M + 2194560, 2606040, 8229600, 822960, titolo, 34, 'INK', True)
        if sotto:
            self._testo(s, self.M + 2194560, 3337560, 8229600, 548640, sotto, 18, 'MUT')

    def punti(self, titolo: str, voci: list, foto: tuple | None = None, sopra: str | None = None, fonte: str | None = None):
        """Un titolo e i punti col trattino blu; `foto` (percorso, didascalia) a destra; `fonte` in grigio sotto."""
        W, M = self.W, self.M
        s = self._nuova()
        self._testa(s, titolo, sopra)
        larga = 5577840 if foto else W - 2 * M
        righe = [(('—  ', 'ACC', True, self.CORPO), (v, 'INK', False, self.CORPO)) for v in voci]
        self._testo(s, M, 1737360, larga, 3931920, righe, spazio=14)
        if foto:
            x = M + 6035040
            s.shapes.add_picture(foto[0], x, 1737360, width=W - M - x)
            self._testo(s, x, 5349240, W - M - x, 274320, foto[1], 11, 'MUT')
        if fonte:
            self._testo(s, M, 5806440, larga, 274320, fonte, 11, 'FAINT')

    def foto(self, titolo: str, foto: list, sopra: str | None = None):
        """Due foto affiancate [(percorso, didascalia)], numerate «Foto 1», «Foto 2» con la didascalia accanto."""
        s = self._nuova()
        self._testa(s, titolo, sopra)
        larga = (self.W - 2 * self.M - 365760) // 2
        for i, (f, d) in enumerate(foto):
            x = self.M + (larga + 365760) * i
            s.shapes.add_picture(f, x, 1737360, width=larga)
            self._testo(s, x, 1737360 + larga * 2 // 3 + 109728, larga, 365760, [((f'Foto {i + 1}  ', 'INK2', True, 12), (d, 'MUT', False, 12))])

    def numeri(self, titolo: str, cifre: list, sopra: str | None = None, fonte: str | None = None):
        """Da due a quattro numeri grandi [(numero, cosa dice)] in riquadri chiari arrotondati; il numero in inchiostro, non in blu."""
        s = self._nuova()
        self._testa(s, titolo, sopra)
        larga = (self.W - 2 * self.M - 274320 * (len(cifre) - 1)) // len(cifre)
        for i, (v, k) in enumerate(cifre):
            x = self.M + (larga + 274320) * i
            self._riquadro(s, x, 2011680, larga, 1874520, 'ACC_T', tondo=True)
            self._testo(s, x + 320040, 2331720, larga - 640080, 1828800, [((v, 'INK', True, 40),), ((k, 'INK2', False, 16),)], spazio=10)
        if fonte:
            self._testo(s, self.M, 4160520, self.W - 2 * self.M, 274320, fonte, 11, 'FAINT')

    def tabella(self, titolo: str, colonne: list, righe: list, totale: list, sopra: str | None = None, fonte: str | None = None):
        """Una tabella [(intestazione, frazione della larghezza, 'l'|'r'|'c')]: la testata e il totale su riquadri arrotondati, nessun filo
        fra le colonne, il filo leggero fra le righe del corpo e nessun filo sopra il totale."""
        from lxml import etree
        from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
        from pptx.oxml.ns import qn
        from pptx.util import Pt
        W, M = self.W, self.M
        s = self._nuova()
        self._testa(s, titolo, sopra)
        n, alta, y = len(righe) + 2, 457200, 1783080
        self._riquadro(s, M, y, W - 2 * M, alta, 'SOFT', tondo=True)
        self._riquadro(s, M, y + alta * (n - 1), W - 2 * M, alta, 'TOT', tondo=True)
        t = s.shapes.add_table(n, len(colonne), M, y, W - 2 * M, alta * n).table
        t._tbl.tblPr.set('bandRow', '0')
        t._tbl.tblPr.set('firstRow', '0')
        for j, (_, f, _a) in enumerate(colonne):
            t.columns[j].width = int((W - 2 * M) * f)

        def cella(i, j, v, col='INK', gr=False, corpo=16, filo=False):
            c = t.cell(i, j)
            c.fill.background()   # il fondo lo danno i riquadri arrotondati sotto la tabella
            c.margin_left = c.margin_right = 109728
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            par = c.text_frame.paragraphs[0]
            par.text = ''
            par.alignment = {'l': PP_ALIGN.LEFT, 'r': PP_ALIGN.RIGHT, 'c': PP_ALIGN.CENTER}[colonne[j][2]]
            run = par.add_run()
            run.text = v
            run.font.name, run.font.size, run.font.bold = F, Pt(corpo), gr
            run.font.color.rgb = self._rgb(col)
            tcPr = c._tc.get_or_add_tcPr()
            for k, lato in enumerate(('a:lnL', 'a:lnR', 'a:lnT', 'a:lnB')):
                for vecchio in tcPr.findall(qn(lato)):
                    tcPr.remove(vecchio)
                ln = etree.Element(qn(lato))
                tcPr.insert(k, ln)   # le linee prima del fondo, come vuole lo schema
                if lato == 'a:lnB' and filo:
                    ln.set('w', str(EMU))
                    colore = etree.SubElement(etree.SubElement(ln, qn('a:solidFill')), qn('a:srgbClr'))
                    colore.set('val', self.c.LINE)
                else:
                    ln.set('w', '0')
                    etree.SubElement(ln, qn('a:noFill'))

        for j, (h, _f, _a) in enumerate(colonne):
            cella(0, j, h, 'INK2', True, 13)
        for i, r in enumerate(righe, 1):
            for j, v in enumerate(r):
                cella(i, j, str(v), filo=i < len(righe))   # l'ultima riga prima del totale senza filo
        for j, v in enumerate(totale):
            cella(n - 1, j, str(v), 'INK', True)
        for r in t.rows:
            r.height = alta
        if fonte:
            self._testo(s, M, y + alta * n + 182880, W - 2 * M, 274320, fonte, 11, 'FAINT')

    def chiusura(self, titolo: str, chi: list):
        """L'ultima diapositiva: il logo, il filo blu, il titolo («Domande», «Grazie») e chi parla, coi recapiti."""
        s = self._nuova(numerata=False)
        self._logo(s)
        self._riquadro(s, self.M, 2331720, 822960, self.ACCENTO, 'ACC')
        self._testo(s, self.M, 2560320, 9144000, 822960, titolo, 34, 'INK', True)
        self._testo(s, self.M, 3429000, 9144000, 1828800, [((r, 'INK' if i == 0 else 'INK2', i == 0, 20 if i == 0 else 18),) for i, r in enumerate(chi)])

    def salva(self, percorso: str):
        """Scrive «N / M» nel piè (M conta anche la copertina e la chiusura) e salva."""
        tutte = len(self.p.slides)
        for n, s in enumerate(self.p.slides, 1):
            for b in self._numeri:
                if b.part is s.part:
                    b.text_frame.paragraphs[0].runs[0].text = f'{n} / {tutte}'
        self.p.save(percorso)


def _prova(cartella: str):
    """Un Word e un Excel d'esempio con il marchio della sessione (o quello di Plintify)."""
    os.makedirs(cartella, exist_ok=True)
    m = Marchio.dalle_carte()
    w = NuovoWord(m, 'Verbale di consegna dei lavori')
    w.titolo('Ristrutturazione del bagno', ['Via delle Rose 12, Fermo', 'Committente: Marco Bianchi', '23 novembre 2026'])
    w.sezione('1', 'Premesse')
    w.testo("L'anno duemilaventisei, il giorno 23 del mese di novembre, presso il cantiere di Via delle Rose 12, il direttore dei lavori "
            "e il rappresentante dell'impresa procedono alla consegna dei lavori.")
    w.sezione('2', 'Dati del contratto')
    w.campi([('Importo dei lavori', '12.250,00 €'), ('Durata', '21 giorni naturali e consecutivi'), ('Ultimazione', 'da concordare')], colonne=3)
    w.sezione('3', 'Lavorazioni')
    w.tabella([('Fase', .6, 'l'), ('Giorni', .15, 'r'), ('Importo €', .25, 'r')],
              [['Demolizioni', '3', '1.850,00'], ['Impianti', '5', '3.420,00'], ['Finiture', '7', '6.980,00']], box=('Totale', '12.250,00'))
    w.firme([('Il direttore dei lavori', 'Ing. Paolo Rossi'), ("Per l'impresa", 'Edil Sole Srl')], luogo='Fermo, 23 novembre 2026')
    w.salva(os.path.join(cartella, 'prova.docx'))
    x = NuovoExcel(m)
    f = x.foglio('Computo', 'Computo metrico estimativo', 'Ristrutturazione del bagno', ['Via delle Rose 12, Fermo', '23 novembre 2026'],
                 [('N.', 5, 'c'), ('Descrizione dei lavori', 48, 'l'), ('U.M.', 7, 'c'), ('Quantità', 10, 'r'), ('Prezzo €', 10, 'r'), ('Importo €', 13, 'r')])
    f.capitolo('01', 'Demolizioni')
    a = f.riga([1, 'Demolizione di pavimento in ceramica compreso il sottofondo fino a 6 cm di spessore, carico e trasporto a discarica', 'm²', 18.4, 14.2, f'=D{f.r}*E{f.r}'])
    b = f.riga([2, 'Rimozione di rivestimento in piastrelle, compreso il collante', 'm²', 24.6, 11.8, f'=D{f.r}*E{f.r}'])
    t = f.totale('Totale demolizioni', f'=F{a}+F{b}')
    f.riquadro('Totale dei lavori', f'=F{t}')
    x.salva(os.path.join(cartella, 'prova.xlsx'))
    print(os.path.join(cartella, 'prova.docx'))
    print(os.path.join(cartella, 'prova.xlsx'))


if __name__ == '__main__':
    if len(sys.argv) >= 3 and sys.argv[1] == 'controlla':
        esito = controlla(sys.argv[2], sistema='--sistema' in sys.argv)
        print(json.dumps(esito, ensure_ascii=False, indent=1) if esito else 'Nessun testo tagliato, ogni formula ha il suo valore.')
        sys.exit(1 if any(p['tipo'] != 'testo tagliato in altezza' or '--sistema' not in sys.argv for p in esito) else 0)
    elif len(sys.argv) >= 3 and sys.argv[1] == 'pdf':
        fatto = in_pdf(sys.argv[2], True if '--pdfa' in sys.argv else None)
        print(fatto or 'PDF non fatto: LibreOffice non c\'è o non ha convertito il file.')
        note = note_di_lavoro(sys.argv[2]) if fatto else []
        aperte = [n for n in note if not n.startswith('Fonte:')]
        if note:
            print(f'\nNel PDF non compaiono le {len(note)} note di lavoro del Word (i commenti): {len(note) - len(aperte)} fonti e '
                  f'{len(aperte)} punti aperti. Chi legge solo il PDF vede come deciso ciò che è ancora da confermare o da completare: '
                  "dillo all'utente nella consegna ed elenca i punti aperti.")
            for n in aperte:
                print(' - ' + n)
        sys.exit(0 if fatto else 1)
    elif len(sys.argv) >= 3 and sys.argv[1] == 'prova':
        _prova(sys.argv[2])
    else:
        print(__doc__)
        sys.exit(2)
