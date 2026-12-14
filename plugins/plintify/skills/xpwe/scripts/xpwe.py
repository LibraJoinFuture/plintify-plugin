#!/usr/bin/env python3
"""Legge e scrive il computo di PriMus in formato XPWE.

    python3 xpwe.py leggi <computo.xpwe>
    python3 xpwe.py scrivi <voci.jsonl> <uscita.xpwe> [--dati <dati.json>]
    python3 xpwe.py scrivi <voci.jsonl> <uscita.xpwe> --origine <computo.xpwe> [--dati <dati.json>]

`leggi` scrive, nella cartella in cui lo lanci, <nome>.voci.jsonl (una voce di computo per riga, con le sue righe di misura,
capitolo e categoria), <nome>.elenco.jsonl (una voce dell'elenco prezzi per riga, con la sua analisi se c'è) e <nome>.dati.json (i
dati generali del file), e stampa il riepilogo.
`scrivi` fa il contrario: da un file di voci nella stessa forma (e dai dati generali, con --dati) scrive il .xpwe, poi lo rilegge e
stampa lo stesso riepilogo. Con --origine parte dal file d'origine e ne cambia solo ciò che la tabella cambia (15/11:
«Modifica l'originale»): moduli, configurazione, WBS, analisi, voci di elenco non usate e id restano com'erano; --dati vi cambia i
dati generali campo per campo.

Il formato non ha specifiche pubbliche: la struttura è quella osservata su due file veri di PriMus (Carmiano 2024, BIM(f); Genola
2021, BIM 2(f)), promessa XPWE del 10/11. I calcoli li fa lo script, con Decimal: la quantità di una riga è il prodotto delle misure
scritte (anche un'espressione come «28*2») arrotondato ai decimali della configurazione del file, la quantità della voce la somma
delle righe, l'importo quantità × Prezzo1 al centesimo (diviso 100 per la voce a percentuale, il flag di PriMus), il totale la somma
degli importi. Solo libreria standard.
"""
import argparse
import ast
import copy
import datetime
import json
import os
import re
import sys
import xml.etree.ElementTree as ET
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation

CENTESIMO = Decimal('0.01')
TESTATA = '<?mso-application progid="PriMus.Document.XPWE"?>'
# Il bit di Flags che PriMus scrive sull'EPItem e sul VCItem della voce a percentuale (Genola: EPItem 165 e 447, VCItem 242, i soli
# con quel bit); 131072 è un altro bit (le 51 voci con analisi di Genola) e resta com'è.
PERCENTUALE = 134217728
# I decimali della quantità di una riga di misura che scrivi usa senza --origine, e la configurazione dei numeri che lo dice.
DECIMALI_RIGHE = 2
# I moduli che scrivi mette senza --origine, come nel file di Carmiano (PriMus BIM(f)): i valori predefiniti di PriMus.
MODULI = (('SpeseUtili', '-1'), ('SpeseGenerali', '14'), ('UtiliImpresa', '10'), ('OneriAccessoriSc', '0'), ('ConfQuantita', '11.3|1'))
# I tre livelli dei capitoli (sulla voce di elenco) e delle categorie (sulla voce di computo): campo della tabella, elemento della
# voce che porta l'id, lista e voce della lista in PweDGCapitoliCategorie.
CAPITOLI = (('supercapitolo', 'IDSpCap', 'PweDGSuperCapitoli', 'DGSuperCapitoliItem'),
            ('capitolo', 'IDCap', 'PweDGCapitoli', 'DGCapitoliItem'),
            ('subcapitolo', 'IDSbCap', 'PweDGSubCapitoli', 'DGSubCapitoliItem'))
CATEGORIE = (('supercategoria', 'IDSpCat', 'PweDGSuperCategorie', 'DGSuperCategorieItem'),
             ('categoria', 'IDCat', 'PweDGCategorie', 'DGCategorieItem'),
             ('subcategoria', 'IDSbCat', 'PweDGSubCategorie', 'DGSubCategorieItem'))
MISURE = (('parti_uguali', 'PartiUguali'), ('lunghezza', 'Lunghezza'), ('larghezza', 'Larghezza'), ('hpeso', 'HPeso'))
# I campi della voce di elenco che il calcolo non usa e che passano dal file alla tabella e ritornano: campo della tabella, elemento
# dell'EPItem e valore che scrivi mette quando la tabella non li ha (un computo nato da un .xlsx); None è la data di oggi.
CAMPI_ELENCO = (('descrizione_ridotta', 'DesRidotta', ''), ('incidenza_manodopera', 'IncMDO', '0'),
                ('incidenza_sicurezza', 'IncSIC', '0'), ('data', 'Data', None))
INCIDENZE = ('incidenza_manodopera', 'incidenza_sicurezza')
# I figli di PweDGDatiGenerali nei file veri, nel loro ordine, col valore che scrivi mette senza --dati.
DATI_GENERALI = (('PercPrezzi', '0'), ('Comune', ''), ('Provincia', ''), ('Oggetto', ''), ('Committente', ''), ('Impresa', ''),
                 ('ParteOpera', ''))
# Le chiavi che leggi scrive in <nome>.voci.jsonl, per la voce e per la riga di misura: scrivi non ne accetta altre (ciò che
# lo script non riconosce si dice, mai ignorato).
CHIAVI_VOCE = (('n', 'id', 'id_elenco', 'tariffa', 'descrizione', 'um', 'percentuale', 'prezzo', 'quantita', 'importo')
               + tuple(campo for campo, _, _ in CAMPI_ELENCO) + ('data_misura',)
               + tuple(campo for campo, _, _, _ in CAPITOLI + CATEGORIE) + ('righe',))
CHIAVI_RIGA = ('id', 'descrizione') + tuple(campo for campo, _ in MISURE) + ('quantita',)
# L'ordine dei figli di EPItem, VCItem e RGItem nei file veri (Genola; Carmiano senza CodiceWBSCAP): scrivi --origine mette al suo
# posto un elemento che il file d'origine non ha.
ORDINE_EP = ('TipoEP', 'Tariffa', 'Articolo', 'DesRidotta', 'DesEstesa', 'DesBreve', 'UnMisura', 'Prezzo1', 'Prezzo2', 'Prezzo3',
             'Prezzo4', 'Prezzo5', 'IDSpCap', 'IDCap', 'IDSbCap', 'CodiceWBSCAP', 'Flags', 'Data', 'AdrInternet', 'IncSIC', 'IncMDO',
             'IncMAT', 'IncATTR', 'TagBIM', 'PweEPAnalisi')
ORDINE_VC = ('IDEP', 'Quantita', 'DataMis', 'Flags', 'IDSpCat', 'IDCat', 'IDSbCat', 'CodiceWBS', 'PweVCMisure')
ORDINE_RG = ('IDVV', 'Descrizione', 'PartiUguali', 'Lunghezza', 'Larghezza', 'HPeso', 'Quantita', 'Flags')


class ErroreXpwe(Exception):
    pass


def numero(testo, dove):
    # PriMus scrive le migliaia con lo spazio («4 222.80»: nel file di Genola 11 quantità di righe di misura e 9 prezzi d'analisi).
    # Decimal legge anche «NaN», «sNaN» e «Infinity»: non sono numeri di un computo.
    try:
        valore = Decimal(testo.replace(' ', ''))
    except InvalidOperation:
        valore = None
    if valore is None or not valore.is_finite():
        raise ErroreXpwe('%s: «%s» non è un numero' % (dove, testo))
    return valore


def importo(quantita, prezzo, percentuale):
    """L'importo di una voce, al centesimo: quantità × prezzo; per la voce a percentuale quantità × prezzo / 100 (la voce
    SIC.SPCL di Genola, 100 % di 52.985,84, vale gli oneri della sicurezza della gara). La voce a percentuale la dice il campo, dal
    flag di PriMus, mai il testo dell'unità."""
    valore = quantita * prezzo / 100 if percentuale else quantita * prezzo
    return valore.quantize(CENTESIMO, rounding=ROUND_HALF_UP)


def scritto(d):
    """Un numero come lo scrive PriMus nella quantità della voce: senza zeri in coda («21780», «435.6»)."""
    t = format(d, 'f')
    return t.rstrip('0').rstrip('.') if '.' in t else t


def scritto_riga(d, decimali):
    """La quantità di una riga di misura coi decimali della configurazione, come la scrive PriMus («8730.00» con 2)."""
    return str(d.quantize(Decimal(1).scaleb(-decimali), rounding=ROUND_HALF_UP))


# ── Lettura ────────────────────────────────────────────────────────────────────────────────────────────────────────────

def _figlio(e, tag, dove):
    f = e.find(tag)
    if f is None:
        raise ErroreXpwe("%s: manca l'elemento %s" % (dove, tag))
    return f


def _testo(e, tag, dove):
    return (_figlio(e, tag, dove).text or '').strip()


def _dove(e):
    return '%s ID=%s' % (e.tag, e.get('ID'))


def _flags(e, dove):
    testo = _testo(e, 'Flags', dove)
    if not re.fullmatch(r'-?\d+', testo):
        raise ErroreXpwe('%s, Flags: «%s» non è un numero intero' % (dove, testo))
    return int(testo)


def _livelli(radice, schema):
    """Per ogni livello, le voci della sua lista per id, con la descrizione."""
    liste = {}
    for campo, _, lista, voce in schema:
        p = 'PweDatiGenerali/PweDGCapitoliCategorie/' + lista
        liste[campo] = {i.get('ID'): {'id': i.get('ID'), 'descrizione': _testo(i, 'DesSintetica', _dove(i)),
                                      'descrizione_estesa': _testo(i, 'DesEstesa', _dove(i))}
                        for i in _figlio(radice, p, 'PweDocumento')}
    return liste


def _livelli_della_voce(e, schema, liste):
    # Id 0: la voce non ha quel livello. Un id che non è nella sua lista è un errore, non un livello vuoto.
    livelli = {}
    for campo, el, lista, _ in schema:
        id_ = _testo(e, el, _dove(e))
        if id_ != '0' and id_ not in liste[campo]:
            raise ErroreXpwe('%s: %s %s non è fra gli id di %s (%s)' % (_dove(e), el, id_, lista, ', '.join(liste[campo]) or 'lista vuota'))
        livelli[campo] = None if id_ == '0' else liste[campo][id_]
    return livelli


def _radice(percorso):
    try:
        radice = ET.parse(percorso).getroot()
    except ET.ParseError as e:
        raise ErroreXpwe('%s: non è un XML leggibile (%s): il file è rovinato o troncato.' % (percorso, e))
    if radice.tag != 'PweDocumento':
        raise ErroreXpwe("%s: manca l'elemento PweDocumento (la radice è <%s>): non è un XPWE di PriMus." % (percorso, radice.tag))
    return radice


def _decimali_delle_righe(radice):
    """I decimali della quantità di una riga di misura: PweDGConfigNumeri/Quantita, «cifre.decimali|n» («11.2|0» a Carmiano, «10.2|1»
    a Genola). ConfQuantita di PweDGAnalisi riguarda le quantità delle analisi, non le righe."""
    testo = _testo(radice, 'PweDatiGenerali/PweDGConfigurazione/PweDGConfigNumeri/Quantita', 'PweDocumento')
    m = re.fullmatch(r'\d+\.(\d+)\|\d+', testo)
    if not m:
        raise ErroreXpwe('PweDGConfigNumeri/Quantita: «%s» non è nella forma di PriMus «cifre.decimali|n» («11.2|0»)' % testo)
    return int(m.group(1))


def _rimandi_della_riga(g):
    """IDVV e Flags di una riga di misura (RGItem) diversi da -2 e da 0, come «IDVV 2», per il riepilogo di scrivi --origine. Sono
    campi di PriMus il cui significato non è noto: nei file veri a disposizione (Carmiano, Genola, Cucunion: 1.269 righe) valgono
    sempre -2 e 0, anche nelle righe «vedi voce» di Carmiano (« (Vedi voce numero 1 [mq 21780])»), che portano la quantità della voce
    richiamata copiata in PartiUguali come numero fermo. leggi legge la riga come le altre, con la sua Quantita; scrivi --origine ne
    tocca solo Descrizione, misure e Quantita, e IDVV e Flags restano com'erano. Un campo assente vale -2 o 0."""
    rimandi = []
    for tag, nessuno in (('IDVV', -2), ('Flags', 0)):
        testo = (g.findtext(tag) or '').strip()
        if testo and not (re.fullmatch(r'-?\d+', testo) and int(testo) == nessuno):
            rimandi.append('%s %s' % (tag, testo))
    return rimandi


def leggi(percorso):
    """Le voci di computo e l'elenco prezzi di un .xpwe, come righe delle due tabelle, più la testata."""
    radice = _radice(percorso)
    decimali = _decimali_delle_righe(radice)
    capitoli = _livelli(radice, CAPITOLI)
    categorie = _livelli(radice, CATEGORIE)
    eps = _figlio(radice, 'PweMisurazioni/PweElencoPrezzi', 'PweDocumento').findall('EPItem')
    vcs = _figlio(radice, 'PweMisurazioni/PweVociComputo', 'PweDocumento').findall('VCItem')

    elenco, per_id = [], {}
    for e in eps:
        d = _dove(e)
        voce = {'id': e.get('ID'), 'tariffa': _testo(e, 'Tariffa', d), 'descrizione': _testo(e, 'DesEstesa', d),
                'um': _testo(e, 'UnMisura', d), 'percentuale': bool(_flags(e, d) & PERCENTUALE), 'prezzo': _testo(e, 'Prezzo1', d)}
        # Campi che il calcolo non usa: un file senza l'elemento si legge lo stesso, col campo vuoto (scrivi gli mette il suo valore).
        voce.update({campo: (e.findtext(el) or '').strip() for campo, el, _ in CAMPI_ELENCO})
        voce.update(_livelli_della_voce(e, CAPITOLI, capitoli))
        elenco.append(voce)
        per_id[voce['id']] = voce
    for e, voce in zip(eps, elenco):
        elementi = e.findall('PweEPAnalisi/PweEPAR/EPARItem')
        if elementi:
            voce['analisi'] = []
            for a in elementi:
                d = _dove(a)
                # IDEP -2: l'elemento non rimanda a una voce dell'elenco.
                rimando = per_id.get(_testo(a, 'IDEP', d))
                voce['analisi'].append({
                    'tipo': _testo(a, 'Tipo', d),
                    'voce_elenco': {k: rimando[k] for k in ('id', 'tariffa', 'descrizione')} if rimando else None,
                    'descrizione': _testo(a, 'Descrizione', d), 'um': _testo(a, 'Misura', d),
                    'quantita': _testo(a, 'Qt', d), 'prezzo': scritto(numero(_testo(a, 'Prezzo', d), d + ', Prezzo'))})

    voci = []
    for n, v in enumerate(vcs, start=1):
        d = _dove(v)
        idep = _testo(v, 'IDEP', d)
        if idep not in per_id:
            raise ErroreXpwe('%s: IDEP %s non è fra gli EPItem di PweElencoPrezzi' % (d, idep))
        ep = per_id[idep]
        quantita = numero(_testo(v, 'Quantita', d), d + ', Quantita')
        prezzo = numero(ep['prezzo'], 'EPItem ID=%s, Prezzo1' % idep)
        righe = []
        for g in _figlio(v, 'PweVCMisure', d).findall('RGItem'):
            dg = '%s, %s' % (d, _dove(g))
            riga = {'id': g.get('ID'), 'descrizione': _testo(g, 'Descrizione', dg)}
            for campo, el in MISURE:
                riga[campo] = _testo(g, el, dg)
            riga['quantita'] = scritto_riga(numero(_testo(g, 'Quantita', dg), dg + ', Quantita'), decimali)
            righe.append(riga)
        voce = {'n': n, 'id': v.get('ID'), 'id_elenco': idep, 'tariffa': ep['tariffa'], 'descrizione': ep['descrizione'],
                'um': ep['um'], 'percentuale': ep['percentuale'], 'prezzo': ep['prezzo'], 'quantita': scritto(quantita),
                'importo': str(importo(quantita, prezzo, ep['percentuale']))}
        voce.update({k: ep[k] for k, _, _ in CAMPI_ELENCO})
        voce['data_misura'] = (v.findtext('DataMis') or '').strip()
        voce.update({k: ep[k] for k, _, _, _ in CAPITOLI})
        voce.update(_livelli_della_voce(v, CATEGORIE, categorie))
        voce['righe'] = righe
        voci.append(voce)
    testata = {k: (radice.findtext(k) or '').strip() for k in ('Versione', 'SourceNome', 'SourceVersione')}
    generali = radice.find('PweDatiGenerali/PweDGProgetto/PweDGDatiGenerali')
    dati = {e.tag: (e.text or '').strip() for e in (generali if generali is not None else [])}
    return testata, voci, elenco, dati


def _diversa_da_zero(incidenza):
    """Per il riepilogo: un'incidenza vuota vale 0; un testo del file che non è un numero non è 0 (la lettura non si ferma: il
    calcolo non la usa, e scrivi la rifiuta con il suo errore)."""
    try:
        return numero(incidenza or '0', '') != 0
    except ErroreXpwe:
        return True


def riepilogo(percorso, testata, voci, elenco, dati):
    totale = sum(importo(numero(v['quantita'], 'voce %d, quantita' % v['n']), numero(v['prezzo'], 'voce %d, prezzo' % v['n']),
                         v['percentuale']) for v in voci)
    elementi = [a for e in elenco for a in e.get('analisi', [])]
    righe = ['%s: XPWE %s di %s' % (percorso, testata['Versione'], ' '.join(filter(None, (testata['SourceNome'], testata['SourceVersione'])))),
             'Voci di computo: %d, righe di misura: %d, importo totale: %s' % (
                 len(voci), sum(len(v['righe']) for v in voci), totale.quantize(CENTESIMO)),
             'Elenco prezzi: %d voci' % len(elenco) + (', %d con analisi (%d elementi)' % (
                 sum(1 for e in elenco if 'analisi' in e), len(elementi)) if elementi else ''),
             "Voci dell'elenco prezzi con l'incidenza della manodopera diversa da 0: %d" % sum(
                 1 for e in elenco if _diversa_da_zero(e['incidenza_manodopera']))]
    # Compilati: i dati generali con un valore diverso da quello che scrivi mette senza --dati.
    vuoti = dict(DATI_GENERALI)
    compilati = [k for k, testo in dati.items() if testo != vuoti.get(k, '')]
    righe.append('Dati generali: ' + ('compilati (%s)' % ', '.join(compilati) if compilati else 'vuoti'))
    base = os.path.splitext(os.path.basename(percorso))[0]
    for nome, tabella, cosa in (('voci', voci, 'Voci di computo, una per riga con le sue righe di misura'),
                                ('elenco', elenco, 'Elenco prezzi, una voce per riga')):
        uscita = os.path.abspath('%s.%s.jsonl' % (base, nome))
        with open(uscita, 'w', encoding='utf-8') as f:
            for r in tabella:
                f.write(json.dumps(r, ensure_ascii=False) + '\n')
        righe.append('%s: %s (%d righe)' % (cosa, uscita, len(tabella)))
    uscita = os.path.abspath('%s.dati.json' % base)
    with open(uscita, 'w', encoding='utf-8') as f:
        f.write(json.dumps(dati, ensure_ascii=False, indent=2) + '\n')
    righe.append('Dati generali, un campo per chiave: %s (%d campi)' % (uscita, len(dati)))
    righe.append('Importo = quantità × Prezzo1 (per la voce a percentuale, il flag di PriMus, quantità × Prezzo1 / 100), al centesimo; '
                 'totale = somma degli importi.')
    return '\n'.join(righe)


# ── Scrittura ──────────────────────────────────────────────────────────────────────────────────────────────────────────

def _sotto(padre, tag, testo=None, **attributi):
    e = ET.SubElement(padre, tag, attributi)
    if testo is not None:
        e.text = testo
    return e


def _campo(riga, campo):
    """Il valore di un campo della tabella come testo: un numero JSON vale come il suo testo, un campo che manca come vuoto."""
    v = riga.get(campo)
    return '' if v is None else str(v).strip()


def _chiave_del_livello(livello):
    return (_campo(livello, 'descrizione'), _campo(livello, 'descrizione_estesa'))


OPERAZIONI = {ast.Add: lambda a, b: a + b, ast.Sub: lambda a, b: a - b, ast.Mult: lambda a, b: a * b, ast.Div: lambda a, b: a / b}


def misura(testo, dove):
    """Il valore di una misura scritta: un numero o un'espressione con numeri, + - * /, parentesi e il meno unario, come le scrive
    PriMus (17 nelle parti uguali di Genola: «28*2», «13*2+25*2»). Un numero lo legge numero(), come prima delle espressioni
    («+2», «05»); il resto lo calcola ast, senza eval: ogni altro elemento è un errore."""
    try:
        return numero(testo, dove)
    except ErroreXpwe:
        pass
    sorgente = testo.replace(' ', '')  # le migliaia con lo spazio, come in numero()
    errore = ErroreXpwe("%s: «%s» non è un numero né un'espressione con numeri, + - * / e parentesi" % (dove, testo))
    try:
        albero = ast.parse(sorgente, mode='eval').body
    except SyntaxError:
        raise errore

    def valore(n):
        if isinstance(n, ast.Constant) and type(n.value) in (int, float):
            # Il numero com'è scritto, non il float di Python.
            return Decimal(ast.get_source_segment(sorgente, n))
        if isinstance(n, ast.BinOp) and type(n.op) in OPERAZIONI:
            return OPERAZIONI[type(n.op)](valore(n.left), valore(n.right))
        if isinstance(n, ast.UnaryOp) and isinstance(n.op, ast.USub):
            return -valore(n.operand)
        raise errore
    return valore(albero)


def quantita_della_riga(riga, dove, decimali):
    """Il prodotto delle misure scritte, arrotondato ai decimali della configurazione; una misura vuota non conta, una riga senza
    misure vale 0. Così sono le righe dei due file veri: 1.181 con misure in numeri e 17 con un'espressione, tutte uguali al prodotto
    arrotondato (61 di Genola lo sono), e 47 senza misure, a 0.00."""
    unita = Decimal(1).scaleb(-decimali)
    misure = [misura(_campo(riga, campo), '%s, %s' % (dove, campo)) for campo, _ in MISURE if _campo(riga, campo)]
    if not misure:
        return Decimal(0).quantize(unita)
    prodotto = Decimal(1)
    for m in misure:
        prodotto *= m
    return prodotto.quantize(unita, rounding=ROUND_HALF_UP)


def _nome(n, v):
    return 'voce %d (%s)' % (n, _campo(v, 'tariffa')) if _campo(v, 'tariffa') else 'voce %d' % n


def _controlla_tabella(voci):
    """Le chiavi della tabella sono quelle che leggi scrive: altrimenti un errore, prima di scrivere."""
    estranee = []
    for n, v in enumerate(voci, start=1):
        estranee += ['%s: chiave «%s»' % (_nome(n, v), k) for k in v if k not in CHIAVI_VOCE]
        for i, r in enumerate(v.get('righe') or [], start=1):
            estranee += ['%s, riga %d: chiave «%s»' % (_nome(n, v), i, k) for k in r if k not in CHIAVI_RIGA]
    if estranee:
        raise ErroreXpwe('chiavi che scrivi non conosce: %s. Le chiavi della voce sono quelle di <nome>.voci.jsonl: %s; quelle della '
                         'riga di misura: %s' % ('; '.join(estranee), ', '.join(CHIAVI_VOCE), ', '.join(CHIAVI_RIGA)))


def _controlla_percentuale(voci):
    """Ogni voce dice se è a percentuale, true o false: altrimenti un errore, prima di scrivere. scrivi --origine lo controlla sulle
    voci fuse col file, dove la voce che non lo scrive l'ha preso dalla sua voce di elenco."""
    senza = ['%d (%s)' % (n, _campo(v, 'tariffa')) for n, v in enumerate(voci, start=1) if 'percentuale' not in v]
    if senza:
        raise ErroreXpwe('manca il campo percentuale (true o false) nelle voci: %s' % ', '.join(senza))
    for n, v in enumerate(voci, start=1):
        if not isinstance(v['percentuale'], bool):
            raise ErroreXpwe('%s, percentuale: «%s» non è true o false' % (_nome(n, v), json.dumps(v['percentuale'], ensure_ascii=False)))


def _voce_controllata(n, v, decimali, oggi):
    """Prezzo, campi della voce di elenco e quantità delle righe di una voce della tabella, coi loro controlli."""
    dove = 'voce %d' % n
    prezzo = numero(_campo(v, 'prezzo'), dove + ', prezzo') if _campo(v, 'prezzo') else None
    for campo in INCIDENZE:
        if _campo(v, campo):
            numero(_campo(v, campo), '%s, %s' % (dove, campo))
    # Un campo che manca o è vuoto prende il valore di CAMPI_ELENCO (0, la data di oggi, testo vuoto), come il prezzo vuoto o
    # assente prende Prezzo1 0.
    propri = {el: _campo(v, campo) or (oggi if vuoto is None else vuoto) for campo, el, vuoto in CAMPI_ELENCO}
    quantita_righe = [quantita_della_riga(r, '%s, riga %d' % (dove, i), decimali) for i, r in enumerate(v.get('righe') or [], start=1)]
    return prezzo, propri, quantita_righe


def _flags_della_voce(v):
    return str(PERCENTUALE) if v['percentuale'] else '0'


def _livello_nuovo(lista, tag, id_, chiave):
    i = _sotto(lista, tag, ID=id_)
    for t, testo in (('DesSintetica', chiave[0]), ('DesEstesa', chiave[1]), ('DataInit', '30/12/1899'), ('Durata', '0'),
                     ('CodFase', ''), ('Percentuale', '0'), ('Codice', '')):
        _sotto(i, t, testo)


def _ep_nuovo(elenco, id_, v, prezzo, propri, capitoli):
    e = _sotto(elenco, 'EPItem', ID=id_)
    for tag, testo in (('TipoEP', '0'), ('Tariffa', _campo(v, 'tariffa')), ('Articolo', _campo(v, 'tariffa')),
                       ('DesRidotta', propri['DesRidotta']), ('DesEstesa', _campo(v, 'descrizione')), ('DesBreve', ''),
                       ('UnMisura', _campo(v, 'um')), ('Prezzo1', scritto(prezzo or Decimal(0))),
                       ('Prezzo2', '0'), ('Prezzo3', '0'), ('Prezzo4', '0'), ('Prezzo5', '0')):
        _sotto(e, tag, testo)
    for (_, el, _, _), id_livello in zip(CAPITOLI, capitoli):
        _sotto(e, el, id_livello)
    for tag, testo in (('Flags', _flags_della_voce(v)), ('Data', propri['Data']), ('AdrInternet', ''), ('IncSIC', propri['IncSIC']),
                       ('IncMDO', propri['IncMDO']), ('IncMAT', '0'), ('IncATTR', '0'), ('TagBIM', ''), ('PweEPAnalisi', None)):
        _sotto(e, tag, testo)
    return e


def _riga_nuova(misure, id_, r, q, decimali):
    g = _sotto(misure, 'RGItem', ID=id_)
    _sotto(g, 'IDVV', '-2')
    _sotto(g, 'Descrizione', _campo(r, 'descrizione'))
    for campo, el in MISURE:
        _sotto(g, el, _campo(r, campo))
    _sotto(g, 'Quantita', scritto_riga(q, decimali))
    _sotto(g, 'Flags', '0')
    return g


def _vc_nuovo(computo, id_, idep, v, quantita_righe, categorie, decimali, oggi):
    vc = _sotto(computo, 'VCItem', ID=id_)
    for tag, testo in (('IDEP', idep), ('Quantita', scritto(sum(quantita_righe, Decimal(0)))),
                       ('DataMis', _campo(v, 'data_misura') or oggi), ('Flags', _flags_della_voce(v))):
        _sotto(vc, tag, testo)
    for (_, el, _, _), id_livello in zip(CATEGORIE, categorie):
        _sotto(vc, el, id_livello)
    _sotto(vc, 'CodiceWBS', '')
    misure = _sotto(vc, 'PweVCMisure')
    for i, (r, q) in enumerate(zip(v.get('righe') or [], quantita_righe), start=2):
        _riga_nuova(misure, str(i), r, q, decimali)
    return vc


def scrivi(voci, uscita, dati=None):
    """Il .xpwe di una tabella di voci (la forma di <nome>.voci.jsonl): testata, dati generali (da `dati`, la forma di
    <nome>.dati.json, se c'è), capitoli e categorie, elenco prezzi (una voce per tariffa, descrizione, unità, prezzo, capitoli, campi
    di CAMPI_ELENCO e percentuale uguali) e voci di computo con le righe di misura. Gli id del VCItem, dell'EPItem e delle RGItem
    della tabella (`id`, `id_elenco`, `id` delle righe) qui non contano: rimandano a un file d'origine, e quel file lo riscrive
    scrivi_origine.
    Una voce senza prezzo (vuoto o assente) entra con Prezzo1 0: la funzione le restituisce, con tariffa, descrizione e
    quantità, per il riepilogo, insieme alle righe da aggiungere al riepilogo."""
    _controlla_tabella(voci)
    _controlla_percentuale(voci)
    oggi = datetime.date.today().strftime('%d/%m/%Y')
    radice = ET.Element('PweDocumento')
    # La testata dei file veri; SourceNome dice chi ha scritto il file.
    for tag, testo in (('CopyRight', 'Copyright ACCA software S.p.A.'), ('TipoDocumento', '1'), ('TipoFormato', 'XMLPwe'),
                       ('Versione', '5.04'), ('SourceVersione', ''), ('SourceNome', 'Plintify'),
                       ('FileNameDocumento', os.path.basename(uscita))):
        _sotto(radice, tag, testo)
    generali = _sotto(radice, 'PweDatiGenerali')
    generali_dg = _sotto(_sotto(generali, 'PweDGProgetto'), 'PweDGDatiGenerali')
    dati, noti = dati or {}, dict(DATI_GENERALI)
    for tag, vuoto in DATI_GENERALI:
        _sotto(generali_dg, tag, dati.get(tag, vuoto))
    # Un campo che i file veri non hanno resta, dopo quelli noti, nell'ordine di `dati`.
    for tag, testo in dati.items():
        if tag not in noti:
            _sotto(generali_dg, tag, testo)

    # Capitoli e categorie: una voce della lista per descrizione, con l'id nell'ordine in cui compare.
    liste = {}
    for campo, _, _, _ in CAPITOLI + CATEGORIE:
        liste[campo] = {}
        for v in voci:
            livello = v.get(campo)
            if livello:
                liste[campo].setdefault(_chiave_del_livello(livello), str(len(liste[campo]) + 1))
    cc = _sotto(generali, 'PweDGCapitoliCategorie')
    for campo, _, lista, voce in CAPITOLI + CATEGORIE:
        l = _sotto(cc, lista)
        for chiave, id_ in liste[campo].items():
            _livello_nuovo(l, voce, id_, chiave)

    def id_del_livello(v, campo):
        livello = v.get(campo)
        return liste[campo][_chiave_del_livello(livello)] if livello else '0'

    # I moduli e la configurazione dei numeri come nel file di Carmiano (PriMus BIM(f)): quantità delle righe con DECIMALI_RIGHE
    # decimali, prezzi con 2.
    analisi = _sotto(_sotto(generali, 'PweDGModuli'), 'PweDGAnalisi')
    for tag, testo in MODULI:
        _sotto(analisi, tag, testo)
    numeri = _sotto(_sotto(generali, 'PweDGConfigurazione'), 'PweDGConfigNumeri')
    for tag, testo in (('Divisa', 'eur'), ('ConversioniIN', 'lire'), ('FattoreConversione', '1936.27'), ('Cambio', '1'),
                       ('PartiUguali', '8.3|0'), ('Lunghezza', '9.3|0'), ('Larghezza', '9.3|0'), ('HPeso', '10.3|0'),
                       ('Quantita', '11.%d|0' % DECIMALI_RIGHE), ('Prezzi', '10.2|0'), ('PrezziTotale', '14.2|0'),
                       ('ConvPrezzi', '11.2|0'), ('ConvPrezziTotale', '15.2|0'), ('IncidenzaPercentuale', '7.4|0'),
                       ('Aliquote', '7.4|0')):
        _sotto(numeri, tag, testo)

    misurazioni = _sotto(radice, 'PweMisurazioni')
    elenco = _sotto(misurazioni, 'PweElencoPrezzi')
    computo = _sotto(misurazioni, 'PweVociComputo')
    # Gli id partono da dove partono nei due file veri: EPItem da 3, VCItem e RGItem da 2.
    ep_di, senza_prezzo = {}, []
    for n, v in enumerate(voci, start=1):
        prezzo, propri, quantita_righe = _voce_controllata(n, v, DECIMALI_RIGHE, oggi)
        capitoli = tuple(id_del_livello(v, campo) for campo, _, _, _ in CAPITOLI)
        chiave = (_campo(v, 'tariffa'), _campo(v, 'descrizione'), _campo(v, 'um'), scritto(prezzo or Decimal(0)), capitoli,
                  tuple(propri[el] for _, el, _ in CAMPI_ELENCO), v['percentuale'])
        if chiave not in ep_di:
            ep_di[chiave] = str(len(ep_di) + 3)
            _ep_nuovo(elenco, ep_di[chiave], v, prezzo, propri, capitoli)
        if prezzo is None:
            senza_prezzo.append((_campo(v, 'tariffa'), _campo(v, 'descrizione'), scritto(sum(quantita_righe, Decimal(0)))))
        _vc_nuovo(computo, str(n + 1), ep_di[chiave], v, quantita_righe,
                  tuple(id_del_livello(v, campo) for campo, _, _, _ in CATEGORIE), DECIMALI_RIGHE, oggi)
    with open(uscita, 'w', encoding='utf-8') as f:
        f.write(TESTATA + ET.tostring(radice, encoding='unicode'))
    moduli = dict(MODULI)
    return senza_prezzo, ["Spese generali (%s), utile d'impresa (%s) e configurazione dei numeri: i valori predefiniti di PriMus, non "
                          "quelli di un file." % (moduli['SpeseGenerali'], moduli['UtiliImpresa'])]


# ── Scrittura sul file d'origine ───────────────────────────────────────────────────────────────────────────────────────

def _testo_di(e, tag):
    return (e.findtext(tag) or '').strip()


def _imposta(padre, tag, testo, ordine):
    """Il testo di un figlio; se il file d'origine non ha l'elemento, lo crea al suo posto nell'ordine dei file veri."""
    e = padre.find(tag)
    if e is None:
        precedenti = ordine[:ordine.index(tag)]
        e = ET.Element(tag)
        padre.insert(max((i + 1 for i, c in enumerate(padre) if c.tag in precedenti), default=0), e)
    e.text = testo or None


def _imposta_se_diverso(padre, tag, testo, ordine):
    """Come _imposta, se il file d'origine non ha l'elemento o ha un altro testo; dice se l'ha cambiato."""
    if padre.find(tag) is None or _testo_di(padre, tag) != testo:
        _imposta(padre, tag, testo, ordine)
        return True
    return False


def _imposta_percentuale(e, percentuale, ordine):
    """Il bit della voce a percentuale in Flags, con gli altri bit com'erano."""
    flags = _flags(e, _dove(e))
    nuovi = flags | PERCENTUALE if percentuale else flags & ~PERCENTUALE
    if nuovi != flags:
        _imposta(e, 'Flags', str(nuovi), ordine)


def _oltre_il_massimo(ids, dove):
    numeri = []
    for i in ids:
        if not re.fullmatch(r'\d+', i or ''):
            raise ErroreXpwe('%s: l\'id «%s» non è un numero' % (dove, i))
        numeri.append(int(i))
    return str(max(numeri, default=0) + 1)


def _confrontabile(campo, testo):
    """Il valore di un campo di CAMPI_ELENCO da confrontare: un'incidenza è un numero («35» e «35.00» sono la stessa; vuota vale 0,
    come nel riepilogo), gli altri campi sono testo. Un'incidenza del file che non è un numero si confronta come testo (la lettura
    non la rifiuta; la tabella sì, con il suo errore)."""
    if campo in INCIDENZE:
        try:
            return numero(testo or '0', campo)
        except ErroreXpwe:
            pass
    return testo


def _misura_cambiata(vecchia, nuova, dove):
    """Se una misura della tabella cambia quella del file: cambia il valore, non il testo («970» e «970.000», «28*2» e «56» sono la
    stessa misura), come Prezzo1 e le incidenze. Il vuoto non è 0 (il vuoto non conta nel prodotto, lo 0 lo azzera); una misura del
    file che misura() non legge vale come cambiata. Quella della tabella l'ha già letta _voce_controllata."""
    if vecchia == nuova:
        return False
    if not vecchia or not nuova:
        return True
    try:
        return misura(vecchia, dove) != misura(nuova, dove)
    except ErroreXpwe:
        return True


def _contenuto_ep(e):
    """Ciò che la tabella dice di una voce di elenco, letto dall'EPItem: tariffa, descrizione, unità, prezzo, CAMPI_ELENCO, capitoli
    e percentuale."""
    return (_testo_di(e, 'Tariffa'), _testo_di(e, 'DesEstesa'), _testo_di(e, 'UnMisura'),
            numero(_testo_di(e, 'Prezzo1'), _dove(e) + ', Prezzo1'),
            tuple(_confrontabile(campo, _testo_di(e, el)) for campo, el, _ in CAMPI_ELENCO),
            tuple(_testo_di(e, el) for _, el, _, _ in CAPITOLI), bool(_flags(e, _dove(e)) & PERCENTUALE))


def scrivi_origine(voci, uscita, origine, dati=None):
    """Il .xpwe d'origine con i cambiamenti della tabella («Modifica l'originale»; come i campi sconosciuti di protobuf,
    il file si modifica e non si ricostruisce, così ciò che lo script non legge resta). Del VCItem (per `id`) cambiano IDEP, Quantita,
    righe di misura, DataMis, categorie e il bit della voce a percentuale. Le righe di misura si abbinano alle RGItem per `id`, come le
    voci ai VCItem: di una RGItem cambiano Descrizione e misure, e la Quantita si ricalcola solo se la tabella ne cambia le misure; una
    riga senza `id` è una RGItem nuova, una RGItem che la tabella non ha è tolta, e le righe vanno nell'ordine della tabella. La
    Quantita del VCItem si ricalcola solo se la tabella ne cambia, aggiunge o toglie righe, ed è la somma delle Quantita delle sue
    righe. Dell'EPItem (per `id_elenco`) cambiano tariffa, descrizione, unità,
    Prezzo1, CAMPI_ELENCO, capitoli e il bit della voce a percentuale, solo dove la tabella dice un'altra cosa. Una voce senza `id` è
    un VCItem nuovo, un VCItem che la tabella non ha è tolto dal computo (la sua voce di elenco resta); un EPItem si aggiorna se tutte
    le voci che lo usano dicono la stessa cosa, altrimenti la voce che dice un'altra cosa ha un EPItem nuovo, copia del suo. Gli id
    nuovi vanno oltre il massimo del file. `dati` (la forma di <nome>.dati.json) si applica sui dati generali del file campo per
    campo, come JSON Merge Patch (RFC 7396): una chiave assente lascia il campo com'è, una chiave che il file non ha si aggiunge (un
    campo dei file veri al suo posto, gli altri in fondo, come in scrivi). Restituisce le voci senza prezzo e le righe da aggiungere
    al riepilogo."""
    _controlla_tabella(voci)
    # Il file d'origine passa gli stessi controlli di leggi, coi suoi messaggi; le sue voci sono la base su cui si fonde la tabella.
    _, voci_del_file, elenco_del_file, _ = leggi(origine)
    radice = _radice(origine)
    oggi = datetime.date.today().strftime('%d/%m/%Y')
    decimali = _decimali_delle_righe(radice)
    elenco = radice.find('PweMisurazioni/PweElencoPrezzi')
    computo = radice.find('PweMisurazioni/PweVociComputo')
    ep_di = {e.get('ID'): e for e in elenco.findall('EPItem')}
    vc_di = {v.get('ID'): v for v in computo.findall('VCItem')}
    prima_ep = {i: ET.tostring(e) for i, e in ep_di.items()}
    prima_vc = {i: ET.tostring(v) for i, v in vc_di.items()}
    # Le righe con IDVV o Flags diversi da -2 e 0, com'erano: il riepilogo le nomina.
    rimandi = [(vc, g, ', '.join(r), ET.tostring(g)) for vc in vc_di.values() for g in vc.findall('PweVCMisure/RGItem')
               for r in (_rimandi_della_riga(g),) if r]

    usati = {}
    for n, v in enumerate(voci, start=1):
        id_, id_elenco = _campo(v, 'id'), _campo(v, 'id_elenco')
        if id_ and id_ not in vc_di:
            raise ErroreXpwe('%s: id %s non è fra i VCItem di %s' % (_nome(n, v), id_, origine))
        if id_ in usati:
            raise ErroreXpwe('%s: id %s è anche della voce %d' % (_nome(n, v), id_, usati[id_]))
        if id_:
            usati[id_] = n
        if id_elenco and id_elenco not in ep_di:
            raise ErroreXpwe('%s: id_elenco %s non è fra gli EPItem di %s' % (_nome(n, v), id_elenco, origine))
        # L'id di una riga è quello di una RGItem della sua voce (gli id delle RGItem ricominciano in ogni VCItem).
        ids_righe = [g.get('ID') for g in vc_di[id_].findall('PweVCMisure/RGItem')] if id_ else []
        righe_usate = {}
        for i, r in enumerate(v.get('righe') or [], start=1):
            id_riga = _campo(r, 'id')
            if not id_riga:
                continue
            if not id_:
                raise ErroreXpwe('%s, riga %d: id %s, ma la voce è nuova (senza id): le sue righe sono nuove, senza id'
                                 % (_nome(n, v), i, id_riga))
            if id_riga not in ids_righe:
                raise ErroreXpwe('%s, riga %d: id %s non è fra le RGItem del VCItem %s di %s' % (_nome(n, v), i, id_riga, id_, origine))
            if id_riga in righe_usate:
                raise ErroreXpwe('%s, riga %d: id %s è anche della riga %d' % (_nome(n, v), i, id_riga, righe_usate[id_riga]))
            righe_usate[id_riga] = i

    # Una chiave che la voce non scrive resta com'è nel file, come per --dati (JSON Merge Patch, RFC 7396): la voce si fonde sui
    # record di leggi, per fonte. Dal VCItem con lo stesso id: id_elenco, data_misura, categorie e righe; dall'EPItem della voce
    # (l'id_elenco della tabella, altrimenti quello del VCItem): tariffa, descrizione, unità, percentuale, prezzo, CAMPI_ELENCO e
    # capitoli. null e "" restano espliciti, i livelli si sostituiscono interi; una riga con id si fonde sulla riga del file con
    # quell'id. Una voce senza id né id_elenco resta com'è.
    vc_letti = {v['id']: v for v in voci_del_file}
    ep_letti = {e['id']: e for e in elenco_del_file}
    dal_vc = ('id_elenco', 'data_misura') + tuple(campo for campo, _, _, _ in CATEGORIE) + ('righe',)
    dall_ep = (('tariffa', 'descrizione', 'um', 'percentuale', 'prezzo') + tuple(campo for campo, _, _ in CAMPI_ELENCO)
               + tuple(campo for campo, _, _, _ in CAPITOLI))
    fuse = []
    for v in voci:
        letta = vc_letti.get(_campo(v, 'id'))
        ep_eff = _campo(v, 'id_elenco') or (letta['id_elenco'] if letta else '')
        base = {k: letta[k] for k in dal_vc} if letta else {}
        if ep_eff:
            base.update({k: ep_letti[ep_eff][k] for k in dall_ep})
        v = {**base, **v}
        if letta and isinstance(v.get('righe'), list):
            righe_lette = {r['id']: r for r in letta['righe']}
            v['righe'] = [{**righe_lette[_campo(r, 'id')], **r} if _campo(r, 'id') else r for r in v['righe']]
        fuse.append(v)
    voci = fuse
    # La voce che non dice percentuale l'ha presa dalla sua voce di elenco; resta da dirla a una voce senza id né id_elenco.
    _controlla_percentuale(voci)
    tolte = [(i, _testo_di(ep_di[vc.findtext('IDEP')], 'Tariffa')) for i, vc in vc_di.items() if i not in usati]

    # Capitoli e categorie: il livello della tabella è quello dell'origine col suo id se la descrizione è la stessa, altrimenti
    # quello con la stessa descrizione; se non c'è, si aggiunge alla lista d'origine con un id oltre il massimo.
    cc = radice.find('PweDatiGenerali/PweDGCapitoliCategorie')
    liste = {}
    for campo, _, lista, tag in CAPITOLI + CATEGORIE:
        l = cc.find(lista)
        liste[campo] = (l, tag, {i.get('ID'): (_testo_di(i, 'DesSintetica'), _testo_di(i, 'DesEstesa')) for i in l})

    def id_del_livello(v, campo):
        livello = v.get(campo)
        if not livello:
            return '0'
        l, tag, ids = liste[campo]
        chiave = _chiave_del_livello(livello)
        if ids.get(_campo(livello, 'id')) == chiave:
            return _campo(livello, 'id')
        for i, k in ids.items():
            if k == chiave:
                return i
        nuovo = _oltre_il_massimo(ids, l.tag)
        _livello_nuovo(l, tag, nuovo, chiave)
        ids[nuovo] = chiave
        return nuovo

    righe = []
    for n, v in enumerate(voci, start=1):
        prezzo, propri, quantita_righe = _voce_controllata(n, v, decimali, oggi)
        capitoli = tuple(id_del_livello(v, campo) for campo, _, _, _ in CAPITOLI)
        categorie = tuple(id_del_livello(v, campo) for campo, _, _, _ in CATEGORIE)
        contenuto = (_campo(v, 'tariffa'), _campo(v, 'descrizione'), _campo(v, 'um'), prezzo,
                     tuple(_confrontabile(campo, _campo(v, campo)) for campo, _, _ in CAMPI_ELENCO), capitoli, v['percentuale'])
        righe.append((v, prezzo, propri, quantita_righe, capitoli, categorie, contenuto))
    attuale = {i: _contenuto_ep(ep_di[i]) for i in {_campo(v, 'id_elenco') for v in voci} if i}
    contenuti = {}
    for v, *_, contenuto in righe:
        if _campo(v, 'id_elenco'):
            contenuti.setdefault(_campo(v, 'id_elenco'), set()).add(contenuto)

    analisi_cambiate, prezzi_cambiati, ep_nuovi = [], [], []

    def aggiorna_ep(e, v, prezzo, propri, capitoli):
        for tag, campo in (('Tariffa', 'tariffa'), ('DesEstesa', 'descrizione'), ('UnMisura', 'um')):
            _imposta_se_diverso(e, tag, _campo(v, campo), ORDINE_EP)
        vecchio = _testo_di(e, 'Prezzo1')
        if numero(vecchio, _dove(e) + ', Prezzo1') != (prezzo or Decimal(0)):
            _imposta(e, 'Prezzo1', scritto(prezzo or Decimal(0)), ORDINE_EP)
            cambio = (e.get('ID'), _campo(v, 'tariffa'), vecchio, _testo_di(e, 'Prezzo1'))
            if e.find('PweEPAnalisi/PweEPAR/EPARItem') is not None:
                analisi_cambiate.append(cambio)
            prezzi_cambiati.append(cambio)
        for campo, el, _ in CAMPI_ELENCO:
            if _confrontabile(campo, _testo_di(e, el)) != _confrontabile(campo, _campo(v, campo)):
                _imposta(e, el, propri[el], ORDINE_EP)
        for (_, el, _, _), id_livello in zip(CAPITOLI, capitoli):
            _imposta_se_diverso(e, el, id_livello, ORDINE_EP)
        _imposta_percentuale(e, v['percentuale'], ORDINE_EP)

    prossimo_ep = int(_oltre_il_massimo(ep_di, 'PweElencoPrezzi'))
    nuovi, aggiornati, ep_della_voce = {}, set(), []
    for v, prezzo, propri, quantita_righe, capitoli, categorie, contenuto in righe:
        id_elenco = _campo(v, 'id_elenco')
        if id_elenco and (len(contenuti[id_elenco]) == 1 or contenuto == attuale[id_elenco]):
            # Tutte le voci che usano l'EPItem dicono la stessa cosa (si aggiorna), o questa dice ciò che l'EPItem dice già.
            if contenuto != attuale[id_elenco] and id_elenco not in aggiornati:
                aggiorna_ep(ep_di[id_elenco], v, prezzo, propri, capitoli)
                aggiornati.add(id_elenco)
            ep_della_voce.append(id_elenco)
            continue
        if (id_elenco, contenuto) not in nuovi:
            id_ = str(prossimo_ep)
            prossimo_ep += 1
            if id_elenco:
                e = copy.deepcopy(ep_di[id_elenco])
                e.set('ID', id_)
                elenco.append(e)
                aggiorna_ep(e, v, prezzo, propri, capitoli)
            else:
                _ep_nuovo(elenco, id_, v, prezzo, propri, capitoli)
            nuovi[(id_elenco, contenuto)] = id_
            ep_nuovi.append((id_, _campo(v, 'tariffa')))
        ep_della_voce.append(nuovi[(id_elenco, contenuto)])

    prossimo_vc = int(_oltre_il_massimo(vc_di, 'PweVociComputo'))
    ordine, aggiunte = [], []
    for (v, prezzo, propri, quantita_righe, capitoli, categorie, contenuto), idep in zip(righe, ep_della_voce):
        if not _campo(v, 'id'):
            vc = _vc_nuovo(computo, str(prossimo_vc), idep, v, quantita_righe, categorie, decimali, oggi)
            aggiunte.append((str(prossimo_vc), _campo(v, 'tariffa')))
            prossimo_vc += 1
            ordine.append(vc)
            continue
        vc = vc_di[_campo(v, 'id')]
        _imposta_se_diverso(vc, 'IDEP', idep, ORDINE_VC)
        misure = _figlio(vc, 'PweVCMisure', _dove(vc))
        rg_di = {g.get('ID'): g for g in misure.findall('RGItem')}
        # La quantità di una riga è il prodotto delle misure solo se la tabella le scrive (riga nuova) o ne cambia il valore: una
        # RGItem di cui la tabella non cambia le misure resta com'è, con la sua Quantita anche quando non è il prodotto (leggi la
        # legge così) e col testo delle sue misure.
        righe_vc, quantita_vc, ricalcola = [], [], len(rg_di) != len(v.get('righe') or [])
        for r, q in zip(v.get('righe') or [], quantita_righe):
            if not _campo(r, 'id'):
                id_riga = _oltre_il_massimo([g.get('ID') for g in misure.findall('RGItem')] or ['1'], _dove(vc))
                righe_vc.append(_riga_nuova(misure, id_riga, r, q, decimali))
                quantita_vc.append(q)
                ricalcola = True
                continue
            g = rg_di[_campo(r, 'id')]
            _imposta_se_diverso(g, 'Descrizione', _campo(r, 'descrizione'), ORDINE_RG)
            misure_cambiate = [(el, _campo(r, campo)) for campo, el in MISURE
                               if _misura_cambiata(_testo_di(g, el), _campo(r, campo), '%s, %s, %s' % (_dove(vc), _dove(g), el))]
            for el, testo in misure_cambiate:
                _imposta(g, el, testo, ORDINE_RG)
            if misure_cambiate:
                ricalcola = True
                if numero(_testo_di(g, 'Quantita'), '%s, %s, Quantita' % (_dove(vc), _dove(g))) != q:
                    _imposta(g, 'Quantita', scritto_riga(q, decimali), ORDINE_RG)
            righe_vc.append(g)
            quantita_vc.append(numero(_testo_di(g, 'Quantita'), '%s, %s, Quantita' % (_dove(vc), _dove(g))))
        # Le righe nell'ordine della tabella; quelle che la tabella non ha escono dalla voce.
        for g in misure.findall('RGItem'):
            misure.remove(g)
        misure.extend(righe_vc)
        quantita = sum(quantita_vc, Decimal(0))
        if ricalcola and numero(_testo_di(vc, 'Quantita'), _dove(vc) + ', Quantita') != quantita:
            _imposta(vc, 'Quantita', scritto(quantita), ORDINE_VC)
        if _testo_di(vc, 'DataMis') != _campo(v, 'data_misura'):
            _imposta(vc, 'DataMis', _campo(v, 'data_misura') or oggi, ORDINE_VC)
        _imposta_percentuale(vc, v['percentuale'], ORDINE_VC)
        for (_, el, _, _), id_livello in zip(CATEGORIE, categorie):
            _imposta_se_diverso(vc, el, id_livello, ORDINE_VC)
        ordine.append(vc)
    # Le voci di computo nell'ordine della tabella; quelle che la tabella non ha escono dal computo.
    for vc in computo.findall('VCItem'):
        computo.remove(vc)
    computo.extend(ordine)
    senza_prezzo = [(_campo(v, 'tariffa'), _campo(v, 'descrizione'),
                     scritto(numero(_testo_di(vc, 'Quantita'), _dove(vc) + ', Quantita')))
                    for (v, prezzo, *_), vc in zip(righe, ordine) if prezzo is None]

    def cambiata(vc):
        """Un VCItem del file d'origine che la tabella ha cambiato: lui o la sua voce di elenco (una voce di elenco nuova cambia IDEP)."""
        idep = vc.findtext('IDEP')
        return ET.tostring(vc) != prima_vc[vc.get('ID')] or ET.tostring(ep_di[idep]) != prima_ep[idep]
    cambiate = [(vc.get('ID'), _campo(v, 'tariffa')) for (v, *_), vc in zip(righe, ordine) if vc.get('ID') in prima_vc and cambiata(vc)]
    righe_rimandi = [(vc.get('ID'), g.get('ID'), valore,
                      'tolta dalla tabella' if vc not in ordine or g not in list(vc.find('PweVCMisure'))
                      else 'cambiata dalla tabella' if ET.tostring(g) != prima else "la tabella non l'ha cambiata")
                     for vc, g, valore, prima in rimandi]
    # Le voci dell'elenco col prezzo cambiato che sono elementi dell'analisi di altre voci: l'elemento dell'analisi (EPARItem) ha il
    # suo Prezzo, e quell'analisi resta col prezzo di prima.
    in_analisi = {}
    for e in elenco.findall('EPItem'):
        for a in e.findall('PweEPAnalisi/PweEPAR/EPARItem'):
            in_analisi.setdefault(_testo_di(a, 'IDEP'), {})[e.get('ID')] = _testo_di(e, 'Tariffa')
    elementi_cambiati = [c + (', '.join('EPItem %s (%s)' % x for x in in_analisi[c[0]].items()),)
                         for c in prezzi_cambiati if c[0] in in_analisi]

    dati_cambiati = []
    if dati:
        # Un file senza dati generali li riceve dove li hanno i file veri: PweDGProgetto/PweDGDatiGenerali, primo di PweDatiGenerali.
        progetto = radice.find('PweDatiGenerali/PweDGProgetto')
        if progetto is None:
            progetto = ET.Element('PweDGProgetto')
            radice.find('PweDatiGenerali').insert(0, progetto)
        generali = progetto.find('PweDGDatiGenerali')
        if generali is None:
            generali = _sotto(progetto, 'PweDGDatiGenerali')
        noti = tuple(tag for tag, _ in DATI_GENERALI)
        altri = tuple(dict.fromkeys(c.tag for c in generali if c.tag not in noti))
        ordine_dg = noti + altri + tuple(tag for tag in dati if tag not in noti + altri)
        dati_cambiati = [tag for tag, testo in dati.items() if _imposta_se_diverso(generali, tag, testo, ordine_dg)]
    nome = radice.find('FileNameDocumento')
    if nome is not None:
        nome.text = os.path.basename(uscita)
    with open(uscita, 'w', encoding='utf-8') as f:
        f.write(TESTATA + ET.tostring(radice, encoding='unicode'))
    # Di ogni voce cambiata, quantità e importo prima e dopo come li dice leggi (<nome>.voci.jsonl), e le righe di misura del file
    # che una voce rimasta nel computo non ha più (`righe` è la lista intera della voce: una riga che la tabella non scrive esce).
    scritte = {v['id']: v for v in leggi(uscita)[1]}
    cambiate = [(i, tariffa, vc_letti[i]['quantita'], scritte[i]['quantita'], vc_letti[i]['importo'], scritte[i]['importo'])
                for i, tariffa in cambiate]
    righe_tolte = [(vc.get('ID'), r['id'], r['descrizione'], r['quantita']) for vc in ordine if vc.get('ID') in vc_letti
                   for presenti in ({g.get('ID') for g in vc.findall('PweVCMisure/RGItem')},)
                   for r in vc_letti[vc.get('ID')]['righe'] if r['id'] not in presenti]

    note = ["Dal file d'origine %s: voci di computo aggiunte %d, tolte %d, cambiate %d; voci dell'elenco prezzi nuove %d"
            % (os.path.abspath(origine), len(aggiunte), len(tolte), len(cambiate), len(ep_nuovi))]
    for titolo, formato, elementi in (('Voci aggiunte', '- VCItem %s | %s', aggiunte), ('Voci tolte', '- VCItem %s | %s', tolte),
                                      ('Voci cambiate', '- VCItem %s | %s | quantità da %s a %s | importo da %s a %s', cambiate),
                                      ('Righe di misura tolte', '- VCItem %s | RGItem %s | %s | quantità %s', righe_tolte),
                                      ("Voci dell'elenco prezzi nuove", '- EPItem %s | %s', ep_nuovi)):
        if elementi:
            note.append('%s: %d' % (titolo, len(elementi)))
            note += [formato % e for e in elementi]
    if dati_cambiati:
        note.append('Dati generali cambiati: %d' % len(dati_cambiati))
        note += ['- %s' % tag for tag in dati_cambiati]
    if analisi_cambiate:
        note.append("Prezzo cambiato su voci dell'elenco con analisi (l'analisi resta quella di prima): %d" % len(analisi_cambiate))
        note += ['- EPItem %s | %s | Prezzo1 da %s a %s' % a for a in analisi_cambiate]
    if elementi_cambiati:
        note.append("Prezzo cambiato su voci dell'elenco che sono elementi dell'analisi di altre voci (quelle analisi restano con il "
                    "prezzo di prima): %d" % len(elementi_cambiati))
        note += ["- EPItem %s | %s | Prezzo1 da %s a %s | nell'analisi di %s" % a for a in elementi_cambiati]
    if righe_rimandi:
        note.append("Righe di misura con IDVV diverso da -2 o Flags diverso da 0 (campi di PriMus il cui significato non è noto: lo "
                    "script li lascia com'erano): %d" % len(righe_rimandi))
        note += ['- VCItem %s | RGItem %s | %s | %s' % r for r in righe_rimandi]
    return senza_prezzo, note


def _leggi_tabella(percorso):
    voci = []
    with open(percorso, encoding='utf-8') as f:
        for n, riga in enumerate(f, start=1):
            if riga.strip():
                try:
                    voci.append(json.loads(riga))
                except json.JSONDecodeError as e:
                    raise ErroreXpwe('%s, riga %d: non è JSON (%s)' % (percorso, n, e))
    return voci


def _leggi_dati(percorso):
    """I dati generali per scrivi: un oggetto JSON con un testo per campo, la forma di <nome>.dati.json."""
    errore = '%s: non è un oggetto JSON di testi (nome del campo → testo), la forma di <nome>.dati.json' % percorso
    with open(percorso, encoding='utf-8') as f:
        try:
            dati = json.load(f)
        except json.JSONDecodeError as e:
            raise ErroreXpwe('%s (%s)' % (errore, e))
    if not isinstance(dati, dict) or not all(isinstance(t, str) for t in dati.values()):
        raise ErroreXpwe(errore)
    return dati


def main(argv=None):
    ap = argparse.ArgumentParser(prog='xpwe.py', description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest='comando', required=True)
    le = sub.add_parser('leggi')
    le.add_argument('xpwe')
    sc = sub.add_parser('scrivi')
    sc.add_argument('voci')
    sc.add_argument('uscita')
    sc.add_argument('--dati')
    sc.add_argument('--origine')
    a = ap.parse_args(argv)
    try:
        senza_prezzo, note = [], []
        if a.comando == 'scrivi':
            voci = _leggi_tabella(a.voci)
            dati = _leggi_dati(a.dati) if a.dati else None
            if a.origine:
                senza_prezzo, note = scrivi_origine(voci, a.uscita, a.origine, dati)
            else:
                senza_prezzo, note = scrivi(voci, a.uscita, dati)
            print('Scritto: %s' % os.path.abspath(a.uscita))
            percorso = a.uscita
        else:
            percorso = a.xpwe
        print(riepilogo(percorso, *leggi(percorso)))
        for riga in note:
            print(riga)
        if senza_prezzo:
            print('Voci senza prezzo, scritte con Prezzo1 0: %d' % len(senza_prezzo))
            for voce in senza_prezzo:
                print('- %s | %s | quantità %s' % voce)
    except ErroreXpwe as e:
        print('Non letto: %s' % e)
        return 1
    return 0


if __name__ == '__main__':
    sys.exit(main())
