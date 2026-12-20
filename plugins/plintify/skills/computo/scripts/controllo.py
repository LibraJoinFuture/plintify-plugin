"""Controlla che il file di lavoro del controllo delle regole sia completo, e stampa le regole non rispettate.

Uso: python3 controllo.py lavoro/controllo.md

Le regole sono quelle di controllo.md, nella cartella della skill (le righe con il numero in grassetto, per esempio **P2.5**).
Il file di lavoro ha una tabella con tre colonne, Regola | Esito | Prova, una riga per regola. L'esito comincia con
«rispettata», «non rispettata:» o «non si applica:»; dopo i due punti, il perché. La prova non è vuota.

Lo script dice le regole senza riga, le righe doppie, quelle con un esito non valido o senza prova, e le regole che il file
nomina e la lista non ha; poi stampa le righe non rispettate, da riportare nel messaggio di consegna. Esce con 1 se il
controllo è incompleto, con 0 se è completo (anche con regole non rispettate). Controlla che il controllo ci sia per intero,
non che gli esiti siano giusti.
"""
import os
import re
import sys

QUI = os.path.dirname(os.path.abspath(__file__))
LISTA = os.path.normpath(os.path.join(QUI, '..', 'controllo.md'))

_REGOLA = re.compile(r'\*\*((?:S|P\d\.)\d+)\*\*')
_RIGA = re.compile(r'^\s*\|\s*((?:S|P\d\.)\d+)\s*\|(.*)\|\s*$')


def regole(testo):
    """I numeri delle regole della lista, nell'ordine in cui la lista li scrive."""
    visti = []
    for numero in _REGOLA.findall(testo):
        if numero not in visti:
            visti.append(numero)
    return visti


def esito(testo):
    """('rispettata' | 'non rispettata' | 'non si applica' | None, il perché)."""
    t = testo.strip()
    basso = t.lower()
    if basso.startswith('non rispettata'):
        perche = t[len('non rispettata'):].lstrip(' :').strip()
        return ('non rispettata', perche) if t[len('non rispettata'):].lstrip().startswith(':') and perche else (None, '')
    if basso.startswith('non si applica'):
        perche = t[len('non si applica'):].lstrip(' :').strip()
        return ('non si applica', perche) if t[len('non si applica'):].lstrip().startswith(':') and perche else (None, '')
    if basso.startswith('rispettata'):
        return ('rispettata', t[len('rispettata'):].lstrip(' :').strip())
    return (None, '')


def controlla(lista, lavoro):
    """(problemi, non_rispettate): i problemi sono frasi; le non rispettate sono (regola, perché, prova)."""
    attese = regole(lista)
    righe = {}
    problemi = []
    for n, riga in enumerate(lavoro.splitlines(), 1):
        m = _RIGA.match(riga)
        if not m:
            continue
        numero, resto = m.group(1), m.group(2)
        celle = [c.strip() for c in resto.split('|')]
        if len(celle) < 2:
            problemi.append('riga %d, %s: servono le colonne Esito e Prova' % (n, numero))
            continue
        if numero in righe:
            problemi.append('riga %d, %s: la regola ha già una riga (riga %d)' % (n, numero, righe[numero][0]))
            continue
        righe[numero] = (n, celle[0], ' | '.join(celle[1:]).strip())
    for numero in attese:
        if numero not in righe:
            problemi.append('%s: manca la riga' % numero)
    non_rispettate = []
    for numero, (n, testo_esito, prova) in righe.items():
        if numero not in attese:
            problemi.append('riga %d, %s: la lista delle regole non ha questo numero' % (n, numero))
            continue
        tipo, perche = esito(testo_esito)
        if tipo is None:
            problemi.append('riga %d, %s: l\'esito deve essere «rispettata», «non rispettata: …» o «non si applica: …», '
                            'col perché dopo i due punti' % (n, numero))
        if not prova:
            problemi.append('riga %d, %s: manca la prova (il file di lavoro e il punto, o dove hai cercato)' % (n, numero))
        if tipo == 'non rispettata':
            non_rispettate.append((numero, perche, prova))
    ordine = {numero: i for i, numero in enumerate(attese)}
    non_rispettate.sort(key=lambda r: ordine.get(r[0], len(ordine)))
    return problemi, non_rispettate


def main(argv):
    if len(argv) != 1:
        print('uso: python3 controllo.py <file del controllo>', file=sys.stderr)
        return 2
    with open(LISTA, encoding='utf-8') as f:
        lista = f.read()
    with open(argv[0], encoding='utf-8') as f:
        lavoro = f.read()
    problemi, non_rispettate = controlla(lista, lavoro)
    if problemi:
        print('Controllo incompleto: %d problemi.' % len(problemi))
        for p in problemi:
            print('- ' + p)
    else:
        print('Controllo completo: %d regole.' % len(regole(lista)))
    print()
    if non_rispettate:
        print('Regole non rispettate (%d), da riportare tutte nel messaggio di consegna:' % len(non_rispettate))
        for numero, perche, prova in non_rispettate:
            print('- %s: %s (prova: %s)' % (numero, perche, prova))
    else:
        print('Nessuna regola segnata come non rispettata.')
    return 1 if problemi else 0


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
