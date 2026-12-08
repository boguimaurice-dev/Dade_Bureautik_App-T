"""Tests de l'API d'analyse. Lancer : python3 tests/test_api.py

Le script démarre lui-même le serveur sur un port libre puis l'arrête.
"""
import atexit, json, urllib.request, urllib.parse, io, os, subprocess, sys, time as time_module
from datetime import datetime, date, time
from pathlib import Path

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parent.parent
PORT = int(os.environ.get('DBAPP_TEST_PORT', '8791'))
BASE = f'http://127.0.0.1:{PORT}'
FAILS = []
SERVER = None


def start_server():
    global SERVER
    env = dict(os.environ, PORT=str(PORT))
    SERVER = subprocess.Popen(
        [sys.executable, str(ROOT / 'server.py')],
        cwd=str(ROOT), env=env, stdout=subprocess.DEVNULL, stderr=subprocess.PIPE,
    )
    for _ in range(60):
        try:
            with urllib.request.urlopen(BASE + '/health', timeout=1):
                return
        except Exception:
            time_module.sleep(0.1)
    raise SystemExit('Le serveur de test n\'a pas démarré.')


@atexit.register
def stop_server():
    if SERVER and SERVER.poll() is None:
        SERVER.terminate()
        try:
            SERVER.wait(timeout=5)
        except subprocess.TimeoutExpired:
            SERVER.kill()

def post(name, data, ct='application/octet-stream'):
    req = urllib.request.Request(BASE + '/api/analyze', data=data, headers={
        'Content-Type': ct, 'X-File-Name': urllib.parse.quote(name), 'Content-Length': str(len(data))}, method='POST')
    try:
        with urllib.request.urlopen(req, timeout=90) as r:
            return r.status, json.loads(r.read().decode())
    except urllib.error.HTTPError as e:
        try:
            return e.code, json.loads(e.read().decode() or '{}')
        except Exception:
            return e.code, {}

def xlsx(build):
    wb = Workbook(); build(wb); buf = io.BytesIO(); wb.save(buf); return buf.getvalue()

def check(label, cond, detail=''):
    print(('PASS ' if cond else 'FAIL ') + label + ('' if cond else ' :: ' + str(detail)))
    if not cond: FAILS.append(label)

start_server()
atexit.register(stop_server)

# ---- normal workbook
def b_ventes(wb):
    ws = wb.active; ws.title = 'Ventes'
    ws.append(['Date','Client','Région','Montant (FCFA)','Statut'])
    for i in range(30):
        ws.append([datetime(2026,1,1+i%28), f'Client {i}', ['Abidjan','Bouaké','Daloa'][i%3], (i+1)*10000, ['Payée','En attente','En retard'][i%3]])
    ws2 = wb.create_sheet('Contacts')
    ws2.append(['Nom','Email','Téléphone'])
    for i in range(4): ws2.append([f'N{i}', f'n{i}@x.ci', f'010203040{i}'])
st, res = post('ventes.xlsx', xlsx(b_ventes))
check('xlsx 200', st == 200, res)
check('xlsx 2 sheets', len(res['sheets']) == 2, res.get('sheets'))
check('xlsx rows', res['sheets'][0]['rowCount'] == 30, res['sheets'][0]['rowCount'])
types = {h['label']: h['type'] for h in res['sheets'][0]['headers']}
check('xlsx types', types == {'Date':'date','Client':'text','Région':'category','Montant (FCFA)':'number','Statut':'category'}, types)
check('xlsx mode dashboard', res['sheets'][0]['mode'] == 'dashboard')
check('xlsx sheet2 dashboard', res['sheets'][1]['mode'] == 'dashboard', res['sheets'][1]['mode'])

# ---- empty
def b_empty(wb): pass
st, res = post('empty.xlsx', xlsx(b_empty))
check('empty xlsx 422', st == 422 and 'error' in res, (st, res))

# ---- title row above header
def b_title(wb):
    ws = wb.active
    ws['A1'] = 'Rapport mensuel'; ws.merge_cells('A1:D1')
    ws.append(['Date','Client','Montant','Statut'])
    for i in range(5): ws.append([date(2026,1,1+i), f'C{i}', (i+1)*100, 'Payée'])
st, res = post('titre.xlsx', xlsx(b_title))
s = res['sheets'][0]
labels = [h['label'] for h in s['headers']]
check('title row detected header', labels == ['Date','Client','Montant','Statut'], labels)
check('title row rowCount', s['rowCount'] == 5, s['rowCount'])
check('title row headerRow', s.get('headerRow') == 2, s.get('headerRow'))

# ---- offset blanks
def b_off(wb):
    ws = wb.active; ws.title = 'Decale'
    ws.append([None,None,None])
    ws.append([None,'Produit','Qté',None])
    for i in range(4): ws.append([None, f'P{i}', i+1, None])
st, res = post('offset.xlsx', xlsx(b_off))
labels = [h['label'] for h in res['sheets'][0]['headers']]
check('offset label', labels == ['Colonne 1','Produit','Qté'], labels)
check('offset rows', res['sheets'][0]['rowCount'] == 4, res['sheets'][0]['rowCount'])

# ---- booleans / time
def b_types(wb):
    ws = wb.active
    ws.append(['Actif','Heure','Jour','Montant','Libellé'])
    for i in range(4):
        ws.append([i % 2 == 0, time(9+i,30), date(2026,3,4+i), 1200.5+i, 'ok'])
st, res = post('types.xlsx', xlsx(b_types))
t = {h['label']: h['type'] for h in res['sheets'][0]['headers']}
check('bool type', t['Actif'] == 'boolean', t)
check('time -> text/category', t['Heure'] in ('category','text'), t)
check('date type', t['Jour'] == 'date', t)

# ---- duplicate headers
def b_dup(wb):
    ws = wb.active
    ws.append(['Nom', None, 'Nom', 'nom', '   '])
    for i in range(4): ws.append(['a','b','c','d','e'])
st, res = post('dups.xlsx', xlsx(b_dup))
labels = [h['label'] for h in res['sheets'][0]['headers']]
check('dup headers unique', len(set(labels)) == len(labels) and labels[1]=='Colonne 2', labels)

# ---- truncation
def b_big(wb):
    ws = wb.active; ws.title = 'Big'; ws.append(['n','v'])
    for i in range(6000): ws.append([i, i*2])
st, res = post('big.xlsx', xlsx(b_big))
check('big truncated', res['sheets'][0]['truncated'] and res['sheets'][0]['rowCount'] == 2000, res['sheets'][0]['rowCount'])
check('big warning', any('2000' in w for w in res['warnings']), res['warnings'])

def b_wide(wb):
    ws = wb.active; ws.append([f'c{i}' for i in range(60)])
    for r in range(4): ws.append([f'v{r}-{c}' for c in range(60)])
st, res = post('wide.xlsx', xlsx(b_wide))
check('wide 40 cols', len(res['sheets'][0]['headers']) == 40, len(res['sheets'][0]['headers']))
check('wide columnsTruncated flag', res['sheets'][0].get('columnsTruncated') is True, res['sheets'][0].get('columnsTruncated'))

# ---- hidden sheets
def b_hidden(wb):
    ws = wb.active; ws.title = 'Visible'; ws.append(['a','b'])
    for i in range(4): ws.append([i,i])
    hs = wb.create_sheet('Cachee'); hs.append(['x','y']); hs.append([1,2]); hs.sheet_state = 'hidden'
st, res = post('hidden.xlsx', xlsx(b_hidden))
check('hidden skipped', [s['name'] for s in res['sheets']] == ['Visible'], [s['name'] for s in res['sheets']])
check('hidden warning', any('masquées' in w for w in res['warnings']), res['warnings'])

# ---- >6 sheets
def b_many(wb):
    for i in range(8):
        ws = wb.create_sheet(f'S{i}')
        ws.append(['a','b'])
        for j in range(4): ws.append([j,j])
    del wb['Sheet']
st, res = post('many.xlsx', xlsx(b_many))
check('max 6 sheets', len(res['sheets']) == 6, len(res['sheets']))
check('6 sheets warning', any('6 premières' in w for w in res['warnings']), res['warnings'])

# ---- formula only workbook (no cached values)
def b_formulas(wb):
    ws = wb.active
    ws.append(['A','B','Somme'])
    for i in range(1, 5):
        ws.append([i, i*2, f'=A{i}+B{i}'])
st, res = post('formulas.xlsx', xlsx(b_formulas))
check('formula workbook still 200', st == 200, res)
if st == 200:
    body = json.dumps(res, ensure_ascii=False)
    check('formula fallback warning', any('formule' in w for w in res['warnings']), res['warnings'])
    check('formula text visible', '=A1+B1' in body, body[:400])

# ---- CSV basics
st, res = post('semi.csv', 'Date;Client;Montant\n01/02/2026;A;1 200,50\n02/02/2026;B;3 000,00\n03/02/2026;C;450\n'.encode('utf-8-sig'), 'text/csv')
s = res['sheets'][0]
check('csv semi 200', st == 200, res)
check('csv semi types', [h['type'] for h in s['headers']] == ['date','text','number'], [h['type'] for h in s['headers']])
check('csv semi values', [r['c2'] for r in s['rows']] == [1200.5, 3000.0, 450], [r['c2'] for r in s['rows']])

st, res = post('comma.csv', b'name,amount,note\n"Smith, John",10,"hello"\nJane,20,"x"\n', 'text/csv')
check('csv comma quoted', res['sheets'][0]['rows'][0]['c0'] == 'Smith, John', res['sheets'][0]['rows'][0])

st, res = post('nl.csv', b'a,b\n"line1\nline2",2\nx,3\ny,4\n', 'text/csv')
check('csv quoted newline', res['sheets'][0]['rowCount'] == 3, res['sheets'][0]['rowCount'])

st, res = post('cp.csv', "nom;ville\nAndré;Abidjan\nRenée;Bouaké\nZoé;Daloa\nAndréa;Abidjan\n".encode('cp1252'), 'text/csv')
check('csv cp1252', res['sheets'][0]['rows'][0]['c0'] == 'André', res['sheets'][0]['rows'][0])

st, res = post('utf16.csv', "nom;montant\nAwa;100\nIvoire;200\nBouaké;300\n".encode('utf-16'), 'text/csv')
check('csv utf-16', st == 200 and res['sheets'][0]['rows'][0]['c0'] == 'Awa', (st, res))

st, res = post('phones.csv', b"nom;tel\nA;0102030405\nB;0708091011\nC;00225010203\nD;1234567890\nE;0605040302\nF;0101010101\n", 'text/csv')
check('csv phones stay text', [h['type'] for h in res['sheets'][0]['headers']][1] != 'number', [h['type'] for h in res['sheets'][0]['headers']])
check('csv phones leading zero', res['sheets'][0]['rows'][0]['c1'] == '0102030405', res['sheets'][0]['rows'][0])

st, res = post('euro.csv', b"a;b\n1.234,56;x\n2.345,67;y\n3.456,78;z\n", 'text/csv')
check('csv euro thousands', [r['c0'] for r in res['sheets'][0]['rows']] == [1234.56, 2345.67, 3456.78], [r['c0'] for r in res['sheets'][0]['rows']])

st, res = post('tab.csv', b"a\tb\tc\n1\t2\t3\n4\t5\t6\n7\t8\t9\n", 'text/csv')
check('csv tab delimiter', res['sheets'][0]['headers'][2]['label'] == 'c', [h['label'] for h in res['sheets'][0]['headers']])

st, res = post('headeronly.csv', b'a;b;c\n', 'text/csv')
check('csv header only', st == 200 and res['sheets'][0]['rowCount'] == 0, (st, res))

st, res = post('blank.csv', b'\n\n\n', 'text/csv')
check('csv blank 422', st == 422, (st, res))

# big csv truncation
rows = ['h1,h2'] + [f'{i},{i*2}' for i in range(3000)]
st, res = post('big.csv', '\n'.join(rows).encode(), 'text/csv')
check('big csv truncated 2000', res['sheets'][0]['rowCount'] == 2000 and res['sheets'][0]['truncated'], res['sheets'][0]['rowCount'])

# csv with title row
st, res = post('title.csv', b'Ventes 2026\n\nDate;Client;Montant\n01/02/2026;A;10\n02/02/2026;B;20\n03/02/2026;C;30\n', 'text/csv')
labels = [h['label'] for h in res['sheets'][0]['headers']]
check('csv title row detected', labels == ['Date','Client','Montant'], labels)

# ---- error handling
st, res = post('fake.xlsx', b'hello')
check('fake xlsx 422', st == 422, (st, res))
st, res = post('fake.csv', b'\x00\x01\x02\x03binary')
check('binary csv handled', st in (200, 422), (st, res))
st, res = post('a.xls', b'abc')
check('xls 415', st == 415, (st, res))
st, res = post('x.csv', b'')
check('empty 400', st == 400, (st, res))
st, res = post('../../etc/passwd.csv', b'a,b\n1,2\n3,4\n', 'text/csv')
check('traversal stripped', res.get('fileName') == 'passwd.csv', res.get('fileName'))
st, res = post('dot.xlsx', b'PK')
check('broken zip 422', st == 422, (st, res))

# ---- health & static
import urllib.error
def get(path):
    try:
        with urllib.request.urlopen(BASE + path, timeout=20) as r:
            return r.status, r.read()
    except urllib.error.HTTPError as e:
        return e.code, e.read()
st, body = get('/health')
check('health 200', st == 200 and b'"ok":true' in body.replace(b' ', b''), body)
st, body = get('/')
check('index 200 html', st == 200 and b'DBApp' in body, st)
for secret in ['/server.py', '/.git/config', '/.git/HEAD', '/.venv/pyvenv.cfg', '/.env']:
    st, _ = get(secret)
    check('blocked ' + secret, st == 404, st)

# ---- locale money / single column / delimiters
st, res = post('money.csv', "Article;Prix\nA;12,50 €\nB;15,00 €\nC;9,99 €\n".encode(), 'text/csv')
check('csv currency suffix numbers', [h['type'] for h in res['sheets'][0]['headers']][1] == 'number', res['sheets'][0]['headers'])
check('csv currency values', [r['c1'] for r in res['sheets'][0]['rows']] == [12.5, 15.0, 9.99], res['sheets'][0]['rows'])

st, res = post('fcfa.csv', "Produit;Montant\nA;1 500 FCFA\nB;2 500 FCFA\nC;3 500 FCFA\n".encode(), 'text/csv')
check('csv fcfa values', [r['c1'] for r in res['sheets'][0]['rows']] == [1500, 2500, 3500], res['sheets'][0]['rows'])

st, res = post('single.csv', "Prix\n12,50 €\n15,00 €\n9,99 €\n".encode(), 'text/csv')
check('single column csv not split', [h['label'] for h in res['sheets'][0]['headers']] == ['Prix'], res['sheets'][0]['headers'])
check('single column values', [r['c0'] for r in res['sheets'][0]['rows']] == [12.5, 15.0, 9.99], res['sheets'][0]['rows'])

st, res = post('pipe.csv', b"a|b|c\n1|2|3\n4|5|6\n", 'text/csv')
check('pipe delimiter', [h['label'] for h in res['sheets'][0]['headers']] == ['a','b','c'], res['sheets'][0]['headers'])

# xlsx money text column becomes number
def b_money_xlsx(wb):
    ws = wb.active; ws.append(['Produit','Montant (FCFA)'])
    for p_, m in [('A',1500),('B','2 500'),('C','3 000 FCFA'),('D',4500),('E',1200)]:
        ws.append([p_, m])
st, res = post('money.xlsx', xlsx(b_money_xlsx))
types = [h['type'] for h in res['sheets'][0]['headers']]
check('xlsx money column numeric', types[1] == 'number', types)
check('xlsx money converted', [r['c1'] for r in res['sheets'][0]['rows']] == [1500, 2500, 3000, 4500, 1200], res['sheets'][0]['rows'])

# text column stays text
st, res = post('notes.csv', "Produit;Note\nA;bon\nB;moyen\nC;excellent\n".encode(), 'text/csv')
check('text column stays text', [h['type'] for h in res['sheets'][0]['headers']][1] == 'text', res['sheets'][0]['headers'])

print()
print(f'{"ALL API TESTS PASSED" if not FAILS else str(len(FAILS)) + " FAILURES: " + ", ".join(FAILS)}')
sys.exit(1 if FAILS else 0)
