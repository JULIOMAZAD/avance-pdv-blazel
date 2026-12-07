# Alerta Telegram: clientes Multimarca criticos (mes actual vs anterior a dias iguales).
# Misma logica que la vista "Cartera Multimarca" (vendedor_campo.html?mm=1).
import os, re, sys, json, urllib.request, urllib.parse
from collections import defaultdict
import openpyxl

XLSX = 'CONTROL_MULTIMARCA_BLAZEL.xlsx'
LINK = 'https://juliomazad.github.io/avance-pdv-blazel/'
MESES = ['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre']
SINV = re.compile(r'^(VENDEDOR\s*\d*|BLAZEL)$', re.I)

def nd(x):
    s = re.sub(r'\D', '', '' if x is None else str(x))
    return str(int(s)) if s else ''

def tc(s):
    return ' '.join(w.capitalize() for w in s.split())

wb = openpyxl.load_workbook(XLSX, read_only=True, data_only=True)
rows = wb['BASE'].iter_rows(values_only=True)
H = [str(x or '').upper() for x in next(rows)]
iF, iM, iD = H.index('FECHA_VENTA'), H.index('MODALIDAD_VENTA'), H.index('DNI_MULTIMARCA')
agg = defaultdict(lambda: defaultdict(list)); maxd = {}
for r in rows:
    fv = r[iF] if iF < len(r) else None
    if not isinstance(fv, str):
        continue  # igual que el Excel: solo filas con fecha en texto
    m = re.search(r'(\d{4})\D(\d{1,2})\D(\d{1,2})', fv)
    if not m:
        continue
    k, d = int(m[1]) * 100 + int(m[2]), int(m[3])
    maxd[k] = max(maxd.get(k, 0), d)
    dn = nd(r[iD])
    if not dn:
        continue
    post = 1 if 'POST' in str(r[iM] or '').upper() else 0
    agg[dn][k].append((d, post))

prev = lambda k: k - 89 if k % 100 == 1 else k - 1
meses = sorted(k for k in maxd if maxd[k] > 1 and maxd.get(prev(k), 0) > 1)
if not meses:
    sys.exit('Sin meses comparables')
k = meses[-1]; kp = prev(k); D = maxd[k]

cart = []
mrows = wb['MAESTRO_MM'].iter_rows(values_only=True)
hm = [str(x or '').upper() for x in next(mrows)]
iRp = next((i for i, x in enumerate(hm) if 'REEMPLAZ' in x), -1)
for r in mrows:
    if not r or not r[0] or not r[4]:
        continue
    v = str(r[4]).strip()
    reps = [nd(x) for x in re.split(r'[,;/\s]+', str(r[iRp]))] if iRp >= 0 and iRp < len(r) and r[iRp] is not None else []
    cart.append(dict(dn=nd(r[0]), nom=str(r[2] or '').strip(), dist=str(r[1] or '').strip(), dir=str(r[3] or '').strip(),
                     vend='Por asignar' if SINV.match(v) else tc(v), reps=[x for x in reps if x]))
# Mismo punto con otro DNI: filas con el MISMO nombre y direccion se juntan en la primera (el DNI nuevo cuenta como reemplazo)
def _nk(t):
    import unicodedata
    t = unicodedata.normalize('NFD', str(t or ''))
    return ' '.join(''.join(ch for ch in t if unicodedata.category(ch) != 'Mn').upper().split())
_vis, _cart = {}, []
for f in cart:
    key = _nk(f['nom']) + '|' + _nk(f.get('dir', ''))
    if (not _nk(f['nom']) or not _nk(f.get('dir', '')) or _nk(f['nom']) in ('BLOQUEADO', 'ASIGNAR', 'SIN NOMBRE', '-')
            or _nk(f.get('dir', '')) in ('BLOQUEADO', 'ASIGNAR', '-')):
        _cart.append(f)
        continue
    if key in _vis and _vis[key]['dn'] != f['dn']:
        _vis[key]['reps'] += [f['dn']] + f['reps']
        continue
    _vis.setdefault(key, f)
    _cart.append(f)
cart = _cart
# DNI que reemplaza a un cliente (mismo punto, otro DNI): sus ventas se suman a ese cliente
encart = {f['dn'] for f in cart}
for f in cart:
    for x in f['reps']:
        if x != f['dn'] and x not in encart:
            for kk, vv in agg.get(x, {}).items():
                agg[f['dn']][kk].extend(vv)

tot = dict(pc=0, pa=0, sc=0, sa=0); sin = []; rojos = 0; porv = defaultdict(int)
for f in cart:
    a = agg.get(f['dn'], {})
    cur = [p for d, p in a.get(k, []) if d <= D]; ant = [p for d, p in a.get(kp, []) if d <= D]
    tot['pc'] += cur.count(0); tot['sc'] += cur.count(1); tot['pa'] += ant.count(0); tot['sa'] += ant.count(1)
    if len(cur) < len(ant):
        rojos += 1
    if not cur and ant:
        sin.append((len(ant), f)); porv[f['vend']] += 1
sin.sort(key=lambda x: -x[0])

def dif(c, a):
    d = c - a
    return f"{c} vs {a} ({'+' if d > 0 else ''}{d})"

nm, nb = MESES[k % 100 - 1], MESES[kp % 100 - 1]
L = [f"🚨 <b>Avance Multimarca al día {D}</b>",
     f"{nm} vs {nb}, a días iguales", "",
     f"📱 Prepago: {dif(tot['pc'], tot['pa'])}",
     f"📄 Postpago: {dif(tot['sc'], tot['sa'])}", "",
     f"⛔ <b>{len(sin)} clientes sin activar</b> · 🔴 {rojos} en rojo", ""]
if sin:
    L.append("<b>Los más críticos:</b>")
    for i, (n, f) in enumerate(sin[:8], 1):
        L.append(f"{i}. {f['nom'][:34]} ({f['vend'].split()[0]}) {n}→0")
    L += ["", "<b>Sin activar por vendedor:</b>"]
    for v, n in sorted(porv.items(), key=lambda x: -x[1]):
        L.append(f"• {v}: {n}")
L += ["", "👉 Revisa la <b>Cartera Multimarca</b> y llama a tus vendedores críticos."]
msg = '\n'.join(L)
print(msg)

tok = os.environ.get('TG_TOKEN'); chats = [c.strip() for c in os.environ.get('TG_CHATS', '').split(',') if c.strip()]
if not tok or not chats:
    print('(sin TG_TOKEN/TG_CHATS: solo vista previa)'); sys.exit(0)
kb = json.dumps({'inline_keyboard': [[{'text': '📊 Abrir Cartera Multimarca', 'url': LINK}]]})
fallas = 0
for c in chats:
    data = urllib.parse.urlencode({'chat_id': c, 'text': msg, 'parse_mode': 'HTML', 'reply_markup': kb}).encode()
    try:
        urllib.request.urlopen(f'https://api.telegram.org/bot{tok}/sendMessage', data, timeout=30).read()
        print('enviado a', c[-4:])
    except Exception as e:
        fallas += 1; print('fallo', c[-4:], e)
sys.exit(1 if fallas == len(chats) else 0)
