import math, re, base64, io
from collections import defaultdict
from html.parser import HTMLParser
from flask import Flask, request, jsonify, send_file
from flask_cors import CORS
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Border, Side, Alignment

app = Flask(__name__)
CORS(app)

# ── Normalização ──────────────────────────────────────────
def is_tube(name):
    return bool(re.match(r'^GT[SXIAsx\d]*-?400', name, re.I))

def norm(name):
    n = name.strip()
    n = re.sub(r'="[^"]*"&\w+&?"?', '', n).replace('"','').strip()
    for s in [' PU INJETADO',' PU MOLDADO',' INOX',' INJETADO',' MOLDADO',' BEGE',' ESD',
              ' ZINCADO',' BRANCO',' PRETO',' CINZA',' PAINTED',' BLACK',' WHITE',' GREY',' GRAY']:
        n = re.sub(re.escape(s), '', n, flags=re.I).strip()
    n = re.sub(r'\s+', ' ', n).strip()
    n = re.sub(r'^G-([A-Z])', r'G\1', n)
    n = re.sub(r'^(GL)-(\d)', r'\1\2', n)
    n = re.sub(r'^(G[A-Z])-(\d)', r'\1\2', n)
    n = re.sub(r'^([A-Z])-([A-Z]\d*)$', r'\1\2', n)
    n = re.sub(r'^(V\d+)-.*', r'\1', n)
    M = {
        'GR-400':'GR400','RB-400':'RB400','RB-P':'RBP',
        'WS-100':'WSB100','WSB-100':'WSB100','WS100':'WSB100',
        'W-100':'W100','W-75':'W75','W-50':'W50',
        'C-100':'C100','C-150':'C150','C-125':'C125',
        'SC-4':'SC4','RF-1':'RF1','A-F':'AF',
        'G-440':'G440','G-410':'G410','G-450C':'G450C','G-400':'G400',
        'TLH-150':'TLH150','TLS-150':'TLS150',
    }
    return M.get(n.upper(), n).strip()

def geo_pn_tubo(cor, tipo):
    if cor == 'Inox': return 'GTISX-400'
    if cor == 'Alumínio': return 'GTASX-400'
    esd = cor in ('Preto','Azul')
    if tipo == 'T2': return 'GTSX-400ESD' if esd else 'GTSX-400'
    return 'GTS-400ESD' if esd else 'GTS-400'

# ── Parser ────────────────────────────────────────────────
class RP(HTMLParser):
    def __init__(self):
        super().__init__()
        self.cp, self.cg = [], []
        self.sec = None; self.row = []; self.in_td = False
    def handle_starttag(self, tag, a):
        if tag in ('td','th'): self.in_td = True; self.row.append('')
    def handle_endtag(self, tag):
        if tag in ('td','th'): self.in_td = False
        if tag == 'tr':
            r = [c.strip() for c in self.row]; self.row = []
            if not r or not any(r): return
            j = ' '.join(r).upper()
            if 'COMPONENT PARTS' in j: self.sec = 'cp'; return
            if 'CUT GOODS' in j: self.sec = 'cg'; return
            if r[0].upper() in ('NAME','') or 'NAME' in r[0].upper(): return
            if r[0].strip() in ('-',''): return
            if self.sec == 'cp' and len(r) >= 3:
                try: q = float(r[2])
                except: return
                if q > 0: self.cp.append({'name': r[0].strip(), 'qty': q})
            elif self.sec == 'cg' and len(r) >= 4:
                try: q = int(r[2]); l = float(r[3])
                except: return
                if q > 0 and l >= 10: self.cg.append({'name': r[0].strip(), 'qty': q, 'len': l})
    def handle_data(self, d):
        if self.in_td and self.row: self.row[-1] += d.strip()

METR = {'GTS-400','GTSX-400','GTISX-400','GTASX-400','GTS-400ESD','GTSX-400ESD',
        'G400','G410','G440','G450C','GR400','RB400'}
SEM_SUB = {'GTISX-400','GTASX-400'}

@app.route('/health', methods=['GET'])
def health():
    return jsonify({'ok': True})

@app.route('/gerar-bom', methods=['POST'])
def gerar_bom():
    data = request.get_json()
    report_html = data.get('reportHtml', '')
    template_b64 = data.get('templateB64', '')
    nome = data.get('nome', 'BOM')
    cor = data.get('cor', 'Cinza')
    tipo = data.get('tipo', 'T1')
    junta = data.get('junta', 'Preto')
    rod_pol = data.get('rodPol', '')
    rod_mat = data.get('rodMat', '')
    frete = float(data.get('frete', 0))
    z_subs = data.get('zSubs', [])

    # Parse report
    p = RP(); p.feed(report_html)

    tipo_tubo = geo_pn_tubo(cor, tipo)

    # Metragem (CUT GOODS → barras de 4000mm)
    tot = defaultdict(float)
    for c in p.cg:
        geo = tipo_tubo if is_tube(c['name']) else norm(c['name'])
        arr = math.ceil(c['len'] / 5) * 5
        if geo in METR: tot[geo] += arr * c['qty']
    metr = {pn: math.ceil(t/4000) for pn,t in tot.items()}

    # SKP (COMPONENT PARTS)
    skp = {}
    for item in p.cp:
        name = item['name'].strip()
        if name.startswith('!'):
            sub = next((z for z in z_subs if z['original'] == name), None)
            if sub: skp[sub['code']] = round(skp.get(sub['code'],0) + sub['qty'], 3)
            continue
        geo = tipo_tubo if is_tube(name) else norm(name)
        if geo in METR: continue
        skp[geo] = skp.get(geo, 0) + item['qty']
    for pn, qtd in metr.items():
        skp[pn] = qtd

    # Preencher template
    tmpl_bytes = base64.b64decode(template_b64)
    wb = load_workbook(io.BytesIO(tmpl_bytes))

    # ── Aba SKP ──
    ws = wb['SKP']
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=2):
        for cell in row: cell.value = None
    for i, (pn, qty) in enumerate(skp.items(), 1):
        ws.cell(i, 1, pn)
        ws.cell(i, 2, int(qty) if isinstance(qty, float) and qty == int(qty) else round(qty, 3))

    # CUT GOODS tabela col G
    hf = PatternFill('solid', fgColor='1F1F1F'); hfont = Font(bold=True, color='FFFFFF', size=9)
    df = Font(size=9); wf = PatternFill('solid', fgColor='FFFFFF'); af = PatternFill('solid', fgColor='F2F2F2')
    th = Side(style='thin', color='000000'); br = Border(left=th, right=th, top=th, bottom=th)
    ctr = Alignment(horizontal='center', vertical='center')
    SC = 7
    for ci, h in enumerate(['Nº','GEO PN','Qty','Comp. Arr. (mm)']):
        c = ws.cell(1, SC+ci, h); c.fill=hf; c.font=hfont; c.border=br; c.alignment=ctr

    cut_corr = []
    for c in p.cg:
        geo = tipo_tubo if is_tube(c['name']) else norm(c['name'])
        arr = math.ceil(c['len']/5)*5
        cut_corr.append({'geo_pn': geo, 'qty': c['qty'], 'len_arr': arr})

    cut_map = {}
    for c in cut_corr:
        key = c['geo_pn'] + '|' + str(c['len_arr'])
        if key in cut_map: cut_map[key]['qty'] += c['qty']
        else: cut_map[key] = {'geo_pn': c['geo_pn'], 'qty': c['qty'], 'len_arr': c['len_arr']}
    cut_sorted = sorted(cut_map.values(), key=lambda x: (x['geo_pn'], -x['len_arr']))
    rows_exp = []
    for item in cut_sorted:
        for _ in range(item['qty']): rows_exp.append({'pn': item['geo_pn'], 'len': item['len_arr']})
    cur = None; seq = 0
    for ri, rd in enumerate(rows_exp):
        if rd['pn'] != cur: cur = rd['pn']; seq = 1
        else: seq += 1
        r = 2 + ri; fill = wf if ri%2==0 else af
        for ci, val in enumerate([seq, rd['pn'], 1, rd['len']]):
            c = ws.cell(r, SC+ci, val); c.fill=fill; c.font=df; c.border=br; c.alignment=ctr
    for ci, w in enumerate([6,16,6,18]):
        ws.column_dimensions[ws.cell(1, SC+ci).column_letter].width = w

    # ── Abas INTERNO e OUTROS UF ──
    # Monta lookup: GEO PN normalizado → quantidade
    skp_upper = {norm(k).upper(): v for k, v in skp.items()}

    for sn in ['INTERNO', 'OUTROS UF']:
        if sn not in wb.sheetnames: continue
        wi = wb[sn]

        # Seleções do projeto
        wi['A10'] = cor
        wi['C10'] = tipo if tipo_tubo not in SEM_SUB else ''
        wi['D10'] = junta
        wi['A12'] = rod_pol or ''
        wi['D12'] = rod_mat or ''
        if frete > 0:
            wi['F160'] = frete

        # Preencher quantidades por GEO PN (col B)
        for row in wi.iter_rows(min_row=2, max_row=145):
            b_cell = row[1]
            e_cell = row[4]
            f_cell = row[5]

            b_val = b_cell.value
            if b_val is None:
                continue
            if isinstance(b_val, str) and b_val.startswith('='):
                geo_pn = tipo_tubo.upper()
            else:
                geo_pn = str(b_val).strip().upper()

            if not geo_pn:
                continue

            qty = skp_upper.get(geo_pn, None)
            if qty is None:
                continue

            qty_val = int(qty) if isinstance(qty, float) and qty == int(qty) else round(qty, 3)
            e_cell.value = qty_val

            d_cell = row[3]
            d_val = d_cell.value
            if d_val is None or isinstance(d_val, str):
                prices = {'GTS-400':60,'GTSX-400':85,'GTS-400ESD':108.75,'GTSX-400ESD':140,'GTISX-400':107.5,'GTASX-400':81.25}
                d_val = prices.get(tipo_tubo, 0)
            f_cell.value = f'=D{f_cell.row}*E{f_cell.row}'

    # Salvar
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    nome_fmt = re.sub(r'[^a-zA-Z0-9_\-]', '_', nome)
    return send_file(buf, as_attachment=True,
                     download_name=f'{nome} BOM.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=10000)
