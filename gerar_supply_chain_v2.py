# -*- coding: utf-8 -*-
"""
Supply Chain Analytics V2 - gerador do painel HTML offline.

Uso:  python gerar_supply_chain_v2.py [Cadastros.xlsx] [Supply_Chain_Analytics_V2.html]

Apenas biblioteca padrao do Python 3.8+. Le a planilha, valida, consolida e grava um HTML
com os dados incorporados. A gravacao e atomica: se qualquer etapa falhar, o HTML anterior
permanece intacto (e uma copia de seguranca da versao anterior e guardada em ./anteriores).
"""
import sys, os, re, zipfile, json, math, shutil, datetime, calendar, collections, statistics, time, traceback
import xml.etree.ElementTree as ET

VERSION = '2.0'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
HERE = os.path.dirname(os.path.abspath(__file__))

# limiares (spec): <=5 dias critico ; >5 ate 25 saudavel ; >25 excesso
CRIT_DAYS = 5.0
EXCESS_DAYS = 25.0
OP_SHIFT_CONSERV = 3          # premissa: atraso adicional (dias) de entradas de OP no cenario conservador
TARGET_COVER = 15             # premissa: cobertura alvo (dias) para sugerir reposicao
SC_MIN_N = 5                  # amostra minima (linhas OC+codigo) para classificar fornecedor
OTD_TOL = 1                   # dias de tolerancia para considerar entrega no prazo
FILL_TOL = 0.02               # tolerancia de quantidade (2%) entre OC e entrada
TOL_UNITS = 1.0               # tolerancia de conciliacao HIST x movimentos (HIST parece arredondada)

REQUIRED = {
    'SKU': ['CÓDIGO', 'DESCRIÇÃO', 'UNIDADE', 'CURVA', 'TIPO', 'GRUPO', 'CÓDIGO FOR.'],
    'F.T': ['FILIAL', 'CÓDIGO', 'CÓDIGO FLUXO', 'FLUXO DE PROCESSO', 'CÓDIGO INSUMO', 'TAXA'],
    'FOR.': ['CÓDIGO FOR.', 'NOME FOR.'],
    'CL.': ['CÓDIGO CL.', 'NOME CL.'],
    '$': ['CÓDIGO', 'VALOR UNITARIO'],
    'IN.PROD': ['CÓDIGO', 'QUANTIDADE ENTRADA', 'DATA ENTRADA'],
    'OUT.PROD': ['CÓDIGO', 'QUANTIDADE CONSUMO', 'DATA CONSUMO'],
    'L.T': ['EMISSÃO OC', 'OC', 'NOME FOR.', 'CÓDIGO', 'PRAZO OC', 'DATA ENTRADA'],
    'IN.FOR': ['CÓDIGO', 'QUANTIDADE ENTRADA', 'DATA ENTRADA'],
    'OUT.CL': ['CÓDIGO', 'QUANTIDADE SAIDA', 'DATA SAÍDA'],
    'PENDENCIAS': ['PEDIDO', 'ENTREGA', 'CÓD', 'QTD PEND'],
    'HIST.': ['DATA', 'CÓDIGO', 'QUANTIDADE ESTOQUE'],
    'OP': ['OP', 'CÓDIGO', 'QUANTIDADE OP', 'QUANTIDADE ATENDIDA', 'PREVISÃO OP', 'CÓDIGO INSUMO', 'QUANTIDADE INSUMO'],
    'OC': ['OC', 'CÓDIGO', 'QUANTIDADE OC', 'PRAZO OC'],
}


OPTIONAL_SHEETS = {
    'AJUSTES': ['CÓDIGO', 'QUANTIDADE ENTRADA', 'DATA ENTRADA', 'OPERAÇÃO'],
}

OPTIONAL = {
    'OC': ['NOME FOR.', 'VALOR TOTAL', 'VALOR UNITARIO', 'EMISSÃO OC', 'FILIAL', 'DESCRIÇÃO', 'UNIDADE'],
    'PENDENCIAS': ['CL', 'CÓD CL', 'SITUAÇÃO PED', 'VENDEDOR', 'FILIAL', 'DESC', 'EMISSÃO'],
    'OP': ['FILIAL', 'SITUAÇÃO OP', 'CÓDIGO CL.', 'DESCRIÇÃO', 'DESCRIÇÃO INSUMO'],
    'L.T': ['PRAZO OC', 'NOME FOR.'],
}
ALIASES = {'FORNECEDOR': 'NOME FOR.', 'VALOR UNITÁRIO': 'VALOR UNITARIO', 'NOME FORNECEDOR': 'NOME FOR.'}


def _norm(h):
    import unicodedata
    h = unicodedata.normalize('NFKD', h or '')
    h = ''.join(ch for ch in h if not unicodedata.combining(ch))
    return re.sub(r'\s+', ' ', h).strip().upper()


class DataError(Exception):
    pass


LOGF = None
RENAMED = []
MISSING_OPT = []


def log(*a):
    msg = ' '.join(str(x) for x in a)
    try:
        print(msg, flush=True)
    except UnicodeEncodeError:
        print(msg.encode('ascii', 'replace').decode('ascii'), flush=True)
    if LOGF:
        try:
            with open(LOGF, 'a', encoding='utf-8') as f:
                f.write(datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S ') + msg + '\n')
        except OSError:
            pass


# ----------------------------------------------------------------------------- leitura XLSX
def open_book(path):
    try:
        z = zipfile.ZipFile(path)
    except PermissionError:
        raise DataError('Sem permissao para ler "%s". Feche o Excel e tente novamente.' % path)
    except zipfile.BadZipFile:
        raise DataError('"%s" nao e um arquivo .xlsx valido.' % path)
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    rel = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    links = {e.attrib['Id']: e.attrib['Target'].lstrip('/') for e in rel}
    paths = {}
    for s in wb.find('{%s}sheets' % NS):
        p = links[s.attrib['{%s}id' % RNS]]
        paths[s.attrib['name']] = p if p.startswith('xl/') else 'xl/' + p
    shared = []
    if 'xl/sharedStrings.xml' in z.namelist():
        root = ET.fromstring(z.read('xl/sharedStrings.xml'))
        shared = [''.join(t.text or '' for t in si.iter('{%s}t' % NS)) for si in root]
    return z, paths, shared


def read_sheet(z, paths, shared, name):
    """Retorna (cabecalhos, linhas[dict]). Valores sempre texto (codigos preservados); celulas vazias omitidas."""
    if name not in paths:
        if name in OPTIONAL_SHEETS:
            return [], []
        raise DataError('Aba obrigatoria "%s" nao encontrada na planilha.' % name)
    rows = []
    headers = None
    with z.open(paths[name]) as f:
        for ev, elem in ET.iterparse(f, events=('end',)):
            if elem.tag != '{%s}row' % NS:
                continue
            vals = {}
            for c in elem:
                if c.tag != '{%s}c' % NS:
                    continue
                v = c.find('{%s}v' % NS)
                inl = c.find('{%s}is' % NS)
                raw = v.text if v is not None else (''.join(inl.itertext()) if inl is not None else '')
                if raw is None:
                    continue
                if c.attrib.get('t') == 's' and raw != '':
                    raw = shared[int(raw)]
                raw = str(raw).strip()
                if raw != '':
                    col = ''.join(x for x in c.attrib.get('r', '') if x.isalpha())
                    vals[col] = raw
            elem.clear()
            if headers is None:
                headers = {k: v.strip() for k, v in vals.items()}
                continue
            if vals:
                rows.append({headers[k]: v for k, v in vals.items() if k in headers})
    hs = list(headers.values()) if headers else []
    # tolera variacoes de cabecalho (acentos/caixa/espacos e apelidos conhecidos)
    want = {_norm(h): h for h in REQUIRED.get(name, []) + OPTIONAL.get(name, []) + OPTIONAL_SHEETS.get(name, [])}
    ren = {}
    for h in hs:
        if h in want.values():
            continue
        if _norm(h) in want and want[_norm(h)] not in hs:
            ren[h] = want[_norm(h)]
        elif ALIASES.get(h) in want.values() and ALIASES[h] not in hs:
            ren[h] = ALIASES[h]
        elif ALIASES.get(_norm(h)) in want.values() and ALIASES[_norm(h)] not in hs:
            ren[h] = ALIASES[_norm(h)]
    if ren:
        rows = [{ren.get(k, k): v for k, v in r.items()} for r in rows]
        hs = [ren.get(h, h) for h in hs]
        RENAMED.append('%s: %s' % (name, ', '.join('"%s" -> "%s"' % kv for kv in ren.items())))
    opt_missing = [h for h in OPTIONAL.get(name, []) if h not in hs]
    if opt_missing:
        MISSING_OPT.append('%s: %s' % (name, ', '.join(opt_missing)))
    missing = [h for h in REQUIRED.get(name, []) + OPTIONAL_SHEETS.get(name, []) if h not in hs]
    if missing:
        raise DataError('Aba "%s": colunas obrigatorias ausentes: %s' % (name, ', '.join(missing)))
    return hs, rows


# ----------------------------------------------------------------------------- tipos
def code_of(v):
    v = (v or '').strip()
    if re.match(r'^\d+\.0+$', v):
        v = v.split('.')[0]
    return v


def num(v):
    """Numero ou None se invalido/vazio."""
    if v is None or v == '':
        return None
    s = str(v).strip().replace(' ', '')
    try:
        return float(s)
    except ValueError:
        pass
    try:
        if ',' in s and '.' in s:
            s = s.replace('.', '').replace(',', '.')
        else:
            s = s.replace(',', '.')
        return float(s)
    except ValueError:
        return None


EPOCH = datetime.date(1899, 12, 30)


def pdate(v):
    """(date|None, kind) kind: ok | zero | empty | invalid"""
    if v is None or v == '':
        return None, 'empty'
    s = str(v).strip()
    m = re.match(r'^(\d{1,2})/(\d{1,2})/(\d{2,4})', s)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if d == 0 or mo == 0 or y == 0:
            return None, 'zero'
        if y < 100:
            y += 2000
        try:
            return datetime.date(y, mo, d), 'ok'
        except ValueError:
            return None, 'invalid'
    m = re.match(r'^(\d{4})-(\d{2})-(\d{2})', s)
    if m:
        if m.group(1) == '0000' or m.group(2) == '00' or m.group(3) == '00':
            return None, 'zero'
        try:
            return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3))), 'ok'
        except ValueError:
            return None, 'invalid'
    try:
        x = float(s.replace(',', '.'))
    except ValueError:
        return None, 'invalid'
    if x == 0:
        return None, 'zero'
    if x < 20000 or x > 80000:
        return None, 'invalid'
    return EPOCH + datetime.timedelta(days=int(math.floor(x))), 'ok'


def iso(d):
    return d.isoformat() if d else None


def r4(x):
    return None if x is None else round(x, 4)


def median(xs):
    return statistics.median(xs) if xs else None


def pctl(xs, p):
    if not xs:
        return None
    s = sorted(xs)
    k = (len(s) - 1) * p
    f = int(math.floor(k)); c = min(f + 1, len(s) - 1)
    return s[f] + (s[c] - s[f]) * (k - f)


# ----------------------------------------------------------------------------- consolidacao
def build(src, progress=log):
    t0 = time.time()
    quality = []

    def q(level, title, detail, count=None):
        quality.append({'level': level, 'title': title, 'detail': detail, 'count': count})

    z, paths, shared = open_book(src)
    names = list(paths)
    S = {}
    sheet_rows = {}
    for n in REQUIRED:
        progress('  lendo aba %s ...' % n)
        hs, rows = read_sheet(z, paths, shared, n)
        S[n] = rows
        sheet_rows[n] = len(rows)
    if RENAMED:
        q('info', 'Cabecalhos reconhecidos por equivalencia', 'Colunas com nome diferente do padrao foram mapeadas automaticamente: ' + ' | '.join(RENAMED), len(RENAMED))
    if MISSING_OPT:
        q('warn', 'Colunas opcionais ausentes', 'Campos nao encontrados (ficam vazios no painel): ' + ' | '.join(MISSING_OPT), len(MISSING_OPT))
    has_aj = 'AJUSTES' in paths
    if has_aj:
        progress('  lendo aba AJUSTES ...')
        hs, rows = read_sheet(z, paths, shared, 'AJUSTES')
        S['AJUSTES'] = rows
        sheet_rows['AJUSTES'] = len(rows)
    else:
        S['AJUSTES'] = []
        q('warn', 'Aba AJUSTES ausente', 'A planilha nao tem a aba AJUSTES: a conciliacao HIST x movimentos e a reconstrucao do historico NAO incluem ajustes de inventario e tendem a divergir mais.', 1)
    extra = [n for n in names if n not in REQUIRED and n not in OPTIONAL_SHEETS]
    if extra:
        q('info', 'Abas adicionais ignoradas', ', '.join(extra))

    # ---- HIST: data de referencia
    hist = collections.defaultdict(lambda: collections.defaultdict(list))
    bad_hist = 0
    for r in S['HIST.']:
        c = code_of(r.get('CÓDIGO')); d, k = pdate(r.get('DATA')); v = num(r.get('QUANTIDADE ESTOQUE'))
        if not c or d is None or v is None:
            bad_hist += 1
            continue
        hist[c][d].append(v)
    snap_dates = sorted({d for c in hist for d in hist[c]})
    if not snap_dates:
        raise DataError('Aba HIST. sem registros validos: nao ha estoque inicial para projetar.')
    ref = snap_dates[-1]
    month_end = datetime.date(ref.year, ref.month, calendar.monthrange(ref.year, ref.month)[1])
    year_start = datetime.date(ref.year, 1, 1)
    ndays = (ref - year_start).days + 1
    stock_hist = collections.defaultdict(dict)
    dup_hist_same = dup_hist_diff = 0
    for c, dd in hist.items():
        for d, vs in dd.items():
            if len(vs) > 1:
                if len(set(vs)) == 1:
                    dup_hist_same += 1; stock_hist[c][d] = vs[0]
                else:
                    dup_hist_diff += 1; stock_hist[c][d] = sum(vs)
            else:
                stock_hist[c][d] = vs[0]
    if bad_hist:
        q('warn', 'HIST.: linhas descartadas', 'Linhas sem codigo, data ou quantidade validos.', bad_hist)
    if dup_hist_same or dup_hist_diff:
        q('warn', 'HIST.: chave data+codigo repetida',
          '%d repeticoes com valores identicos (mantido um unico saldo, pois um snapshot nao deve somar a mesma chave) e %d com valores diferentes (somados). Verifique a origem do cadastro.' % (dup_hist_same, dup_hist_diff),
          dup_hist_same + dup_hist_diff)
    q('info', 'Datas de saldo (HIST.)', 'Snapshots: %s. Data-base = %s. A "evolucao historica" cobre apenas essas datas.' % (', '.join(iso(d) for d in snap_dates), iso(ref)), len(snap_dates))
    ints = sum(1 for c in stock_hist for v in stock_hist[c].values() if abs(v - round(v)) < 1e-9)
    tot = sum(len(v) for v in stock_hist.values())
    q('info', 'Saldos da HIST. arredondados', '%.1f%% dos saldos sao numeros inteiros (movimentos tem casas decimais); a conciliacao usa tolerancia de %.0f unidade.' % (100.0 * ints / max(1, tot), TOL_UNITS))

    # ---- itens (SKU)
    items = {}
    sup_codes = collections.defaultdict(set)
    sku_rows = 0
    for r in S['SKU']:
        c = code_of(r.get('CÓDIGO'))
        if not c:
            continue
        sku_rows += 1
        if c not in items:
            items[c] = {'c': c, 'n': r.get('DESCRIÇÃO', ''), 'u': r.get('UNIDADE', ''), 'cv': r.get('CURVA', ''),
                        't': r.get('TIPO', ''), 'g': r.get('GRUPO', ''), 'sk': 1}
        fc = code_of(r.get('CÓDIGO FOR.'))
        if fc:
            sup_codes[c].add(fc)
    q('info', 'SKU com multiplos fornecedores', '%d linhas para %d codigos: fornecedor adicional nao duplica estoque nem movimentos (cadastro consolidado por codigo).' % (sku_rows, len(items)), sku_rows - len(items))
    sku_set = set(items)
    miss_hist = [c for c in sku_set if c not in stock_hist]
    not_sku_hist = [c for c in stock_hist if c not in sku_set]
    if miss_hist:
        q('warn', 'SKU sem saldo na HIST.', 'Codigos do SKU sem nenhum registro de saldo.', len(miss_hist))
    if not_sku_hist:
        q('warn', 'HIST. com codigo fora do SKU', 'Saldos de codigos que nao existem no SKU (incluidos como itens sem cadastro).', len(not_sku_hist))
        for c in not_sku_hist:
            items.setdefault(c, {'c': c, 'n': '', 'u': '', 'cv': '', 't': '', 'g': '', 'sk': 0})

    # ---- precos
    price = {}
    pr_conf = 0
    for r in S['$']:
        c = code_of(r.get('CÓDIGO')); v = num(r.get('VALOR UNITARIO'))
        if c and v is not None and v > 0:
            if c in price and abs(price[c] - v) > 1e-9:
                pr_conf += 1
            price.setdefault(c, v)
    if pr_conf:
        q('warn', 'Tabela $: precos conflitantes', 'Mesmo codigo com valores diferentes (mantido o primeiro).', pr_conf)

    # ---- movimentos
    def mon_idx(d):
        return d.month - 1

    mv = collections.defaultdict(lambda: {'sl': 0.0, 'sl90': 0.0, 'cn': 0.0, 'cn90': 0.0, 'ip': 0.0, 'if': 0.0, 'in30': 0.0,
                                         'lastOut': None, 'lastIn': None, 'lastSale': None, 'lastCons': None,
                                         'mo': [0.0] * 12, 'slLines': 0, 'cnLines': 0, 'ipLines': 0, 'ifLines': 0,
                                         'dayNet': collections.defaultdict(float), 'hm': collections.defaultdict(lambda: [0.0, 0.0])})
    desc_seen = {}
    unit_seen = {}
    d90 = ref - datetime.timedelta(days=89)
    d30 = ref - datetime.timedelta(days=29)
    future_rows = pre_year_rows = invalid_date = invalid_qty = 0
    month_series = collections.defaultdict(lambda: collections.defaultdict(float))
    day_set = {}

    def seen(c, r, dk='DESCRIÇÃO', uk='UNIDADE'):
        if c not in desc_seen and r.get(dk):
            desc_seen[c] = r.get(dk)
        if c not in unit_seen and r.get(uk):
            unit_seen[c] = r.get(uk)

    prog = [('OUT.CL', 'QUANTIDADE SAIDA', 'DATA SAÍDA', 'sl', 'sl90', 'slLines', -1),
            ('OUT.PROD', 'QUANTIDADE CONSUMO', 'DATA CONSUMO', 'cn', 'cn90', 'cnLines', -1),
            ('IN.PROD', 'QUANTIDADE ENTRADA', 'DATA ENTRADA', 'ip', None, 'ipLines', 1),
            ('IN.FOR', 'QUANTIDADE ENTRADA', 'DATA ENTRADA', 'if', None, 'ifLines', 1)]
    rows_used = collections.Counter()
    aj_stat = collections.Counter(); aj_net_in = 0.0; aj_net_out = 0.0
    aj_neg_inv = 0; aj_codes_out = set(); aj_by_item = collections.defaultdict(list)
    for r in S['AJUSTES']:
        c = code_of(r.get('CÓDIGO'))
        if not c:
            aj_stat['sem codigo'] += 1
            continue
        op = _norm(r.get('OPERAÇÃO'))
        qv = num(r.get('QUANTIDADE ENTRADA')); d, k = pdate(r.get('DATA ENTRADA'))
        if op.startswith('AJUSTE POSITIVO') or 'POSITIVO' in op:
            sgn = 1
        elif op.startswith('AJUSTE NEGATIVO') or 'NEGATIVO' in op:
            sgn = -1
        else:
            aj_stat['operacao desconhecida'] += 1
            continue
        if qv is None:
            aj_stat['qtd invalida'] += 1
            continue
        if d is None:
            aj_stat['data invalida'] += 1
            continue
        if d > ref or d < year_start:
            aj_stat['fora do periodo'] += 1
            continue
        if qv == 0:
            aj_stat['qtd zero'] += 1
        if sgn < 0 and qv < 0:
            aj_neg_inv += 1      # convencao esperada: negativo vem com quantidade negativa (tratado por |qtd|); so informativo
        # regra: o efeito no saldo e definido pela OPERACAO (positivo soma |qtd|, negativo subtrai |qtd|)
        eff = sgn * abs(qv)
        aj_stat['positivo' if sgn > 0 else 'negativo'] += 1
        mm = mv[c]
        mm['dayNet'][(d, 'AJUSTES')] += eff
        if d >= d90:
            mm['hm'][d][0 if eff > 0 else 1] += abs(eff)
        aj_by_item[c].append([iso(d), r4(eff)])
        if eff > 0: aj_net_in += eff
        else: aj_net_out += -eff
    for sheet, qk, dk, fld, f90, lk, sign in prog:
        for r in S[sheet]:
            c = code_of(r.get('CÓDIGO'))
            qv = num(r.get(qk)); d, k = pdate(r.get(dk))
            if not c:
                continue
            seen(c, r)
            if qv is None or qv < 0:
                invalid_qty += 1
                continue
            if d is None:
                invalid_date += 1
                continue
            if d > ref:
                future_rows += 1
                continue
            if d < year_start:
                pre_year_rows += 1
                continue
            m = mv[c]
            m[fld] += qv; m[lk] += 1; rows_used[sheet] += 1
            m['dayNet'][(d, sheet)] += sign * qv
            if d >= d90:
                m['hm'][d][0 if sign > 0 else 1] += qv
            if sign < 0:
                m['mo'][mon_idx(d)] += qv
                if f90 and d >= d90:
                    m[f90] += qv
                if m['lastOut'] is None or d > m['lastOut']:
                    m['lastOut'] = d
                key = 'lastSale' if sheet == 'OUT.CL' else 'lastCons'
                if m[key] is None or d > m[key]:
                    m[key] = d
            else:
                if m['lastIn'] is None or d > m['lastIn']:
                    m['lastIn'] = d
                if d >= d30:
                    m['in30'] += qv
            ms = month_series[mon_idx(d)]
            ms[sheet] += qv; ms[sheet + '#'] += 1
    if future_rows:
        q('warn', 'Movimentos apos a data-base', 'Linhas de movimento posteriores a data do ultimo saldo (ignoradas no historico).', future_rows)
    if pre_year_rows:
        q('info', 'Movimentos anteriores a janeiro/%d' % ref.year, 'Fora da janela anual de demanda.', pre_year_rows)
    if invalid_date:
        q('warn', 'Movimentos sem data valida', 'Linhas de OUT.CL/OUT.PROD/IN.PROD/IN.FOR com data ausente/invalida (ignoradas).', invalid_date)
    if invalid_qty:
        q('warn', 'Movimentos com quantidade invalida/negativa', 'Ignoradas.', invalid_qty)
    # linhas identicas (legitimas) em IN.PROD / OUT.PROD
    for sh in ('IN.PROD', 'OUT.PROD'):
        cnt = collections.Counter(tuple(sorted(r.items())) for r in S[sh])
        g = sum(1 for v in cnt.values() if v > 1); rws = sum(v for v in cnt.values() if v > 1)
        q('info', '%s: linhas identicas preservadas' % sh, '%d grupos (%d linhas) identicos foram MANTIDOS: podem ser OPs diferentes. Nao ha chave de OP nessas abas para comprovar duplicidade.' % (g, rws), rws)

    # ---- itens fora do SKU que aparecem em documentos abertos / catalogo
    # (adicionados depois de ler OP/OC/PENDENCIAS)

    # ---- OP
    ops = {}
    op_mat_lines = collections.Counter()
    op_inc = 0
    for r in S['OP']:
        oid = r.get('OP', '').strip(); c = code_of(r.get('CÓDIGO'))
        if not oid or not c:
            continue
        key = (oid, c, r.get('FILIAL', ''))
        qty = num(r.get('QUANTIDADE OP')); att = num(r.get('QUANTIDADE ATENDIDA')) or 0.0
        d, k = pdate(r.get('PREVISÃO OP'))
        if key not in ops:
            ops[key] = {'id': oid, 'c': c, 'n': r.get('DESCRIÇÃO', ''), 'qty': qty or 0.0, 'att': att, 'd': d, 'dk': k,
                        'raw': r.get('PREVISÃO OP', ''), 'st': r.get('SITUAÇÃO OP', ''), 'br': r.get('FILIAL', ''),
                        'cl': r.get('CÓDIGO CL.', ''), 'mat': collections.OrderedDict(), 'lines': 0, 'matn': {}}
            seen(c, r)
        else:
            o = ops[key]
            if (qty or 0.0) != o['qty'] or att != o['att']:
                op_inc += 1
        o = ops[key]; o['lines'] += 1
        m = code_of(r.get('CÓDIGO INSUMO')); mq = num(r.get('QUANTIDADE INSUMO'))
        if m:
            o['mat'][m] = o['mat'].get(m, 0.0) + (mq or 0.0)
            o['matn'][m] = o['matn'].get(m, 0) + 1
            if m not in desc_seen and r.get('DESCRIÇÃO INSUMO'):
                desc_seen[m] = r.get('DESCRIÇÃO INSUMO')
    op_rep = sum(1 for o in ops.values() if any(v > 1 for v in o['matn'].values()))
    if op_inc:
        q('warn', 'OP: quantidades divergentes entre linhas da mesma OP', 'Usada a primeira linha para QUANTIDADE OP/ATENDIDA.', op_inc)
    q('info', 'OP: insumo repetido na mesma OP', '%d OPs possuem o mesmo insumo em mais de uma linha. Conforme regra, as quantidades de INSUMO foram SOMADAS (nao foram excluidas) e a QUANTIDADE OP foi lida uma unica vez por OP/produto/filial. Podem ser linhas legitimas ou fluxos alternativos listados juntos: confirmar com a engenharia.' % op_rep, op_rep)
    zero_op = sum(1 for o in ops.values() if o['dk'] == 'zero')
    inv_op = sum(1 for o in ops.values() if o['dk'] not in ('ok', 'zero'))
    q('info', 'OP: datas zeradas (00/00/0000)', 'Interpretadas como ultimo dia do mes da atualizacao (%s).' % iso(month_end), zero_op)
    if inv_op:
        q('warn', 'OP: data de previsao invalida/ausente', 'Tratadas como ultimo dia do mes (premissa) e sinalizadas.', inv_op)
    for o in ops.values():
        o['rem'] = max(0.0, o['qty'] - o['att'])
        if o['dk'] != 'ok':
            o['d'] = month_end; o['z'] = 1
        else:
            o['z'] = 0

    # ---- OC
    ocs = []
    oc_keys = collections.Counter()
    for r in S['OC']:
        c = code_of(r.get('CÓDIGO')); qv = num(r.get('QUANTIDADE OC'))
        if not c or qv is None or qv <= 0:
            continue
        d, k = pdate(r.get('PRAZO OC'))
        z = 0
        if k != 'ok':
            d = month_end; z = 1
        seen(c, r)
        ocs.append({'id': r.get('OC', ''), 'c': c, 'n': r.get('DESCRIÇÃO', ''), 'qty': qv, 'd': d, 'z': z, 'sup': r.get('NOME FOR.', ''),
                    'br': r.get('FILIAL', ''), 'u': r.get('UNIDADE', ''), 'val': num(r.get('VALOR TOTAL')) or 0.0,
                    'vu': num(r.get('VALOR UNITARIO')), 'em': pdate(r.get('EMISSÃO OC'))[0]})
        oc_keys[(r.get('OC', ''), c)] += 1
    ocdup = sum(1 for v in oc_keys.values() if v > 1)
    q('info', 'OC: linhas com mesma OC+codigo', 'Mantidas separadas (quantidades/valores diferentes): QUANTIDADE OC e saldo pendente de cada linha.', ocdup)
    q('info', 'OC: datas zeradas', 'Interpretadas como ultimo dia do mes (%s).' % iso(month_end), sum(o['z'] for o in ocs))
    unit_mis = 0
    for o in ocs:
        su = items[o['c']]['u'] if o['c'] in items else None
        if su and o['u'] and su != o['u']:
            unit_mis += 1
            o['umis'] = 1
    if unit_mis:
        q('warn', 'OC: unidade diferente do cadastro SKU', 'Quantidades de OC em unidade diferente (ex.: MT x M2/KG). NAO convertidas: conferir antes de somar ao saldo.', unit_mis)

    # ---- PENDENCIAS
    orders = []
    for r in S['PENDENCIAS']:
        c = code_of(r.get('CÓD')); qv = num(r.get('QTD PEND'))
        if not c or qv is None or qv <= 0:
            continue
        d, k = pdate(r.get('ENTREGA'))
        imm = 1 if k != 'ok' else 0
        seen(c, r, 'DESC', 'UNIDADE')
        orders.append({'id': r.get('PEDIDO', ''), 'c': c, 'n': r.get('DESC', ''), 'qty': qv, 'd': d, 'imm': imm,
                       'cl': r.get('CL', ''), 'clc': r.get('CÓD CL', ''), 'st': r.get('SITUAÇÃO PED', ''), 'sel': r.get('VENDEDOR', ''),
                       'br': r.get('FILIAL', ''), 'em': pdate(r.get('EMISSÃO'))[0]})
    q('info', 'PENDENCIAS: datas zeradas', 'Pedidos de venda com ENTREGA 00/00/0000 = atendimento imediato.', sum(o['imm'] for o in orders))

    # ---- itens de documentos fora do SKU
    doc_codes = set(o['c'] for o in ops.values()) | set(m for o in ops.values() for m in o['mat']) | set(o['c'] for o in ocs) | set(o['c'] for o in orders)
    for c in doc_codes:
        if c not in items:
            items[c] = {'c': c, 'n': '', 'u': '', 'cv': '', 't': '', 'g': '', 'sk': 0}
    for c, it in items.items():
        if not it['n']:
            it['n'] = desc_seen.get(c, '')
        if not it['u']:
            it['u'] = unit_seen.get(c, '') or ''
    outside = collections.Counter()
    for sh, key in (('OUT.CL', 'CÓDIGO'), ('OUT.PROD', 'CÓDIGO'), ('IN.PROD', 'CÓDIGO'), ('IN.FOR', 'CÓDIGO'), ('OC', 'CÓDIGO'), ('PENDENCIAS', 'CÓD')):
        n_out = sum(1 for r in S[sh] if code_of(r.get(key)) not in sku_set)
        outside[sh] = n_out
        q('warn' if n_out else 'ok', '%s: linhas com codigo fora do SKU' % sh,
          '%d de %d linhas (%.0f%%). Esses codigos NAO possuem saldo na HIST.; nos documentos abertos (OP/OC/Pedidos) foram mantidos como itens "sem saldo informado".' % (n_out, len(S[sh]), 100.0 * n_out / max(1, len(S[sh]))), n_out)
    loaded = set(items)
    unl = set()
    for sh, key in (('OUT.CL', 'CÓDIGO'), ('OUT.PROD', 'CÓDIGO'), ('IN.PROD', 'CÓDIGO'), ('IN.FOR', 'CÓDIGO')):
        for r in S[sh]:
            cc = code_of(r.get(key))
            if cc and cc not in loaded:
                unl.add(cc)
    q('info', 'Codigos fora do SKU sem documento aberto', '%d codigos aparecem apenas em movimentos historicos (sem saldo na HIST. e sem OP/OC/pedido aberto); nao foram carregados como itens do painel, pois nao ha saldo nem programacao a projetar. Seu consumo entra no real x teorico (producao) quando aplicavel.' % len(unl), len(unl))
    op_out = sum(1 for o in ops.values() if o['c'] not in sku_set)
    mat_out = len({m for o in ops.values() for m in o['mat'] if m not in sku_set})
    q('warn', 'OP: produtos e insumos fora do SKU', '%d de %d OPs sao de produtos fora do SKU; %d insumos distintos das OPs nao possuem saldo. A V1 descartava esses registros; na V2 eles entram em PCP/MRP/Compras com saldo "nao informado" (nunca assumido como zero).' % (op_out, len(ops), mat_out), op_out)

    # ---- lead times (L.T)
    lt_sup = collections.defaultdict(lambda: {'lt': [], 'dl': []})
    lt_item = collections.defaultdict(lambda: {'lt': [], 'dl': []})
    lt_bad = 0
    sc_rows = collections.defaultdict(list)
    for r in S['L.T']:
        em, _ = pdate(r.get('EMISSÃO OC')); pz, _ = pdate(r.get('PRAZO OC')); en, _ = pdate(r.get('DATA ENTRADA'))
        if not (em and pz and en):
            lt_bad += 1
            continue
        lt = (en - em).days; dl = (en - pz).days
        if lt < 0:
            lt_bad += 1
            continue
        s = r.get('NOME FOR.', ''); c = code_of(r.get('CÓDIGO'))
        lt_sup[s]['lt'].append(lt); lt_sup[s]['dl'].append(dl)
        lt_item[c]['lt'].append(lt); lt_item[c]['dl'].append(dl)
        sc_rows[s].append({'en': en, 'em': em, 'pz': pz, 'c': c, 'oc': (r.get('OC') or '').strip(), 'qoc': num(r.get('QUANTIDADE OC')) or 0.0,
                           'qin': num(r.get('QUANTIDADE ENTRADA')) or 0.0, 'nf': r.get('NF', ''), 'lt': lt, 'dl': dl, 'pt': (pz - em).days})
    if lt_bad:
        q('warn', 'L.T: linhas sem datas validas', 'Ignoradas no calculo de lead time.', lt_bad)
    all_dl = [x for v in lt_sup.values() for x in v['dl']]
    all_lt = [x for v in lt_sup.values() for x in v['lt']]
    glob_delay = max(0, int(round(median([x for x in all_dl if x > 0]) or 0))) if all_dl else 0
    glob_lt = int(round(sum(all_lt) / len(all_lt))) if all_lt else None   # lead time = MEDIA real (L.T), conforme solicitado

    # nomes de fornecedor x codigo
    for_names = collections.defaultdict(set)
    for r in S['FOR.']:
        for_names[r.get('NOME FOR.', '')].add(code_of(r.get('CÓDIGO FOR.')))
    homon = sum(1 for v in for_names.values() if len(v) > 1)
    cl_names = collections.defaultdict(set)
    for r in S['CL.']:
        cl_names[r.get('NOME CL.', '')].add(code_of(r.get('CÓDIGO CL.')))
    homon_cl = sum(1 for v in cl_names.values() if len(v) > 1)
    q('info', 'FOR./CL.: homonimos preservados', 'Cadastros com CNPJs/codigos diferentes e nomes iguais foram mantidos separados (%d nomes de fornecedor e %d de cliente repetidos). OC/L.T trazem apenas o NOME do fornecedor; nesses casos o agrupamento por nome pode misturar fornecedores homonimos.' % (homon, homon_cl), homon + homon_cl)
    oc_names = {o['sup'] for o in ocs}
    q('info' if not any(len(for_names.get(n, ())) > 1 for n in oc_names) else 'warn', 'Fornecedores das OCs abertas com homonimos',
      'Fornecedores das OCs abertas cujo nome possui mais de um codigo em FOR.', sum(1 for n in oc_names if len(for_names.get(n, ())) > 1))
    cl_in_orders = {o['clc'] for o in orders}
    # ---- fornecedores (stats)
    sup_stats = {}
    for s, v in lt_sup.items():
        sup_stats[s] = {'n': len(v['lt']), 'ltMed': median(v['lt']), 'ltP90': pctl(v['lt'], .9),
                        'dlMed': median(v['dl']), 'pctLate': 100.0 * sum(1 for x in v['dl'] if x > 0) / len(v['dl']),
                        'homon': 1 if len(for_names.get(s, ())) > 1 else 0}

    # ---- F.T: fluxos
    ft = collections.defaultdict(lambda: collections.OrderedDict())
    ft_unit_mis = 0
    ft_dup = 0
    for r in S['F.T']:
        p = code_of(r.get('CÓDIGO')); m = code_of(r.get('CÓDIGO INSUMO')); tx = num(r.get('TAXA'))
        if not p or not m or tx is None:
            continue
        key = (r.get('FILIAL', ''), r.get('CÓDIGO FLUXO', ''))
        if m not in desc_seen and r.get('DESCRIÇÃO INSUMO'):
            desc_seen[m] = r.get('DESCRIÇÃO INSUMO')
        if m not in unit_seen and r.get('UNIDADE DE MEDIDA'):
            unit_seen[m] = r.get('UNIDADE DE MEDIDA')
        fl = ft[p].setdefault(key, {'f': key[0], 'c': key[1], 'n': r.get('FLUXO DE PROCESSO', ''), 'ins': {}})
        if m in fl['ins']:
            ft_dup += 1
        fl['ins'][m] = fl['ins'].get(m, 0.0) + tx
    n_multi = sum(1 for p, f in ft.items() if len(f) > 1)
    q('info', 'F.T: fluxos alternativos', '%d produtos possuem mais de um fluxo. Fluxos NUNCA sao somados: o teorico e apresentado como faixa (minimo-maximo entre fluxos) e o MRP indica o fluxo compativel.' % n_multi, n_multi)
    if ft_dup:
        q('warn', 'F.T: insumo repetido no mesmo fluxo', 'Taxas somadas dentro do mesmo fluxo.', ft_dup)

    # ---- OP x F.T consistencia
    op_cons = collections.Counter()
    for o in ops.values():
        fls = list(ft.get(o['c'], {}).values())
        if not fls:
            o['ftc'] = 'sem F.T'; op_cons['sem F.T'] += 1; continue
        match = None
        for fl in fls:
            if all(abs(fl['ins'].get(m, 0.0) * o['qty'] - v) <= 0.02 * max(1.0, v) for m, v in o['mat'].items()):
                match = fl; break
        if match:
            o['ftc'] = 'compativel'; o['flow'] = match['c'] + ' - ' + match['n']; op_cons['compativel'] += 1
        else:
            # mesmo conjunto de insumos com razao constante (k != 1): taxa da F.T em outra base (ex.: par x unidade, perda embutida)
            fk = None
            for fl in fls:
                if set(fl['ins']) == set(o['mat']) and o['qty'] > 0:
                    rs = [v / (fl['ins'][m] * o['qty']) for m, v in o['mat'].items() if fl['ins'][m] > 0]
                    if rs and len(rs) == len(o['mat']) and all(abs(r / rs[0] - 1) <= 0.02 for r in rs):
                        fk = rs[0]; o['flow'] = fl['c'] + ' - ' + fl['n']; break
            if fk is not None:
                o['ftc'] = 'fator'; o['fk'] = round(fk, 3); op_cons['fator'] += 1
            else:
                o['ftc'] = 'divergente'; op_cons['divergente'] += 1
    q('info', 'OP x F.T: consistencia dos insumos', 'Compativel com algum fluxo: %d | mesmos insumos com fator constante (taxa em outra base): %d | divergente (insumos/quantidades fora de qualquer fluxo cadastrado): %d | produto sem F.T: %d. Divergencia nao e erro confirmado (pode ser insumo substituto/fluxo nao cadastrado).' % (op_cons['compativel'], op_cons['fator'], op_cons['divergente'], op_cons['sem F.T']), op_cons['divergente'])

    # ------------------------------------------------------------------ campos por item
    sales_start_note = min([d for c in mv for d in [mv[c]['lastOut']] if d] or [ref])
    for c, it in items.items():
        m = mv.get(c)
        h = stock_hist.get(c, {})
        it['sd'] = iso(max(h)) if h else None
        it['st'] = r4(h[max(h)]) if h else None
        it['h'] = [[iso(d), r4(h[d])] for d in sorted(h)]
        it['sup'] = len(sup_codes.get(c, ()))
        # custo
        if c in price:
            it['co'] = price[c]; it['cs'] = 'tabela $'
        else:
            last_oc = None
            for o in ocs:
                if o['c'] == c and o['vu']:
                    last_oc = o['vu']
            if last_oc:
                it['co'] = last_oc; it['cs'] = 'OC aberta'
            else:
                it['co'] = None; it['cs'] = ''
        if m:
            it['sl'] = r4(m['sl']); it['sl90'] = r4(m['sl90']); it['cn'] = r4(m['cn']); it['cn90'] = r4(m['cn90'])
            it['ip'] = r4(m['ip']); it['if'] = r4(m['if']); it['in30'] = r4(m['in30'])
            it['lo'] = iso(m['lastOut']); it['li'] = iso(m['lastIn']); it['ls'] = iso(m['lastSale']); it['lc'] = iso(m['lastCons'])
            it['mo'] = [r4(x) for x in m['mo'][:ref.month]]
            it['hm'] = [[(d - ref).days, r4(v[0]), r4(v[1])] for d, v in sorted(m['hm'].items())]
        else:
            it['sl'] = it['sl90'] = it['cn'] = it['cn90'] = it['ip'] = it['if'] = it['in30'] = 0
            it['lo'] = it['li'] = it['ls'] = it['lc'] = None
            it['hm'] = []
            it['mo'] = [0] * ref.month
        out = (it['sl'] or 0) + (it['cn'] or 0)
        it['dB'] = r4(out / ndays)
        it['d90'] = r4(((it['sl90'] or 0) + (it['cn90'] or 0)) / 90.0)
        it['dm'] = ('Vendas + consumo produtivo' if it['sl'] and it['cn'] else 'Vendas' if it['sl'] else 'Consumo produtivo' if it['cn'] else 'Sem histórico')
        # origem de suprimento
        buys = (it['if'] or 0) > 0 or any(o['c'] == c for o in ocs) or c in lt_item
        prod = (it['ip'] or 0) > 0 or any(o['c'] == c for o in ops.values())
        it['or'] = 'Ambos' if buys and prod else 'Compra' if buys else 'Produção' if prod else 'Sem entradas'
        # lead time
        li_ = lt_item.get(c)
        it['lt'] = r4(sum(li_['lt']) / len(li_['lt'])) if li_ else None   # media (L.T)
        it['ltn'] = len(li_['lt']) if li_ else 0
        # dias sem saida
        if it['lo']:
            it['dso'] = (ref - datetime.date.fromisoformat(it['lo'])).days
        else:
            it['dso'] = None

    # ---- classificacao ABC (valor da saida anual) e XYZ
    valued = []
    for c, it in items.items():
        if not it['sk']:
            continue
        out = (it['sl'] or 0) + (it['cn'] or 0)
        if out > 0 and it['co']:
            valued.append((c, out * it['co']))
    valued.sort(key=lambda x: -x[1])
    tot_val = sum(v for _, v in valued) or 1.0
    acc = 0.0; abc = {}
    for c, v in valued:
        acc += v
        abc[c] = 'A' if acc - v < 0.80 * tot_val else ('B' if acc - v < 0.95 * tot_val else 'C')
    full_months = ref.month - 1 if ref.day < calendar.monthrange(ref.year, ref.month)[1] else ref.month
    for c, it in items.items():
        out = (it['sl'] or 0) + (it['cn'] or 0)
        if not it['sk']:
            it['abc'] = ''; it['xyz'] = ''
        else:
            it['abc'] = abc.get(c, 'Sem demanda' if out <= 0 else 'S/ preço')
            ms = it['mo'][:max(0, full_months)]
            if out <= 0:
                it['xyz'] = 'Sem demanda'
            elif len(ms) < 3 or statistics.mean(ms) <= 0:
                it['xyz'] = 'N/D'
            else:
                cv = statistics.pstdev(ms) / statistics.mean(ms)
                it['xyz'] = 'X' if cv <= 0.5 else ('Y' if cv <= 1.0 else 'Z')
                it['cvx'] = r4(cv)
        # valor / giro
        st = it['st']
        if st is not None and it['co']:
            it['val'] = r4(max(0.0, st) * it['co'])
        else:
            it['val'] = None
        it['giro'] = r4(it['dB'] * 365.0 / st) if (st and st > 0 and it['dB'] > 0) else None

    # ---- conciliacao HIST x movimentos
    recon_ok = recon_bad = 0
    r0_ok = r0_bad = 0            # sem ajustes (comparativo)
    ra_ok = ra_bad = ra0_ok = ra0_bad = 0   # somente intervalos que contem ajustes: com / sem
    for c, it in items.items():
        it['aj'] = aj_by_item.get(c, [])
        h = stock_hist.get(c, {})
        ds = sorted(h)
        rec = []
        m = mv.get(c)
        for i in range(1, len(ds)):
            d = ds[i]; delta = h[d] - h[ds[i - 1]]
            net = 0.0; aj = 0.0; has_aj_row = False
            if m:
                for (dd, sh), v in m['dayNet'].items():
                    if ds[i - 1] < dd <= d:
                        net += v
                        if sh == 'AJUSTES':
                            aj += v; has_aj_row = True
            rec.append([iso(d), r4(delta), r4(net), r4(delta - net), r4(aj)])
            good = abs(delta - net) <= TOL_UNITS
            good0 = abs(delta - (net - aj)) <= TOL_UNITS
            if good: recon_ok += 1
            else: recon_bad += 1
            if good0: r0_ok += 1
            else: r0_bad += 1
            if has_aj_row:
                if good: ra_ok += 1
                else: ra_bad += 1
                if good0: ra0_ok += 1
                else: ra0_bad += 1
        it['rec'] = rec
    q('info', 'Conciliacao HIST. x movimentos', 'Variacao do saldo entre snapshots consecutivos comparada ao liquido de IN.PROD + IN.FOR + AJUSTES - OUT.CL - OUT.PROD no intervalo (do dia seguinte ao snapshot anterior ate o snapshot). %d conferem (tolerancia %.0f un.), %d divergem. Divergencia e INDICIO (ex.: transferencias nao constam da planilha); acuracidade real exige contagem fisica.' % (recon_ok, TOL_UNITS, recon_bad), recon_bad)
    if has_aj:
        q('info', 'Efeito dos AJUSTES na conciliacao', 'Sem considerar a aba AJUSTES: %d conferem / %d divergem. Considerando AJUSTES: %d conferem / %d divergem. Nos intervalos que contem ajustes: %d conferem / %d divergem sem ajuste e %d conferem / %d divergem com ajuste.' % (r0_ok, r0_bad, recon_ok, recon_bad, ra0_ok, ra0_bad, ra_ok, ra_bad), ra_bad)
        tot_rows = len(S['AJUSTES'])
        q('info', 'AJUSTES de inventario incorporados', '%d linhas lidas (%d positivos, %d negativos). Regra: efeito no saldo definido pela coluna OPERACAO (Positivo soma |qtd|, Negativo subtrai |qtd|); a quantidade vem com sinal invertido nos negativos (%d linhas), o que e tratado. Entradas de ajuste: +%s un.; saidas: -%s un. Incluidos nos movimentos diarios, na conciliacao e na reconstrucao do historico.' % (tot_rows, aj_stat['positivo'], aj_stat['negativo'], aj_neg_inv, format(round(aj_net_in), ','), format(round(aj_net_out), ',')), tot_rows)
        out_sku = sum(1 for r in S['AJUSTES'] if code_of(r.get('CÓDIGO')) and code_of(r.get('CÓDIGO')) not in items)
        if out_sku:
            q('warn', 'AJUSTES de codigos fora da aba SKU', '%d linhas de ajuste referem codigos que nao estao na SKU: sao mantidas apenas nos movimentos (sem estoque/HIST para conciliar).' % out_sku, out_sku)
        anom = {k: v for k, v in aj_stat.items() if k not in ('positivo', 'negativo')}
        if anom:
            q('warn', 'Anomalias na aba AJUSTES', ' | '.join('%s: %d' % kv for kv in anom.items()) + '. Linhas de quantidade zero nao alteram saldo; linhas com operacao desconhecida ou data invalida foram ignoradas.', sum(anom.values()))
        dup = collections.Counter(tuple(sorted(r.items())) for r in S['AJUSTES'])
        ndup = sum(v - 1 for v in dup.values() if v > 1)
        if ndup:
            q('info', 'Linhas identicas em AJUSTES', '%d linhas repetem exatamente outra linha. Foram MANTIDAS (podem ser ajustes legitimos repetidos); se forem duplicidade de extracao, o saldo reconstruido sera distorcido.' % ndup, ndup)
    neg = sum(1 for it in items.values() if it['st'] is not None and it['st'] < 0)
    q('warn' if neg else 'ok', 'Saldos negativos na HIST.', 'Estoque negativo e inconsistencia de sistema/apontamento: tratado como ruptura fisica e sinalizado para inventario.', neg)
    q('info', 'Precos (tabela $)', 'Cobertura: %d de %d SKUs. Precos da tabela $ coincidem (+-5%%) com o valor unitario das OCs em apenas parte dos casos comparaveis; a tabela $ e tratada como CUSTO UNITARIO (definicao do negocio): valor de estoque, excesso e capital parado = saldo x custo.' % (sum(1 for it in items.values() if it['sk'] and it['cs'] == 'tabela $'), sum(1 for it in items.values() if it['sk'])))

    # ------------------------------------------------------------------ eventos
    for it in items.values():
        it['ev'] = {'oc': [], 'op': [], 'ped': [], 'mat': []}
    me_off = (month_end - ref).days

    def off(d):
        return (d - ref).days

    # tabelas de documentos (indices)
    op_list = []
    for key, o in sorted(ops.items(), key=lambda kv: (kv[1]['d'] or month_end, kv[0])):
        op_list.append(o)
    ins_unk = {m for o in op_list if o['rem'] > 0 for m in o['mat'] if items.get(m, {}).get('st') is None}
    ops_unk = sum(1 for o in op_list if o['rem'] > 0 and any(items.get(m, {}).get('st') is None for m in o['mat']))
    if ins_unk:
        q('warn', 'Insumos de OP sem saldo na HIST.', '%d insumos usados em OPs abertas nao tem saldo na HIST. (fora do SKU): %d OPs abertas nao podem ter a liberacao de insumos confirmada (aparecem como "Sem saldo"). Inclua esses insumos na HIST./SKU.' % (len(ins_unk), ops_unk), len(ins_unk))
    for i, o in enumerate(op_list):
        o['i'] = i
    for i, o in enumerate(ocs):
        o['i'] = i
        sh = sup_stats.get(o['sup'])
        o['sh'] = int(max(0, round(sh['dlMed']))) if sh and sh['n'] >= 3 and sh['dlMed'] is not None else glob_delay
        o['shsrc'] = 'fornecedor' if (sh and sh['n'] >= 3) else 'global'
    for i, o in enumerate(orders):
        o['i'] = i

    for o in ocs:
        items[o['c']]['ev']['oc'].append([off(o['d']), r4(o['qty']), o['id'], o['sup'], o['z'], o['sh'], o['i'], o.get('umis', 0)])
    for o in op_list:
        if o['rem'] > 0:
            items[o['c']]['ev']['op'].append([off(o['d']), r4(o['rem']), o['id'], o['st'], o['z'], o['i']])
        if o['qty'] > 0 and o['rem'] > 0:
            ratio = o['rem'] / o['qty']
            for m_, need in o['mat'].items():
                if need > 0:
                    items[m_]['ev']['mat'].append([off(o['d']), r4(need * ratio), o['id'], o['z'], o['i']])
    for o in orders:
        d = o['d']
        items[o['c']]['ev']['ped'].append([off(d) if d else 0, r4(o['qty']), o['id'], o['imm'], o['cl'], o['i']])

    # ------------------------------------------------------------------ cobertura comercial (planejado)
    ord_by_item = collections.defaultdict(list)
    for o in orders:
        ord_by_item[o['c']].append(o)
    for c, lst in ord_by_item.items():
        it = items[c]
        known = it['st'] is not None
        pool = max(0.0, it['st'] or 0.0)
        sup_ev = []
        for e in it['ev']['op']:
            if e[0] >= 0:
                sup_ev.append([e[0], e[1], 'OP', e[2]])
        for e in it['ev']['oc']:
            if e[0] >= 0:
                sup_ev.append([e[0], e[1], 'OC', e[2]])
        sup_ev.sort(key=lambda x: x[0])
        late_sup = sum(e[1] for e in it['ev']['op'] if e[0] < 0) + sum(e[1] for e in it['ev']['oc'] if e[0] < 0)

        def okey(o):
            late_or_imm = o['imm'] or (o['d'] and o['d'] < ref)
            return (0 if late_or_imm else 1, o['d'] or ref, o['id'])
        for o in sorted(lst, key=okey):
            need = o['qty']
            late_or_imm = bool(o['imm'] or (o['d'] and o['d'] < ref))
            due = 0 if late_or_imm else off(o['d'])
            o['late'] = 1 if (o['d'] and o['d'] < ref) else 0
            if not known:
                o['cov'] = 'INDETERMINADO'; o['covs'] = 0; o['covx'] = 0; o['eta'] = None; o['sf'] = need
                o['why'] = 'Item sem saldo na HIST.: cobertura de estoque desconhecida.'
                continue
            from_stock = min(pool, need); pool -= from_stock; need -= from_stock
            used = collections.Counter(); eta = None
            on_time = True
            for e in sup_ev:
                if need <= 1e-9:
                    break
                if e[1] <= 1e-9:
                    continue
                take = min(e[1], need); e[1] -= take; need -= take; used[e[2]] += take
                eta = e[0] if eta is None else max(eta, e[0])
                if e[0] > due or late_or_imm:
                    on_time = False
            o['covs'] = r4(from_stock); o['covx'] = r4(sum(used.values())); o['sf'] = r4(need)
            o['eta'] = iso(ref + datetime.timedelta(days=eta)) if eta is not None else None
            if need > 1e-9:
                o['cov'] = 'EM RISCO'
                o['why'] = 'Sem entrada programada suficiente' + (' (há %s em OP/OC atrasada, não garantida)' % round(late_sup, 2) if late_sup > 0 else '') + '.'
            elif sum(used.values()) <= 1e-9:
                o['cov'] = 'ATENDÍVEL'; o['why'] = 'Coberto pelo saldo atual.'
            elif not on_time:
                o['cov'] = 'EM RISCO'
                o['why'] = 'Cobertura chega apos a entrega prometida' if not late_or_imm else 'Pedido vencido/imediato depende de entrada futura'
                o['why'] += ' (%s).' % ', '.join('%s %s' % (k, round(v, 2)) for k, v in used.items())
            else:
                o['cov'] = 'DEP. PRODUÇÃO' if used['OP'] >= used['OC'] else 'DEP. COMPRAS'
                o['why'] = 'Depende de entrada prevista: %s.' % ', '.join('%s %s' % (k, round(v, 2)) for k, v in used.items())
    for o in orders:
        o.setdefault('cov', 'INDETERMINADO'); o.setdefault('covs', 0); o.setdefault('covx', 0); o.setdefault('eta', None); o.setdefault('sf', o['qty']); o.setdefault('why', '')
        o.setdefault('late', 1 if (o['d'] and o['d'] < ref) else 0)

    # ------------------------------------------------------------------ producao: real x teorico (nivel material)
    ip_by = {c: mv[c]['ip'] for c in mv if mv[c]['ip'] > 0}
    th = collections.defaultdict(lambda: [0.0, 0.0])
    produced_with_ft = produced_without_ft = 0.0
    n_with = n_without = 0
    for p, qty in ip_by.items():
        fls = list(ft.get(p, {}).values())
        if not fls:
            n_without += 1; produced_without_ft += qty; continue
        n_with += 1; produced_with_ft += qty
        mats = set(m_ for fl in fls for m_ in fl['ins'])
        for m_ in mats:
            rates = [fl['ins'].get(m_, 0.0) for fl in fls]
            th[m_][0] += qty * min(rates); th[m_][1] += qty * max(rates)
    q('info', 'Producao: cobertura da F.T sobre IN.PROD', '%d produtos com entrada de producao possuem F.T e %d nao (sem teorico). Teorico = quantidade produzida x taxa, em faixa (min-max) entre fluxos alternativos.' % (n_with, n_without), n_without)
    prod_rows = []
    for m_, (lo, hi) in th.items():
        real = mv[m_]['cn'] if m_ in mv else 0.0
        it = items.get(m_) or {}
        cost = price.get(m_)
        row = {'c': m_, 'n': desc_seen.get(m_, (items.get(m_) or {}).get('n', '')), 'u': (items.get(m_) or {}).get('u') or unit_seen.get(m_, ''),
               'lo': r4(lo), 'hi': r4(hi), 'real': r4(real), 'co': cost}
        if real > hi * 1.02 + 1e-9:
            row['dev'] = r4(real - hi); row['cls'] = 'ACIMA'
        elif real < lo * 0.98 - 1e-9:
            row['dev'] = r4(real - lo); row['cls'] = 'ABAIXO'
        else:
            row['dev'] = 0; row['cls'] = 'DENTRO'
        base = hi if row['cls'] == 'ACIMA' else (lo if row['cls'] == 'ABAIXO' else (lo + hi) / 2.0)
        row['pct'] = r4(100.0 * row['dev'] / base) if base > 0 else None
        row['cdev'] = r4(row['dev'] * cost) if cost else None
        prod_rows.append(row)
    prod_rows.sort(key=lambda r: -abs(r['cdev'] if r['cdev'] is not None else (r['dev'] or 0)))
    cons_all = []
    for c, m in mv.items():
        if m['cn'] > 0:
            cons_all.append((c, m['cn']))

    # ------------------------------------------------------------------ series / evolucao
    def classify(stock, daily, known):
        if stock is None:
            return 'Sem saldo'
        if stock <= 0:
            return 'Ruptura física' if (daily > 0 or known) else 'Zerado s/ demanda'
        if daily <= 0:
            return 'Sem demanda'
        cov = stock / daily
        return 'Crítico' if cov <= CRIT_DAYS else ('Saudável' if cov <= EXCESS_DAYS else 'Excesso')
    evo = []
    for d in snap_dates:
        cnt = collections.Counter(); val = 0.0
        for c, it in items.items():
            if not it['sk']:
                continue
            h = stock_hist.get(c, {})
            if d not in h:
                continue
            cnt[classify(h[d], it['dB'], bool(it['ev']['ped'] or it['ev']['mat']))] += 1
            if it['co']:
                val += max(0.0, h[d]) * it['co']
        evo.append({'d': iso(d), 'cls': dict(cnt), 'val': r4(val)})
    months = []
    for i in range(ref.month):
        ms = month_series.get(i, {})
        months.append({'m': '%04d-%02d' % (ref.year, i + 1), 'sales': r4(ms.get('OUT.CL', 0)), 'salesN': int(ms.get('OUT.CL#', 0)),
                       'cons': r4(ms.get('OUT.PROD', 0)), 'consN': int(ms.get('OUT.PROD#', 0)),
                       'inprodN': int(ms.get('IN.PROD#', 0)), 'inforN': int(ms.get('IN.FOR#', 0))})

    # ------------------------------------------------------------------ o que mudou desde o snapshot anterior
    prev = snap_dates[-2] if len(snap_dates) > 1 else None
    chg = {'prev': iso(prev), 'ref': iso(ref), 'recv': [], 'prod': [], 'sales': [], 'aj': [], 'nrecv': 0, 'nprod': 0, 'nsales': 0}
    if prev:
        for it in items.values():
            h = stock_hist.get(it['c'], {})
            sp = h.get(prev)
            it['sp'] = r4(sp) if sp is not None else None
            it['clsP'] = classify(sp, it['dB'], bool(it['ev']['ped'] or it['ev']['mat'])) if (it['sk'] and sp is not None) else None
        def inwin(d):
            return d is not None and prev < d <= ref
        for r in S['IN.FOR']:
            d, _ = pdate(r.get('DATA ENTRADA')); qv = num(r.get('QUANTIDADE ENTRADA')); c = code_of(r.get('CÓDIGO'))
            if c and qv and inwin(d):
                chg['nrecv'] += 1; chg['recv'].append([iso(d), c, r.get('NOME FOR.', ''), r4(qv)])
        for r in S['IN.PROD']:
            d, _ = pdate(r.get('DATA ENTRADA')); qv = num(r.get('QUANTIDADE ENTRADA')); c = code_of(r.get('CÓDIGO'))
            if c and qv and inwin(d):
                chg['nprod'] += 1; chg['prod'].append([iso(d), c, r4(qv)])
        for r in S['OUT.CL']:
            d, _ = pdate(r.get('DATA SAÍDA')); qv = num(r.get('QUANTIDADE SAIDA')); c = code_of(r.get('CÓDIGO'))
            if c and qv and inwin(d):
                chg['nsales'] += 1; chg['sales'].append([iso(d), c, r4(qv), r.get('NOME CL.', '')])
        for c, lst in aj_by_item.items():
            for dd, eff in lst:
                if prev < datetime.date.fromisoformat(dd) <= ref:
                    chg['aj'].append([dd, c, eff])
    else:
        for it in items.values():
            it['sp'] = None; it['clsP'] = None
        q('warn', 'Sem snapshot anterior', 'A HIST. tem apenas uma data: o bloco "O que mudou" nao pode ser calculado.', 1)

    # ------------------------------------------------------------------ saida
    sku_n = sum(1 for it in items.values() if it['sk'])
    # lista de itens: SKU + documentos abertos
    item_list = []
    for c, it in items.items():
        item_list.append(it)
    item_list.sort(key=lambda it: (0 if it['sk'] else 1, it['c']))

    def out_op(o):
        return {'i': o['i'], 'id': o['id'], 'c': o['c'], 'n': o['n'], 'qty': r4(o['qty']), 'att': r4(o['att']), 'rem': r4(o['rem']),
                'd': iso(o['d']), 'z': o['z'], 'raw': o['raw'], 'st': o['st'], 'br': o['br'], 'cl': o['cl'], 'ftc': o['ftc'], 'flow': o.get('flow', ''), 'fk': o.get('fk'),
                'mat': [[m_, r4(v), o['matn'][m_]] for m_, v in o['mat'].items()]}

    def out_oc(o):
        return {'i': o['i'], 'id': o['id'], 'c': o['c'], 'n': o['n'], 'qty': r4(o['qty']), 'd': iso(o['d']), 'z': o['z'], 'sup': o['sup'],
                'br': o['br'], 'u': o['u'], 'val': r4(o['val']), 'sh': o['sh'], 'shsrc': o['shsrc'], 'umis': o.get('umis', 0),
                'em': iso(o['em'])}

    def out_ord(o):
        return {'i': o['i'], 'id': o['id'], 'c': o['c'], 'n': o['n'], 'qty': r4(o['qty']), 'd': iso(o['d']), 'imm': o['imm'], 'late': o['late'],
                'cl': o['cl'], 'st': o['st'], 'sel': o['sel'], 'br': o['br'], 'em': iso(o['em']), 'cov': o['cov'], 'covs': o['covs'], 'covx': o['covx'],
                'eta': o['eta'], 'sf': o['sf'], 'why': o['why']}

    flows_out = {}
    mnames = {}
    for c0 in list(items):
        if c0 in ft:
            flows_out[c0] = [{'f': fl['f'], 'c': fl['c'], 'n': fl['n'], 'ins': {m_: r4(v) for m_, v in fl['ins'].items()}} for fl in ft[c0].values()]
            for fl in ft[c0].values():
                for m_ in fl['ins']:
                    if m_ not in items and m_ not in mnames:
                        mnames[m_] = [desc_seen.get(m_, ''), unit_seen.get(m_, '')]

    # ---- scorecard de fornecedores (L.T): pontualidade, atendimento de quantidade, previsibilidade
    open_keys = {((o['id'] or '').strip(), o['c']) for o in ocs}
    d90s = ref - datetime.timedelta(days=90)
    def mean(xs):
        return sum(xs) / len(xs) if xs else None
    sc_out = {}
    for s, rows in sc_rows.items():
        n = len(rows)
        dls = [x['dl'] for x in rows]
        late = [x for x in dls if x > OTD_TOL]
        pont = 100.0 * (n - len(late)) / n
        grp = collections.OrderedDict()
        for x in rows:
            g = grp.setdefault((x['oc'], x['c'], x['qoc']), {'qoc': x['qoc'], 'qin': 0.0})
            g['qin'] += x['qin']
        ng = len(grp); under = over = popen = ok_g = 0
        for (oc_, c_, q_), g in grp.items():
            if q_ <= 0:
                ok_g += 1; continue
            if g['qin'] < q_ * (1 - FILL_TOL):
                if (oc_, c_) in open_keys:
                    popen += 1      # saldo ainda aberto na OC: entrega parcial, nao e divergencia
                else:
                    under += 1
            elif g['qin'] > q_ * (1 + FILL_TOL):
                over += 1
            else:
                ok_g += 1
        evalg = max(1, ng - popen)
        qty_pct = 100.0 * (evalg - under - over) / evalg
        mlate = median(late) if late else 0.0      # mediana: robusta a datas com erro de digitacao
        prev_pct = 100.0 * max(0.0, 1.0 - mlate / 10.0) if late else 100.0
        score = 0.5 * pont + 0.3 * qty_pct + 0.2 * prev_pct
        cls = 'Amostra pequena' if ng < SC_MIN_N else ('Confiável' if score >= 80 else ('Atenção' if score >= 60 else 'Avaliar substituição'))
        r90 = [x for x in rows if x['en'] >= d90s]; rpr = [x for x in rows if x['en'] < d90s]
        t90 = 100.0 * sum(1 for x in r90 if x['dl'] <= OTD_TOL) / len(r90) if r90 else None
        tpr = 100.0 * sum(1 for x in rpr if x['dl'] <= OTD_TOL) / len(rpr) if rpr else None
        its = collections.Counter(x['c'] for x in rows)
        last = sorted(rows, key=lambda x: x['en'], reverse=True)[:30]
        sc_out[s] = {'ng': ng, 'ltAvg': mean([x['lt'] for x in rows]), 'ltProm': mean([x['pt'] for x in rows]), 'dlAvg': mean(dls),
                     'dlLate': mlate if late else 0.0, 'dlMax': max(dls), 'pont': pont, 'qty': qty_pct, 'under': under, 'over': over, 'popen': popen,
                     'fill': (sum(g['qin'] for g in grp.values() if g['qoc'] > 0) / max(1e-9, sum(g['qoc'] for g in grp.values())) * 100.0),
                     'score': score, 'scls': cls, 't90': t90, 'tPrev': tpr, 'n90': len(r90),
                     'items': [[c_, k_] for c_, k_ in its.most_common(40)],
                     'last': [[iso(x['en'].date() if hasattr(x['en'], 'date') else x['en']), x['oc'], x['c'], r4(x['qoc']), r4(x['qin']), x['dl']] for x in last]}
    q('info', 'Scorecard de fornecedores (L.T)', 'Nota = 50%% pontualidade (entrega <= prazo da OC +%d d) + 30%% atendimento de quantidade (entrada dentro de +-%d%% da OC; entrega parcial com saldo ainda aberto na aba OC nao penaliza) + 20%% previsibilidade (atraso MEDIANO das entregas atrasadas; 10 d ou mais zera). Classes: >=80 Confiavel, 60-79 Atencao, <60 Avaliar substituicao; menos de %d linhas = Amostra pequena. Lead time = MEDIA emissao->entrada da propria L.T (prazo informado nao e usado).' % (OTD_TOL, int(FILL_TOL * 100), SC_MIN_N), len(sc_out))
    sup_list = []
    for s in sorted(oc_names | set(sup_stats) | set(sc_out)):
        st = sup_stats.get(s, {})
        row = {'s': s, **{k: (r4(v) if isinstance(v, float) else v) for k, v in st.items()}}
        if s in sc_out:
            row['sc'] = {k: (r4(v) if isinstance(v, float) else v) for k, v in sc_out[s].items()}
        sup_list.append(row)

    payload = {
        'v': VERSION,
        'meta': {'ref': iso(ref), 'monthEnd': iso(month_end), 'monthEndOffset': me_off, 'yearStart': iso(year_start), 'ndays': ndays,
                 'generated': datetime.datetime.now().strftime('%Y-%m-%d %H:%M'), 'source': os.path.basename(src),
                 'snapshots': [iso(d) for d in snap_dates], 'prev': iso(prev), 'sheetRows': sheet_rows, 'globalDelay': glob_delay, 'globalLT': glob_lt,
                 'params': {'crit': CRIT_DAYS, 'excess': EXCESS_DAYS, 'opShift': OP_SHIFT_CONSERV, 'target': TARGET_COVER, 'tol': TOL_UNITS},
                 'skuCount': sku_n, 'itemCount': len(item_list), 'fullMonths': full_months},
        'items': item_list, 'ops': [out_op(o) for o in op_list], 'ocs': [out_oc(o) for o in ocs], 'orders': [out_ord(o) for o in orders],
        'suppliers': sup_list, 'chg': chg, 'flows': flows_out, 'mnames': mnames, 'quality': quality, 'evo': evo, 'months': months,
        'production': {'rows': prod_rows[:400], 'total': len(prod_rows), 'withFT': n_with, 'withoutFT': n_without,
                       'producedWithFT': r4(produced_with_ft), 'producedWithoutFT': r4(produced_without_ft)},
    }
    stats = {'items': len(item_list), 'sku': sku_n, 'ops': len(op_list), 'ocs': len(ocs), 'orders': len(orders), 'ref': iso(ref),
             'secs': round(time.time() - t0, 1), 'quality': len(quality)}
    return payload, stats


def render(payload, template):
    raw = json.dumps(payload, ensure_ascii=False, separators=(',', ':'), allow_nan=False)
    raw = raw.replace('</', '<\\/').replace('\u2028', '\\u2028').replace('\u2029', '\\u2029')
    return template.replace('/*__DATA__*/null', raw)


def safe_write(dest, html, keep=5):
    """Grava em arquivo temporario, valida, guarda a versao anterior e troca de forma atomica."""
    folder = os.path.dirname(os.path.abspath(dest)) or '.'
    tmp = os.path.join(folder, '.novo_' + os.path.basename(dest))
    with open(tmp, 'w', encoding='utf-8', newline='\n') as f:
        f.write(html)
    with open(tmp, 'r', encoding='utf-8') as f:
        chk = f.read()
    if len(chk) < 20000 or '</html>' not in chk or 'const D={' not in chk:
        os.remove(tmp)
        raise DataError('Validacao do HTML gerado falhou; versao anterior preservada.')
    if os.path.exists(dest):
        bdir = os.path.join(folder, 'anteriores')
        os.makedirs(bdir, exist_ok=True)
        stamp = datetime.datetime.fromtimestamp(os.path.getmtime(dest)).strftime('%Y-%m-%d_%H%M%S')
        base, ext = os.path.splitext(os.path.basename(dest))
        shutil.copy2(dest, os.path.join(bdir, '%s_%s%s' % (base, stamp, ext)))
        olds = sorted(x for x in os.listdir(bdir) if x.startswith(base + '_'))
        for x in olds[:-keep]:
            try:
                os.remove(os.path.join(bdir, x))
            except OSError:
                pass
    os.replace(tmp, dest)


def main(argv):
    global LOGF
    if sys.version_info < (3, 8):
        print('ERRO: e necessario Python 3.8 ou superior.')
        return 2
    try:
        sys.stdout.reconfigure(errors='replace')
    except Exception:  # noqa
        pass
    src = argv[1] if len(argv) > 1 else None
    if not src:
        cands = [x for x in os.listdir(HERE) if re.match(r'(?i)^cadastros.*\.xlsx$', x) and not x.startswith('~$')]
        if not cands:
            log('ERRO: informe a planilha ou coloque um Cadastros*.xlsx nesta pasta.')
            return 2
        src = max((os.path.join(HERE, x) for x in cands), key=os.path.getmtime)
    dest = argv[2] if len(argv) > 2 else os.path.join(HERE, 'Supply_Chain_Analytics_V2.html')
    LOGF = os.path.join(os.path.dirname(os.path.abspath(dest)), 'atualizacao.log')
    try:
        log('Supply Chain Analytics V%s' % VERSION)
        log('Planilha: %s' % src)
        payload, stats = build(src)
        html = render(payload, TEMPLATE)
        safe_write(dest, html)
    except DataError as e:
        log('ERRO: %s' % e)
        return 2
    except Exception as e:  # noqa
        log('ERRO inesperado: %s' % e)
        traceback.print_exc()
        return 3
    log('OK: %s (%.1f MB) | itens %d (SKU %d) | OPs %d | OCs %d | pedidos %d | data-base %s | %ss' % (
        dest, os.path.getsize(dest) / 1048576.0, stats['items'], stats['sku'], stats['ops'], stats['ocs'], stats['orders'], stats['ref'], stats['secs']))
    return 0


TEMPLATE = r'''<!doctype html>
<html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Supply Chain Analytics V2 | Painel Integrado</title>
<style>
:root{--bg:#0d1420;--bg2:#121c2c;--card:#162235;--card2:#1b2a40;--line:#2a3b54;--tx:#e8eef6;--mut:#93a7c0;--pri:#2fb8aa;--pri2:#1a8f85;--bad:#f0627a;--badbg:#4d2030;--warn:#f2b548;--warnbg:#4f3a17;--ok:#4fcfa6;--okbg:#15443c;--info:#6aa8ff;--infobg:#1f3a63;--mutbg:#243247;--c-plan:#2fb8aa;--c-cons:#f2b548;--c-sim:#b392ff;--shadow:0 8px 28px #0007;color-scheme:dark}
:root[data-theme=light]{--bg:#f2f5f9;--bg2:#e8edf3;--card:#fff;--card2:#f4f7fb;--line:#d3dce8;--tx:#16222f;--mut:#566a82;--pri:#0e8f84;--pri2:#0b7a70;--bad:#c4304a;--badbg:#fbdfe4;--warn:#9a6200;--warnbg:#fdecc8;--ok:#0a7a5a;--okbg:#d5f2e8;--info:#1f5fc2;--infobg:#dce9fd;--mutbg:#e4eaf2;--c-plan:#0e8f84;--c-cons:#c27a00;--c-sim:#7a4cd6;--shadow:0 8px 24px #0002;color-scheme:light}
@media(prefers-color-scheme:light){:root:not([data-theme=dark]){--bg:#f2f5f9;--bg2:#e8edf3;--card:#fff;--card2:#f4f7fb;--line:#d3dce8;--tx:#16222f;--mut:#566a82;--pri:#0e8f84;--pri2:#0b7a70;--bad:#c4304a;--badbg:#fbdfe4;--warn:#9a6200;--warnbg:#fdecc8;--ok:#0a7a5a;--okbg:#d5f2e8;--info:#1f5fc2;--infobg:#dce9fd;--mutbg:#e4eaf2;--c-plan:#0e8f84;--c-cons:#c27a00;--c-sim:#7a4cd6;--shadow:0 8px 24px #0002;color-scheme:light}}
*{box-sizing:border-box}html{scroll-behavior:smooth}body{margin:0;background:var(--bg);color:var(--tx);font:14px/1.45 "Segoe UI",Inter,system-ui,-apple-system,Arial,sans-serif;-webkit-text-size-adjust:100%}
a{color:var(--info);text-decoration:none}a:hover{text-decoration:underline}
header.top{display:flex;align-items:center;gap:16px;justify-content:space-between;padding:14px 24px;background:var(--bg2);border-bottom:1px solid var(--line);flex-wrap:wrap}
header.top h1{font-size:19px;margin:0;letter-spacing:.2px}header.top .sub{color:var(--mut);font-size:12px;margin-top:2px}
.hdr-r{display:flex;gap:8px;align-items:center;flex-wrap:wrap}
.tag{font-size:12px;color:var(--mut);background:var(--card2);border:1px solid var(--line);border-radius:8px;padding:5px 9px;white-space:nowrap}
.tag b{color:var(--tx)}
nav#nav{display:flex;gap:6px;overflow-x:auto;padding:10px 24px 0;background:var(--bg2);border-bottom:1px solid var(--line);position:sticky;top:0;z-index:30;scrollbar-width:thin}
nav#nav button{background:transparent;color:var(--mut);border:0;border-bottom:3px solid transparent;padding:9px 13px;font:inherit;font-weight:600;cursor:pointer;white-space:nowrap;border-radius:8px 8px 0 0}
nav#nav button:hover{color:var(--tx);background:var(--card2)}nav#nav button.on{color:var(--tx);border-bottom-color:var(--pri)}
nav#nav .badge{display:inline-block;min-width:18px;padding:0 5px;margin-left:6px;border-radius:9px;background:var(--badbg);color:var(--bad);font-size:11px;text-align:center}
.filters{display:flex;gap:10px;flex-wrap:wrap;align-items:end;padding:10px 24px;background:var(--bg);border-bottom:1px solid var(--line)}
.filters label,.ctl label{display:block;font-size:11px;color:var(--mut);margin-bottom:3px;text-transform:uppercase;letter-spacing:.4px}
input,select,textarea{background:var(--card);color:var(--tx);border:1px solid var(--line);border-radius:8px;padding:8px 10px;font:inherit;min-width:0;max-width:100%}
input[type=search]{width:260px}input[type=number]{width:96px}select{padding-right:6px}
input:focus-visible,select:focus-visible,button:focus-visible,a:focus-visible{outline:2px solid var(--pri);outline-offset:1px}
.btn{background:var(--card2);color:var(--tx);border:1px solid var(--line);border-radius:8px;padding:8px 12px;font:inherit;font-weight:600;cursor:pointer}
.btn:hover{border-color:var(--pri)}.btn.pri{background:var(--pri2);border-color:var(--pri);color:#fff}.btn.sm{padding:5px 9px;font-size:12px}
main{max-width:1680px;margin:0 auto;padding:20px 24px 60px}
h2{font-size:20px;margin:6px 0 14px}h3{font-size:15px;margin:0 0 10px}h4{margin:0 0 6px;font-size:13px}
.sub-nav{display:flex;gap:6px;flex-wrap:wrap;margin:0 0 14px}
.sub-nav button,.chip{background:var(--card);border:1px solid var(--line);color:var(--mut);border-radius:20px;padding:6px 13px;font:inherit;font-size:12.5px;font-weight:600;cursor:pointer}
.sub-nav button.on,.chip.on{background:var(--pri2);border-color:var(--pri);color:#fff}
.cards{display:grid;grid-template-columns:repeat(auto-fill,minmax(210px,1fr));gap:12px;margin:0 0 16px}
.card,.panel{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:15px 16px}
.panel{margin:0 0 16px}
.kpi{cursor:default;position:relative;overflow:hidden}.kpi.link{cursor:pointer}.kpi.link:hover{border-color:var(--pri)}
.kpi .l{font-size:11.5px;color:var(--mut);text-transform:uppercase;letter-spacing:.4px}
.kpi .v{font-size:27px;font-weight:750;margin:5px 0 2px;font-variant-numeric:tabular-nums}.kpi .d{font-size:12px;color:var(--mut)}
.kpi.bad .v{color:var(--bad)}.kpi.warn .v{color:var(--warn)}.kpi.ok .v{color:var(--ok)}.kpi.info .v{color:var(--info)}
.kpi:before{content:"";position:absolute;left:0;top:0;bottom:0;width:4px;background:var(--line)}
.kpi.bad:before{background:var(--bad)}.kpi.warn:before{background:var(--warn)}.kpi.ok:before{background:var(--ok)}.kpi.info:before{background:var(--info)}
.grid2{display:grid;grid-template-columns:1.2fr 1fr;gap:16px}.grid3{display:grid;grid-template-columns:repeat(3,1fr);gap:16px}
.tw{overflow:auto;max-height:560px;border:1px solid var(--line);border-radius:10px}
table{border-collapse:collapse;width:100%;font-size:12.5px}
th,td{padding:8px 10px;border-bottom:1px solid var(--line);text-align:left;white-space:nowrap}
td.r,th.r{text-align:right;font-variant-numeric:tabular-nums}td.w{white-space:normal;min-width:240px}
th{background:var(--card2);position:sticky;top:0;z-index:1;color:var(--mut);cursor:pointer;user-select:none;font-size:11.5px;text-transform:uppercase;letter-spacing:.3px}
th.on:after{content:" ▲"}th.on.desc:after{content:" ▼"}
tbody tr:hover td{background:var(--card2)}tr.sel td{background:var(--infobg)}
.tbar{display:flex;justify-content:space-between;align-items:center;gap:8px;margin:0 0 8px;flex-wrap:wrap}.tbar .n{color:var(--mut);font-size:12px}
.pill{display:inline-block;border-radius:20px;padding:2px 9px;font-size:11px;font-weight:700;white-space:nowrap}
.p-bad{background:var(--badbg);color:var(--bad)}.p-warn{background:var(--warnbg);color:var(--warn)}.p-ok{background:var(--okbg);color:var(--ok)}.p-info{background:var(--infobg);color:var(--info)}.p-mut{background:var(--mutbg);color:var(--mut)}
.callout{border-left:3px solid var(--pri);background:var(--card2);border-radius:6px;padding:10px 13px;margin:0 0 14px;font-size:12.8px;line-height:1.6}
.callout.warn{border-color:var(--warn)}.callout.bad{border-color:var(--bad)}.callout.info{border-color:var(--info)}
.mut{color:var(--mut)}.small{font-size:12px}.mono{font-family:Consolas,monospace}.nowrap{white-space:nowrap}
.ctl{display:flex;gap:10px;flex-wrap:wrap;align-items:end;margin:0 0 12px}
.legend{display:flex;gap:14px;flex-wrap:wrap;font-size:12px;color:var(--mut);margin:6px 0}.legend i{display:inline-block;width:12px;height:3px;margin-right:6px;vertical-align:middle;border-radius:2px}
.chart{position:relative}.chart svg{width:100%;height:auto;display:block}
#tip{position:fixed;pointer-events:none;display:none;background:var(--card2);border:1px solid var(--line);border-radius:9px;padding:9px 11px;font-size:12px;z-index:100;box-shadow:var(--shadow);max-width:320px;line-height:1.5}
.bars{display:grid;gap:6px}.bar{display:grid;grid-template-columns:150px 1fr 150px;gap:8px;align-items:center;font-size:12px}.bar .t{height:14px;background:var(--mutbg);border-radius:7px;overflow:hidden}.bar .t i{display:block;height:100%;border-radius:7px}
.modal{position:fixed;inset:0;background:#0009;z-index:60;display:none;align-items:flex-start;justify-content:center;padding:4vh 14px;overflow:auto}
.modal.on{display:flex}.modal .box{background:var(--bg);border:1px solid var(--line);border-radius:16px;padding:20px;width:min(1100px,100%);box-shadow:var(--shadow)}
.modal .x{float:right}
.rec{display:grid;gap:8px}.rec .it{padding:10px 12px;border-radius:10px;border:1px solid var(--line);background:var(--card2);font-size:13px}
.rec .it.bad{border-color:var(--bad)}.rec .it.warn{border-color:var(--warn)}.rec .it.ok{border-color:var(--ok)}
.fx{font-family:Consolas,monospace;background:var(--card2);border:1px solid var(--line);border-radius:6px;padding:2px 6px;font-size:12px}
details{margin:0 0 10px}summary{cursor:pointer;font-weight:650}
.foot{color:var(--mut);font-size:12px;margin-top:26px;line-height:1.7}
.dot{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:6px}
.empty{padding:22px;text-align:center;color:var(--mut)}
@media(max-width:980px){.grid2,.grid3{grid-template-columns:1fr}main{padding:14px 12px 50px}header.top,.filters,nav#nav{padding-left:12px;padding-right:12px}input[type=search]{width:100%}.filters>div{flex:1 1 140px}}
@media print{nav#nav,.filters,.btn,.sub-nav{display:none}body{background:#fff;color:#000}}

.grid2>*,.grid3>*,.cards>*,.panel,main{min-width:0}.tw{max-width:100%}.ctl select{max-width:100%}

#ftoggle{display:none}@media(max-width:980px){#ftoggle{display:inline-block}.filters.closed{display:none}header.top .sub{display:none}.kpi .v{font-size:23px}h2{font-size:18px}}

.gs{position:relative}.gs input{width:260px;max-width:100%;padding:6px 10px;border-radius:9px;border:1px solid var(--line);background:var(--card);color:inherit;font:inherit;font-size:13px}
#gsr{display:none;position:absolute;right:0;top:100%;margin-top:4px;z-index:50;width:min(480px,92vw);max-height:60vh;overflow:auto;background:var(--card);border:1px solid var(--line);border-radius:10px;box-shadow:0 8px 30px rgba(0,0,0,.35)}
#gsr button{display:block;width:100%;text-align:left;background:none;border:0;border-bottom:1px solid var(--line);color:inherit;font:inherit;font-size:13px;padding:7px 10px;cursor:pointer}#gsr button:hover{background:var(--hover,rgba(127,127,127,.15))}
#prof{max-width:170px}details.panel>summary{font-size:15px;margin-bottom:6px}
.hdr-r{flex-wrap:wrap}@media(max-width:980px){.gs{flex:1 1 100%}.gs input{width:100%}}

</style></head><body>
<header class="top"><div><h1>◈ Supply Chain Analytics <span style="font-weight:400;color:var(--mut)">V2</span></h1><div class="sub">Estoque · PCP · Compras · Produção · Comercial — painel offline, dados incorporados</div></div><div class="hdr-r"><div class="gs"><input id="gs" type="search" placeholder="🔎 Buscar item, pedido, OP, OC, fornecedor, cliente…" autocomplete="off" aria-label="Busca global"><div id="gsr"></div></div><select id="prof" class="btn sm" title="Perfil: mostra só os módulos do setor" aria-label="Perfil"></select><button class="btn sm" id="lnk" title="Copiar link direto para esta tela">🔗 Link</button><span class="tag" id="meta"></span><span class="tag" id="meta2"></span><button class="btn sm" id="ftoggle">☰ Filtros</button><button class="btn sm" id="theme" title="Alternar tema claro/escuro">◐ Tema</button></div></header>
<nav id="nav" aria-label="Módulos"></nav>
<div class="filters closed" id="f"></div>
<main id="view" aria-live="polite"></main>
<div class="modal" id="modal"><div class="box" id="mbody"></div></div>
<div id="tip" role="tooltip"></div>
<script>
'use strict';
const D=/*__DATA__*/null;
const META=D.meta,PRM=META.params;
const $=(s,r)=>(r||document).querySelector(s),$$=(s,r)=>[...(r||document).querySelectorAll(s)];
const nf=(n,d)=>n==null||(typeof n==='number'&&!isFinite(n))?'—':Number(n).toLocaleString('pt-BR',{minimumFractionDigits:0,maximumFractionDigits:d==null?0:d});
const money=n=>n==null||!isFinite(n)?'—':Number(n).toLocaleString('pt-BR',{style:'currency',currency:'BRL',maximumFractionDigits:0});
const esc=s=>String(s==null?'':s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const [RY,RM,RD]=META.ref.split('-').map(Number),REF0=Date.UTC(RY,RM-1,RD);
const isoOff=o=>new Date(REF0+o*864e5).toISOString().slice(0,10);
const offOf=s=>Math.round((Date.parse(s+'T00:00:00Z')-REF0)/864e5);
const fd=s=>{if(!s)return '—';const p=s.split('-');return p[2]+'/'+p[1]+'/'+p[0]};
const fds=s=>{if(!s)return '—';const p=s.split('-');return p[2]+'/'+p[1]};
const WD=['dom','seg','ter','qua','qui','sex','sáb'];const wd=iso=>WD[new Date(iso+'T12:00:00Z').getUTCDay()];
const H_EOM=META.monthEndOffset>=1?META.monthEndOffset:30;
const HZ={eom:H_EOM,30:30,60:60,90:90};
const IT=new Map(D.items.map(i=>[i.c,i]));
const CLS_ORDER=['Ruptura física','Crítico','Saudável','Excesso','Sem demanda','Zerado s/ demanda','Sem saldo'];
const CLS_TONE={'Ruptura física':'bad','Crítico':'warn','Saudável':'ok','Excesso':'info','Sem demanda':'mut','Zerado s/ demanda':'mut','Sem saldo':'mut'};
const CLS_COLOR={'Ruptura física':'#f0627a','Crítico':'#f2b548','Saudável':'#4fcfa6','Excesso':'#6aa8ff','Sem demanda':'#7d8ea6','Zerado s/ demanda':'#4a5a72','Sem saldo':'#37455a'};

/* ------------------------------------------------------------ estado */
const state={hb:'mes',tab:'exec',sub:{},code:null,hz:'eom',scen:{plan:true,cons:true,sim:false},
  sim:{mult:1,ocAdd:0,opAdd:0,late:'exclude',lateAt:7,stock:null,exd:7,exq:0,dem:'ytd'},
  f:{q:'',type:'',cls:'',abc:'',scope:'sku'},tbl:{},chip:{}};
const SCEN={
  plan:{k:'plan',name:'Planejado',dem:'ytd',mult:1,ocMode:'none',ocAdd:0,opAdd:0,late:'exclude',lateAt:1,stock:null,extra:[]},
  cons:{k:'cons',name:'Conservador',dem:'max',mult:1,ocMode:'hist',ocAdd:0,opAdd:PRM.opShift,late:'exclude',lateAt:1,stock:null,extra:[]}
};
function simScen(){const s=state.sim;return {k:'sim',name:'Simulado',dem:s.dem,mult:s.mult,ocMode:'none',ocAdd:s.ocAdd,opAdd:s.opAdd,late:s.late,lateAt:s.lateAt,stock:s.stock,extra:s.exq>0?[{d:s.exd,q:s.exq}]:[]}}

/* ------------------------------------------------------------ motor de projeção */
// Saldo(t)=Saldo(t-1)+Entradas(t)-Saídas(t); Saídas = demanda conhecida (pedidos + materiais das OPs) + demanda adicional estimada.
function project(it,sc,H){
  const n=H+1,oc=new Float64Array(n),op=new Float64Array(n),pd=new Float64Array(n),mt=new Float64Array(n),xr=new Float64Array(n);
  const s0=sc.stock!=null?sc.stock:(it.st==null?0:it.st);
  let lateOC=0,lateOP=0,beyond=0;
  for(const e of it.ev.oc){let d=e[0];
    if(d<0){if(sc.late==='at')d=Math.max(1,sc.lateAt);else{lateOC+=e[1];continue}}
    else d=Math.max(1,d)+(sc.ocMode==='hist'?e[5]:0)+sc.ocAdd;
    if(d>H){beyond+=e[1];continue}oc[d]+=e[1]}
  for(const e of it.ev.op){let d=e[0];
    if(d<0){if(sc.late==='at')d=Math.max(1,sc.lateAt);else{lateOP+=e[1];continue}}
    else d=Math.max(1,d)+sc.opAdd;
    if(d>H){beyond+=e[1];continue}op[d]+=e[1]}
  for(const x of sc.extra){if(x.q>0&&x.d>=1&&x.d<=H)xr[x.d]+=x.q}
  let known=0;
  for(const e of it.ev.ped){const d=(e[3]||e[0]<=0)?1:e[0];if(d<=H){pd[d]+=e[1];known+=e[1]}}
  for(const e of it.ev.mat){const d=e[0]<=0?1:e[0];if(d<=H){mt[d]+=e[1];known+=e[1]}}
  const base=(sc.dem==='max'?Math.max(it.dB||0,it.d90||0):(it.dB||0))*sc.mult;
  const addTot=Math.max(0,base*H-known),add=addTot/H;
  const rows=[{t:0,bal:s0,oc:0,op:0,xr:0,ped:0,mat:0,add:0}];
  let bal=s0,zero=null,crit=null,min=s0,minT=0;
  const hasDem=(base>0||known>0)&&(it.st!=null||sc.stock!=null),thr=PRM.crit*base;
  if(hasDem&&s0<=0)zero=0;
  const knownStock=it.st!=null||sc.stock!=null;
  if(base>0&&knownStock&&s0<=thr)crit=0;
  for(let t=1;t<=H;t++){
    bal=bal+oc[t]+op[t]+xr[t]-pd[t]-mt[t]-add;
    rows.push({t,bal,oc:oc[t],op:op[t],xr:xr[t],ped:pd[t],mat:mt[t],add});
    if(hasDem&&zero==null&&bal<=1e-9)zero=t;
    if(base>0&&knownStock&&crit==null&&bal<=thr)crit=t;
    if(bal<min){min=bal;minT=t}
  }
  return {rows,s0,base,add,known,H,thr,zero,crit,end:bal,min,minT,short:hasDem?Math.max(0,-min):0,lateOC,lateOP,beyond,addTot,unk:it.st==null&&sc.stock==null};
}
const PC={};
function proj(it,k,H){const key=it.c+'|'+k+'|'+H;return PC[key]||(PC[key]=project(it,SCEN[k],H))}
const curH=()=>HZ[state.hz];

/* ------------------------------------------------------------ preparação dos itens */
function classify(it){
  if(it.st==null)return 'Sem saldo';
  const dem=it.dB>0||it.known;
  if(it.st<=0)return dem?'Ruptura física':'Zerado s/ demanda';
  if(!(it.dB>0))return 'Sem demanda';
  const c=it.st/it.dB;return c<=PRM.crit?'Crítico':c<=PRM.excess?'Saudável':'Excesso';
}
function ltExp(it){return it.lt!=null?it.lt:(META.globalLT||15)}
const vals=D.items.filter(i=>i.val>0).map(i=>i.val).sort((a,b)=>a-b);
const P90=vals.length?vals[Math.floor(vals.length*.9)]:Infinity;
D.items.forEach(it=>{
  it.known=(it.ev.ped.length+it.ev.mat.length)>0;
  it.cov=(it.st>0&&it.dB>0)?it.st/it.dB:null;
  it.cls=classify(it);
  it.excQty=(it.cls==='Excesso')?it.st-PRM.excess*it.dB:0;
  it.excVal=it.co&&it.excQty>0?it.excQty*it.co:null;
  it.bucket=null;
  if(it.sk&&it.st>0){if(it.dso==null||it.dso>=90)it.bucket='90+';else if(it.dso>=60)it.bucket='60–89';else if(it.dso>=30)it.bucket='30–59'}
  it.recBad=it.rec.some(r=>Math.abs(r[3])>PRM.tol);
  it.hay=(it.c+' '+it.n+' '+(it.g||'')).toLowerCase();
  // ranking de suspeita de divergência (indício, não erro confirmado)
  let sc=0;const why=[];
  if(it.sk&&it.st>0){
    if(it.bucket==='90+'){sc+=40;why.push(it.dso==null?'sem saída em '+RY:'≥90 dias sem saída')}else if(it.bucket==='60–89'){sc+=28;why.push('60–89 dias sem saída')}else if(it.bucket==='30–59'){sc+=15;why.push('30–59 dias sem saída')}
    if(it.in30>0&&(!it.lo||(it.li&&it.li>it.lo))){sc+=10;why.push('entrada recente sem saída posterior')}
  }
  if(it.sk&&it.recBad){sc+=25;why.push('HIST × movimentos não concilia')}
  if(it.sk&&it.st<0){sc+=30;why.push('saldo negativo')}
  if(sc>0){if(it.val>=P90&&it.val>0){sc+=15;why.push('valor no top 10%')}if(it.abc==='A'){sc+=10;why.push('curva A')}else if(it.abc==='B')sc+=5}
  it.susp=Math.min(100,sc);it.suspWhy=why;
});
D.ops.forEach(o=>{o.off=offOf(o.d);o.late=o.off<0;o.today=o.off===0});
D.ocs.forEach(o=>{o.off=offOf(o.d);o.late=o.off<0;o.today=o.off===0});
D.orders.forEach(o=>{o.off=o.d?offOf(o.d):0});
const SUP=new Map(D.suppliers.map(s=>[s.s,s]));
const OPBY=new Map(D.ops.map(o=>[o.id+'|'+o.c,o]));

/* ------------------------------------------------------------ recomendações */
function onTimeSupply(it,win){let s=0;for(const e of it.ev.oc)if(e[0]>=0&&e[0]<=win)s+=e[1];for(const e of it.ev.op)if(e[0]>=0&&e[0]<=win)s+=e[1];return s}
function sugQty(it){
  if(!(it.dB>0||it.known))return 0;
  const win=Math.round(ltExp(it)+PRM.target);let kn=0;
  for(const e of it.ev.ped)if(((e[3]||e[0]<=0)?0:e[0])<=win)kn+=e[1];
  for(const e of it.ev.mat)if(Math.max(0,e[0])<=win)kn+=e[1];
  const need=Math.max((it.dB||0)*win,kn);
  return Math.max(0,need-Math.max(0,it.st||0)-onTimeSupply(it,win));
}
function recommend(it,H){
  const R=[];const p=proj(it,'plan',H),c=proj(it,'cons',H);
  const lt=ltExp(it),ltTxt=it.lt!=null?'LT do item '+nf(it.lt,0)+' d (n='+it.ltn+')':'LT global '+lt+' d (sem histórico do item)';
  if(it.st==null){R.push({t:'warn',x:'Item sem saldo na HIST.: o estoque inicial é desconhecido e NÃO foi assumido como zero. A projeção é relativa (parte de 0). Informe o saldo no cenário Simulado ou inclua o código no SKU/HIST.'});}
  const nextIn=[...it.ev.oc.filter(e=>e[0]>=0).map(e=>({d:e[0],t:'OC',id:e[2]})),...it.ev.op.filter(e=>e[0]>=0).map(e=>({d:e[0],t:'OP',id:e[2]}))].sort((a,b)=>a.d-b.d)[0];
  const lateIn=it.ev.oc.filter(e=>e[0]<0).length+it.ev.op.filter(e=>e[0]<0).length;
  if(it.st!=null&&it.cls==='Ruptura física'){
    R.push({t:'bad',x:'Ruptura física: saldo '+nf(it.st,2)+' '+it.u+(it.st<0?' (NEGATIVO — inconsistência de apontamento/estoque; incluir em inventário).':'.')+(nextIn&&nextIn.d<=7?' Próxima entrada '+nextIn.t+' '+nextIn.id+' em '+fds(isoOff(nextIn.d))+': acompanhar.':' Sem entrada programada nos próximos 7 dias.')});
  }else if(it.cls==='Crítico'){R.push({t:'warn',x:'Cobertura crítica: '+nf(it.cov,1)+' dias (≤ '+PRM.crit+').'})}
  if(p.zero!=null&&p.zero>0)R.push({t:'bad',x:'Ruptura projetada (planejado) em '+fd(isoOff(p.zero))+' (D+'+p.zero+'). Saldo final '+nf(p.end,2)+' '+it.u+'; déficit máximo '+nf(p.short,2)+'.'});
  else if(p.zero==null&&c.zero!=null)R.push({t:'warn',x:'Sem ruptura no cenário planejado, mas o conservador projeta ruptura em '+fd(isoOff(c.zero))+' (atrasos históricos do fornecedor / demanda recente maior).'});
  if(p.crit!=null&&p.crit>0&&p.zero==null)R.push({t:'warn',x:'Entra na faixa crítica (≤ '+PRM.crit+' dias de cobertura) em '+fd(isoOff(p.crit))+'.'});
  if(p.zero!=null&&it.sk){
    const q=sugQty(it);
    const act=it.or==='Produção'?'programar/antecipar OP':it.or==='Compra'?'emitir/antecipar OC':it.or==='Ambos'?'emitir OC ou programar OP (definir pela política do item)':'definir origem de suprimento (sem entradas no ano)';
    if(nextIn&&nextIn.d>p.zero)R.push({t:'bad',x:'A próxima entrada ('+nextIn.t+' '+nextIn.id+', '+fd(isoOff(nextIn.d))+') chega DEPOIS da ruptura: antecipar em ≥ '+(nextIn.d-p.zero)+' dias ou complementar. '+(q>0?'Quantidade sugerida adicional: '+nf(q,1)+' '+it.u+'.':'')});
    else if(!nextIn)R.push({t:'bad',x:'Sem OC/OP em aberto: '+act+'. '+ltTxt+'. Quantidade sugerida para '+PRM.target+' dias de cobertura após o LT: '+nf(q,1)+' '+it.u+'.'});
    else R.push({t:'warn',x:'Há entrada programada ('+nextIn.t+' '+nextIn.id+', '+fd(isoOff(nextIn.d))+') mas o saldo ainda fica negativo; reforçar com '+nf(q,1)+' '+it.u+' ('+act+'). '+ltTxt+'.'});
  }
  if(lateIn)R.push({t:'warn',x:lateIn+' entrada(s) de OC/OP ATRASADA(S) neste item não são tratadas como garantidas. Confirmar nova data com Compras/PCP e reprogramar.'});
  if(it.cls==='Excesso')R.push({t:'info',x:'Excesso: cobertura de '+nf(it.cov,0)+' dias (> '+PRM.excess+'). Quantidade acima de '+PRM.excess+' dias: '+nf(it.excQty,1)+' '+it.u+(it.excVal?' (≈ '+money(it.excVal)+' indicativo)':'')+'. Suspender novas compras/OPs e avaliar cancelar/reprogramar entradas.'});
  if(it.cls==='Sem demanda'&&it.sk)R.push({t:'info',x:'Saldo '+nf(it.st,2)+' '+it.u+' sem demanda no ano: avaliar estoque parado (liquidar/remanejar/descontinuar) e priorizar contagem.'});
  if(it.recBad)R.push({t:'warn',x:'Saldo HIST. não concilia com os movimentos em pelo menos um dia (ver ficha): INDÍCIO de divergência — priorizar contagem cíclica. Não é erro confirmado.'});
  if(!R.length)R.push({t:'ok',x:'Sem alertas para o horizonte selecionado.'});
  return R;
}

/* ------------------------------------------------------------ filtros e utilitários de UI */
function passItem(it){
  const f=state.f;
  if(f.scope==='sku'&&!it.sk)return false;
  if(f.type&&it.t!==f.type)return false;
  if(f.cls&&it.cls!==f.cls)return false;
  if(f.abc&&it.abc!==f.abc)return false;
  if(f.q&&!it.hay.includes(f.q))return false;
  return true;
}
function passDoc(code,extra){
  const f=state.f,it=IT.get(code);
  if(f.type&&(!it||it.t!==f.type))return false;
  if(f.abc&&(!it||it.abc!==f.abc))return false;
  if(f.cls&&(!it||it.cls!==f.cls))return false;
  if(f.q){const hay=((it?it.hay:code)+' '+(extra||'')).toLowerCase();if(!hay.includes(f.q))return false}
  return true;
}
const pill=(t,tone)=>'<span class="pill p-'+(tone||'mut')+'">'+esc(t)+'</span>';
const clsPill=c=>pill(c,CLS_TONE[c]||'mut');
const lnk=c=>'<a href="#" data-item="'+esc(c)+'" class="mono">'+esc(c)+'</a>';
const prioOf=off=>off<0?['ATRASADO','bad']:off===0?['HOJE','warn']:['PROGRAMADO','ok'];
function kpi(l,v,d,tone,go){return '<div class="card kpi '+(tone||'')+(go?' link':'')+'"'+(go?' data-go="'+esc(go)+'"':'')+'><div class="l">'+l+'</div><div class="v">'+v+'</div><div class="d">'+(d||'')+'</div></div>'}
function callout(t,tone){return '<div class="callout '+(tone||'')+'">'+t+'</div>'}
function chips(id,opts){const cur=state.chip[id]||'';return '<div class="sub-nav">'+opts.map(o=>'<button class="chip'+(cur===o[0]?' on':'')+'" data-chip="'+id+'" data-v="'+esc(o[0])+'">'+esc(o[1])+'</button>').join('')+'</div>'}
function subnav(id,opts){const cur=state.sub[id]||opts[0][0];return '<div class="sub-nav">'+opts.map(o=>'<button class="'+(cur===o[0]?'on':'')+'" data-sub="'+id+'" data-v="'+o[0]+'">'+o[1]+'</button>').join('')+'</div>'}
const subOf=(id,def)=>state.sub[id]||def;

/* tabela genérica: cols=[[titulo,fn(r)->html,{s:sortFn,c:csvFn,a:'r',w:1}]] */
const TB={};
function table(id,cols,rows,opt){
  opt=opt||{};const st=state.tbl[id]||(state.tbl[id]={sort:opt.sort==null?-1:opt.sort,dir:opt.dir||'desc',lim:opt.lim||100});
  TB[id]={cols,rows,name:opt.csv||id};
  let data=rows;
  if(st.sort>=0&&cols[st.sort]){const c=cols[st.sort],sf=(c[2]&&c[2].s)||(r=>{const v=c[1](r);return typeof v==='string'?v.replace(/<[^>]+>/g,''):v});
    const m=st.dir==='desc'?-1:1;data=rows.slice().sort((a,b)=>{let x=sf(a),y=sf(b);if(x==null&&y==null)return 0;if(x==null)return 1;if(y==null)return -1;return (typeof x==='number'&&typeof y==='number'?x-y:String(x).localeCompare(String(y),'pt-BR'))*m})}
  const shown=data.slice(0,st.lim);
  const th=cols.map((c,i)=>'<th class="'+((c[2]&&c[2].a==='r')?'r ':'')+(st.sort===i?'on '+(st.dir==='desc'?'desc':''):'')+'" data-sort="'+id+'" data-i="'+i+'">'+c[0]+'</th>').join('');
  const body=shown.map(r=>'<tr'+(opt.rowAttr?opt.rowAttr(r):'')+'>'+cols.map(c=>'<td class="'+((c[2]&&c[2].a==='r')?'r':'')+((c[2]&&c[2].w)?' w':'')+'">'+c[1](r)+'</td>').join('')+'</tr>').join('');
  return '<div class="tbar"><span class="n">'+nf(rows.length)+' registro(s)'+(rows.length>shown.length?' · exibindo '+nf(shown.length):'')+'</span><span>'+(rows.length>shown.length?'<button class="btn sm" data-more="'+id+'">Mostrar +200</button> ':'')+'<button class="btn sm" data-csv="'+id+'">Exportar CSV</button></span></div>'
    +'<div class="tw"><table><thead><tr>'+th+'</tr></thead><tbody>'+(body||'<tr><td colspan="'+cols.length+'" class="empty">Sem registros para os filtros atuais</td></tr>')+'</tbody></table></div>';
}
function csvOf(id){
  const t=TB[id];if(!t)return;const st=state.tbl[id];
  let data=t.rows;if(st&&st.sort>=0&&t.cols[st.sort]){const c=t.cols[st.sort],sf=(c[2]&&c[2].s)||(r=>String(c[1](r)).replace(/<[^>]+>/g,''));const m=st.dir==='desc'?-1:1;data=t.rows.slice().sort((a,b)=>{let x=sf(a),y=sf(b);if(x==null)return 1;if(y==null)return -1;return (typeof x==='number'&&typeof y==='number'?x-y:String(x).localeCompare(String(y),'pt-BR'))*m})}
  const cell=(c,r)=>{let v=(c[2]&&c[2].c)?c[2].c(r):String(c[1](r)).replace(/<[^>]+>/g,'').replace(/&amp;/g,'&').replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&#39;/g,"'").replace(/&quot;/g,'"');return v==null?'':v};
  downloadCSV(t.name+'.csv',t.cols.map(c=>c[0].replace(/<[^>]+>/g,'')),data.map(r=>t.cols.map(c=>cell(c,r))));
}
function downloadCSV(name,heads,rows){
  const cv=v=>{v=v==null?'':(typeof v==='number'?String(Math.round(v*1e4)/1e4).replace('.',','):String(v));return '"'+v.replace(/"/g,'""')+'"'};
  const csv=[heads,...rows].map(r=>r.map(cv).join(';')).join('\r\n');
  const a=document.createElement('a');a.href=URL.createObjectURL(new Blob(['﻿'+csv],{type:'text/csv;charset=utf-8'}));a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),1500);
}

/* ------------------------------------------------------------ gráficos SVG */
function niceTicks(lo,hi,n){if(hi===lo){hi=lo+1}const span=hi-lo,step0=span/n,mag=Math.pow(10,Math.floor(Math.log10(step0))),f=step0/mag,step=(f<1.5?1:f<3?2:f<7?5:10)*mag;const a=Math.floor(lo/step)*step,b=Math.ceil(hi/step)*step,t=[];for(let v=a;v<=b+step/2;v+=step)t.push(+v.toFixed(10));return t}
const tipEl=()=>$('#tip');
function showTip(e,html){const t=tipEl();t.innerHTML=html;t.style.display='block';const w=t.offsetWidth,h=t.offsetHeight;let x=e.clientX+14,y=e.clientY+14;if(x+w>innerWidth-8)x=e.clientX-w-14;if(y+h>innerHeight-8)y=innerHeight-h-8;t.style.left=Math.max(4,x)+'px';t.style.top=Math.max(4,y)+'px'}
function hideTip(){tipEl().style.display='none'}
function lineChart(el,model){
  // model: {series:[{k,name,color,dash,pts:[y...]}], days:[iso...], thr, events:[{t,kind}], H, tipFn(t)}
  const W=Math.max(520,el.clientWidth||900),Hh=Math.round(Math.min(380,Math.max(260,W*.36))),L=70,R=16,T=14,B=34,w=W-L-R,h=Hh-T-B;
  let lo=0,hi=0;model.series.forEach(s=>s.pts.forEach(v=>{if(v==null)return;if(v<lo)lo=v;if(v>hi)hi=v}));if(model.thr>hi)hi=model.thr;
  const pad=(hi-lo||1)*.08;lo=lo<0?lo-pad:0;hi+=pad;const tk=niceTicks(lo,hi,5);lo=tk[0];hi=tk[tk.length-1];
  const N=model.days.length-1||1,X=i=>L+i*w/N,Y=v=>T+(hi-v)*h/(hi-lo);
  let s='<svg viewBox="0 0 '+W+' '+Hh+'" role="img" aria-label="Projeção de estoque">';
  tk.forEach(v=>{s+='<line x1="'+L+'" x2="'+(W-R)+'" y1="'+Y(v)+'" y2="'+Y(v)+'" stroke="var(--line)" stroke-width="1"/><text x="'+(L-8)+'" y="'+(Y(v)+4)+'" text-anchor="end" fill="var(--mut)" font-size="11">'+nf(v,Math.abs(hi-lo)<10?1:0)+'</text>'});
  const stepX=Math.max(1,Math.ceil(model.days.length/10));
  model.days.forEach((d,i)=>{if(i%stepX===0||(i===N&&N%stepX>stepX*0.6))s+='<text x="'+X(i)+'" y="'+(Hh-12)+'" text-anchor="middle" fill="var(--mut)" font-size="11">'+fds(d)+'</text>'});
  if(lo<0)s+='<rect x="'+L+'" y="'+Y(0)+'" width="'+w+'" height="'+(Y(lo)-Y(0))+'" fill="var(--bad)" opacity=".07"/>';
  s+='<line x1="'+L+'" x2="'+(W-R)+'" y1="'+Y(0)+'" y2="'+Y(0)+'" stroke="var(--bad)" stroke-width="1.3" stroke-dasharray="5 4"/>';
  if(model.thr>0)s+='<line x1="'+L+'" x2="'+(W-R)+'" y1="'+Y(model.thr)+'" y2="'+Y(model.thr)+'" stroke="var(--warn)" stroke-width="1.2" stroke-dasharray="2 4"/><text x="'+(W-R-4)+'" y="'+(Y(model.thr)-5)+'" text-anchor="end" fill="var(--warn)" font-size="10.5">limite crítico ('+PRM.crit+' d)</text>';
  model.events.forEach(e=>{const x=X(e.t);s+='<path d="M'+x+' '+(T+h)+' l-5 8 h10 z" fill="'+(e.kind==='in'?'var(--ok)':'var(--info)')+'" opacity=".85"/>'});
  model.series.forEach(se=>{let d='',pen=false;se.pts.forEach((v,i)=>{if(v==null){pen=false;return}d+=(pen?'L':'M')+X(i).toFixed(1)+' '+Y(v).toFixed(1);pen=true});s+='<path d="'+d+'" fill="none" stroke="'+se.color+'" stroke-width="2.4" stroke-linejoin="round" '+(se.dash?'stroke-dasharray="7 5"':'')+'/>'});
  if(model.todayIdx!=null&&model.todayIdx>0){const xt=X(model.todayIdx);s+='<line x1="'+xt+'" x2="'+xt+'" y1="'+T+'" y2="'+(T+h)+'" stroke="var(--mut)" stroke-width="1.2" stroke-dasharray="3 3"/><text x="'+(xt+4)+'" y="'+(T+11)+'" fill="var(--mut)" font-size="10.5">data-base</text>'}
  (model.snaps||[]).forEach(p=>{s+='<circle cx="'+X(p.i)+'" cy="'+Y(p.v)+'" r="4.5" fill="var(--card)" stroke="'+p.color+'" stroke-width="2.2"/>'});
  s+='<line id="cx" x1="0" x2="0" y1="'+T+'" y2="'+(T+h)+'" stroke="var(--mut)" stroke-width="1" style="display:none"/><rect id="cov" x="'+L+'" y="'+T+'" width="'+w+'" height="'+h+'" fill="transparent" style="cursor:crosshair"/></svg>';
  el.innerHTML=s;
  const cov=$('#cov',el),cx=$('#cx',el),svg=$('svg',el);
  cov.onmousemove=ev=>{const r=svg.getBoundingClientRect(),sx=W/r.width,px=(ev.clientX-r.left)*sx,i=Math.max(0,Math.min(N,Math.round((px-L)/w*N)));cx.setAttribute('x1',X(i));cx.setAttribute('x2',X(i));cx.style.display='';showTip(ev,model.tipFn(i))};
  cov.onmouseleave=()=>{cx.style.display='none';hideTip()};
}
function stackBars(items,keys,colors,opt){
  // items:[{label,vals:{k:n}}]
  const W=Math.max(420,(opt&&opt.w)||560),Hh=210,L=44,B=30,T=10,w=W-L-10,h=Hh-T-B;
  const mx=Math.max(1,...items.map(i=>keys.reduce((a,k)=>a+(i.vals[k]||0),0))),tk=niceTicks(0,mx,4),top=tk[tk.length-1];
  let s='<svg viewBox="0 0 '+W+' '+Hh+'">';tk.forEach(v=>{const y=T+(top-v)*h/top;s+='<line x1="'+L+'" x2="'+(W-10)+'" y1="'+y+'" y2="'+y+'" stroke="var(--line)"/><text x="'+(L-6)+'" y="'+(y+4)+'" text-anchor="end" fill="var(--mut)" font-size="11">'+nf(v)+'</text>'});
  const bw=Math.min(70,w/items.length*.6);
  items.forEach((it,i)=>{const cxx=L+(i+.5)*w/items.length;let acc=0;keys.forEach(k=>{const v=it.vals[k]||0;if(!v)return;const y1=T+(top-acc-v)*h/top,hh=v*h/top;s+='<rect x="'+(cxx-bw/2)+'" y="'+y1+'" width="'+bw+'" height="'+hh+'" fill="'+colors[k]+'"><title>'+esc(it.label+' · '+k+': '+nf(v))+'</title></rect>';acc+=v});s+='<text x="'+cxx+'" y="'+(Hh-10)+'" text-anchor="middle" fill="var(--mut)" font-size="11">'+esc(it.label)+'</text>'});
  return s+'</svg>';
}
function columnChart(items,color,title){
  const W=620,Hh=210,L=52,B=30,T=10,w=W-L-10,h=Hh-T-B,mx=Math.max(1,...items.map(i=>i.v)),tk=niceTicks(0,mx,4),top=tk[tk.length-1];
  let s='<svg viewBox="0 0 '+W+' '+Hh+'" role="img" aria-label="'+esc(title)+'">';tk.forEach(v=>{const y=T+(top-v)*h/top;s+='<line x1="'+L+'" x2="'+(W-10)+'" y1="'+y+'" y2="'+y+'" stroke="var(--line)"/><text x="'+(L-6)+'" y="'+(y+4)+'" text-anchor="end" fill="var(--mut)" font-size="11">'+nf(v)+'</text>'});
  const bw=w/items.length*.62;items.forEach((it,i)=>{const cxx=L+(i+.5)*w/items.length,hh=it.v*h/top;s+='<rect x="'+(cxx-bw/2)+'" y="'+(T+h-hh)+'" width="'+bw+'" height="'+hh+'" rx="3" fill="'+color+'"><title>'+esc(it.label+': '+nf(it.v))+'</title></rect><text x="'+cxx+'" y="'+(Hh-10)+'" text-anchor="middle" fill="var(--mut)" font-size="11">'+esc(it.label)+'</text>'});
  return s+'</svg>';
}
function hbars(rows,color){const mx=Math.max(1,...rows.map(r=>r.v));return '<div class="bars">'+rows.map(r=>'<div class="bar"><span title="'+esc(r.label)+'" style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap">'+esc(r.label)+'</span><span class="t"><i style="width:'+(100*r.v/mx).toFixed(1)+'%;background:'+(r.color||color||'var(--pri)')+'"></i></span><span class="mut" style="text-align:right">'+esc(r.txt!=null?r.txt:nf(r.v))+'</span></div>').join('')+'</div>'}

/* ------------------------------------------------------------ alertas */
let ALERTS=[];
function buildAlerts(){
  resetDerived();
  const H=curH(),A=[];let id=0;
  const add=(setor,prio,tipo,ref,desc,data,acao,score,code)=>A.push({id:++id,setor,prio,tipo,ref,desc,data,acao,score:score||0,code:code||''});
  const pr=s=>s>=70?'Alta':s>=40?'Média':'Baixa';
  const origSetor=it=>it.or==='Compra'?'Compras':it.or==='Produção'?'PCP':'PCP / Compras';
  D.items.forEach(it=>{
    if(!it.sk)return;
    const p=proj(it,'plan',H),c=proj(it,'cons',H),w=it.abc==='A'?15:it.abc==='B'?8:0;
    if(it.cls==='Ruptura física'){
      const nin=[...it.ev.oc,...it.ev.op].filter(e=>e[0]>=0).map(e=>e[0]).sort((a,b)=>a-b)[0];
      add(origSetor(it),'Alta','Ruptura física',it.c,it.n,fd(META.ref),(nin!=null&&nin<=7?'Acompanhar entrada em '+fds(isoOff(nin)):'Sem entrada em 7 dias: '+(it.or==='Produção'?'programar OP':it.or==='Compra'?'emitir/expedir OC':'definir OC/OP'))+(it.st<0?' · saldo NEGATIVO: verificar apontamentos':''),90+w,it.c);
    }else if(it.cls==='Crítico'){
      add(origSetor(it),p.zero!=null&&p.zero<=7?'Alta':'Média','Cobertura crítica',it.c,it.n,'cob. '+nf(it.cov,1)+' d',p.zero!=null?'Ruptura prevista '+fds(isoOff(p.zero))+': antecipar/emitir':'Garantir reposição dentro do LT ('+nf(ltExp(it),0)+' d)',60+w+(p.zero!=null?10:0),it.c);
    }
    if(it.cls!=='Ruptura física'&&p.zero!=null&&p.zero>0&&it.cls!=='Crítico'){
      add(origSetor(it),p.zero<=7?'Alta':'Média','Ruptura projetada',it.c,it.n,fd(isoOff(p.zero)),'Saldo final '+nf(p.end,1)+' '+it.u+' · sugerido '+nf(sugQty(it),1),50+w+(p.zero<=7?25:0),it.c);
    }else if(it.cls!=='Ruptura física'&&p.zero==null&&c.zero!=null){
      add(origSetor(it),'Baixa','Risco só no conservador',it.c,it.n,fd(isoOff(c.zero)),'Monitorar atrasos do fornecedor / demanda recente',30+w,it.c);
    }
    if(it.excVal&&it.excVal>=P90){add('PCP / Compras','Média','Excesso relevante',it.c,it.n,'cob. '+nf(it.cov,0)+' d','Suspender reposição; excesso ≈ '+money(it.excVal),42+w,it.c)}
    if(it.bucket==='90+'&&it.val>=P90){add('Estoque / Inventário','Média','Estoque parado',it.c,it.n,(it.dso==null?'sem saída no ano':it.dso+' d sem saída'),'Contagem cíclica e avaliação de liquidação ('+money(it.val)+')',45+w,it.c)}
    if(it.st<0)add('Estoque / Inventário','Alta','Saldo negativo',it.c,it.n,nf(it.st,2),'Auditar apontamentos e corrigir saldo',85,it.c);
    else if(it.recBad&&it.susp>=40)add('Estoque / Inventário','Média','Divergência de conciliação',it.c,it.n,'score '+it.susp,it.suspWhy.join('; '),it.susp,it.c);
  });
  D.ocs.forEach(o=>{if(!o.late)return;const it=IT.get(o.c),p=it&&it.sk?proj(it,'plan',H):null;const urg=p&&p.zero!=null;
    add('Compras',urg||(it&&it.cls==='Ruptura física')?'Alta':'Média','OC atrasada',o.id,o.n,fd(o.d)+' ('+(-o.off)+' d)','Cobrar '+o.sup+' e obter nova data; não considerar recebimento garantido'+(urg?' · item entra em ruptura em '+fds(isoOff(p.zero)):''),55+Math.min(30,-o.off)+(urg?15:0),o.c)});
  D.ops.forEach(o=>{if(!o.late)return;const it=IT.get(o.c),p=it&&it.sk?proj(it,'plan',H):null;const urg=p&&p.zero!=null;
    add('PCP / Produção',urg?'Alta':'Média','OP atrasada',o.id,o.n,fd(o.d)+' ('+(-o.off)+' d)','Reprogramar OP ('+o.st+'); saldo '+nf(o.rem,1),50+Math.min(30,-o.off)+(urg?15:0),o.c)});
  D.orders.forEach(o=>{if(o.cov!=='EM RISCO')return;add('Comercial / PCP',(o.imm||o.late)?'Alta':'Média','Pedido em risco',o.id,o.n+' · '+o.cl,o.imm?'IMEDIATO':fd(o.d)+(o.late?' (vencido)':''),o.why,(o.imm||o.late)?75:55,o.c)});
  const nm=D.ocs.filter(o=>o.umis).length;if(nm)add('Compras','Média','Dado: unidade da OC',nm+' OC(s)','Unidade da OC difere do cadastro SKU',nm+' linhas','Conferir unidade/conversão antes de considerar o recebimento',40,'');
  A.forEach(a=>{a.prio=a.prio||pr(a.score)});
  ALERTS=A.sort((a,b)=>b.score-a.score);
}
const PRIO_TONE={Alta:'bad',Média:'warn',Baixa:'info'};

/* ------------------------------------------------------------ visão executiva */
function viewExec(){
  const H=curH(),sku=D.items.filter(i=>i.sk);
  const cnt={};CLS_ORDER.forEach(c=>cnt[c]=0);sku.forEach(i=>cnt[i.cls]++);
  const val=sku.reduce((s,i)=>s+(i.val||0),0),exV=sku.reduce((s,i)=>s+(i.excVal||0),0),parV=sku.filter(i=>i.bucket==='90+').reduce((s,i)=>s+(i.val||0),0);
  const lateOP=D.ops.filter(o=>o.late),lateOC=D.ocs.filter(o=>o.late),risk=D.orders.filter(o=>o.cov==='EM RISCO');
  const pz=sku.filter(i=>{const p=proj(i,'plan',H);return p.zero!=null&&p.zero>0&&i.cls!=='Ruptura física'}),cz=sku.filter(i=>{const p=proj(i,'plan',H),c=proj(i,'cons',H);return p.zero==null&&c.zero!=null});
  const rec=sku.reduce((a,i)=>{i.rec.forEach(r=>{a.t++;if(Math.abs(r[3])<=PRM.tol)a.ok++});return a},{t:0,ok:0});
  const semSaldo=new Set([...D.ocs.map(o=>o.c),...D.ops.map(o=>o.c),...D.orders.map(o=>o.c)].filter(c=>{const i=IT.get(c);return i&&!i.sk}));
  const byS={};ALERTS.forEach(a=>{(byS[a.setor]=byS[a.setor]||{Alta:0,Média:0,Baixa:0})[a.prio]++});
  const evoItems=D.evo.map(e=>({label:fds(e.d),vals:e.cls}));
  const mon=D.months.map(m=>({label:m.m.slice(5),v:m.salesN}));
  const top=ALERTS.filter(a=>a.prio==='Alta').slice(0,8);
  return '<h2>Visão executiva <span class="mut small">· data-base '+fd(META.ref)+' · horizonte '+(state.hz==='eom'?'fim do mês ('+H+' d)':H+' dias')+'</span></h2>'
  +'<div class="cards">'
  +kpi('Ruptura física (c/ demanda)',nf(cnt['Ruptura física']),'estoque ≤ 0 com demanda','bad','estoque:Ruptura física')
  +kpi('Cobertura crítica (≤ '+PRM.crit+' d)',nf(cnt['Crítico']),'itens com saldo e demanda','warn','estoque:Crítico')
  +kpi('Rupturas projetadas',nf(pz.length),'planejado, até '+fds(isoOff(H))+' · +'+cz.length+' só no conservador','warn','estoque:proj')
  +kpi('Excesso (> '+PRM.excess+' d)',nf(cnt['Excesso']),'≈ '+money(exV)+' acima do limite (indicativo)','info','estoque:Excesso')
  +kpi('OPs atrasadas',nf(lateOP.length),'de '+nf(D.ops.filter(o=>o.rem>0).length)+' abertas','bad','pcp')
  +kpi('OCs atrasadas',nf(lateOC.length),'de '+nf(D.ocs.length)+' linhas · '+money(lateOC.reduce((s,o)=>s+o.val,0)),'bad','compras')
  +kpi('Pedidos em risco',nf(risk.length),'de '+nf(D.orders.length)+' linhas · '+nf(D.orders.filter(o=>o.imm).length)+' imediatas','warn','comercial')
  +kpi('Estoque parado ≥ 90 d',nf(sku.filter(i=>i.bucket==='90+').length),'≈ '+money(parV)+' (indicativo)','warn','inventario')
  +kpi('Valor em estoque (custo)',money(val),'tabela $ = custo · cobertura de custo '+nf(100*sku.filter(i=>i.co).length/sku.length,0)+'%','info','')
  +kpi('Conciliação HIST × movimentos',rec.t?nf(100*rec.ok/rec.t,1)+'%':'—',nf(rec.t-rec.ok)+' divergências em '+nf(rec.t)+' conferências','ok','inventario')
  +kpi('Sem demanda (c/ saldo)',nf(cnt['Sem demanda']),'saldo sem saída no ano','','estoque:Sem demanda')
  +kpi('Itens sem saldo informado',nf(semSaldo.size),'em OP/OC/pedidos, fora de SKU/HIST.','warn','qualidade')
  +'</div>'
  +'<div class="grid2"><div class="panel"><h3>Distribuição por classe de cobertura (SKU)</h3>'+hbars(CLS_ORDER.filter(c=>cnt[c]).map(c=>({label:c,v:cnt[c],color:CLS_COLOR[c],txt:nf(cnt[c])+' ('+nf(100*cnt[c]/sku.length,1)+'%)'})))+'</div>'
  +'<div class="panel"><h3>Evolução da classificação (snapshots da HIST.)</h3>'+stackBars(evoItems,CLS_ORDER,CLS_COLOR)+'<div class="legend">'+CLS_ORDER.map(c=>'<span><i style="background:'+CLS_COLOR[c]+'"></i>'+c+'</span>').join('')+'</div><div class="small mut">Cada barra usa o saldo do snapshot com a demanda média atual. Valor em estoque: '+D.evo.map(e=>fds(e.d)+' '+money(e.val)).join(' · ')+'</div></div></div>'
  +'<div class="grid2"><div class="panel"><h3>Atividade comercial: linhas de saída por mês (OUT.CL)</h3>'+columnChart(mon,'var(--pri)','Linhas de saída por mês')+'<div class="small mut">Contagem de linhas (unidades de medida são heterogêneas e não são somadas).'+(D.months.length?' '+D.months[D.months.length-1].m.slice(5)+'/'+D.months[D.months.length-1].m.slice(0,4)+' é mês parcial.':'')+'</div></div>'
  +'<div class="panel"><h3>Alertas por setor responsável</h3>'+table('exec_setor',[['Setor',r=>esc(r[0])],['Alta',r=>pill(r[1].Alta,'bad'),{a:'r',s:r=>r[1].Alta}],['Média',r=>pill(r[1].Média,'warn'),{a:'r',s:r=>r[1].Média}],['Baixa',r=>pill(r[1].Baixa,'info'),{a:'r',s:r=>r[1].Baixa}]],Object.entries(byS),{sort:1,csv:'alertas_por_setor',lim:50})+'</div></div>'
  +'<div class="panel"><h3>Principais riscos (prioridade alta)</h3>'+(top.length?'<div class="rec">'+top.map(a=>'<div class="it bad"><b>'+esc(a.tipo)+'</b> · <span class="mono">'+esc(a.ref)+'</span> — '+esc(a.desc.slice(0,70))+'<br><span class="mut">'+esc(a.setor)+' · '+esc(a.data)+' · '+esc(a.acao)+'</span></div>').join('')+'</div>':'<div class="empty">Sem alertas de prioridade alta.</div>')+'</div>'
  +'<div class="panel"><h3>Central de alertas</h3><div class="ctl"><div><label>Setor</label><select data-chipsel="al_setor"><option value="">Todos</option>'+[...new Set(ALERTS.map(a=>a.setor))].sort().map(s=>'<option '+(state.chip.al_setor===s?'selected':'')+'>'+esc(s)+'</option>').join('')+'</select></div><div><label>Prioridade</label><select data-chipsel="al_prio"><option value="">Todas</option>'+['Alta','Média','Baixa'].map(s=>'<option '+(state.chip.al_prio===s?'selected':'')+'>'+s+'</option>').join('')+'</select></div><div><label>Tipo</label><select data-chipsel="al_tipo"><option value="">Todos</option>'+[...new Set(ALERTS.map(a=>a.tipo))].sort().map(s=>'<option '+(state.chip.al_tipo===s?'selected':'')+'>'+esc(s)+'</option>').join('')+'</select></div></div>'
  +alertTable()+'</div>';
}
function alertTable(){
  const f=state.chip,q=state.f.q;
  const rows=ALERTS.filter(a=>(!f.al_setor||a.setor===f.al_setor)&&(!f.al_prio||a.prio===f.al_prio)&&(!f.al_tipo||a.tipo===f.al_tipo)&&(!q||(a.ref+' '+a.desc).toLowerCase().includes(q))&&(!state.f.type||!a.code||(IT.get(a.code)||{}).t===state.f.type));
  return table('alertas',[['Prio.',a=>pill(a.prio,PRIO_TONE[a.prio]),{s:a=>a.score,c:a=>a.prio}],['Setor',a=>esc(a.setor)],['Tipo',a=>esc(a.tipo)],['Referência',a=>a.code&&IT.has(a.code)&&IT.get(a.code).c===a.ref?lnk(a.ref):esc(a.ref),{c:a=>a.ref}],['Descrição',a=>esc(a.desc.slice(0,70)),{c:a=>a.desc}],['Data/Indicador',a=>esc(a.data)],['Ação recomendada',a=>esc(a.acao),{w:1}]],rows,{sort:0,csv:'central_alertas',lim:100});
}

/* ------------------------------------------------------------ estoque */
function viewEstoque(){
  const sub=subOf('est','pos'),H=curH();
  const items=D.items.filter(passItem);
  let body='';
  const sk=D.items.filter(i=>i.sk);
  if(sub==='pos'){
    const cnt={},val={};CLS_ORDER.forEach(c=>{cnt[c]=0;val[c]=0});items.forEach(i=>{cnt[i.cls]++;val[i.cls]+=i.val||0});
    const rows=items.filter(i=>!state.chip.est_cls||i.cls===state.chip.est_cls);
    body='<div class="cards">'+CLS_ORDER.filter(c=>cnt[c]).map(c=>kpi(c,nf(cnt[c]),money(val[c])+' indicativo',CLS_TONE[c]==='mut'?'':CLS_TONE[c])).join('')+'</div>'
    +callout('<b>Cobertura</b> = estoque ÷ demanda média diária ('+nf(META.ndays)+' dias corridos desde 01/01; vendas + consumo produtivo). <b>≤ '+PRM.crit+' d</b> = Crítico · <b>> '+PRM.crit+' até '+PRM.excess+' d</b> = Saudável · <b>> '+PRM.excess+' d</b> = Excesso. Estoque ≤ 0 com demanda = <b>Ruptura física</b> (separada do crítico). Demanda zero tem classe própria.')
    +chips('est_cls',[['','Todas'],...CLS_ORDER.filter(c=>cnt[c]).map(c=>[c,c+' ('+cnt[c]+')'])])
    +table('estoque',[['Código',r=>lnk(r.c),{s:r=>r.c}],['Descrição',r=>esc(r.n.slice(0,52)),{s:r=>r.n}],['UM',r=>esc(r.u)],['Tipo',r=>esc((r.t||'').replace('Produto ','P. '))],['ABC',r=>esc(r.abc)],['XYZ',r=>esc(r.xyz)],['Saldo',r=>nf(r.st,2),{a:'r',s:r=>r.st}],['Dem./dia',r=>nf(r.dB,3),{a:'r',s:r=>r.dB}],['Cobertura (d)',r=>r.cov==null?'—':nf(r.cov,1),{a:'r',s:r=>r.cov}],['Classe',r=>clsPill(r.cls),{s:r=>r.cls}],['Giro/ano',r=>r.giro==null?'—':nf(r.giro,1),{a:'r',s:r=>r.giro}],['Valor (ind.)',r=>r.val==null?'—':money(r.val),{a:'r',s:r=>r.val}],['Ruptura proj.',r=>{const p=proj(r,'plan',H);return p.zero==null?'—':(p.zero===0?'já':fds(isoOff(p.zero)))},{s:r=>{const p=proj(r,'plan',H);return p.zero}}],['Última saída',r=>fd(r.lo),{s:r=>r.lo}]],rows,{sort:8,dir:'asc',csv:'estoque_posicao'});
  }else if(sub==='rep'){
    const rows=items.filter(i=>i.sk&&(i.cls==='Ruptura física'||i.cls==='Crítico'||(proj(i,'plan',H).zero!=null)||proj(i,'cons',H).zero!=null)).map(i=>({i,p:proj(i,'plan',H),c:proj(i,'cons',H),q:sugQty(i)}));
    body=callout('<b>Sugestão de reposição</b> = máx(demanda média × (LT + '+PRM.target+' d); demanda conhecida na janela) − saldo − entradas OC/OP programadas (não atrasadas) dentro de (LT + '+PRM.target+' d). LT = média real do item (L.T: emissão → entrada); sem histórico usa o LT global ('+META.globalLT+' d). É uma sugestão matemática: validar mínimos/múltiplos de compra e capacidade.')
    +table('reposicao',[['Código',r=>lnk(r.i.c),{s:r=>r.i.c}],['Descrição',r=>esc(r.i.n.slice(0,48)),{s:r=>r.i.n}],['Origem',r=>esc(r.i.or)],['Classe',r=>clsPill(r.i.cls),{s:r=>r.i.cls}],['Saldo',r=>nf(r.i.st,1),{a:'r',s:r=>r.i.st}],['Dem./dia',r=>nf(r.i.dB,2),{a:'r',s:r=>r.i.dB}],['Ruptura (plan.)',r=>r.p.zero==null?'—':fd(isoOff(r.p.zero)),{s:r=>r.p.zero==null?999:r.p.zero}],['Ruptura (cons.)',r=>r.c.zero==null?'—':fd(isoOff(r.c.zero)),{s:r=>r.c.zero==null?999:r.c.zero}],['LT esp. (d)',r=>nf(ltExp(r.i),0),{a:'r',s:r=>ltExp(r.i)}],['Entradas prog.',r=>nf(onTimeSupply(r.i,H),1),{a:'r'}],['Qtd. sugerida',r=>'<b>'+nf(r.q,1)+'</b> '+esc(r.i.u),{a:'r',s:r=>r.q}],['Valor sug. (ind.)',r=>r.i.co?money(r.q*r.i.co):'—',{a:'r',s:r=>r.i.co?r.q*r.i.co:null}]],rows,{sort:6,dir:'asc',csv:'reposicao_sugerida'});
  }else{
    const ex=items.filter(i=>i.sk&&i.cls==='Excesso'),pr=items.filter(i=>i.sk&&i.bucket);
    body='<div class="grid2"><div class="panel"><h3>Excesso de estoque (cobertura > '+PRM.excess+' d) — recomendação: reduzir/suspender reposição</h3>'
    +table('excesso',[['Código',r=>lnk(r.c)],['Descrição',r=>esc(r.n.slice(0,44)),{s:r=>r.n}],['Saldo',r=>nf(r.st,1),{a:'r',s:r=>r.st}],['Cobertura (d)',r=>nf(r.cov,0),{a:'r',s:r=>r.cov}],['Acima do limite',r=>nf(r.excQty,1)+' '+esc(r.u),{a:'r',s:r=>r.excQty}],['Valor exc. (ind.)',r=>r.excVal?money(r.excVal):'—',{a:'r',s:r=>r.excVal}],['Entradas abertas',r=>nf(r.ev.oc.length+r.ev.op.length),{a:'r'}]],ex,{sort:5,csv:'excesso'})+'</div>'
    +'<div class="panel"><h3>Estoque parado (saldo > 0 sem saída há 30+ dias)</h3>'
    +table('parado',[['Código',r=>lnk(r.c)],['Descrição',r=>esc(r.n.slice(0,44)),{s:r=>r.n}],['Faixa',r=>pill(r.bucket,r.bucket==='90+'?'bad':r.bucket==='60–89'?'warn':'info')],['Dias s/ saída',r=>r.dso==null?'sem saída em '+RY:nf(r.dso),{a:'r',s:r=>r.dso==null?9999:r.dso}],['Saldo',r=>nf(r.st,1),{a:'r',s:r=>r.st}],['Valor (ind.)',r=>r.val?money(r.val):'—',{a:'r',s:r=>r.val}]],pr,{sort:5,csv:'estoque_parado'})+'</div></div>';
  }
  return '<h2>Estoque e cobertura</h2>'+subnav('est',[['pos','Posição e cobertura'],['rep','Reposição sugerida'],['exc','Excesso e parados']])+body;
}

/* ------------------------------------------------------------ acuracidade & inventário */
function viewInv(){
  const items=D.items.filter(i=>i.sk&&passItem(i));
  const b={'30–59':[0,0],'60–89':[0,0],'90+':[0,0]};items.forEach(i=>{if(i.bucket){b[i.bucket][0]++;b[i.bucket][1]+=i.val||0}});
  const rec=items.reduce((a,i)=>{i.rec.forEach(r=>{a.t++;if(Math.abs(r[3])<=PRM.tol)a.ok++});return a},{t:0,ok:0});
  const neg=items.filter(i=>i.st<0);
  const cur=state.chip.inv_b||'';
  const rows=items.filter(i=>i.susp>0&&(!cur||(cur==='neg'?i.st<0:cur==='rec'?i.recBad:i.bucket===cur)));
  return '<h2>Acuracidade e inventário cíclico</h2>'+todayPanel('inv')
  +callout('<b>Atenção:</b> ausência de saída ou divergência de conciliação são <b>indícios</b>, não erro confirmado. Acuracidade real só se obtém com contagem física. A conciliação compara a variação do saldo entre snapshots consecutivos da HIST. com o líquido (IN.PROD + IN.FOR + AJUSTES − OUT.CL − OUT.PROD) do intervalo; transferências e outras movimentações não constam da planilha. Há apenas '+(META.snapshots.length)+' snapshots ('+META.snapshots.map(fds).join(', ')+').','warn')
  +'<div class="cards">'+kpi('Sem saída 30–59 d',nf(b['30–59'][0]),money(b['30–59'][1]),'info')+kpi('Sem saída 60–89 d',nf(b['60–89'][0]),money(b['60–89'][1]),'warn')+kpi('Sem saída 90+ d',nf(b['90+'][0]),money(b['90+'][1])+' · inclui sem saída no ano','bad')
  +kpi('Conciliação HIST × mov.',rec.t?nf(100*rec.ok/rec.t,1)+'%':'—',nf(rec.t-rec.ok)+' divergências (tol. '+PRM.tol+' un.)','ok')+kpi('Saldo negativo',nf(neg.length),'inconsistência de sistema','bad')+'</div>'
  +chips('inv_b',[['','Todos'],['90+','Sem saída 90+'],['60–89','60–89 d'],['30–59','30–59 d'],['rec','Divergência de conciliação'],['neg','Saldo negativo']])
  +'<div class="panel"><h3>Ranking de prioridade para inventário cíclico</h3><div class="small mut" style="margin-bottom:8px">Score (0–100) = sem saída 90+ (40) / 60–89 (28) / 30–59 (15) + entrada recente sem saída (10) + não concilia (25) + saldo negativo (30) + valor top 10% (15) + curva A (10) / B (5).</div>'
  +table('inventario',[['Score',r=>'<b>'+r.susp+'</b>',{a:'r',s:r=>r.susp}],['Código',r=>lnk(r.c)],['Descrição',r=>esc(r.n.slice(0,46)),{s:r=>r.n}],['Saldo',r=>nf(r.st,2),{a:'r',s:r=>r.st}],['Valor (ind.)',r=>r.val?money(r.val):'—',{a:'r',s:r=>r.val}],['ABC',r=>esc(r.abc)],['Última saída',r=>r.lo?fd(r.lo):'sem saída em '+RY,{s:r=>r.lo||''}],['Dias s/ saída',r=>r.dso==null?'—':nf(r.dso),{a:'r',s:r=>r.dso==null?9999:r.dso}],['Última entrada',r=>fd(r.li),{s:r=>r.li||''}],['Entradas 30 d',r=>nf(r.in30,1),{a:'r',s:r=>r.in30}],['Concilia.',r=>r.rec.length?r.rec.map(x=>'<span title="'+fd(x[0])+': Δ saldo '+nf(x[1],2)+' × movimentos '+nf(x[2],2)+(x[4]?' (inclui ajuste '+nf(x[4],2)+')':'')+'" class="'+(Math.abs(x[3])<=PRM.tol?'mut':'')+'">'+(Math.abs(x[3])<=PRM.tol?'OK':'<b style="color:var(--bad)">'+nf(x[3],1)+'</b>')+'</span>').join(' · '):'—',{s:r=>r.recBad?1:0,c:r=>r.rec.map(x=>fd(x[0])+': res '+x[3]).join(' | ')}],['Motivos',r=>esc(r.suspWhy.join('; ')),{w:1}]],rows,{sort:0,csv:'inventario_ciclico'})+'</div>';
}

/* ------------------------------------------------------------ PCP e produção */
function opStatus(o){return o.late?['ATRASADO','bad']:o.today?['HOJE','warn']:['PROGRAMADO','ok']}
function viewPCP(){
  const sub=subOf('pcp','hoje'),H=curH();let body='';
  const ops=D.ops.filter(o=>o.rem>0&&passDoc(o.c,o.id+' '+o.n));
  if(sub==='hoje'){body=todayPanel('pcp')
  }else if(sub==='ops'){
    const late=ops.filter(o=>o.late),z=ops.filter(o=>o.z);
    const cur=state.chip.op_f||'';
    const rows=ops.filter(o=>!cur||(cur==='late'?o.late:cur==='today'?o.today:cur==='zero'?o.z:cur==='div'?o.ftc==='divergente':o.st===cur));
    body='<div class="cards">'+kpi('OPs abertas',nf(ops.length),'saldo a produzir > 0')+kpi('Atrasadas',nf(late.length),'previsão < '+fd(META.ref),'bad')+kpi('Previsão hoje',nf(ops.filter(o=>o.today).length),'','warn')+kpi('Data zerada → fim do mês',nf(z.length),'00/00/0000 = '+fd(META.monthEnd),'info')+kpi('Insumos divergentes da F.T',nf(ops.filter(o=>o.ftc==='divergente').length),'indício; ver detalhe','')+'</div>'
    +callout('<b>Saldo a produzir</b> = QUANTIDADE OP − QUANTIDADE ATENDIDA (produto acabado). O atendimento do produto <b>não</b> é descontado do insumo; a necessidade remanescente de material é estimada proporcionalmente (insumo total × saldo ÷ qtd. OP) por falta de apontamento de consumo por OP. OPs atrasadas <b>não</b> entram como entrada garantida nas projeções (cenários planejado e conservador). Clique em uma OP para ver insumos, estoque e fluxos alternativos.')
    +chips('op_f',[['','Todas'],['late','Atrasadas'],['today','Hoje'],['zero','Data zerada'],['div','Insumos ≠ F.T'],['Iniciada','Iniciadas'],['Planejada','Planejadas'],['Não Iniciada','Não iniciadas']])
    +table('ops',[['OP',r=>'<a href="#" data-op="'+r.i+'" class="mono">'+esc(r.id)+'</a>',{s:r=>r.id,c:r=>r.id}],['Código',r=>lnk(r.c)],['Produto',r=>esc(r.n.slice(0,44)),{s:r=>r.n}],['Qtd. OP',r=>nf(r.qty,1),{a:'r',s:r=>r.qty}],['Atendida',r=>nf(r.att,1),{a:'r',s:r=>r.att}],['Saldo',r=>nf(r.rem,1),{a:'r',s:r=>r.rem}],['Previsão',r=>fd(r.d)+(r.z?' <span class="mut" title="data zerada">*</span>':''),{s:r=>r.d}],['Prioridade',r=>pill(opStatus(r)[0],opStatus(r)[1]),{s:r=>r.off}],['Situação',r=>esc(r.st)],['Filial',r=>esc(r.br)],['Insumos',r=>nf(r.mat.length),{a:'r'}],['F.T',r=>r.ftc==='compativel'?pill('compatível','ok'):r.ftc==='divergente'?pill('divergente','warn'):pill('sem F.T','mut'),{s:r=>r.ftc}]],rows,{sort:7,dir:'asc',csv:'ordens_producao'});
  }else if(sub==='mrp'){
    const mats=new Map();
    const qq=state.f.q;const prodMats=new Set();
    if(qq)D.ops.forEach(o=>{if(o.rem>0&&IT.get(o.c)&&(IT.get(o.c).hay.includes(qq)||o.id.toLowerCase().includes(qq)))o.mat.forEach(m=>prodMats.add(m[0]))});
    const savedQ=state.f.q;
    D.items.forEach(it=>{if(!it.ev.mat.length)return;state.f.q='';const ok=passDoc(it.c);state.f.q=savedQ;if(ok&&(!qq||it.hay.includes(qq)||prodMats.has(it.c)))mats.set(it.c,it)});
    const rows=[...mats.values()].map(it=>{const p=proj(it,'plan',H),c=proj(it,'cons',H);let need=0,oc=0,first=null;it.ev.mat.forEach(e=>{const d=Math.max(1,e[0]);if(d<=H){need+=e[1]}});it.ev.oc.forEach(e=>{if(e[0]>=0&&Math.max(1,e[0])<=H)oc+=e[1]});
      if(p.zero!=null){const e=it.ev.mat.filter(e=>Math.max(1,e[0])>=Math.max(1,p.zero)).sort((a,b)=>a[0]-b[0])[0];first=e?e[2]:null}
      const status=it.st==null?'SEM SALDO':p.zero!=null?'FALTA':c.zero!=null?'RISCO (cons.)':'OK';
      return {it,p,c,need,oc,status,first,net:need-oc-Math.max(0,it.st||0)}});
    const cur=state.chip.mrp_f||'';const shown=rows.filter(r=>!cur||r.status===cur);
    const cnt=s=>rows.filter(r=>r.status===s).length;
    body=bomPanel()+'<div class="cards">'+kpi('Materiais com necessidade em OP',nf(rows.length),'no horizonte de '+H+' d')+kpi('Faltas (planejado)',nf(cnt('FALTA')),'saldo projetado ≤ 0','bad')+kpi('Risco só no conservador',nf(cnt('RISCO (cons.)')),'','warn')+kpi('Sem saldo informado',nf(cnt('SEM SALDO')),'fora de SKU/HIST.: necessidade líquida de compra','info')+kpi('OK',nf(cnt('OK')),'','ok')+'</div>'
    +callout('<b>MRP:</b> cada material é projetado pelo motor diário (saldo + OC − necessidade das OPs − demanda adicional). Para materiais <b>sem saldo na HIST.</b> não é possível afirmar falta: mostramos a <b>necessidade líquida de compra</b> = necessidade das OPs − OCs programadas (sem considerar estoque). <b>Fluxos alternativos</b> (F.T) nunca são somados: a OP é comparada com cada fluxo cadastrado no detalhe da OP.','info')
    +chips('mrp_f',[['','Todos'],['FALTA','Falta'],['RISCO (cons.)','Risco cons.'],['SEM SALDO','Sem saldo'],['OK','OK']])
    +table('mrp',[['Material',r=>lnk(r.it.c),{s:r=>r.it.c}],['Descrição',r=>esc(r.it.n.slice(0,46)),{s:r=>r.it.n}],['UM',r=>esc(r.it.u)],['Estoque',r=>r.it.st==null?'<span class="mut">n/i</span>':nf(r.it.st,1),{a:'r',s:r=>r.it.st}],['Necessidade OPs',r=>nf(r.need,1),{a:'r',s:r=>r.need}],['OC programadas',r=>nf(r.oc,1),{a:'r',s:r=>r.oc}],['Falta (plan.)',r=>r.it.st==null?'<span class="mut" title="sem saldo">n/i</span>':nf(r.p.short,1),{a:'r',s:r=>r.p.short}],['Necessidade líq. compra',r=>nf(Math.max(0,r.net),1),{a:'r',s:r=>r.net}],['1ª falta',r=>r.p.zero==null?'—':fd(isoOff(r.p.zero)),{s:r=>r.p.zero==null?999:r.p.zero}],['1ª OP impactada',r=>esc(r.first||'—')],['Status',r=>pill(r.status,r.status==='FALTA'?'bad':r.status.startsWith('RISCO')?'warn':r.status==='OK'?'ok':'info'),{s:r=>r.status}]],shown,{sort:6,csv:'mrp_materiais'});
  }else if(sub==='rel'){body=relView()
  }else if(sub==='sim'){body=simView()
  }else{
    const pr=D.production,rows=pr.rows.filter(r=>passDoc(r.c));
    const cc={ACIMA:0,DENTRO:0,ABAIXO:0};pr.rows.forEach(r=>cc[r.cls]++);
    body=callout('<b>Consumo real × teórico (nível material).</b> Teórico = Σ (entradas de produção do produto × TAXA da F.T), apresentado como <b>faixa mínimo–máximo</b> entre os fluxos alternativos do produto (nunca somados). Real = baixas de OUT.PROD no ano. Não há vínculo entre apontamento de consumo e OP, então <b>desvios por OP não são calculados</b>. Cobertura: '+nf(pr.withFT)+' produtos produzidos têm F.T; '+nf(pr.withoutFT)+' não (sem teórico). Se uma grande parte dos materiais aparece "abaixo", suspeite de baixas de consumo ausentes/em outro código ou de F.T não refletindo o processo real — <b>não use como rendimento sem validar</b>.','warn')
    +'<div class="cards">'+kpi('Materiais com teórico',nf(pr.total),'maiores '+pr.rows.length+' desvios listados')+kpi('Real acima do máx. teórico',nf(cc.ACIMA),'','bad')+kpi('Dentro da faixa',nf(cc.DENTRO),'','ok')+kpi('Real abaixo do mín. teórico',nf(cc.ABAIXO),'','warn')+'</div>'
    +table('prod',[['Material',r=>lnk(r.c)],['Descrição',r=>esc(r.n.slice(0,46)),{s:r=>r.n}],['UM',r=>esc(r.u)],['Teórico mín.',r=>nf(r.lo,1),{a:'r',s:r=>r.lo}],['Teórico máx.',r=>nf(r.hi,1),{a:'r',s:r=>r.hi}],['Real (OUT.PROD)',r=>nf(r.real,1),{a:'r',s:r=>r.real}],['Desvio vs faixa',r=>nf(r.dev,1),{a:'r',s:r=>r.dev}],['Desvio %',r=>r.pct==null?'—':nf(r.pct,1)+'%',{a:'r',s:r=>r.pct}],['Situação',r=>pill(r.cls,r.cls==='ACIMA'?'bad':r.cls==='DENTRO'?'ok':'warn'),{s:r=>r.cls}],['Custo do desvio (ind.)',r=>r.cdev==null?'—':money(r.cdev),{a:'r',s:r=>r.cdev}]],rows,{sort:9,csv:'consumo_real_teorico'});
  }
  return '<h2>PCP e Produção</h2>'+subnav('pcp',[['hoje','Hoje: mudanças e tarefas'],['ops','Ordens de produção'],['rel','OPs que podem rodar'],['sim','Simulador de produção'],['mrp','MRP de materiais'],['cons','Consumo real × teórico']])+body;
}
function openOP(i){
  const o=D.ops[i],H=curH();const it=IT.get(o.c);
  const flows=D.flows[o.c]||[];
  const mats=o.mat.map(m=>{const mi=IT.get(m[0]);const ratio=o.qty>0?o.rem/o.qty:0;const p=mi&&mi.sk?proj(mi,'plan',H):null;return {c:m[0],n:mi?mi.n:'',u:mi?mi.u:'',tot:m[1],rem:m[1]*ratio,lines:m[2],st:mi?mi.st:null,p,mi}});
  const flowHtml=flows.length?flows.map(f=>{const fit=o.mat.every(m=>Math.abs((f.ins[m[0]]||0)*o.qty-m[1])<=0.02*Math.max(1,m[1]));return '<tr><td>'+esc(f.c)+' · '+esc(f.n)+'</td><td>'+esc(f.f)+'</td><td class="r">'+Object.keys(f.ins).length+'</td><td>'+Object.entries(f.ins).slice(0,6).map(([k,v])=>esc(k)+' ×'+nf(v,4)).join(', ')+(Object.keys(f.ins).length>6?'…':'')+'</td><td>'+(fit?pill('compatível com os insumos da OP','ok'):pill('não corresponde','mut'))+'</td></tr>'}).join(''):'<tr><td colspan="5" class="empty">Produto sem fluxo cadastrado na F.T</td></tr>';
  $('#mbody').innerHTML='<button class="btn sm x" data-close="1">Fechar</button><h3>OP '+esc(o.id)+' · '+lnk(o.c)+' '+esc(o.n)+'</h3>'
  +'<div class="cards">'+kpi('Qtd. OP',nf(o.qty,2))+kpi('Atendida (prod. acabado)',nf(o.att,2))+kpi('Saldo a produzir',nf(o.rem,2),'entrada prevista '+fd(o.d)+(o.z?' (data zerada → fim do mês)':''),opStatus(o)[1])+kpi('Situação',esc(o.st),'filial '+esc(o.br)+' · cliente '+esc(o.cl||'—'))+'</div>'
  +'<h4>Insumos (necessidade total × remanescente estimada)</h4><div class="tw"><table><thead><tr><th>Insumo</th><th>Descrição</th><th class="r">Total OP</th><th class="r">Remanescente (prop.)</th><th class="r">Linhas</th><th class="r">Estoque</th><th>1ª falta (plan.)</th></tr></thead><tbody>'
  +mats.map(m=>'<tr><td>'+lnk(m.c)+'</td><td>'+esc(m.n.slice(0,40))+'</td><td class="r">'+nf(m.tot,2)+' '+esc(m.u)+'</td><td class="r">'+nf(m.rem,2)+'</td><td class="r">'+m.lines+(m.lines>1?' <span title="Insumo repetido na OP: somado, não excluído">⚠</span>':'')+'</td><td class="r">'+(m.st==null?'<span class="mut">n/i</span>':nf(m.st,1))+'</td><td>'+(m.p?(m.p.zero==null?pill('sem falta','ok'):pill(fd(isoOff(m.p.zero)),'bad')):'<span class="mut">sem saldo</span>')+'</td></tr>').join('')
  +'</tbody></table></div><h4 style="margin-top:14px">Fluxos alternativos da F.T (não somados)</h4><div class="tw"><table><thead><tr><th>Fluxo</th><th>Filial</th><th class="r">Insumos</th><th>Taxas (amostra)</th><th>Comparação</th></tr></thead><tbody>'+flowHtml+'</tbody></table></div>'
  +'<div class="small mut" style="margin-top:8px">F.T: '+esc(o.ftc)+(o.flow?' · '+esc(o.flow):'')+'. Divergência não é erro confirmado: pode haver insumo substituto/fluxo não cadastrado.</div>';
  $('#modal').classList.add('on');
}

/* ------------------------------------------------------------ compras */
function viewCompras(){
  const sub=subOf('cmp','hoje'),H=curH();let body='';
  const ocs=D.ocs.filter(o=>passDoc(o.c,o.id+' '+o.sup+' '+o.n));
  if(sub==='hoje'){body=todayPanel('compras')
  }else if(sub==='oc'){
    const late=ocs.filter(o=>o.late),cur=state.chip.oc_f||'';
    const rows=ocs.filter(o=>!cur||(cur==='late'?o.late:cur==='ant'?ocAnt(o)!=null:cur==='umis'?o.umis:true));
    body='<div class="cards">'+kpi('Linhas de OC abertas',nf(ocs.length),nf(new Set(ocs.map(o=>o.id)).size)+' OCs distintas')+kpi('Atrasadas',nf(late.length),money(late.reduce((s,o)=>s+o.val,0))+' em atraso','bad')+kpi('Valor em aberto',money(ocs.reduce((s,o)=>s+o.val,0)),'VALOR TOTAL das OCs')+kpi('A antecipar',nf(ocs.filter(o=>ocAnt(o)!=null).length),'chegam depois da ruptura projetada','warn')+kpi('Unidade ≠ cadastro',nf(ocs.filter(o=>o.umis).length),'não convertidas','info')+'</div>'
    +callout('<b>QUANTIDADE OC já é o saldo pendente</b> (nada é descontado novamente). OCs com prazo anterior à data-base são <b>atrasadas e não garantidas</b>; no cenário conservador as demais entradas são deslocadas pelo atraso mediano histórico do fornecedor (L.T: entrada − prazo; mínimo 3 entregas, senão mediana global = '+META.globalDelay+' d). Prazo zerado = último dia do mês.')
    +chips('oc_f',[['','Todas'],['late','Atrasadas'],['ant','A antecipar'],['umis','Unidade divergente']])
    +table('ocs',[['OC',r=>esc(r.id)],['Código',r=>lnk(r.c)],['Descrição',r=>esc(r.n.slice(0,40)),{s:r=>r.n}],['Fornecedor',r=>esc(r.sup.slice(0,34)),{s:r=>r.sup}],['Saldo',r=>nf(r.qty,2)+' '+esc(r.u)+(r.umis?' <span title="Unidade difere do SKU">⚠</span>':''),{a:'r',s:r=>r.qty}],['Prazo',r=>fd(r.d)+(r.z?' *':''),{s:r=>r.d}],['Prioridade',r=>pill(prioOf(r.off)[0],prioOf(r.off)[1]),{s:r=>r.off}],['Atraso hist. forn.',r=>{const s=SUP.get(r.sup);return s&&s.dlMed!=null?nf(s.dlMed,0)+' d · '+nf(s.pctLate,0)+'% atrasam':'—'},{s:r=>{const s=SUP.get(r.sup);return s?s.pctLate:null}}],['Situação do item',r=>{const it=IT.get(r.c);return it?clsPill(it.cls):'—'}],['Antecipar',r=>{const a=ocAnt(r);return a==null?'—':pill('≥ '+a+' d','warn')},{s:r=>ocAnt(r)}],['Valor',r=>money(r.val),{a:'r',s:r=>r.val}]],rows,{sort:6,dir:'asc',csv:'ocs_abertas'});
  }else if(sub==='sup'){
    body=supView();
  }else{
    const rows=D.items.filter(i=>i.sk&&passItem(i)&&(i.or==='Compra'||i.or==='Ambos')).map(i=>({i,p:proj(i,'plan',H),c:proj(i,'cons',H),q:sugQty(i),late:i.ev.oc.filter(e=>e[0]<0).length,next:i.ev.oc.filter(e=>e[0]>=0).sort((a,b)=>a[0]-b[0])[0]})).filter(r=>r.i.cls==='Ruptura física'||r.i.cls==='Crítico'||r.p.zero!=null||r.c.zero!=null);
    body=callout('<b>Materiais críticos e riscos de abastecimento</b> (origem Compra/Ambos, derivada de IN.FOR/OC/L.T): itens em ruptura, crítico ou com ruptura projetada. A coluna <i>Ação</i> resume a resposta: emitir OC (sem OC aberta), antecipar (OC chega após a ruptura) ou cobrar (OC atrasada).')
    +table('crit',[['Código',r=>lnk(r.i.c),{s:r=>r.i.c}],['Descrição',r=>esc(r.i.n.slice(0,46)),{s:r=>r.i.n}],['Classe',r=>clsPill(r.i.cls)],['Saldo',r=>nf(r.i.st,1),{a:'r',s:r=>r.i.st}],['Ruptura plan.',r=>r.p.zero==null?'—':(r.p.zero===0?'já':fd(isoOff(r.p.zero))),{s:r=>r.p.zero==null?999:r.p.zero}],['Ruptura cons.',r=>r.c.zero==null?'—':(r.c.zero===0?'já':fd(isoOff(r.c.zero))),{s:r=>r.c.zero==null?999:r.c.zero}],['Próxima OC',r=>r.next?fd(isoOff(r.next[0]))+' · '+nf(r.next[1],1):'—',{s:r=>r.next?r.next[0]:999}],['OCs atrasadas',r=>r.late?pill(r.late,'bad'):'—',{a:'r',s:r=>r.late}],['LT esp.',r=>nf(ltExp(r.i),0)+' d',{a:'r',s:r=>ltExp(r.i)}],['Qtd. sugerida',r=>nf(r.q,1)+' '+esc(r.i.u),{a:'r',s:r=>r.q}],['Ação',r=>{const z=r.p.zero!=null?r.p.zero:(r.c.zero!=null?r.c.zero:null);if(!r.next&&!r.late)return pill('Emitir OC','bad');if(r.next&&z!=null&&r.next[0]>z)return pill('Antecipar OC','warn');if(r.late)return pill('Cobrar OC atrasada','warn');return pill('Acompanhar','info')},{s:r=>r.next?1:0}]],rows,{sort:4,dir:'asc',csv:'materiais_criticos'});
  }
  return '<h2>Compras e abastecimento</h2>'+subnav('cmp',[['hoje','Hoje: mudanças e tarefas'],['oc','OCs abertas'],['sup','Scorecard de fornecedores'],['crit','Materiais críticos / antecipar']])+body;
}
function ocAnt(o){const it=IT.get(o.c);if(!it||!it.sk||o.late)return null;const p=proj(it,'plan',curH());if(p.zero==null)return null;const d=Math.max(1,o.off);return d>p.zero?d-p.zero:null}

/* ------------------------------------------------------------ comercial */
function viewCom(){
  const oq=(state.ordQ||'').trim().toLowerCase();
  const ords=D.orders.filter(o=>(!oq||o.id.toLowerCase().includes(oq))&&passDoc(o.c,o.id+' '+o.cl+' '+o.n));
  const cc=s=>ords.filter(o=>o.cov===s).length,cur=state.chip.com_f||'';
  const rows=ords.filter(o=>!cur||(cur==='late'?o.late:cur==='imm'?o.imm:o.cov===cur));
  const cl=new Map();ords.forEach(o=>{const x=cl.get(o.cl)||{n:0,r:0};x.n++;if(o.cov==='EM RISCO')x.r++;cl.set(o.cl,x)});
  const topc=[...cl.entries()].sort((a,b)=>b[1].n-a[1].n).slice(0,10).map(([k,v])=>({label:k.slice(0,26),v:v.n,txt:v.n+' linhas · '+v.r+' em risco'}));
  return '<h2>Comercial · carteira de pedidos</h2>'+todayPanel('comercial')+orderPanel()+'<div class="cards">'+kpi('Linhas pendentes',nf(ords.length),nf(new Set(ords.map(o=>o.id)).size)+' pedidos distintos')+kpi('Vencidas',nf(ords.filter(o=>o.late).length),'entrega < '+fd(META.ref),'bad')+kpi('Atendimento imediato',nf(ords.filter(o=>o.imm).length),'data zerada','warn')
  +kpi('Atendíveis agora',nf(cc('ATENDÍVEL')),'cobertas pelo saldo','ok')+kpi('Dep. de produção / compras',nf(cc('DEP. PRODUÇÃO'))+' / '+nf(cc('DEP. COMPRAS')),'cobertas por OP/OC no prazo','info')+kpi('Em risco',nf(cc('EM RISCO')),'sem cobertura no prazo','bad')+kpi('Indeterminadas',nf(cc('INDETERMINADO')),'item sem saldo na HIST.','')+'</div>'
  +callout('<b>Cobertura por pedido</b> (cenário planejado): o saldo atual é alocado por ordem de urgência (imediatos/vencidos primeiro, depois data de entrega); o que falta é coberto, em ordem cronológica, por OP/OC <b>não atrasadas</b> do item. Se a cobertura chega depois da entrega prometida (ou o pedido é imediato/vencido e depende de entrada futura) → <b>Em risco</b>. Entradas atrasadas não são consideradas. Valor financeiro não exibido: a natureza da tabela de preços não foi validada.')
  +'<div class="grid2"><div class="panel"><h3>Maiores carteiras por cliente (nº de linhas)</h3>'+hbars(topc)+'</div><div class="panel"><h3>Cobertura da carteira</h3>'+hbars(['ATENDÍVEL','DEP. PRODUÇÃO','DEP. COMPRAS','EM RISCO','INDETERMINADO'].map(s=>({label:s,v:cc(s),color:s==='ATENDÍVEL'?'#4fcfa6':s==='EM RISCO'?'#f0627a':s==='INDETERMINADO'?'#7d8ea6':'#6aa8ff'})))+'</div></div>'
  +chips('com_f',[['','Todos'],['ATENDÍVEL','Atendíveis'],['DEP. PRODUÇÃO','Dep. produção'],['DEP. COMPRAS','Dep. compras'],['EM RISCO','Em risco'],['late','Vencidos'],['imm','Imediatos'],['INDETERMINADO','Indeterminados']])
  +table('orders',[['Pedido',r=>'<a href="#" data-ord="'+esc(r.id)+'" class="mono">'+esc(r.id)+'</a>',{s:r=>r.id,c:r=>r.id}],['Código',r=>lnk(r.c)],['Produto',r=>esc(r.n.slice(0,40)),{s:r=>r.n}],['Cliente',r=>esc(r.cl.slice(0,32)),{s:r=>r.cl}],['Saldo',r=>nf(r.qty,2),{a:'r',s:r=>r.qty}],['Entrega',r=>r.imm?pill('IMEDIATO','bad'):fd(r.d)+(r.late?' '+pill('vencido','bad'):''),{s:r=>r.imm?'0':r.d}],['Cobertura',r=>pill(r.cov,r.cov==='ATENDÍVEL'?'ok':r.cov==='EM RISCO'?'bad':r.cov==='INDETERMINADO'?'mut':'info'),{s:r=>r.cov}],['Do estoque',r=>nf(r.covs,1),{a:'r',s:r=>r.covs}],['De OP/OC',r=>nf(r.covx,1),{a:'r',s:r=>r.covx}],['Descoberto',r=>nf(r.sf,1),{a:'r',s:r=>r.sf}],['Cobertura até',r=>fd(r.eta),{s:r=>r.eta||''}],['Situação',r=>esc(r.st)],['Vendedor',r=>esc(r.sel)],['Motivo',r=>esc(r.why),{w:1}]],rows,{sort:5,dir:'asc',csv:'carteira_pedidos'})
  +'';
}

/* ---- estrutura do produto (F.T) x estoque, para a quantidade a produzir */
function bomPanel(){
  const q=state.f.q;
  const prods=q?D.items.filter(i=>i.sk&&D.flows[i.c]&&i.hay.includes(q)):[];
  let h='<div class="panel"><h3>Insumos necessários por produto (estrutura F.T)</h3>';
  if(!q)return h+'<div class="small mut">Pesquise um código ou descrição de <b>produto acabado</b> no filtro global (topo) para ver os insumos de cada fluxo, a necessidade para a quantidade a produzir e o saldo dos insumos. Sem busca, a tabela abaixo mostra os materiais das OPs abertas.</div></div>';
  if(!prods.length)return h+'<div class="small mut">Nenhum produto com F.T cadastrada corresponde a “'+esc(q)+'”.</div></div>';
  const qty=state.bomQty||1000;
  h+='<div class="ctl"><div><label>Quantidade a produzir (UM do produto)</label><input type="number" id="bomq" value="'+qty+'" min="0" step="any"></div></div><div class="small mut" style="margin-bottom:8px">Fluxos são <b>alternativos</b> (nunca somados): cada tabela é um fluxo possível. Necessidade = taxa × quantidade. “Produzível” = estoque do insumo ÷ taxa. Estoque “n/i” = insumo sem saldo na HIST.</div>';
  prods.slice(0,6).forEach(p=>{
    const ops=D.ops.filter(o=>o.c===p.c&&o.rem>0);
    h+='<h4 style="margin-top:12px">'+lnk(p.c)+' '+esc(p.n)+' <span class="mut">· UM '+esc(p.u)+' · '+ops.length+' OP(s) aberta(s) · saldo a produzir '+nf(ops.reduce((s,o)=>s+o.rem,0),1)+'</span></h4>';
    D.flows[p.c].forEach((f,fi)=>{
      const rows=Object.entries(f.ins).map(([m,t])=>{const mi=IT.get(m),nm=mi?mi.n:(D.mnames[m]||[''])[0],u=mi?mi.u:(D.mnames[m]||['',''])[1],st=mi?mi.st:null,need=t*qty,oc=mi?mi.ev.oc.filter(e=>e[0]>=0).reduce((s,e)=>s+e[1],0):0;return {m,nm,u,t,st,need,oc,prod:t>0&&st!=null?Math.max(0,st)/t:null}});
      const falta=rows.filter(r=>r.st!=null&&r.st<r.need).length,ni=rows.filter(r=>r.st==null).length;
      h+='<div class="small" style="margin:8px 0 4px"><b>Fluxo '+esc(f.c)+' · '+esc(f.n)+'</b> (filial '+esc(f.f)+') — '+rows.length+' insumo(s) · '+(falta?pill(falta+' com saldo insuficiente','bad'):pill('saldo suficiente nos insumos com saldo','ok'))+(ni?' '+pill(ni+' sem saldo informado','info'):'')+'</div>'
       +'<div class="tw" style="max-height:300px"><table><thead><tr><th>Insumo</th><th>Descrição</th><th>UM</th><th class="r">Taxa</th><th class="r">Necessidade</th><th class="r">Estoque</th><th class="r">OC prog.</th><th class="r">Produzível c/ estoque</th><th>Status</th></tr></thead><tbody>'
       +rows.map(r=>'<tr><td>'+lnk(r.m)+'</td><td>'+esc((r.nm||'').slice(0,44))+'</td><td>'+esc(r.u)+'</td><td class="r">'+nf(r.t,4)+'</td><td class="r">'+nf(r.need,2)+'</td><td class="r">'+(r.st==null?'<span class="mut">n/i</span>':nf(r.st,2))+'</td><td class="r">'+nf(r.oc,1)+'</td><td class="r">'+(r.prod==null?'—':nf(r.prod,1))+'</td><td>'+(r.st==null?pill('sem saldo','info'):r.st>=r.need?pill('OK','ok'):(r.st+r.oc>=r.need?pill('depende de OC','warn'):pill('FALTA '+nf(r.need-r.st-r.oc,1),'bad')))+'</td></tr>').join('')+'</tbody></table></div>';
    });
  });
  if(prods.length>6)h+='<div class="small mut">Exibindo 6 de '+prods.length+' produtos: refine a busca.</div>';
  return h+'</div>';
}

/* ---- análise de atendimento por pedido ---- */
const ORDS=new Map();D.orders.forEach(o=>{if(!ORDS.has(o.id))ORDS.set(o.id,[]);ORDS.get(o.id).push(o)});
const ALC={};
function allocItem(it,k){
  const key=it.c+'|'+k;if(ALC[key])return ALC[key];
  const cons=k==='cons',res={};
  const lst=D.orders.filter(o=>o.c===it.c),known=it.st!=null;let pool=Math.max(0,it.st||0);
  const sup=[];
  it.ev.op.forEach(e=>{if(e[0]>=0)sup.push({d:Math.max(0,e[0])+(cons?PRM.opShift:0),q:e[1],t:'OP',id:e[2],d0:e[0]})});
  it.ev.oc.forEach(e=>{if(e[0]>=0)sup.push({d:Math.max(0,e[0])+(cons?e[5]:0),q:e[1],t:'OC',id:e[2],d0:e[0]})});
  sup.sort((a,b)=>a.d-b.d);
  const lateSup=it.ev.op.filter(e=>e[0]<0).reduce((s,e)=>s+e[1],0)+it.ev.oc.filter(e=>e[0]<0).reduce((s,e)=>s+e[1],0);
  const ordKey=o=>[(o.imm||o.late)?0:1,o.d||'',o.id];
  lst.slice().sort((a,b)=>{const x=ordKey(a),y=ordKey(b);return x[0]-y[0]||String(x[1]).localeCompare(y[1])||String(x[2]).localeCompare(y[2])}).forEach(o=>{
    let need=o.qty,fs=0,used=[],eta=0;
    if(known){fs=Math.min(pool,need);pool-=fs;need-=fs;
      for(const e of sup){if(need<=1e-9)break;if(e.q<=1e-9)continue;const t=Math.min(e.q,need);e.q-=t;need-=t;used.push({t:e.t,id:e.id,d:e.d,q:t});eta=Math.max(eta,e.d)}}
    res[o.i]={known,fs,used,sf:known?need:o.qty,eta:known&&need<=1e-9?eta:null,lateSup};
  });
  return ALC[key]=res;
}
function lineAnalysis(o){
  const it=IT.get(o.c),p=it?allocItem(it,'plan')[o.i]:null,c=it?allocItem(it,'cons')[o.i]:null;
  const prom=(o.imm||o.late)?0:o.off;
  const conc=D.orders.filter(x=>x.c===o.c&&x.i!==o.i).reduce((s,x)=>s+x.qty,0);
  let v,tone;
  if(!p||!p.known){v='SALDO DESCONHECIDO';tone='mut'}
  else if(p.eta==null){v='SEM PREVISÃO';tone='bad'}
  else if(p.eta===0){v='DISPONÍVEL';tone='ok'}
  else{v='AGUARDAR '+p.eta+' d';tone=p.eta<=prom?'info':'warn'}
  let esp='—';
  if(p&&p.known){
    if(p.eta==null)esp='Sem previsão: avaliar atendimento parcial, substituto ou cancelamento'+(p.lateSup>0?' (há '+nf(p.lateSup,1)+' em OP/OC atrasada, não garantida)':'');
    else if(p.eta===0)esp='Atender agora';
    else{const dif=p.eta-prom;esp=dif<=0?'Vale esperar: chega dentro do prazo prometido':'Chega '+dif+' d após o prazo prometido';if(c&&c.eta!=null&&c.eta>prom&&dif<=0)esp+=' (mas no conservador passa o prazo)'}
  }
  return {o,it,p,c,prom,conc,v,tone,esp};
}
function orderPanel(){
  const q=(state.ordQ||'').trim();
  const ids=[...ORDS.keys()];
  const dl='<datalist id="ordlist">'+ids.slice(0,800).map(i=>'<option value="'+esc(i)+'">').join('')+'</datalist>';
  let h='<div class="panel"><h3>Atendimento por número de pedido</h3><div class="ctl"><div><label>Nº do pedido</label><input type="search" id="ordq" list="ordlist" value="'+esc(q)+'" placeholder="digite ou escolha o pedido" style="width:260px"></div></div>'+dl;
  if(!q)return h+'<div class="small mut">Informe o número do pedido para ver todos os itens, o saldo em estoque e, para o que faltar, em quantos dias cada item pode ser atendido (cenários planejado e conservador) em comparação ao prazo prometido. A tabela “Carteira” abaixo também é filtrada por esse número.</div></div>';
  let id=ORDS.has(q)?q:null;
  if(!id){const m=ids.filter(x=>x.toLowerCase().includes(q.toLowerCase()));
    if(m.length===1)id=m[0];
    else return h+(m.length?'<div class="small mut" style="margin-bottom:6px">'+m.length+' pedidos encontrados — escolha um:</div><div class="sub-nav">'+m.slice(0,40).map(x=>'<button class="chip" data-ord="'+esc(x)+'">'+esc(x)+'</button>').join('')+'</div>':'<div class="small mut">Nenhum pedido pendente com “'+esc(q)+'”. (Só constam pedidos com saldo pendente na aba PENDENCIAS.)</div>')+'</div>'}
  const L=ORDS.get(id).map(lineAnalysis);
  const o0=L[0].o,cnt=t=>L.filter(x=>x.tone===t).length;
  const nOk=L.filter(x=>x.v==='DISPONÍVEL').length,nWait=L.filter(x=>x.v.startsWith('AGUARDAR')).length,nNo=L.filter(x=>x.v==='SEM PREVISÃO').length,nUnk=L.filter(x=>x.v==='SALDO DESCONHECIDO').length;
  const maxP=nNo||nUnk?null:Math.max(0,...L.map(x=>x.p.eta)),maxC=nNo||nUnk?null:(L.every(x=>x.c&&x.c.eta!=null)?Math.max(0,...L.map(x=>x.c.eta)):null);
  const lim=maxP>0?L.filter(x=>x.p.eta===maxP).map(x=>x.o.c).join(', '):'';
  const late=L.filter(x=>x.p&&x.p.eta!=null&&x.p.eta>x.prom).length;
  let tone,msg;
  if(nOk===L.length){tone='ok';msg='<b>PODE SER ATENDIDO AGORA (total)</b> com o estoque da data-base ('+fd(META.ref)+').'}
  else if(maxP!=null){tone=late?'warn':'info';msg='<b>Atendimento total previsto em '+maxP+' dia(s) ('+fd(isoOff(maxP))+')</b> no cenário planejado'+(maxC!=null?' e em '+maxC+' dia(s) ('+fd(isoOff(maxC))+') no conservador':'')+'. Item(ns) limitante(s): '+esc(lim)+'. '+(late?late+' item(ns) chegam <b>após o prazo prometido</b>.':'Todos chegam dentro do prazo prometido.')+(nOk?' Atendimento parcial hoje: '+nOk+' de '+L.length+' itens.':'')}
  else{tone='bad';msg='<b>NÃO é possível prever o atendimento total.</b> '+(nNo?nNo+' item(ns) sem entrada programada suficiente (OP/OC não atrasada). ':'')+(nUnk?nUnk+' item(ns) sem saldo na HIST. (não dá para afirmar). ':'')+(nOk||nWait?'Atendimento parcial: '+nOk+' disponível(is) hoje'+(nWait?' e '+nWait+' a aguardar':'')+'.':'')}
  h+='<div class="small" style="margin-bottom:10px">Pedido <b class="mono">'+esc(id)+'</b> · cliente <b>'+esc(o0.cl)+'</b> · vendedor '+esc(o0.sel||'—')+' · filial '+esc(o0.br||'—')+' · situação '+esc(o0.st||'—')+' · '+L.length+' item(ns)</div>';
  h+='<div class="callout '+(tone==='ok'?'':tone==='bad'?'bad':'warn')+'">'+msg+'</div>';
  h+='<div class="cards">'+kpi('Disponíveis agora',nf(nOk),'cobertos pelo estoque','ok')+kpi('A aguardar',nf(nWait),'cobertos por OP/OC programada','info')+kpi('Sem previsão',nf(nNo),'sem entrada suficiente','bad')+kpi('Saldo desconhecido',nf(nUnk),'item fora da HIST.','')+kpi('Após o prazo prometido',nf(late),'ETA planejado > entrega','warn')+'</div>';
  h+=table('pedido_det',[
   ['Item',r=>lnk(r.o.c),{s:r=>r.o.c,c:r=>r.o.c}],['Descrição',r=>esc(r.o.n.slice(0,44)),{s:r=>r.o.n}],['UM',r=>esc(r.it?r.it.u:'')],
   ['Qtd. pedida',r=>nf(r.o.qty,2),{a:'r',s:r=>r.o.qty}],
   ['Estoque (HIST.)',r=>!r.it||r.it.st==null?'<span class="mut">n/i</span>':nf(r.it.st,2),{a:'r',s:r=>r.it?r.it.st:null,c:r=>r.it&&r.it.st!=null?r.it.st:'n/i'}],
   ['Outros pedidos do item',r=>nf(r.conc,2),{a:'r',s:r=>r.conc}],
   ['Alocado do estoque',r=>r.p?nf(r.p.fs,2):'—',{a:'r',s:r=>r.p?r.p.fs:null}],
   ['Falta',r=>r.p&&r.p.known?nf(r.p.sf+r.p.used.reduce((s,u)=>s+u.q,0),2):'—',{a:'r',s:r=>r.p&&r.p.known?r.p.sf+r.p.used.reduce((s,u)=>s+u.q,0):null}],
   ['Reposição (fonte · data)',r=>r.p&&r.p.used.length?r.p.used.map(u=>u.t+' '+esc(u.id)+' · '+fds(isoOff(u.d))+' · '+nf(u.q,1)).join('<br>'):'—',{c:r=>r.p?r.p.used.map(u=>u.t+' '+u.id+' '+isoOff(u.d)+' '+u.q).join(' | '):''}],
   ['Pendente (planejado)',r=>r.p&&r.p.known?(r.p.eta==null?'sem previsão':r.p.eta===0?'0 d':r.p.eta+' d'):'—',{a:'r',s:r=>r.p&&r.p.eta!=null?r.p.eta:9999,c:r=>r.p&&r.p.eta!=null?r.p.eta:'sem previsão'}],
   ['Pendente (conservador)',r=>r.c&&r.c.known?(r.c.eta==null?'sem previsão':r.c.eta===0?'0 d':r.c.eta+' d'):'—',{a:'r',s:r=>r.c&&r.c.eta!=null?r.c.eta:9999,c:r=>r.c&&r.c.eta!=null?r.c.eta:'sem previsão'}],
   ['Data prevista',r=>r.p&&r.p.eta!=null?fd(isoOff(r.p.eta)):'—',{s:r=>r.p&&r.p.eta!=null?r.p.eta:9999}],
   ['Prazo prometido',r=>r.o.imm?pill('IMEDIATO','bad'):fd(r.o.d)+(r.o.late?' '+pill('vencido','bad'):''),{s:r=>r.prom,c:r=>r.o.imm?'IMEDIATO':r.o.d}],
   ['Situação',r=>pill(r.v,r.tone),{s:r=>r.v}],
   ['Vale esperar?',r=>esc(r.esp),{w:1,c:r=>r.esp}]],L,{sort:-1,lim:200,csv:'pedido_'+id});
  h+='<div class="small mut" style="margin-top:8px"><b>Como ler:</b> o estoque é alocado por urgência entre <i>todos</i> os pedidos pendentes do item (imediatos/vencidos primeiro, depois por data de entrega); “Outros pedidos do item” mostra a concorrência. “Pendente” = dias da data-base ('+fd(META.ref)+') até a reposição cobrir a quantidade, usando só OP/OC <b>não atrasadas</b>; no conservador as OCs são deslocadas pelo atraso mediano do fornecedor e as OPs em +'+PRM.opShift+' dias (premissa). Prazo prometido imediato/vencido conta como dia 0. É uma estimativa de planejamento: confirme datas com Compras/PCP e verifique reservas antes de prometer ao cliente.</div></div>';
  return h;
}


/* ============================================================ app4a: o que mudou + tarefas do dia */
const REFD=META.ref,PREV=META.prev,CHG=D.chg||{},offP=PREV?offOf(PREV):null;
const RISK=new Set(['Ruptura física','Crítico']);
const TAG={u:['URGENTE','bad',0],p:['PRIORIDADE','warn',1],c:['CASO POSSÍVEL','info',2]};
const SETORES=[['compras','Compras'],['pcp','PCP / Produção'],['comercial','Comercial'],['inv','Estoque / Inventário'],['dir','Diretoria']];
const SET_NAME=Object.fromEntries(SETORES);
const NEAR_DAYS=7;           // "data de atendimento próxima" (pedidos)
let REL=null,TASKS=null,CHX=null,OCR=null;
function resetDerived(){REL=null;TASKS=null;OCR=null}
const cost=c=>{const i=IT.get(c);return i&&i.co?i.co:0};
const COMM=new Map();D.ops.forEach(o=>{if(!(o.rem>0)||!(o.qty>0))return;const k=o.rem/o.qty;o.mat.forEach(m=>COMM.set(m[0],(COMM.get(m[0])||0)+m[1]*k))});
let DONE={};try{DONE=JSON.parse(localStorage.getItem('sca_done_'+REFD)||'{}')}catch(e){}
function saveDone(){try{localStorage.setItem('sca_done_'+REFD,JSON.stringify(DONE))}catch(e){}}
const mini=(id,cols,rows)=>rows.length?table(id,cols,rows,{lim:8,sort:-1,csv:id}):'<div class="small mut">Nenhum registro no período.</div>';
const origIn=(i,arr)=>arr.includes(i.or);

/* ---------- o que mudou desde o snapshot anterior (HIST.) ---------- */
function chgCalc(){
  if(CHX)return CHX;
  const x={ok:!!PREV&&D.items.some(i=>i.sp!=null)};if(!x.ok)return CHX=x;
  const sku=D.items.filter(i=>i.sk);x.sku=sku;
  const ch=sku.filter(i=>i.clsP&&i.clsP!==i.cls);x.ch=ch;
  x.worse=ch.filter(i=>RISK.has(i.cls)&&!RISK.has(i.clsP));
  x.better=ch.filter(i=>RISK.has(i.clsP)&&!RISK.has(i.cls));
  x.toExc=ch.filter(i=>i.cls==='Excesso');
  x.valNow=0;x.valPrev=0;
  sku.forEach(i=>{if(i.co&&i.sp!=null&&i.st!=null){x.valNow+=Math.max(0,i.st)*i.co;x.valPrev+=Math.max(0,i.sp)*i.co}});
  x.recv=CHG.recv||[];x.recvVal=x.recv.reduce((s,r)=>s+r[3]*cost(r[1]),0);
  x.prod=CHG.prod||[];x.prodVal=x.prod.reduce((s,r)=>s+r[2]*cost(r[1]),0);
  x.sales=CHG.sales||[];x.salesVal=x.sales.reduce((s,r)=>s+r[2]*cost(r[1]),0);
  x.aj=CHG.aj||[];x.ajNet=x.aj.reduce((s,r)=>s+r[2],0);x.ajVal=x.aj.reduce((s,r)=>s+r[2]*cost(r[1]),0);
  x.ocNew=D.ocs.filter(o=>o.em&&o.em>PREV&&o.em<=REFD);x.ocNewVal=x.ocNew.reduce((s,o)=>s+o.val,0);
  x.ocLate=D.ocs.filter(o=>o.late&&o.off>=offP);
  x.opLate=D.ops.filter(o=>o.rem>0&&o.late&&o.off>=offP);
  x.ordNew=[...ORDS.entries()].filter(([id,L])=>L.some(o=>o.em&&o.em>PREV&&o.em<=REFD));
  x.ordLate=[...ORDS.entries()].filter(([id,L])=>L.some(o=>!o.imm&&o.d&&o.late&&o.off>=offP));
  x.negNew=sku.filter(i=>i.st<0&&i.sp!=null&&i.sp>=0);x.negFix=sku.filter(i=>i.st>=0&&i.sp!=null&&i.sp<0);
  x.recBad=sku.filter(i=>{const r=i.rec[i.rec.length-1];return r&&r[0]===REFD&&Math.abs(r[3])>PRM.tol});
  return CHX=x;
}
function clsRows(rows,id){
  return mini(id,[['Código',r=>lnk(r.c),{s:r=>r.c}],['Descrição',r=>esc(r.n.slice(0,40)),{s:r=>r.n}],['Antes',r=>clsPill(r.clsP),{s:r=>r.clsP}],['Agora',r=>clsPill(r.cls),{s:r=>r.cls}],['Saldo ant.',r=>nf(r.sp,1),{a:'r',s:r=>r.sp}],['Saldo atual',r=>nf(r.st,1),{a:'r',s:r=>r.st}]],rows);
}
function chgPanel(k){
  const x=chgCalc();
  if(!x.ok)return callout('A HIST. tem uma única data: não há snapshot anterior para comparar.','info');
  const dv=x.valNow-x.valPrev;
  let cards='',tbl='';
  const sub=t=>'<h4 style="margin:12px 0 6px">'+t+'</h4>';
  if(k==='compras'){
    const by=new Map();x.recv.forEach(r=>{const o=by.get(r[2])||{s:r[2],n:0,its:new Set(),v:0};o.n++;o.its.add(r[1]);o.v+=r[3]*cost(r[1]);by.set(r[2],o)});
    const wc=x.worse.filter(i=>origIn(i,['Compra','Ambos']));
    cards=kpi('Recebimentos no período',nf(x.recv.length),money(x.recvVal)+' a custo')+kpi('OCs emitidas',nf(new Set(x.ocNew.map(o=>o.id)).size),money(x.ocNewVal),'info')+kpi('OCs que passaram a atrasar',nf(x.ocLate.length),money(x.ocLate.reduce((s,o)=>s+o.val,0)),'bad')+kpi('Itens (compra) que entraram em risco',nf(wc.length),'ruptura/crítico','warn')+kpi('Itens que saíram do risco',nf(x.better.filter(i=>origIn(i,['Compra','Ambos'])).length),'','ok');
    tbl=sub('Itens de compra que entraram em ruptura/crítico')+clsRows(wc,'ch_c1')
      +sub('OCs que venceram desde a última atualização')+mini('ch_c2',[['OC',r=>esc(r.id)],['Fornecedor',r=>esc(r.sup.slice(0,32))],['Código',r=>lnk(r.c)],['Prazo',r=>fd(r.d)],['Dias atraso',r=>nf(-r.off),{a:'r',s:r=>-r.off}],['Valor',r=>money(r.val),{a:'r',s:r=>r.val}]],x.ocLate)
      +sub('Recebimentos por fornecedor')+mini('ch_c3',[['Fornecedor',r=>esc(r.s.slice(0,40)),{s:r=>r.s}],['Linhas',r=>nf(r.n),{a:'r',s:r=>r.n}],['Itens',r=>nf(r.its.size),{a:'r',s:r=>r.its.size}],['Valor (custo)',r=>money(r.v),{a:'r',s:r=>r.v}]],[...by.values()].sort((a,b)=>b.v-a.v));
  }else if(k==='pcp'){
    const wp=x.worse.filter(i=>origIn(i,['Produção','Ambos']));
    const pr=new Map();x.prod.forEach(r=>{const o=pr.get(r[1])||{c:r[1],q:0};o.q+=r[2];pr.set(r[1],o)});
    cards=kpi('Produção lançada no período',nf(x.prod.length)+' lin.',money(x.prodVal)+' a custo')+kpi('OPs que passaram a atrasar',nf(x.opLate.length),'','bad')+kpi('Produtos que entraram em risco',nf(wp.length),'ruptura/crítico','warn')+kpi('Produtos que saíram do risco',nf(x.better.filter(i=>origIn(i,['Produção','Ambos'])).length),'','ok')+kpi('OPs liberadas p/ rodar (insumos ok)',nf([...opRelease().values()].filter(r=>r.st==='LIBERADA').length),'','info');
    tbl=sub('Produtos que entraram em ruptura/crítico')+clsRows(wp,'ch_p1')
      +sub('OPs que venceram desde a última atualização')+mini('ch_p2',[['OP',r=>'<a href="#" data-op="'+r.i+'" class="mono">'+esc(r.id)+'</a>'],['Código',r=>lnk(r.c)],['Produto',r=>esc(r.n.slice(0,40))],['Previsão',r=>fd(r.d)],['Dias atraso',r=>nf(-r.off),{a:'r'}],['Saldo',r=>nf(r.rem,1),{a:'r'}]],x.opLate)
      +sub('Produção lançada (por produto)')+mini('ch_p3',[['Código',r=>lnk(r.c)],['Produto',r=>esc(((IT.get(r.c)||{}).n||'').slice(0,40))],['Qtd.',r=>nf(r.q,1),{a:'r',s:r=>r.q}]],[...pr.values()].sort((a,b)=>b.q-a.q));
  }else if(k==='comercial'){
    const inOrd=new Set(D.orders.map(o=>o.c));const wo=x.worse.filter(i=>inOrd.has(i.c));
    const cl=new Set(x.sales.map(r=>r[3]));
    cards=kpi('Pedidos novos',nf(x.ordNew.length),'emitidos no período','info')+kpi('Vendas faturadas',nf(x.sales.length)+' lin.',money(x.salesVal)+' a custo · '+nf(cl.size)+' clientes')+kpi('Pedidos que passaram a vencer',nf(x.ordLate.length),'','bad')+kpi('Itens de carteira que entraram em risco',nf(wo.length),'estoque ruptura/crítico','warn');
    tbl=sub('Pedidos novos')+mini('ch_o1',[['Pedido',r=>'<a href="#" data-ord="'+esc(r[0])+'" class="mono">'+esc(r[0])+'</a>',{s:r=>r[0]}],['Cliente',r=>esc(r[1][0].cl.slice(0,36))],['Linhas',r=>nf(r[1].length),{a:'r'}],['Entrega',r=>r[1].some(o=>o.imm)?pill('IMEDIATO','bad'):fd(r[1][0].d)]],x.ordNew)
      +sub('Pedidos que venceram desde a última atualização')+mini('ch_o2',[['Pedido',r=>'<a href="#" data-ord="'+esc(r[0])+'" class="mono">'+esc(r[0])+'</a>',{s:r=>r[0]}],['Cliente',r=>esc(r[1][0].cl.slice(0,36))],['Linhas',r=>nf(r[1].length),{a:'r'}],['Entrega',r=>fd(r[1][0].d)]],x.ordLate)
      +sub('Itens com pedidos que entraram em ruptura/crítico')+clsRows(wo,'ch_o3');
  }else if(k==='inv'){
    cards=kpi('Ajustes lançados',nf(x.aj.length),'líquido '+nf(x.ajNet,1)+' un. · '+money(x.ajVal),'info')+kpi('Saldos negativos novos',nf(x.negNew.length),'','bad')+kpi('Saldos negativos corrigidos',nf(x.negFix.length),'','ok')+kpi('Novas divergências HIST × mov.',nf(x.recBad.length),'no último intervalo','warn')+kpi('Valor em estoque (custo)',(dv>=0?'+':'')+money(dv),'variação vs '+fd(PREV));
    const ajBy=new Map();x.aj.forEach(r=>{const o=ajBy.get(r[1])||{c:r[1],q:0,n:0};o.q+=r[2];o.n++;ajBy.set(r[1],o)});
    tbl=sub('Ajustes lançados no período (por item)')+mini('ch_i1',[['Código',r=>lnk(r.c)],['Descrição',r=>esc(((IT.get(r.c)||{}).n||'').slice(0,40))],['Lançamentos',r=>nf(r.n),{a:'r'}],['Líquido (un.)',r=>nf(r.q,2),{a:'r',s:r=>r.q}],['Valor (custo)',r=>money(r.q*cost(r.c)),{a:'r',s:r=>r.q*cost(r.c)}]],[...ajBy.values()].sort((a,b)=>Math.abs(b.q*cost(b.c))-Math.abs(a.q*cost(a.c))))
      +sub('Saldos que ficaram negativos')+clsRows(x.negNew,'ch_i2')
      +sub('Itens que deixaram de conciliar no último intervalo')+mini('ch_i3',[['Código',r=>lnk(r.c)],['Descrição',r=>esc(r.n.slice(0,40))],['Resíduo',r=>nf(r.rec[r.rec.length-1][3],2),{a:'r'}],['Saldo',r=>nf(r.st,1),{a:'r'}]],x.recBad);
  }else{
    const ex=x.toExc;
    cards=kpi('Valor em estoque (custo)',(dv>=0?'+':'')+money(dv),(x.valPrev?nf(100*dv/x.valPrev,1)+'% vs ':'vs ')+fd(PREV))+kpi('Compras recebidas',money(x.recvVal),nf(x.recv.length)+' lançamentos')+kpi('Produção lançada',money(x.prodVal),'a custo')+kpi('Saídas (vendas a custo)',money(x.salesVal),nf(x.sales.length)+' linhas')+kpi('Ajustes de inventário',money(x.ajVal),nf(x.aj.length)+' lançamentos',x.ajVal<0?'warn':'')+kpi('OCs emitidas',money(x.ocNewVal),nf(new Set(x.ocNew.map(o=>o.id)).size)+' OCs','info')+kpi('Itens que entraram em excesso',nf(ex.length),money(ex.reduce((s,i)=>s+(i.excVal||0),0))+' acima do limite','info');
    tbl=sub('Itens que passaram a excesso')+clsRows(ex,'ch_d1');
  }
  return '<div class="small mut" style="margin:2px 0 8px">Comparação: snapshot de <b>'+fd(PREV)+'</b> → <b>'+fd(REFD)+'</b> (classe anterior calculada com o saldo daquele dia e a mesma demanda média; movimentos lançados no intervalo).</div><div class="cards">'+cards+'</div>'+tbl;
}

/* ---------- tarefas do dia ---------- */
function orderAgg(){
  const out=[];
  ORDS.forEach((L,id)=>{const o0=L[0];
    const offs=L.filter(x=>!x.imm&&x.d).map(x=>x.off);
    out.push({id,L,cl:o0.cl,allOk:L.every(x=>x.cov==='ATENDÍVEL'),risk:L.filter(x=>x.cov==='EM RISCO'),late:L.some(x=>x.late),imm:L.some(x=>x.imm),minOff:offs.length?Math.min(...offs):null});
  });
  return out;
}
function getTasks(){
  if(TASKS)return TASKS;
  const H=curH(),T=[],SKU=D.items.filter(i=>i.sk);
  const add=(k,tg,tipo,ref,t,d,ex)=>T.push({k,tg,tipo,ref,t,d:d||'',score:0,val:0,...(ex||{}),key:k+'|'+tipo+'|'+ref});
  const pz=it=>{const p=proj(it,'plan',H);return it.cls==='Ruptura física'?0:p.zero};
  const nextIn=it=>[...it.ev.oc.filter(e=>e[0]>=0).map(e=>({d:e[0],t:'OC',id:e[2]})),...it.ev.op.filter(e=>e[0]>=0).map(e=>({d:e[0],t:'OP',id:e[2]}))].sort((a,b)=>a.d-b.d)[0];
  const imp=i=>i.abc==='A'||i.abc==='B'||i.known||(i.val||0)>=P90;   // item relevante: curva A/B, com pedido/OP consumindo ou valor alto
  const dn=(tg,ok)=>ok?tg:tg==='u'?'p':'c';
  /* ===== Compras ===== */
  D.ocs.forEach(o=>{if(!o.late)return;const it=IT.get(o.c),p=it&&it.sk?proj(it,'plan',H):null;
    const risk=it&&it.sk&&(RISK.has(it.cls)||(p&&p.zero!=null&&p.zero<=7));
    add('compras',risk?'u':'p','OC atrasada',o.id+'|'+o.c,'Cobrar '+o.sup+': OC '+o.id+' atrasada '+(-o.off)+' d ('+o.c+' '+o.n.slice(0,36)+')',(risk?'Item em '+it.cls+(p&&p.zero!=null?' · ruptura '+fds(isoOff(p.zero)):'')+' · ':'')+'obter nova data firme',{code:o.c,sup:o.sup,val:o.val,score:Math.min(60,-o.off)+(risk?40:0)})});
  SKU.filter(i=>i.or==='Compra'||i.or==='Ambos').forEach(i=>{const z=pz(i);if(z==null)return;const ni=nextIn(i),q=sugQty(i),lt=ltExp(i);
    if(!ni){add('compras',dn((z<=lt||z===0)?'u':z<=lt+15?'p':'c',imp(i)),'Emitir OC',i.c,'Emitir OC: '+i.c+' '+i.n.slice(0,40),(z===0?'em ruptura':'ruptura '+fds(isoOff(z)))+' · LT médio '+nf(lt,0)+' d · qtd. sugerida '+nf(q,1)+' '+i.u,{code:i.c,val:q*(i.co||0),score:100-Math.min(90,z)})}
    else if(ni.d>z)add('compras',dn(z<=7?'u':'p',imp(i)),'Antecipar OC/OP',i.c,'Antecipar '+ni.t+' '+ni.id+' de '+i.c+' (chega '+fds(isoOff(ni.d))+', ruptura '+(z===0?'já':fds(isoOff(z)))+')',(ni.d-z)+' d após a ruptura',{code:i.c,score:90-Math.min(80,z)});
    else add('compras','p','Reforçar OC',i.c,'Reforçar compra de '+i.c+' '+i.n.slice(0,40),'há entrada programada, mas o saldo ainda fica negativo · sugerido +'+nf(q,1)+' '+i.u,{code:i.c,val:q*(i.co||0),score:50})});
  D.suppliers.filter(s=>s.sc&&s.sc.scls==='Avaliar substituição'&&s.sc.ng>=10).forEach(s=>{const oc=D.ocs.filter(o=>o.sup===s.s);if(!oc.length)return;const late=oc.filter(o=>o.late).length;
    add('compras',late?'p':'c','Fornecedor a substituir',s.s,'Buscar alternativa para '+s.s,'nota '+nf(s.sc.score,0)+' · pontualidade '+nf(s.sc.pont,0)+'% · '+oc.length+' linha(s) de OC aberta(s) ('+money(oc.reduce((a,o)=>a+o.val,0))+')',{sup:s.s,val:oc.reduce((a,o)=>a+o.val,0),score:late*10+(60-s.sc.score)})});
  ocReview().forEach(r=>{if(r.act==='CANCELAR')add('compras','p','OC a cancelar',r.o.id+'|'+r.o.c,'Avaliar cancelamento da OC '+r.o.id+' ('+r.o.c+' '+r.o.n.slice(0,34)+')',r.why+' · '+r.o.sup,{code:r.o.c,sup:r.o.sup,val:r.o.val,score:r.o.val/1000});else if(r.act==='POSTERGAR')add('compras','c','OC a postergar',r.o.id+'|'+r.o.c,'Negociar nova data da OC '+r.o.id+' ('+r.o.c+')','pode chegar até '+fd(r.nd)+' (folga '+r.days+' d) · '+r.o.sup,{code:r.o.c,sup:r.o.sup,val:r.o.val,score:r.o.val/1000})});
  const um=D.ocs.filter(o=>o.umis).length;if(um)add('compras','c','Unidade da OC','un','Conferir unidade de '+um+' linha(s) de OC','unidade da OC difere do cadastro do SKU');
  /* ===== PCP ===== */
  const REL_=opRelease();
  REL_.forEach(r=>{const o=r.o,it=r.it;const base={code:o.c,op:o.i,score:100-Math.min(90,Math.max(0,o.off))+(r.urg?30:0)};
    const insTxt=r.short.slice(0,3).map(m=>m.c+' (falta '+nf(m.falta,1)+')').join(', ');
    if(r.st==='LIBERADA'||r.st==='PARCIAL'){
      if(r.rec==='RODAR JÁ')add('pcp',(r.urg||o.late)?'u':'p','OP a iniciar',o.id,'Iniciar OP '+o.id+' · '+o.c+' '+o.n.slice(0,36),(r.st==='PARCIAL'?'PARCIAL: insumos para '+nf(r.frac*100,0)+'% do saldo · ':'todos os insumos em estoque · ')+'saldo '+nf(o.rem,1)+(o.late?' · atrasada '+(-o.off)+' d':'')+(r.urg?' · produto em '+(it?it.cls:'risco'):''),base);
      else if(r.rec==='PODE ADIAR')add('pcp','c','OP a adiar',o.id,'OP '+o.id+' liberada, mas produto com excesso: avaliar adiar','cobertura '+nf(it.cov,0)+' d (> '+PRM.excess+')',base);
      else if(o.off<=7)add('pcp','p','OP a iniciar',o.id,'Programar OP '+o.id+' · '+o.c+' '+o.n.slice(0,36),'insumos disponíveis · previsão '+(o.off<=0?'hoje':fds(o.d)),base);
    }else if(r.st==='BLOQUEADA'&&(o.late||o.off<=7||r.urg))add('pcp',r.urg?'u':'p','OP bloqueada',o.id,'OP '+o.id+' sem insumo: acionar Compras ('+o.c+')','falta '+insTxt+(o.late?' · atrasada '+(-o.off)+' d':''),base);
    else if(o.late&&r.st!=='BLOQUEADA')add('pcp',r.urg?'u':'p','OP atrasada',o.id,'Reprogramar OP '+o.id+' ('+o.c+' '+o.n.slice(0,34)+')','atrasada '+(-o.off)+' d · situação '+o.st,base)});
  SKU.filter(i=>(i.or==='Produção'||i.or==='Ambos')&&i.cls==='Ruptura física'&&!D.ops.some(o=>o.c===i.c&&o.rem>0&&!o.late)).forEach(i=>add('pcp',dn('u',imp(i)),'Programar OP',i.c,'Programar OP para '+i.c+' '+i.n.slice(0,40),'em ruptura e sem OP no prazo · sugerido '+nf(sugQty(i),1)+' '+i.u,{code:i.c,score:95}));
  const zOP=D.ops.filter(o=>o.rem>0&&o.z).length;if(zOP)add('pcp','c','Data zerada','z','Ajustar previsão de '+zOP+' OP(s) com data 00/00/0000','tratadas como fim do mês nas projeções');
  const dv=D.ops.filter(o=>o.rem>0&&o.ftc==='divergente').length;if(dv)add('pcp','c','Insumos ≠ F.T','f','Conferir '+dv+' OP(s) com insumos divergentes da F.T','indício: substituto ou fluxo não cadastrado');
  /* ===== Comercial ===== */
  orderAgg().forEach(a=>{const base={ord:a.id};
    if(a.late){const dd=Math.max(...a.L.filter(x=>x.late).map(x=>-x.off)),tg=dd<=15?'u':dd<=60?'p':'c';
      add('comercial',tg,'Pedido vencido',a.id,'Tratar pedido vencido '+a.id+' · '+a.cl.slice(0,30),'vencido há '+dd+' d · '+(a.allOk?'todos os itens disponíveis: separar e expedir já':a.risk.length+' item(ns) sem cobertura: avisar cliente/renegociar prazo')+(dd>60?' · pedido muito antigo: confirmar se ainda é válido':'')+' · '+a.L.length+' linha(s)',{...base,score:80-Math.min(60,dd)})}
    else{
      if(a.allOk&&(a.imm||(a.minOff!=null&&a.minOff<=NEAR_DAYS)))add('comercial',(a.imm||a.minOff<=1)?'u':'p','Separar pedido',a.id,'Separar pedido '+a.id+' · '+a.cl.slice(0,30),'todos os '+a.L.length+' item(ns) disponíveis · '+(a.imm?'atendimento imediato':'entrega '+(a.minOff<=0?'hoje':fds(isoOff(a.minOff)))),{...base,score:100-(a.minOff==null?0:a.minOff)});
      else if(a.risk.length){const tg=(a.imm||(a.minOff!=null&&a.minOff<=NEAR_DAYS))?'u':(a.minOff!=null&&a.minOff<=15)?'p':'c';add('comercial',tg,'Pedido em risco',a.id,'Alinhar prazo: pedido '+a.id+' · '+a.cl.slice(0,30),a.risk.length+' item(ns) sem cobertura no prazo ('+a.risk.slice(0,3).map(x=>x.c).join(', ')+')',{...base,score:70-(a.minOff==null?0:a.minOff)})}
      else if(!a.allOk&&a.minOff!=null&&a.minOff<=15)add('comercial','c','Acompanhar pedido',a.id,'Acompanhar pedido '+a.id+' · '+a.cl.slice(0,30),'depende de OP/OC dentro do prazo · entrega '+fds(isoOff(a.minOff)),{...base,score:20});
    }});
  /* ===== Estoque / Inventário ===== */
  SKU.filter(i=>i.st<0).sort((a,b)=>Math.abs((b.st||0)*(b.co||0))-Math.abs((a.st||0)*(a.co||0))).slice(0,25).forEach(i=>add('inv','u','Saldo negativo',i.c,'Corrigir saldo negativo: '+i.c+' '+i.n.slice(0,40),'saldo '+nf(i.st,2)+' '+i.u+' · auditar apontamentos',{code:i.c,val:Math.abs(i.st*(i.co||0)),score:90}));
  const nn=SKU.filter(i=>i.st<0).length;if(nn>25)add('inv','p','Saldo negativo','+','Há mais '+(nn-25)+' saldos negativos além dos 25 listados','use o módulo Acuracidade e inventário');
  SKU.filter(i=>i.susp>=45&&i.st>0).sort((a,b)=>b.susp-a.susp).slice(0,40).forEach(i=>add('inv',i.susp>=60?'p':'c','Contagem cíclica',i.c,'Contar '+i.c+' '+i.n.slice(0,40),'score '+i.susp+' · '+i.suspWhy.join('; ')+' · '+money(i.val||0),{code:i.c,val:i.val||0,score:i.susp}));
  const x=chgCalc();if(x.ok){const ajBy=new Map();x.aj.forEach(r=>{const o=ajBy.get(r[1])||{c:r[1],q:0};o.q+=r[2];ajBy.set(r[1],o)});
    [...ajBy.values()].sort((a,b)=>Math.abs(b.q*cost(b.c))-Math.abs(a.q*cost(a.c))).slice(0,10).forEach(r=>add('inv','c','Ajuste do dia',r.c,'Conferir ajuste lançado em '+r.c,'líquido '+nf(r.q,2)+' un. ('+money(r.q*cost(r.c))+') desde '+fd(PREV),{code:r.c,val:Math.abs(r.q*cost(r.c)),score:Math.abs(r.q*cost(r.c))/100}))}
  const nh=D.items.filter(i=>i.sk&&i.st==null).length;if(nh)add('inv','c','Sem saldo HIST.','h','Regularizar '+nh+' SKU(s) sem saldo na HIST.','cadastro/extração: sem saldo não há projeção');
  /* ===== Diretoria ===== */
  const R=ocReview(),sum=a=>R.filter(r=>r.act===a).reduce((s,r)=>s+r.o.val,0),cnt=a=>R.filter(r=>r.act===a).length;
  if(cnt('CANCELAR'))add('dir','p','Cancelar compras','c','Cancelar '+cnt('CANCELAR')+' OC(s) sem necessidade: '+money(sum('CANCELAR')),'veja a lista na aba Diretoria',{val:sum('CANCELAR'),score:95});
  if(cnt('POSTERGAR'))add('dir','p','Postergar compras','p','Postergar '+cnt('POSTERGAR')+' OC(s) com folga de cobertura: '+money(sum('POSTERGAR')),'preservar caixa sem risco de ruptura (mesma projeção do painel)',{val:sum('POSTERGAR'),score:90});
  const par=SKU.filter(i=>i.bucket==='90+'&&i.val>0).sort((a,b)=>b.val-a.val);
  if(par.length)add('dir','p','Estoque sem giro','sg','Definir destino do estoque sem giro (≥ 90 d): '+money(par.reduce((s,i)=>s+i.val,0)),par.length+' itens · liquidar, devolver ao fornecedor, remanejar ou baixar',{val:par.reduce((s,i)=>s+i.val,0),score:85});
  par.slice(0,8).forEach(i=>add('dir','c','Sem giro',i.c,'Estoque parado: '+i.c+' '+i.n.slice(0,40),(i.dso==null?'sem saída no ano':i.dso+' d sem saída')+' · '+money(i.val),{code:i.c,val:i.val,score:i.val/1000}));
  SKU.filter(i=>i.excVal>0).sort((a,b)=>b.excVal-a.excVal).slice(0,8).forEach(i=>add('dir','c','Excesso',i.c,'Suspender reposição: '+i.c+' '+i.n.slice(0,40),'excesso ≈ '+money(i.excVal)+' · cobertura '+nf(i.cov,0)+' d',{code:i.c,val:i.excVal,score:i.excVal/1000}));
  D.suppliers.filter(s=>s.sc&&s.sc.scls==='Avaliar substituição'&&s.sc.ng>=10).map(s=>({s,v:D.ocs.filter(o=>o.sup===s.s).reduce((a,o)=>a+o.val,0)})).filter(r=>r.v>0).sort((a,b)=>b.v-a.v).slice(0,5).forEach(r=>add('dir','p','Fornecedor crítico',r.s.s,'Fornecedor com baixa confiabilidade e compras abertas: '+r.s.s,'nota '+nf(r.s.sc.score,0)+' · '+money(r.v)+' em OCs abertas',{sup:r.s.s,val:r.v,score:r.v/1000}));
  T.forEach(t=>{t.rank=TAG[t.tg][2]*1000-t.score});
  return TASKS=T;
}
function refLink(r){
  if(r.op!=null)return '<a href="#" data-op="'+r.op+'" class="mono">'+esc(r.ref.split('|')[0])+'</a>';
  if(r.ord)return '<a href="#" data-ord="'+esc(r.ord)+'" class="mono">'+esc(r.ord)+'</a>';
  if(r.code)return lnk(r.code);
  if(r.sup)return '<a href="#" data-sup="'+esc(r.sup)+'">'+esc(r.sup.slice(0,24))+'</a>';
  return '—';
}
function taskTable(k){
  const T=getTasks().filter(t=>t.k===k),cur=state.chip['tk_'+k]||'';
  const n=g=>T.filter(t=>t.tg===g).length,rows=T.filter(t=>!cur||t.tg===cur);
  return chips('tk_'+k,[['','Todas ('+T.length+')'],['u','Urgente ('+n('u')+')'],['p','Prioridade ('+n('p')+')'],['c','Caso possível ('+n('c')+')']])
   +table('tk_'+k,[['✔',r=>'<input type="checkbox" data-tk="'+esc(r.key)+'"'+(DONE[r.key]?' checked':'')+' aria-label="feito">',{s:r=>DONE[r.key]?1:0,c:r=>DONE[r.key]?'feito':''}],
     ['Prioridade',r=>pill(TAG[r.tg][0],TAG[r.tg][1]),{s:r=>r.rank,c:r=>TAG[r.tg][0]}],['Tipo',r=>esc(r.tipo),{s:r=>r.tipo}],['Tarefa',r=>esc(r.t),{w:1,s:r=>r.t}],['Detalhe',r=>esc(r.d),{w:1,s:r=>r.d}],['Ref.',r=>refLink(r),{s:r=>r.ref,c:r=>r.ref.split('|')[0]}],['Valor',r=>r.val?money(r.val):'—',{a:'r',s:r=>r.val}]],rows,{sort:1,dir:'asc',csv:'tarefas_'+k,rowAttr:r=>DONE[r.key]?' style="opacity:.5"':''});
}
function todayPanel(k){
  return '<details class="panel" open><summary>📌 Hoje · '+SET_NAME[k]+' — o que mudou e o que fazer</summary>'
   +'<h4 style="margin:10px 0 4px">O que mudou desde a última atualização</h4>'+chgPanel(k)
   +'<h4 style="margin:16px 0 4px">Tarefas sugeridas para hoje</h4><div class="small mut" style="margin-bottom:6px">Geradas automaticamente das regras do painel (projeção, OCs, OPs, pedidos, inventário). <b>Urgente</b> = agir hoje · <b>Prioridade</b> = nos próximos dias · <b>Caso possível</b> = quando houver folga. Marque ✔ para acompanhar (salvo neste navegador, por data-base).</div>'+taskTable(k)+'</details>';
}
function taskSummary(){
  const T=getTasks();
  return '<div class="panel"><h3>Tarefas do dia por setor</h3><div class="grid3" style="grid-template-columns:repeat(auto-fit,minmax(190px,1fr))">'+SETORES.map(([k,n])=>{const L=T.filter(t=>t.k===k),c=g=>L.filter(t=>t.tg===g).length;
    return '<div class="card kpi link" data-prof="'+k+'"><div class="l">'+esc(n)+'</div><div class="v">'+nf(L.length)+'</div><div class="d">'+pill(c('u')+' urgentes','bad')+' '+pill(c('p')+' prioridade','warn')+' '+pill(c('c')+' caso possível','info')+'</div></div>'}).join('')+'</div></div>';
}


/* ============================================================ app4b: PCP (liberação + simulador), Compras (scorecard), Diretoria */

/* ---------- OPs que podem rodar (insumos em estoque) ---------- */
function opRelease(){
  if(REL)return REL;
  const H=curH(),pool=new Map();
  const getPool=c=>{if(!pool.has(c)){const m=IT.get(c);pool.set(c,m&&m.st!=null?Math.max(0,m.st):null)}return pool.get(c)};
  const riskProd=new Set(D.orders.filter(o=>o.cov==='EM RISCO').map(o=>o.c));
  const ops=D.ops.filter(o=>o.rem>0).slice().sort((a,b)=>(a.late?0:1)-(b.late?0:1)||a.off-b.off||a.id.localeCompare(b.id));
  const res=new Map();
  ops.forEach(o=>{
    const k=o.qty>0?o.rem/o.qty:0,it=IT.get(o.c),p=it&&it.sk?proj(it,'plan',H):null;
    const mats=o.mat.map(m=>({c:m[0],need:m[1]*k,st:getPool(m[0])}));
    let st='LIBERADA',frac=1;const short=[],unk=[];
    if(!mats.length)st='SEM INSUMOS';
    else{
      mats.forEach(m=>{if(m.st==null){unk.push(m);return}if(m.need>1e-9){const f=m.st/m.need;if(f<frac)frac=f;if(m.st+1e-9<m.need)short.push({...m,falta:m.need-m.st})}});
      if(short.length)st=frac>1e-9?'PARCIAL':'BLOQUEADA';else if(unk.length)st='SEM SALDO';
      if(st==='LIBERADA'||st==='SEM SALDO'||st==='PARCIAL'){const use=st==='PARCIAL'?frac:1;mats.forEach(m=>{if(m.st!=null)pool.set(m.c,Math.max(0,m.st-m.need*use))})}
    }
    const urg=!!(it&&(RISK.has(it.cls)||(p&&p.zero!=null&&p.zero<=7)||riskProd.has(o.c)));
    const exc=!!(it&&it.cls==='Excesso'&&(!p||p.zero==null));
    let rec;
    if(st==='LIBERADA'||st==='PARCIAL')rec=(urg||o.late||o.today)?'RODAR JÁ':exc?'PODE ADIAR':'PODE RODAR';
    else if(st==='BLOQUEADA')rec='AGUARDAR INSUMO';else if(st==='SEM SALDO')rec='CONFERIR INSUMO';else rec='CADASTRO SEM INSUMOS';
    res.set(o.i,{o,it,p,st,frac,short,unk,urg,exc,rec,mats});
  });
  return REL=res;
}
const REC_TONE={'RODAR JÁ':'ok','PODE RODAR':'ok','PODE ADIAR':'info','AGUARDAR INSUMO':'bad','CONFERIR INSUMO':'warn','CADASTRO SEM INSUMOS':'mut'};
const REL_TONE={'LIBERADA':'ok','PARCIAL':'warn','BLOQUEADA':'bad','SEM SALDO':'warn','SEM INSUMOS':'mut'};
function relView(){
  const all=[...opRelease().values()].filter(r=>passDoc(r.o.c,r.o.id+' '+r.o.n));
  const cur=state.chip.rel_f||'',rows=all.filter(r=>!cur||(cur==='RODAR JÁ'?r.rec==='RODAR JÁ':r.st===cur));
  const c=s=>all.filter(r=>r.st===s).length;
  const unkIns=new Set(),opsUnk=new Set();D.ops.forEach(o=>{if(!(o.rem>0))return;o.mat.forEach(m=>{const i=IT.get(m[0]);if(!i||i.st==null){unkIns.add(m[0]);opsUnk.add(o.i)}})});
  return (unkIns.size?callout('<b>Limitação dos dados:</b> '+nf(unkIns.size)+' insumo(s) usados em OPs abertas <b>não têm saldo na HIST.</b> (fora do SKU): '+nf(opsUnk.size)+' de '+nf(D.ops.filter(o=>o.rem>0).length)+' OPs não podem ser confirmadas como liberadas e aparecem como “Sem saldo”. Inclua esses insumos na HIST./SKU para a recomendação ficar completa.','warn'):'')+'<div class="cards">'+kpi('Liberadas (todos os insumos)',nf(c('LIBERADA')),'estoque físico cobre o saldo da OP','ok')+kpi('Rodar já',nf(all.filter(r=>r.rec==='RODAR JÁ').length),'liberada + produto crítico/ruptura, atrasada ou hoje','warn')+kpi('Parciais',nf(c('PARCIAL')),'insumo para parte do saldo','warn')+kpi('Bloqueadas',nf(c('BLOQUEADA')),'falta insumo','bad')+kpi('Sem saldo de insumo',nf(c('SEM SALDO')),'insumo fora da HIST.: não afirmável','info')+'</div>'
  +callout('<b>Como é feito:</b> as OPs abertas são percorridas em ordem de prioridade (atrasadas primeiro, depois por previsão) e cada uma <b>reserva</b> o estoque físico atual dos insumos (necessidade remanescente = insumo total × saldo ÷ qtd. OP). Assim, duas OPs não contam o mesmo insumo duas vezes. Não considera reservas de insumo para vendas, nem estoque em trânsito. “Rodar já” = liberada e (produto em ruptura/crítico ou com pedido em risco, OP atrasada ou prevista para hoje). “Pode adiar” = liberada, mas o produto está em excesso e sem ruptura projetada.')
  +chips('rel_f',[['','Todas'],['RODAR JÁ','Rodar já'],['LIBERADA','Liberadas'],['PARCIAL','Parciais'],['BLOQUEADA','Bloqueadas'],['SEM SALDO','Sem saldo']])
  +table('rel',[['OP',r=>'<a href="#" data-op="'+r.o.i+'" class="mono">'+esc(r.o.id)+'</a>',{s:r=>r.o.id,c:r=>r.o.id}],['Código',r=>lnk(r.o.c),{s:r=>r.o.c}],['Produto',r=>esc(r.o.n.slice(0,40)),{s:r=>r.o.n}],['Saldo a produzir',r=>nf(r.o.rem,1),{a:'r',s:r=>r.o.rem}],['Previsão',r=>fd(r.o.d)+(r.o.late?' '+pill('atrasada','bad'):''),{s:r=>r.o.d}],['Cobertura produto',r=>r.it?clsPill(r.it.cls):'—',{s:r=>r.it?r.it.cls:''}],['Insumos',r=>pill(r.st,REL_TONE[r.st]||'mut'),{s:r=>r.st}],['Possível hoje',r=>r.st==='BLOQUEADA'?'0':nf(r.o.rem*(r.st==='PARCIAL'?r.frac:1),1),{a:'r',s:r=>r.o.rem*(r.st==='PARCIAL'?r.frac:r.st==='BLOQUEADA'?0:1)}],['Faltas',r=>esc(r.short.slice(0,3).map(m=>m.c+' (−'+nf(m.falta,1)+')').join(', ')+(r.short.length>3?'…':'')+(r.unk.length?(r.short.length?' · ':'')+r.unk.length+' s/ saldo':''))||'—',{w:1}],['Recomendação',r=>pill(r.rec,REC_TONE[r.rec]||'mut'),{s:r=>r.rec}]],rows,{sort:3,csv:'ops_liberadas'});
}

/* ---------- simulador de produção ---------- */
state.psim=state.psim||{c:'',q:0,pt:0};
function flowsOf(code){
  const f=(D.flows[code]||[]).map(x=>({f:'Fluxo '+x.c+(x.f?' · '+x.f:''),ins:x.ins}));
  if(f.length)return {flows:f,src:'F.T'};
  const o=D.ops.find(o=>o.c===code&&o.qty>0&&o.mat.length);
  if(o){const ins={};o.mat.forEach(m=>{ins[m[0]]=(ins[m[0]]||0)+m[1]/o.qty});return {flows:[{f:'Insumos da OP '+o.id+' (sem F.T cadastrada)',ins}],src:'OP'}}
  return {flows:[],src:''};
}
function simView(){
  const s=state.psim;
  const codes=D.items.filter(i=>i.sk&&(D.flows[i.c]||i.or==='Produção'||i.or==='Ambos')).map(i=>i.c);
  let h='<div class="panel"><h3>Simulador de produção</h3><div class="ctl"><div><label>Código do produto</label><input type="search" id="simc" list="simcl" value="'+esc(s.c)+'" placeholder="código do produto" style="width:200px"></div><div><label>Quantidade a produzir</label><input type="number" id="simq" min="0" step="any" value="'+(s.q||'')+'" style="width:130px"></div><div><label>Prazo de produção (dias)</label><input type="number" id="simpt" min="0" step="1" value="'+s.pt+'" style="width:110px" title="tempo entre iniciar e ter o produto pronto; 0 = não considerar"></div></div><datalist id="simcl">'+codes.slice(0,1500).map(c=>'<option value="'+esc(c)+'">').join('')+'</datalist>';
  const code=(s.c||'').trim(),qty=+s.q||0;
  if(!code||!(qty>0))return h+'<div class="small mut">Informe o código e a quantidade: o simulador confere os insumos em estoque (por fluxo da F.T), diz o que falta e quando chega, e sugere a melhor data para produzir com base na projeção do produto.</div></div>';
  const it=IT.get(code);
  if(!it)return h+callout('Código <b>'+esc(code)+'</b> não encontrado.','warn')+'</div>';
  const {flows,src}=flowsOf(code);
  if(!flows.length)return h+callout('<b>'+esc(code)+' · '+esc(it.n)+'</b>: não há estrutura (F.T) nem OP com insumos para este produto: não dá para verificar insumos.','warn')+'</div>';
  const ev=flows.map(f=>{
    const rows=Object.entries(f.ins).map(([m,tx])=>{const mi=IT.get(m),need=tx*qty,st=mi?mi.st:null,comm=COMM.get(m)||0;
      let when=null,state_;
      if(st==null)state_='SEM SALDO';
      else if(st+1e-9>=need)state_='OK';
      else{state_='FALTA';if(mi.sk){const pj=proj(mi,'plan',120);for(const r of pj.rows){if(r.t>=1&&r.bal>=need-1e-9){when=r.t;break}}}}
      return {m,mi,tx,need,st,comm,free:st==null?null:st-comm,state_,when};});
    const unk=rows.filter(r=>r.state_==='SEM SALDO'),sh=rows.filter(r=>r.state_==='FALTA');
    const maxQ=Math.min(...rows.filter(r=>r.st!=null&&r.tx>0).map(r=>Math.max(0,r.st)/r.tx),Infinity);
    let ready=sh.length?(sh.some(r=>r.when==null)?null:Math.max(...sh.map(r=>r.when))):0;
    const verdict=unk.length&&!sh.length?'INSUMO SEM SALDO':sh.length?'FALTAM INSUMOS':'PODE PRODUZIR AGORA';
    const conflict=rows.some(r=>r.state_==='OK'&&r.free!=null&&r.free+1e-9<r.need);
    return {f,rows,unk,sh,maxQ,ready,verdict,conflict};
  });
  const okF=ev.filter(e=>e.verdict==='PODE PRODUZIR AGORA'),best=okF[0]||ev.filter(e=>e.ready!=null&&!e.unk.length).sort((a,b)=>a.ready-b.ready)[0]||ev[0];
  const ready=best.verdict==='PODE PRODUZIR AGORA'?0:best.ready;
  /* data recomendada pela projeção do produto */
  const P=it.sk&&it.st!=null?project(it,SCEN.plan,180):null,pt=Math.max(0,+s.pt||0);
  let rec,recDay=null,tone='info';
  if(!P){rec='Produto sem saldo na HIST.: não é possível usar a projeção para escolher a data. '+(ready===0?'Os insumos permitem produzir hoje.':ready==null?'Não há previsão de insumos.':'Insumos disponíveis em ~'+ready+' d.');recDay=ready}
  else if(!(P.base>0||P.known>0)){rec='Produto sem demanda histórica nem pedidos/OPs que o consumam: não há urgência pela projeção. Produza apenas se houver decisão comercial.';tone='warn'}
  else if(P.crit==null){rec='Cobertura <b>acima do limite crítico (≤ '+PRM.crit+' d de demanda) em todo o horizonte de 180 d</b>: não há necessidade de produzir agora. Programe a produção próxima à data em que a cobertura chegar ao limite crítico (ainda fora do horizonte).';tone='ok'}
  else{
    const ideal=Math.max(0,P.crit-pt);
    if(ready==null){rec='Há insumos faltando sem previsão de chegada em 120 d: antes de programar, acione Compras. Limite crítico do produto em '+(P.crit===0?'<b>já atingido</b>':'<b>'+fd(isoOff(P.crit))+'</b>')+'.';tone='bad'}
    else{recDay=Math.max(ideal,ready);
      rec=(P.crit===0?'Produto <b>já está no limite crítico/ruptura</b>: produzir assim que possível — ':'Limite crítico do produto em <b>'+fd(isoOff(P.crit))+'</b> (cobertura ≤ '+PRM.crit+' d): produzir o mais próximo dessa data — ')+'<b>iniciar em '+fd(isoOff(recDay))+(recDay===0?' (hoje)':' (D+'+recDay+')')+'</b>'+(pt?', pronto em '+fd(isoOff(recDay+pt)):'')+'.'+(ready>ideal?' A data é limitada pela disponibilidade dos insumos (D+'+ready+').':'');
      if(P.zero!=null&&recDay+pt>P.zero){rec+=' <b>Atenção:</b> a ruptura projetada ('+fd(isoOff(P.zero))+') ocorre antes da entrada desta produção.';tone='warn'}else tone=P.crit===0?'warn':'ok'}
  }
  let after='';
  if(P&&recDay!=null){const dIn=Math.min(180,Math.max(1,recDay+pt));const P2=project(it,{...SCEN.plan,extra:[{d:dIn,q:qty}]},180);
    after='<div class="small" style="margin-top:8px">Com <b>'+nf(qty,1)+' '+esc(it.u)+'</b> entrando em '+fd(isoOff(dIn))+': saldo mínimo projetado em 180 d = <b>'+nf(P2.min,1)+'</b> (sem a produção: '+nf(P.min,1)+') · ruptura '+(P2.zero==null?'<b>evitada</b> em todo o horizonte':'ainda ocorre em '+fd(isoOff(P2.zero)))+(P.base>0?' · a produção equivale a '+nf(qty/P.base,0)+' dias de demanda':'')+'.</div>'}
  const opsOpen=D.ops.filter(o=>o.c===code&&o.rem>0);
  const info=opsOpen.length?'<div class="small mut" style="margin-top:6px">Já há '+opsOpen.length+' OP(s) aberta(s) deste produto (saldo '+nf(opsOpen.reduce((a,o)=>a+o.rem,0),1)+'; próxima previsão '+fd(opsOpen.map(o=>o.d).sort()[0])+'): considere antes de abrir outra.</div>':'';
  h+='<div class="small" style="margin-bottom:8px"><b>'+esc(code)+'</b> · '+esc(it.n)+' · saldo atual '+(it.st==null?'n/i':nf(it.st,1)+' '+esc(it.u))+' · cobertura '+clsPill(it.cls)+(src==='OP'?' · <span class="mut">estrutura obtida de OP aberta</span>':'')+'</div>';
  h+=callout((best.verdict==='PODE PRODUZIR AGORA'?'<b>✔ Há insumos em estoque para produzir '+nf(qty,1)+' '+esc(it.u)+'</b> ('+esc(best.f.f)+').'+(best.conflict?' <b>Atenção:</b> parte desse estoque já está comprometida em outras OPs abertas.':''):best.verdict==='INSUMO SEM SALDO'?'<b>Não dá para afirmar</b>: há insumo sem saldo na HIST. ('+best.unk.map(r=>esc(r.m)).join(', ')+').':'<b>✘ Faltam insumos para produzir '+nf(qty,1)+' '+esc(it.u)+'</b> ('+esc(best.f.f)+'). Quantidade possível hoje: <b>'+nf(isFinite(best.maxQ)?best.maxQ:0,1)+'</b>. '+(ready==null?'Sem previsão de chegada em 120 d.':'Insumos completos a partir de <b>'+fd(isoOff(ready))+'</b> (projeção).')),best.verdict==='PODE PRODUZIR AGORA'?'ok':best.verdict==='INSUMO SEM SALDO'?'warn':'bad');
  h+=callout('<b>Melhor data para produzir:</b> '+rec,tone)+after+info;
  h+=ev.map(e=>'<h4 style="margin:14px 0 6px">'+esc(e.f.f)+' '+pill(e.verdict,e.verdict==='PODE PRODUZIR AGORA'?'ok':e.verdict==='FALTAM INSUMOS'?'bad':'warn')+(e===best&&ev.length>1?' '+pill('melhor opção','info'):'')+'</h4><div class="tw"><table><thead><tr><th>Insumo</th><th>Descrição</th><th class="r">Taxa</th><th class="r">Necessário</th><th class="r">Estoque</th><th class="r">Já previsto em OPs</th><th>Situação</th><th>Disponível a partir de</th></tr></thead><tbody>'
    +e.rows.map(r=>'<tr><td>'+lnk(r.m)+'</td><td>'+esc(r.mi?r.mi.n.slice(0,38):'')+'</td><td class="r">'+nf(r.tx,4)+'</td><td class="r">'+nf(r.need,2)+'</td><td class="r">'+(r.st==null?'<span class="mut">n/i</span>':nf(r.st,2))+'</td><td class="r">'+nf(r.comm,2)+'</td><td>'+pill(r.state_,r.state_==='OK'?'ok':r.state_==='FALTA'?'bad':'warn')+(r.state_==='OK'&&r.free!=null&&r.free<r.need?' '+pill('disputa c/ OPs','warn'):'')+'</td><td>'+(r.state_==='FALTA'?(r.when==null?'<span class="mut">sem previsão (120 d)</span>':fd(isoOff(r.when))):'—')+'</td></tr>').join('')+'</tbody></table></div>').join('');
  return h+'<div class="small mut" style="margin-top:10px">Insumos “no chão” = saldo da HIST. na data-base. Data de chegada de insumos faltantes = 1º dia em que o saldo projetado (cenário planejado: OCs/OPs no prazo, demanda conhecida e média) cobre a necessidade. “Limite crítico” = cobertura do produto ≤ '+PRM.crit+' dias; com estoque acima disso a produção deve ficar o mais próximo possível dessa data (evita capital parado).</div></div>';
}

/* ---------- Compras: scorecard de fornecedores ---------- */
const SC_TONE={'Confiável':'ok','Atenção':'warn','Avaliar substituição':'bad','Amostra pequena':'mut'};
let ALT=null;
function altIndex(){
  if(ALT)return ALT;ALT=new Map();
  D.suppliers.forEach(s=>{if(!s.sc)return;s.sc.items.forEach(([c,n])=>{if(!ALT.has(c))ALT.set(c,[]);ALT.get(c).push({s:s.s,n,sc:s.sc})})});
  return ALT;
}
function supOpen(){const m=new Map();D.ocs.forEach(o=>{const x=m.get(o.sup)||{n:0,late:0,val:0,lval:0};x.n++;x.val+=o.val;if(o.late){x.late++;x.lval+=o.val}m.set(o.sup,x)});return m}
function supView(){
  const open=supOpen(),f=state.chip.sc_f||'';
  const all=D.suppliers.filter(s=>s.sc||open.has(s.s)).map(s=>({s,sc:s.sc,o:open.get(s.s)||{n:0,late:0,val:0,lval:0}}));
  const rows=all.filter(r=>!f||(f==='open'?r.o.n>0:(r.sc&&r.sc.scls===f)));
  const cnt=c=>all.filter(r=>r.sc&&r.sc.scls===c).length;
  const bad=all.filter(r=>r.sc&&r.sc.scls==='Avaliar substituição');
  const trend=r=>{if(!r.sc||r.sc.t90==null||r.sc.tPrev==null)return '—';const d=r.sc.t90-r.sc.tPrev;return nf(r.sc.t90,0)+'% '+(d>=5?'<span style="color:var(--ok)">▲</span>':d<=-5?'<span style="color:var(--bad)">▼</span>':'=')+' <span class="mut small">(antes '+nf(r.sc.tPrev,0)+'%)</span>'};
  return '<div class="cards">'+kpi('Fornecedores avaliados',nf(all.filter(r=>r.sc).length),'com histórico na L.T')+kpi('Confiáveis',nf(cnt('Confiável')),'nota ≥ 80','ok')+kpi('Atenção',nf(cnt('Atenção')),'nota 60–79','warn')+kpi('Avaliar substituição',nf(cnt('Avaliar substituição')),'nota < 60','bad')+kpi('OCs abertas nos a substituir',money(bad.reduce((s,r)=>s+r.o.val,0)),nf(bad.reduce((s,r)=>s+r.o.n,0))+' linhas · '+money(bad.reduce((s,r)=>s+r.o.lval,0))+' em atraso','bad')+'</div>'
  +callout('<b>Scorecard (base: aba L.T).</b> <b>Pontualidade</b> = entregas com data de entrada ≤ prazo da OC + 1 dia. <b>Atendimento de quantidade</b> = linhas de OC cuja soma das entradas fica dentro de ±2% da quantidade pedida; entrega parcial com saldo ainda aberto na aba OC <i>não</i> penaliza. <b>Previsibilidade</b> = atraso mediano das entregas atrasadas (≥ 10 d zera). <b>Nota</b> = 50% pontualidade + 30% quantidade + 20% previsibilidade. <b>Lead time usado</b> = <b>média real</b> emissão → entrada da L.T (o prazo informado pelo fornecedor não é usado; a mediana aparece entre parênteses porque datas fora do padrão distorcem a média). Menos de 5 linhas = amostra pequena. Clique no fornecedor para ver itens, entregas e alternativas já utilizadas.','info')
  +chips('sc_f',[['','Todos'],['Avaliar substituição','Avaliar substituição'],['Atenção','Atenção'],['Confiável','Confiáveis'],['Amostra pequena','Amostra pequena'],['open','Com OC aberta']])
  +table('score',[['Fornecedor',r=>'<a href="#" data-sup="'+esc(r.s.s)+'">'+esc(r.s.s.slice(0,40))+'</a>'+(r.s.homon?' <span title="Nome com mais de um código em FOR.">⚠</span>':''),{s:r=>r.s.s,c:r=>r.s.s}],['Classe',r=>r.sc?pill(r.sc.scls,SC_TONE[r.sc.scls]):pill('sem histórico','mut'),{s:r=>r.sc?r.sc.scls:''}],['Nota',r=>r.sc?'<b>'+nf(r.sc.score,0)+'</b>':'—',{a:'r',s:r=>r.sc?r.sc.score:-1}],['Linhas',r=>r.sc?nf(r.sc.ng):'—',{a:'r',s:r=>r.sc?r.sc.ng:0}],['Pontualidade',r=>r.sc?nf(r.sc.pont,0)+'%':'—',{a:'r',s:r=>r.sc?r.sc.pont:-1}],['Atraso mediano (atrasadas)',r=>r.sc?nf(r.sc.dlLate,0)+' d':'—',{a:'r',s:r=>r.sc?r.sc.dlLate:-1}],['LT médio real (med.)',r=>r.sc?nf(r.sc.ltAvg,1)+' <span class="mut">('+nf(r.s.ltMed,0)+')</span>':'—',{a:'r',s:r=>r.sc?r.sc.ltAvg:-1,c:r=>r.sc?r.sc.ltAvg:''}],['LT prometido médio',r=>r.sc?nf(r.sc.ltProm,1):'—',{a:'r',s:r=>r.sc?r.sc.ltProm:-1}],['Qtd. conforme',r=>r.sc?nf(r.sc.qty,0)+'%':'—',{a:'r',s:r=>r.sc?r.sc.qty:-1}],['Entregas a menor',r=>r.sc?pill(r.sc.under,r.sc.under?'warn':'ok'):'—',{a:'r',s:r=>r.sc?r.sc.under:-1}],['Tendência 90 d',r=>trend(r),{a:'r',s:r=>r.sc&&r.sc.t90!=null?r.sc.t90:-1,c:r=>r.sc&&r.sc.t90!=null?r.sc.t90:''}],['OCs abertas',r=>nf(r.o.n),{a:'r',s:r=>r.o.n}],['Atrasadas',r=>pill(r.o.late,r.o.late?'bad':'ok'),{a:'r',s:r=>r.o.late}],['Valor aberto',r=>money(r.o.val),{a:'r',s:r=>r.o.val}]],rows,{sort:2,dir:'asc',csv:'scorecard_fornecedores'});
}
function openSup(name){
  const s=D.suppliers.find(x=>x.s===name);if(!s)return;state.spOpen=name;
  const sc=s.sc,oc=D.ocs.filter(o=>o.sup===name),alt=altIndex();
  let h='<button class="btn sm x" data-close="1">Fechar</button><h3>'+esc(name)+' '+(sc?pill(sc.scls,SC_TONE[sc.scls]):'')+'</h3>';
  if(!sc)return $('#mbody').innerHTML=h+callout('Sem histórico de entregas na aba L.T para este fornecedor.','info')+'<div class="small">OCs abertas: '+oc.length+'.</div>',$('#modal').classList.add('on');
  const itRows=sc.items.map(([c,n])=>{const a=(alt.get(c)||[]).filter(x=>x.s!==name&&x.sc.ng>=SC_MIN).sort((a,b)=>b.sc.score-a.sc.score);return {c,n,a}});
  const withAlt=itRows.filter(r=>r.a.length).length;
  h+='<div class="cards">'+kpi('Nota',nf(sc.score,0),'0,5×pont. + 0,3×qtd. + 0,2×previs.',SC_TONE[sc.scls])+kpi('Pontualidade',nf(sc.pont,0)+'%',nf(sc.ng)+' linhas de OC · atraso mediano das atrasadas '+nf(sc.dlLate,0)+' d')+kpi('Lead time médio real',nf(sc.ltAvg,1)+' d','prometido em média '+nf(sc.ltProm,1)+' d · mediana '+nf(s.ltMed,0)+' d')+kpi('Atendimento de quantidade',nf(sc.qty,0)+'%',sc.under+' a menor · '+sc.over+' a maior · '+sc.popen+' parcial(is) em aberto')+kpi('Tendência 90 d',sc.t90==null?'—':nf(sc.t90,0)+'%',sc.tPrev==null?'sem base anterior':'pontualidade antes: '+nf(sc.tPrev,0)+'% ('+nf(sc.n90)+' entregas em 90 d)')+'</div>';
  if(sc.scls==='Avaliar substituição')h+=callout('<b>Indica procurar alternativa.</b> '+(withAlt?withAlt+' dos '+itRows.length+' itens principais já foram entregues por outros fornecedores (coluna “Alternativas”): comece por eles.':'Nenhum dos itens principais tem outro fornecedor com histórico na L.T: seria preciso cotar novos fornecedores.'),'bad');
  else if(sc.scls==='Atenção')h+=callout('Desempenho irregular: reforçar prazo firme nas OCs e acompanhar; manter alternativa de cotação para os itens críticos.','warn');
  h+='<h4 style="margin-top:12px">Principais itens fornecidos e alternativas históricas</h4><div class="tw"><table><thead><tr><th>Código</th><th>Descrição</th><th class="r">Entregas</th><th>Alternativas (nota · pontualidade)</th></tr></thead><tbody>'
   +itRows.slice(0,15).map(r=>'<tr><td>'+lnk(r.c)+'</td><td>'+esc(((IT.get(r.c)||{}).n||'').slice(0,40))+'</td><td class="r">'+r.n+'</td><td>'+(r.a.length?r.a.slice(0,3).map(x=>'<a href="#" data-sup="'+esc(x.s)+'">'+esc(x.s.slice(0,26))+'</a> ('+nf(x.sc.score,0)+' · '+nf(x.sc.pont,0)+'%)').join('<br>'):'<span class="mut">nenhuma</span>')+'</td></tr>').join('')+'</tbody></table></div>';
  h+='<h4 style="margin-top:12px">Últimas entregas</h4><div class="tw"><table><thead><tr><th>Entrada</th><th>OC</th><th>Código</th><th class="r">Qtd. OC</th><th class="r">Qtd. recebida</th><th class="r">Atraso (d)</th></tr></thead><tbody>'
   +sc.last.map(l=>'<tr><td>'+fd(l[0])+'</td><td>'+esc(l[1])+'</td><td>'+lnk(l[2])+'</td><td class="r">'+nf(l[3],2)+'</td><td class="r">'+nf(l[4],2)+'</td><td class="r">'+pill(l[5]>1?'+'+l[5]:l[5]<=0?'no prazo':'+'+l[5],l[5]>1?'bad':'ok')+'</td></tr>').join('')+'</tbody></table></div>';
  h+='<h4 style="margin-top:12px">OCs abertas ('+oc.length+')</h4>'+(oc.length?'<div class="tw"><table><thead><tr><th>OC</th><th>Código</th><th class="r">Saldo</th><th>Prazo</th><th class="r">Valor</th></tr></thead><tbody>'+oc.slice(0,25).map(o=>'<tr><td>'+esc(o.id)+'</td><td>'+lnk(o.c)+'</td><td class="r">'+nf(o.qty,2)+' '+esc(o.u)+'</td><td>'+fd(o.d)+(o.late?' '+pill('atrasada','bad'):'')+'</td><td class="r">'+money(o.val)+'</td></tr>').join('')+'</tbody></table></div>':'<div class="small mut">Nenhuma.</div>');
  $('#mbody').innerHTML=h;$('#modal').classList.add('on');writeHash();
}
const SC_MIN=5;

/* ---------- Diretoria: revisão de OCs, estoque sem giro, excesso ---------- */
function ocReview(){
  if(OCR)return OCR;const out=[];
  D.ocs.forEach(o=>{const it=IT.get(o.c);
    if(!it||!it.sk||it.st==null){out.push({o,it,act:'SEM ANÁLISE',why:'item sem saldo na HIST.: não dá para avaliar a necessidade',days:null,nd:null});return}
    const ev=it.ev.oc.find(e=>e[2]===o.id&&Math.abs(e[1]-o.qty)<1e-6);
    const it2=ev?{...it,ev:{...it.ev,oc:it.ev.oc.filter(e=>e!==ev)}}:it;
    const p=project(it2,SCEN.plan,120),z=p.zero,cr=p.crit,nodem=!(it.dB>0)&&!it.known,base=Math.max(1,o.off);
    let act='NECESSÁRIA',why='',days=null;
    if(z==null&&(nodem||it.cls==='Excesso'||it.cls==='Sem demanda')){act='CANCELAR';why=nodem?'sem demanda no ano nem pedido/OP que consuma o item':'excesso ('+nf(it.cov,0)+' d de cobertura) e sem ruptura em 120 d mesmo sem esta OC'}
    else if(z==null&&cr==null){act=o.late?'CANCELAR':'POSTERGAR';why='sem ruptura nem faixa crítica em 120 d mesmo sem esta OC';days=o.late?null:Math.max(0,120-base-3)}
    else{const lim=z!=null?z-1:cr,folga=lim-base;
      if(folga>=10){act='POSTERGAR';days=folga-3;why='saldo cobre a demanda até '+fd(isoOff(Math.max(0,lim)))+(z!=null?' (ruptura sem a OC)':' (limite crítico sem a OC)')}
      else{act='NECESSÁRIA';why=folga<0?'chega após o necessário: manter/antecipar':'necessária dentro de '+Math.max(0,folga)+' d'}}
    out.push({o,it,act,why,days,nd:days!=null?isoOff(base+days):null,z,cr});
  });
  return OCR=out;
}
const ACT_TONE={'CANCELAR':'bad','POSTERGAR':'warn','NECESSÁRIA':'ok','SEM ANÁLISE':'mut'};
function viewDir(){
  const sku=D.items.filter(i=>i.sk),x=chgCalc(),R=ocReview();
  const val=sku.reduce((s,i)=>s+(i.val||0),0),exV=sku.reduce((s,i)=>s+(i.excVal||0),0);
  const par=sku.filter(i=>i.bucket==='90+'&&i.val>0).sort((a,b)=>b.val-a.val),parV=par.reduce((s,i)=>s+i.val,0);
  const sumA=a=>R.filter(r=>r.act===a).reduce((s,r)=>s+r.o.val,0),cntA=a=>R.filter(r=>r.act===a).length;
  const ocV=D.ocs.reduce((s,o)=>s+o.val,0),lateV=D.ocs.filter(o=>o.late).reduce((s,o)=>s+o.val,0);
  const semCusto=sku.filter(i=>i.st>0&&!i.co).length;
  const cur=state.chip.dir_f||'',ocRows=R.filter(r=>r.act==='CANCELAR'||r.act==='POSTERGAR').filter(r=>!cur||r.act===cur);
  /* cronograma de desembolso */
  const wk=new Map();D.ocs.forEach(o=>{const w=o.off<0?-1:Math.floor(Math.max(0,o.off)/7);const r=R.find(z=>z.o===o);const e=wk.get(w)||{w,v:0,flex:0};e.v+=o.val;if(r&&(r.act==='CANCELAR'||r.act==='POSTERGAR'))e.flex+=o.val;wk.set(w,e)});
  const wrows=[...wk.values()].sort((a,b)=>a.w-b.w).map(e=>({label:e.w<0?'Atrasadas':(fds(isoOff(e.w*7))+' a '+fds(isoOff(e.w*7+6))),v:e.v,txt:money(e.v)+(e.flex?' · '+money(e.flex)+' cancelável/postergável':''),color:e.w<0?'#f0627a':undefined}));
  const byT=new Map();sku.forEach(i=>{const k=i.t||'(sem tipo)';const e=byT.get(k)||{label:k,v:0,ex:0};e.v+=i.val||0;e.ex+=i.excVal||0;byT.set(k,e)});
  const trows=[...byT.values()].sort((a,b)=>b.v-a.v).slice(0,10).map(e=>({label:e.label,v:e.v,txt:money(e.v)+' · excesso '+money(e.ex)}));
  const dv=x.ok?x.valNow-x.valPrev:null;
  return '<h2>Diretoria · capital e decisões</h2>'+todayPanel('dir')
  +'<div class="cards">'+kpi('Valor em estoque (custo)',money(val),dv==null?'tabela $ = custo unitário':(dv>=0?'+':'')+money(dv)+' vs '+fd(PREV))+kpi('Excesso (> '+PRM.excess+' d)',money(exV),nf(sku.filter(i=>i.excVal>0).length)+' itens · capital acima do necessário','info')+kpi('Estoque sem giro (≥ 90 d)',money(parV),nf(par.length)+' itens sem saída','warn')+kpi('OCs abertas',money(ocV),money(lateV)+' em atraso')+kpi('Cancelar',money(sumA('CANCELAR')),nf(cntA('CANCELAR'))+' OC(s) sem necessidade','bad')+kpi('Postergar',money(sumA('POSTERGAR')),nf(cntA('POSTERGAR'))+' OC(s) com folga','warn')+'</div>'
  +callout('<b>Como ler:</b> valores = saldo × <b>custo unitário (tabela $)</b>; '+nf(semCusto)+' SKU(s) com saldo sem custo ficam fora do valor. A recomendação de cada OC usa o mesmo motor de projeção do painel (cenário planejado) <i>retirando aquela OC</i>: se mesmo sem ela não há ruptura em 120 dias e o item está em excesso/sem demanda → <b>cancelar</b>; se a necessidade só surge com folga ≥ 10 dias após a chegada prevista → <b>postergar</b> até ~3 dias antes do limite (ruptura ou faixa crítica); caso contrário, <b>necessária</b>. Indício para decisão: confirmar com Compras (multas, lotes mínimos, contratos) e PCP antes de agir.','info')
  +'<div class="grid2"><div class="panel"><h3>Capital em estoque por tipo (custo)</h3>'+hbars(trows)+'</div><div class="panel"><h3>Desembolso previsto das OCs abertas (por prazo)</h3>'+hbars(wrows)+'</div></div>'
  +'<h3>Compras a cancelar ou postergar</h3>'+chips('dir_f',[['','Todas'],['CANCELAR','Cancelar'],['POSTERGAR','Postergar']])
  +table('dir_oc',[['OC',r=>esc(r.o.id),{s:r=>r.o.id}],['Fornecedor',r=>'<a href="#" data-sup="'+esc(r.o.sup)+'">'+esc(r.o.sup.slice(0,30))+'</a>',{s:r=>r.o.sup,c:r=>r.o.sup}],['Código',r=>lnk(r.o.c),{s:r=>r.o.c}],['Descrição',r=>esc(r.o.n.slice(0,36)),{s:r=>r.o.n}],['Ação',r=>pill(r.act,ACT_TONE[r.act]),{s:r=>r.act}],['Valor',r=>money(r.o.val),{a:'r',s:r=>r.o.val}],['Prazo atual',r=>fd(r.o.d)+(r.o.late?' '+pill('atrasada','bad'):''),{s:r=>r.o.d}],['Nova data sugerida',r=>r.nd?fd(r.nd):'—',{s:r=>r.nd||''}],['Motivo',r=>esc(r.why),{w:1}]],ocRows,{sort:5,csv:'diretoria_ocs'})
  +'<h3 style="margin-top:18px">Estoque sem giro (≥ 90 dias sem saída ou sem saída no ano)</h3>'
  +table('dir_par',[['Código',r=>lnk(r.c),{s:r=>r.c}],['Descrição',r=>esc(r.n.slice(0,40)),{s:r=>r.n}],['Tipo',r=>esc(r.t||'')],['Saldo',r=>nf(r.st,1)+' '+esc(r.u),{a:'r',s:r=>r.st}],['Valor (custo)',r=>money(r.val),{a:'r',s:r=>r.val}],['Dias s/ saída',r=>r.dso==null?'sem saída no ano':nf(r.dso),{a:'r',s:r=>r.dso==null?9999:r.dso}],['OC aberta',r=>D.ocs.some(o=>o.c===r.c)?pill('cancelar OC','bad'):'—'],['Ação sugerida',r=>esc(D.ocs.some(o=>o.c===r.c)?'cancelar/postergar a OC e avaliar liquidação':r.dso==null||r.dso>=180?'liquidar, devolver ao fornecedor, remanejar ou baixar':'avaliar giro/promoção antes de liquidar'),{w:1}]],par,{sort:4,csv:'diretoria_sem_giro'})
  +'<h3 style="margin-top:18px">Excesso de estoque (acima de '+PRM.excess+' dias de cobertura)</h3>'
  +table('dir_exc',[['Código',r=>lnk(r.c),{s:r=>r.c}],['Descrição',r=>esc(r.n.slice(0,40)),{s:r=>r.n}],['Cobertura (d)',r=>nf(r.cov,0),{a:'r',s:r=>r.cov}],['Excesso (un.)',r=>nf(r.excQty,1),{a:'r',s:r=>r.excQty}],['Excesso (custo)',r=>money(r.excVal),{a:'r',s:r=>r.excVal}],['OC aberta',r=>D.ocs.some(o=>o.c===r.c)?pill('suspender OC','bad'):'—']],sku.filter(i=>i.excVal>0),{sort:4,csv:'diretoria_excesso'});
}


/* ============================================================ app4c: perfis, busca global, links diretos, glossário */
const PROFILES={all:['Todos os módulos',null],compras:['Compras',['compras','estoque','proj','diretoria','operador','qualidade','glossario']],pcp:['PCP / Produção',['pcp','estoque','proj','operador','qualidade','glossario']],comercial:['Comercial',['comercial','estoque','proj','operador','qualidade','glossario']],inv:['Estoque / Inventário',['inventario','estoque','proj','operador','qualidade','glossario']],dir:['Diretoria',['diretoria','exec','estoque','compras','operador','qualidade','glossario']]};
const SET2TAB={compras:'compras',pcp:'pcp',comercial:'comercial',inv:'inventario',dir:'diretoria'};
state.prof='all';
function visibleTabs(){
  const p=PROFILES[state.prof]&&PROFILES[state.prof][1];if(!p)return TABS;
  return p.map(k=>TABS.find(t=>t[0]===k)).filter(Boolean);
}
function setProfile(k,land){
  state.prof=PROFILES[k]?k:'all';try{localStorage.setItem('sca_prof',state.prof)}catch(e){}
  const v=visibleTabs();if(land||!v.some(t=>t[0]===state.tab))state.tab=v[0][0];
  const s=$('#prof');if(s)s.value=state.prof;
}
/* ---- busca global ---- */
let GSI=null;
function gsIndex(){
  if(GSI)return GSI;const a=[];
  D.items.forEach(i=>a.push({k:'item',key:i.c,l:i.c+' · '+i.n,h:(i.c+' '+i.n).toLowerCase()}));
  ORDS.forEach((L,id)=>a.push({k:'ord',key:id,l:id+' · '+L[0].cl,h:(id+' '+L[0].cl).toLowerCase()}));
  D.ops.forEach(o=>a.push({k:'op',key:o.i,l:'OP '+o.id+' · '+o.n,h:(o.id+' '+o.n).toLowerCase()}));
  const seen=new Set();D.ocs.forEach(o=>{if(seen.has(o.id))return;seen.add(o.id);a.push({k:'oc',key:o.id,l:'OC '+o.id+' · '+o.sup,h:(o.id+' '+o.sup).toLowerCase()})});
  D.suppliers.forEach(s=>a.push({k:'sup',key:s.s,l:s.s,h:s.s.toLowerCase()}));
  const cl=new Set();D.orders.forEach(o=>{if(o.cl)cl.add(o.cl)});cl.forEach(c=>a.push({k:'cl',key:c,l:c,h:c.toLowerCase()}));
  return GSI=a;
}
const GS_LABEL={item:'Item',ord:'Pedido',op:'OP',oc:'OC',sup:'Fornecedor',cl:'Cliente'};
function gsSearch(q){
  q=q.trim().toLowerCase();if(q.length<2)return [];
  const toks=q.split(/\s+/),res=[];
  for(const e of gsIndex()){if(toks.every(t=>e.h.includes(t))){res.push({e,sc:(e.h.startsWith(q)?0:1)+(e.k==='item'?0:.5)});if(res.length>400)break}}
  res.sort((a,b)=>a.sc-b.sc);
  const per={},out=[];res.forEach(r=>{per[r.e.k]=(per[r.e.k]||0)+1;if(per[r.e.k]<=4)out.push(r.e)});
  return out.slice(0,16);
}
function gsGo(k,key){
  $('#gsr').style.display='none';$('#gs').value='';
  if(k==='item'){state.code=key;state.tab='proj'}
  else if(k==='ord'){state.ordQ=key;state.tab='comercial'}
  else if(k==='op'){state.tab='pcp';state.sub.pcp='ops';render();openOP(+key);return}
  else if(k==='oc'){state.tab='compras';state.sub.cmp='oc';state.f.q=String(key).toLowerCase();$('#fq').value=key}
  else if(k==='sup'){state.tab='compras';state.sub.cmp='sup';render();openSup(key);return}
  else if(k==='cl'){state.tab='comercial';state.f.q=String(key).toLowerCase();$('#fq').value=key}
  if(!visibleTabs().some(t=>t[0]===state.tab))setProfile('all');
  render();scrollTo(0,0);
}
/* ---- links diretos (hash) ---- */
const SUBKEY={estoque:'est',pcp:'pcp',compras:'cmp'};let LASTH='';
function writeHash(){
  const p=['t='+state.tab],sk=SUBKEY[state.tab];
  if(sk&&state.sub[sk])p.push('s='+encodeURIComponent(state.sub[sk]));
  if(state.tab==='proj'&&state.code)p.push('c='+encodeURIComponent(state.code));
  if(state.tab==='comercial'&&state.ordQ)p.push('o='+encodeURIComponent(state.ordQ));
  if(state.f.q)p.push('q='+encodeURIComponent(state.f.q));
  if(state.spOpen&&$('#modal').classList.contains('on'))p.push('sp='+encodeURIComponent(state.spOpen));
  LASTH='#'+p.join('&');try{history.replaceState(null,'',LASTH)}catch(e){try{location.hash=LASTH}catch(e2){}}
}
function applyHash(){
  const h=location.hash.replace(/^#/,'');if(!h||'#'+h===LASTH)return false;
  const P={};h.split('&').forEach(x=>{const i=x.indexOf('=');if(i>0){try{P[x.slice(0,i)]=decodeURIComponent(x.slice(i+1))}catch(e){}}});
  if(!P.t||!VIEWS[P.t])return false;
  state.tab=P.t;if(!visibleTabs().some(t=>t[0]===P.t))setProfile('all');
  if(P.s&&SUBKEY[P.t])state.sub[SUBKEY[P.t]]=P.s;
  if(P.c&&IT.has(P.c))state.code=P.c;
  if(P.o)state.ordQ=P.o;
  if(P.q!=null){state.f.q=P.q.toLowerCase();const e=$('#fq');if(e)e.value=P.q}
  render();
  if(P.sp)openSup(P.sp);
  return true;
}
function afterRender(){writeHash()}
function copyLink(){
  writeHash();const u=location.href,b=$('#lnk');
  const ok=()=>{if(b){const t=b.textContent;b.textContent='✔ copiado';setTimeout(()=>b.textContent=t,1400)}};
  try{navigator.clipboard.writeText(u).then(ok,()=>{fb()})}catch(e){fb()}
  function fb(){const t=document.createElement('textarea');t.value=u;document.body.appendChild(t);t.select();try{document.execCommand('copy');ok()}catch(e){}t.remove()}
}
function initExtras(){
  const sel=$('#prof');
  if(sel){sel.innerHTML=Object.entries(PROFILES).map(([k,v])=>'<option value="'+k+'">'+v[0]+'</option>').join('');
    sel.addEventListener('change',e=>{setProfile(e.target.value,true);render();scrollTo(0,0)})}
  let sp='all';try{sp=localStorage.getItem('sca_prof')||'all'}catch(e){}
  setProfile(sp,true);
  const g=$('#gs'),r=$('#gsr');
  g.addEventListener('input',()=>{const l=gsSearch(g.value);r.innerHTML=l.length?l.map(e=>'<button type="button" data-gk="'+e.k+'" data-gv="'+esc(e.key)+'"><span class="pill p-mut">'+GS_LABEL[e.k]+'</span> '+esc(e.l.slice(0,70))+'</button>').join(''):'<div class="small mut" style="padding:8px">Nada encontrado</div>';r.style.display=g.value.trim().length>=2?'block':'none'});
  g.addEventListener('keydown',e=>{if(e.key==='Enter'){const b=r.querySelector('button');if(b)gsGo(b.dataset.gk,b.dataset.gv)}else if(e.key==='Escape'){r.style.display='none'}});
  $('#lnk').onclick=copyLink;
  addEventListener('hashchange',applyHash);
  applyHash();
}
/* ---- delegação de eventos dos módulos novos ---- */
document.addEventListener('click',e=>{
  const t=e.target.closest('[data-gk],[data-sup],[data-prof],#gsr');
  if(!t){const r=$('#gsr');if(r&&!e.target.closest('.gs'))r.style.display='none';return}
  if(t.dataset.gk){gsGo(t.dataset.gk,t.dataset.gv)}
  else if(t.dataset.sup){e.preventDefault();openSup(t.dataset.sup)}
  else if(t.dataset.prof){setProfile(t.dataset.prof,false);const tb=SET2TAB[t.dataset.prof];if(tb)state.tab=tb;if(!visibleTabs().some(x=>x[0]===state.tab))setProfile('all');render();scrollTo(0,0)}
});
document.addEventListener('change',e=>{
  const t=e.target;
  if(t.id==='simc'){state.psim.c=t.value.trim();render()}
  else if(t.id==='simq'){state.psim.q=Math.max(0,+t.value||0);render()}
  else if(t.id==='simpt'){state.psim.pt=Math.max(0,+t.value||0);render()}
  else if(t.dataset&&t.dataset.tk!=null){if(t.checked)DONE[t.dataset.tk]=1;else delete DONE[t.dataset.tk];saveDone();const tr=t.closest('tr');if(tr)tr.style.opacity=t.checked?'.5':''}
});
/* ---- glossário ---- */
function viewGlos(){
  const G=[['Cobertura (dias)','Saldo atual ÷ demanda média diária do ano (vendas + consumo produtivo). Classes: Ruptura física (saldo ≤ 0 com demanda), Crítico (≤ '+PRM.crit+' d), Saudável ('+PRM.crit+'–'+PRM.excess+' d), Excesso (> '+PRM.excess+' d), Sem demanda, Sem saldo (item fora da HIST.: nunca assumido como zero).'],
  ['Projeção (planejado × conservador × simulado)','Saldo(t) = saldo(t−1) + entradas(t) − saídas(t). Planejado usa as datas programadas de OC/OP não atrasadas; Conservador desloca OCs pelo atraso mediano do fornecedor, soma '+PRM.opShift+' d às OPs e usa a maior demanda (ano × 90 d); Simulado usa seus parâmetros.'],
  ['Limite crítico','Dia em que o saldo projetado fica ≤ '+PRM.crit+' dias de demanda. Para produtos com estoque confortável, a produção deve ficar próxima a essa data.'],
  ['O que mudou','Comparação entre os dois últimos snapshots da aba HIST. (dias úteis): classes de cobertura, valor em estoque, movimentos lançados no intervalo, OCs/OPs/pedidos que passaram a atrasar e documentos emitidos.'],
  ['Tarefas do dia','Lista gerada por regras: URGENTE = agir hoje; PRIORIDADE = próximos dias; CASO POSSÍVEL = quando houver folga. São sugestões, não ordens: confirme com a área.'],
  ['OP liberada / parcial / bloqueada','Compara o insumo remanescente da OP com o estoque físico atual, reservando por prioridade para não contar o mesmo insumo duas vezes.'],
  ['Scorecard de fornecedor','Nota = 50% pontualidade + 30% atendimento de quantidade + 20% previsibilidade (L.T). Lead time = média real emissão → entrada. Avaliar substituição: nota < 60 com ao menos 5 linhas.'],
  ['Custo / valor em estoque','A tabela $ é tratada como custo unitário. Valor = saldo positivo × custo. Excesso = quantidade acima de '+PRM.excess+' dias × custo.'],
  ['Estoque sem giro','Saldo positivo sem nenhuma saída (venda ou consumo) há 90 dias ou mais, ou sem saída no ano.'],
  ['OC cancelar / postergar','Resultado da projeção retirando a OC: sem necessidade em 120 d (e item em excesso/sem demanda) → cancelar; folga ≥ 10 d até a necessidade → postergar até ~3 d antes; senão necessária.'],
  ['Conciliação HIST × movimentos','Variação do saldo entre snapshots versus IN.PROD + IN.FOR + AJUSTES − OUT.CL − OUT.PROD no intervalo. Divergência é indício, não erro confirmado.'],
  ['Ajustes (aba AJUSTES)','Ajuste Positivo soma |qtd|; Ajuste Negativo subtrai |qtd|. Entram nos movimentos, na conciliação e na reconstrução do histórico.'],
  ['Pedido atendível / dependente / em risco','Atendível: coberto pelo saldo (alocado por urgência). Dep. produção/compras: coberto por OP/OC no prazo. Em risco: sem cobertura no prazo.'],
  ['Data zerada (00/00/0000)','Em pedidos = atendimento imediato; em OP/OC = último dia do mês (premissa).']];
  return '<h2>Glossário e critérios</h2><div class="panel">'+G.map(g=>'<div style="margin:0 0 12px"><b>'+esc(g[0])+'</b><div class="small" style="margin-top:2px">'+g[1]+'</div></div>').join('')+'</div>';
}


/* ============================================================ app4d: aba Operador (qualidade da base: atividades guiadas) */
state.opOpen=state.opOpen||{};state.chip.op_f=state.chip.op_f||'am';
let OPD={};try{OPD=JSON.parse(localStorage.getItem('sca_oper')||'{}')}catch(e){}
function saveOpd(){try{localStorage.setItem('sca_oper',JSON.stringify(OPD))}catch(e){}}
let OPX=null;
const TIPOS=[...new Set(D.items.filter(i=>i.sk&&i.t).map(i=>i.t))];
function operCalc(){
  if(OPX)return OPX;const x={};
  const opsOf=new Map();   // código -> OPs abertas em que é produto ou insumo
  D.ops.forEach(o=>{if(!(o.rem>0))return;[o.c,...o.mat.map(m=>m[0])].forEach(c=>{if(!opsOf.has(c))opsOf.set(c,new Set());opsOf.get(c).add(o.i)})});
  const alt=altIndex();
  x.out=D.items.filter(i=>!i.sk&&i.st==null).map(i=>{
    const mn=D.mnames[i.c]||[],ops=(opsOf.get(i.c)||new Set()).size,ocs=D.ocs.filter(o=>o.c===i.c).length,ped=D.orders.filter(o=>o.c===i.c).length;
    const mov=(i.cn||0)+(i.sl||0)+(i.if||0)+(i.ip||0);
    const sc=ops*10+ocs*15+ped*15+((i.cn||0)>0?8:0)+((i.sl||0)>0?8:0)+((i.if||0)>0?4:0)+((i.ip||0)>0?4:0);
    const band=(ops>=1||ocs||ped)?'Alta':mov>0?'Média':'Baixa';
    const fs=(alt.get(i.c)||[]).sort((a,b)=>b.n-a.n).slice(0,2).map(a=>a.s);
    return {c:i.c,n:i.n||mn[0]||'',u:i.u||mn[1]||'',ops,ocs,ped,cn:i.cn||0,sl:i.sl||0,if_:i.if||0,ip:i.ip||0,co:i.co,band,sc,fs}
  }).sort((a,b)=>b.sc-a.sc);
  x.opsUnk=new Set();D.ops.forEach(o=>{if(o.rem>0&&o.mat.some(m=>{const i=IT.get(m[0]);return !i||i.st==null}))x.opsUnk.add(o.i)});
  x.skuNoSt=D.items.filter(i=>i.sk&&i.st==null);
  x.neg=D.items.filter(i=>i.sk&&i.st<0).sort((a,b)=>Math.abs(b.st*(b.co||1))-Math.abs(a.st*(a.co||1)));
  x.semCusto=D.items.filter(i=>i.sk&&i.st>0&&(!i.co||i.cs!=='tabela $')).map(i=>{const oc=D.ocs.filter(o=>o.c===i.c&&o.vu).map(o=>o.vu);return {i,oc:i.cs==='OC aberta'?i.co:null}}).sort((a,b)=>b.i.st-a.i.st);
  x.div=D.items.filter(i=>i.sk&&i.recBad).sort((a,b)=>b.susp-a.susp);
  x.umis=D.ocs.filter(o=>o.umis);
  x.sups=D.suppliers.filter(s=>s.homon||(!s.sc&&D.ocs.some(o=>o.sup===s.s)));
  x.opz=D.ops.filter(o=>o.rem>0&&o.z);x.opf=D.ops.filter(o=>o.rem>0&&o.ftc==='divergente');
  x.warn=D.quality.filter(q=>q.level==='warn');
  return OPX=x;
}
const dlSku=()=>{const x=operCalc(),f=state.chip.op_f,L=x.out.filter(r=>f==='a'?r.band==='Alta':f==='am'?r.band!=='Baixa':true);
  downloadCSV('SKU_modelo_itens_novos.csv',['CÓDIGO','DESCRIÇÃO','UNIDADE','CURVA','TIPO','GRUPO','CÓDIGO FOR.','APOIO (apagar): prioridade','APOIO (apagar): onde é usado','APOIO (apagar): fornecedores que já entregaram'],
   L.map(r=>[r.c,r.n,r.u,'','','','',r.band,[r.ops?r.ops+' OP(s) abertas':'',r.ocs?r.ocs+' OC(s)':'',r.ped?r.ped+' pedido(s)':'',r.cn?'consumo no ano '+Math.round(r.cn):'',r.sl?'vendas no ano '+Math.round(r.sl):''].filter(Boolean).join(' · '),r.fs.join(' | ')]))};
const dlHist=()=>{const x=operCalc(),f=state.chip.op_f,L=x.out.filter(r=>f==='a'?r.band==='Alta':f==='am'?r.band!=='Baixa':true);
  downloadCSV('HIST_modelo_saldo_'+REFD+'.csv',['DATA','CÓDIGO','DESCRIÇÃO','QUANTIDADE ESTOQUE'],L.map(r=>[fd(REFD),r.c,r.n,'']))};
const dlCusto=()=>{const x=operCalc();downloadCSV('tabela_custo_modelo.csv',['CÓDIGO','DESCRIÇÃO','VALOR UNITARIO','APOIO (apagar): última OC (R$/un.)'],x.semCusto.map(r=>[r.i.c,r.i.n,'',r.oc==null?'':r.oc]))};
const sec=(t,h)=>'<div style="margin:8px 0"><b>'+t+'</b><div class="small" style="margin-top:2px">'+h+'</div></div>';
const mkCols=(...c)=>c;
function operActs(){
  const x=operCalc(),f=state.chip.op_f,sel=x.out.filter(r=>f==='a'?r.band==='Alta':f==='am'?r.band!=='Baixa':true);
  const bandTone={Alta:'bad',Média:'warn',Baixa:'mut'};
  const nA=x.out.filter(r=>r.band==='Alta').length,nM=x.out.filter(r=>r.band==='Média').length;
  const A=[];
  A.push({id:'fora_sku',t:'Incluir na base os itens usados que não estão no SKU nem na HIST.',tag:'u',n:x.out.length,
   why:'Sem saldo, o painel não consegue projetar, calcular MRP nem dizer se uma OP pode rodar. Hoje <b>'+nf(x.opsUnk.size)+' OP(s) aberta(s)</b> não podem ser confirmadas por causa de insumos sem saldo; '+nf(x.out.filter(r=>r.ocs).length)+' item(ns) têm OC aberta e '+nf(x.out.filter(r=>r.ped).length)+' têm pedido. O painel <b>não inventa saldo</b>: esses itens ficam como “n/i” até existirem na HIST.',
   what:'Cadastrar esses códigos na aba <b>SKU</b> e passar a trazer o saldo deles na aba <b>HIST.</b> todos os dias. Comece pela prioridade <b>Alta</b> ('+nf(nA)+' itens: insumo de OP aberta, OC ou pedido), depois <b>Média</b> ('+nf(nM)+': têm movimento no ano).',
   how:['Escolha abaixo o filtro de prioridade (Alta, Alta + Média ou Todos) e clique em <b>Baixar modelo SKU</b>: o arquivo já traz código, descrição e unidade; as colunas “APOIO” mostram onde o item é usado (apague-as antes de colar).',
    'Complete <b>CURVA, TIPO, GRUPO e CÓDIGO FOR.</b> seguindo o padrão do SKU atual (TIPO existentes: '+(TIPOS.length?TIPOS.map(esc).join(' · '):'—')+'). Se não souber o fornecedor, deixe vazio; a coluna de apoio sugere quem já entregou o item.',
    'Cole as linhas no final da aba <b>SKU</b> da planilha base. <b>Melhor solução definitiva:</b> peça à TI/ERP para incluir matérias-primas e insumos (todos os itens com movimento, OP, OC ou pedido) no relatório que gera SKU e HIST, em vez de cadastrar à mão.',
    'Clique em <b>Baixar modelo HIST</b> (já vem com a data-base '+fd(REFD)+'), preencha <b>QUANTIDADE ESTOQUE</b> com o saldo atual do ERP (relatório de posição de estoque) e cole na aba <b>HIST.</b>. Nos dias seguintes a extração diária já deve trazer esses itens.',
    'Dica Excel: ao abrir o CSV, importe a coluna CÓDIGO como <b>Texto</b> (Dados → De Texto/CSV) para não perder zeros à esquerda nem alterar códigos com hífen. Para conferir se um código já existe: <span class="mono">=SEERRO(PROCV(A2;SKU!A:A;1;0);"FALTA")</span>.',
    'Salve como <i>Cadastros*.xlsx</i>, rode o <b>Atualizar_Supply_Chain_V2.bat</b> e volte aqui: os itens preenchidos saem da lista.'],
   done:'O contador desta atividade chega a zero (ou só restam itens de prioridade Baixa que você decidiu não cadastrar, p.ex. códigos descontinuados).',
   extra:()=>'<div class="ctl" style="margin:10px 0"><div><label>Itens a incluir nos modelos</label>'+chips('op_f',[['a','Só prioridade Alta ('+nf(nA)+')'],['am','Alta + Média ('+nf(nA+nM)+')'],['t','Todos ('+nf(x.out.length)+')']]).replace('data-chip="op_f"','data-chip="op_f"')+'</div></div><div style="margin:6px 0"><button class="btn" data-opdl="sku">⬇ Baixar modelo SKU ('+nf(sel.length)+' itens)</button> <button class="btn" data-opdl="hist">⬇ Baixar modelo HIST ('+nf(sel.length)+' itens)</button></div>'
    +table('op_out',mkCols(['Prioridade',r=>pill(r.band,bandTone[r.band]),{s:r=>r.sc,c:r=>r.band}],['Código',r=>lnk(r.c),{s:r=>r.c}],['Descrição',r=>esc(r.n.slice(0,44)),{s:r=>r.n}],['UM',r=>esc(r.u)],['OPs abertas',r=>nf(r.ops),{a:'r',s:r=>r.ops}],['OCs',r=>nf(r.ocs),{a:'r',s:r=>r.ocs}],['Pedidos',r=>nf(r.ped),{a:'r',s:r=>r.ped}],['Consumo no ano',r=>nf(r.cn,0),{a:'r',s:r=>r.cn}],['Vendas no ano',r=>nf(r.sl,0),{a:'r',s:r=>r.sl}],['Entradas (compra+prod.)',r=>nf(r.if_+r.ip,0),{a:'r',s:r=>r.if_+r.ip}],['Custo (tabela $)',r=>r.co?money(r.co):'—',{a:'r',s:r=>r.co||0}],['Já entregaram',r=>esc(r.fs.map(s=>s.slice(0,22)).join(', '))||'—',{s:r=>r.fs.join()}]),sel,{sort:0,csv:'itens_fora_do_SKU'})});
  A.push({id:'sku_sem_hist',t:'SKUs cadastrados sem saldo na HIST.',tag:'p',n:x.skuNoSt.length,
   why:'O item existe no cadastro mas não tem saldo: fica fora de cobertura, projeção e alertas.',
   what:'Confirmar se o item está ativo. Se ativo, incluir na extração da HIST.; se inativo/obsoleto, retirar do SKU.',
   how:['Veja a lista abaixo e consulte cada código no ERP (saldo e situação do cadastro).','Ativo: inclua o saldo na HIST. (mesmo que zero — saldo zero é informação, ausência não é).','Inativo: remova a linha do SKU (ou marque como inativo se o ERP permitir).','Rode o BAT e confira que o contador zerou.'],
   done:'Nenhum SKU sem saldo na HIST.',
   extra:()=>table('op_skuh',mkCols(['Código',r=>lnk(r.c),{s:r=>r.c}],['Descrição',r=>esc(r.n.slice(0,50)),{s:r=>r.n}],['UM',r=>esc(r.u)],['Tipo',r=>esc(r.t||'')]),x.skuNoSt,{sort:0,csv:'sku_sem_hist'})});
  A.push({id:'negativos',t:'Corrigir saldos negativos',tag:'u',n:x.neg.length,
   why:'Saldo negativo é impossível fisicamente: indica apontamento faltando (entrada de NF/produção não lançada ou consumo lançado a mais). Distorce cobertura, MRP e valor de estoque.',
   what:'Descobrir a causa de cada saldo negativo, corrigir o lançamento e, se necessário, fazer o ajuste de inventário.',
   how:['Comece pelos de maior valor/quantidade (lista abaixo, ordenada).','No ERP, abra o extrato do item e procure: NF de compra não dada entrada, OP com consumo apontado sem a entrada do insumo, devolução/transferência não lançada.','Corrija o lançamento de origem. Se não houver origem, faça <b>contagem física</b> e lance um ajuste (ele aparece na aba AJUSTES e entra na conciliação do painel).','Rode o BAT: o item sai da lista quando o saldo da HIST fica ≥ 0.'],
   done:'Nenhum saldo negativo na HIST.',
   extra:()=>table('op_neg',mkCols(['Código',r=>lnk(r.c),{s:r=>r.c}],['Descrição',r=>esc(r.n.slice(0,44)),{s:r=>r.n}],['Saldo',r=>nf(r.st,2)+' '+esc(r.u),{a:'r',s:r=>r.st}],['Valor (custo)',r=>r.co?money(r.st*r.co):'—',{a:'r',s:r=>r.co?r.st*r.co:0}],['Saldo anterior',r=>r.sp==null?'—':nf(r.sp,1),{a:'r',s:r=>r.sp==null?0:r.sp}],['Origem',r=>esc(r.or)]),x.neg,{sort:3,dir:'asc',csv:'saldos_negativos'})});
  A.push({id:'sem_custo',t:'Preencher custo na tabela $ dos SKUs com saldo',tag:'p',n:x.semCusto.length,
   why:'Sem custo, o item fica fora do valor de estoque, do excesso, do capital parado e da curva ABC (Diretoria subestima os números). A tabela $ é tratada como custo unitário.',
   what:'Incluir na aba <b>$</b> o custo unitário dos SKUs com saldo que não têm preço (ou só têm valor vindo de OC).',
   how:['Clique em <b>Baixar modelo da tabela $</b>: traz código e descrição; a coluna de apoio mostra o último valor unitário de OC aberta, quando existir (<b>é só referência</b>: confirme o custo no ERP/contabilidade).','Preencha VALOR UNITARIO (mesma unidade do SKU) e cole na aba <b>$</b>.','Rode o BAT e confira o aumento da cobertura de custo no Executivo.'],
   done:'Todos os SKUs com saldo positivo têm custo na tabela $.',
   extra:()=>'<div style="margin:6px 0"><button class="btn" data-opdl="custo">⬇ Baixar modelo da tabela $ ('+nf(x.semCusto.length)+' itens)</button></div>'+table('op_cus',mkCols(['Código',r=>lnk(r.i.c),{s:r=>r.i.c}],['Descrição',r=>esc(r.i.n.slice(0,44)),{s:r=>r.i.n}],['UM',r=>esc(r.i.u)],['Saldo',r=>nf(r.i.st,1),{a:'r',s:r=>r.i.st}],['Consumo+vendas no ano',r=>nf((r.i.sl||0)+(r.i.cn||0),0),{a:'r',s:r=>(r.i.sl||0)+(r.i.cn||0)}],['Última OC (R$/un.) — referência',r=>r.oc==null?'—':money(r.oc),{a:'r',s:r=>r.oc||0}]),x.semCusto,{sort:4,csv:'sem_custo'})});
  A.push({id:'divergencias',t:'Investigar divergências entre HIST. e movimentos',tag:'p',n:x.div.length,
   why:'O saldo variou diferente do que as entradas, saídas e ajustes explicam: há movimento não lançado/fora da planilha (transferência, devolução) ou saldo incorreto. Também enfraquece a reconstrução do histórico.',
   what:'Para os itens de maior suspeita, achar o movimento que falta ou corrigir o saldo (contagem).',
   how:['Use a lista (ordenada pelo score de suspeita do painel). O <b>resíduo</b> = variação do saldo − movimentos: <b>positivo</b> = saldo subiu mais que os lançamentos (entrada/transferência não registrada); <b>negativo</b> = saldo caiu mais (saída/perda/transferência não registrada).','Compare com o extrato do item no ERP no intervalo indicado e procure lançamentos de tipo diferente dos que o painel lê (transferência entre filiais, devolução, reclassificação).','Se o movimento existe e não está na planilha, inclua a origem na extração; se não existe, conte o item e lance ajuste.','Abra o módulo <b>Acuracidade e inventário</b> para a lista completa e o ranking de contagem cíclica.'],
   done:'Poucas divergências restantes e todas explicadas (ou com contagem programada). Lembrete: é indício, não erro confirmado.',
   extra:()=>table('op_div',mkCols(['Código',r=>lnk(r.c),{s:r=>r.c}],['Descrição',r=>esc(r.n.slice(0,40)),{s:r=>r.n}],['Score',r=>nf(r.susp),{a:'r',s:r=>r.susp}],['Intervalos que não fecham',r=>esc(r.rec.filter(z=>Math.abs(z[3])>PRM.tol).slice(-3).map(z=>fds(z[0])+': '+nf(z[3],1)).join(' · ')),{w:1}],['Saldo',r=>nf(r.st,1),{a:'r',s:r=>r.st}]),x.div,{sort:2,csv:'divergencias_conciliacao'})});
  A.push({id:'unidade_oc',t:'Unidade da OC diferente do cadastro',tag:'c',n:x.umis.length,
   why:'A quantidade da OC pode estar em outra unidade (ex.: MT × KG): somar ao saldo distorce a projeção. O painel não converte.',
   what:'Padronizar a unidade da OC ou cadastrar o fator de conversão.',
   how:['Veja a unidade da OC × a do SKU na lista.','Se for erro de cadastro, corrija a unidade no SKU ou na OC no ERP.','Se for legítimo (compra em KG, estoque em MT), registre o fator de conversão e converta a quantidade na extração.'],
   done:'Nenhuma OC com unidade divergente.',
   extra:()=>table('op_umis',mkCols(['OC',r=>esc(r.id)],['Código',r=>lnk(r.c)],['Descrição',r=>esc(r.n.slice(0,40))],['Fornecedor',r=>esc(r.sup.slice(0,30))],['Unidade da OC',r=>esc(r.u)],['Unidade do SKU',r=>esc((IT.get(r.c)||{}).u||'')],['Saldo da OC',r=>nf(r.qty,2),{a:'r'}]),x.umis,{sort:-1,csv:'oc_unidade'})});
  A.push({id:'fornecedores',t:'Fornecedores: nomes repetidos e sem histórico',tag:'c',n:x.sups.length,
   why:'OC e L.T trazem só o <i>nome</i> do fornecedor: nomes iguais com códigos diferentes se misturam no scorecard, e fornecedores novos ficam sem nota.',
   what:'Incluir o <b>código do fornecedor</b> nas extrações de OC e L.T e unificar cadastros duplicados.',
   how:['Peça à TI para trazer CÓDIGO FOR. nas abas OC, L.T e IN.FOR.','Nos nomes repetidos (⚠), confirme se são o mesmo fornecedor (unifique) ou filiais/CNPJs diferentes (diferencie o nome).','Fornecedores sem histórico ganham nota assim que tiverem entregas na L.T (acompanhe-os).'],
   done:'Sem nomes repetidos e todos os fornecedores com OC aberta com histórico ou justificativa.',
   extra:()=>table('op_sup',mkCols(['Fornecedor',r=>'<a href="#" data-sup="'+esc(r.s)+'">'+esc(r.s.slice(0,44))+'</a>',{s:r=>r.s}],['Problema',r=>esc((r.homon?'nome com mais de um código em FOR.':'')+(r.homon&&!r.sc?' · ':'')+(!r.sc?'sem histórico na L.T':'')),{w:1}],['OCs abertas',r=>nf(D.ocs.filter(o=>o.sup===r.s).length),{a:'r'}]),x.sups,{sort:-1,csv:'fornecedores_cadastro'})});
  A.push({id:'ops',t:'OPs: data zerada e insumos diferentes da F.T',tag:'c',n:new Set([...x.opz,...x.opf]).size,
   why:'OP com previsão 00/00/0000 é tratada como fim do mês (premissa) e OP com insumos diferentes da F.T pode indicar fluxo/substituto não cadastrado: ambos reduzem a confiança do MRP. '+nf(D.ops.filter(o=>o.rem>0&&o.ftc==="fator").length)+' OP(s) usam os mesmos insumos da F.T com <b>fator constante</b> (taxa em outra base, ex.: par × unidade) e <i>não</i> entram nesta lista — vale padronizar a base da taxa.',
   what:'Informar a previsão real nas OPs e conferir/atualizar a ficha técnica (F.T) dos produtos divergentes.',
   how:['Para cada OP com data zerada, preencha a previsão no ERP.','Nas OPs com insumos ≠ F.T, abra a OP no módulo PCP (detalhe) e compare com os fluxos cadastrados.','Se o insumo/fluxo usado é válido, cadastre-o na F.T; se foi erro de apontamento, corrija a OP.'],
   done:'Nenhuma OP aberta com data zerada ou divergente.',
   extra:()=>table('op_ops',mkCols(['OP',r=>'<a href="#" data-op="'+r.i+'" class="mono">'+esc(r.id)+'</a>',{s:r=>r.id}],['Código',r=>lnk(r.c)],['Produto',r=>esc(r.n.slice(0,40))],['Saldo',r=>nf(r.rem,1),{a:'r'}],['Problema',r=>esc((r.z?'data zerada':'')+(r.z&&r.ftc==='divergente'?' · ':'')+(r.ftc==='divergente'?'insumos ≠ F.T':''))]),[...new Set([...x.opz,...x.opf])],{sort:-1,csv:'ops_cadastro'})});
  A.push({id:'avisos',t:'Avisos de qualidade encontrados na leitura da planilha',tag:'c',n:x.warn.length,
   why:'São verificações automáticas feitas a cada geração (linhas fora do SKU, chaves repetidas, anomalias de AJUSTES, etc.).',
   what:'Ler cada aviso e decidir: corrigir na origem ou aceitar (anotando o motivo).',
   how:['Leia a coluna <b>Detalhe</b> de cada aviso.','Prioridade: duplicidades de chave (HIST., AJUSTES), códigos fora do SKU e quantidades zero/negativas.','Corrija na fonte (ERP/relatório), não na planilha: assim o problema não volta amanhã.'],
   done:'Avisos reduzidos ao mínimo; os que ficam estão entendidos.',
   extra:()=>table('op_warn',mkCols(['Aviso',r=>esc(r.title),{s:r=>r.title}],['Ocorrências',r=>nf(r.count),{a:'r',s:r=>r.count||0}],['Detalhe',r=>esc(r.detail),{w:1}]),x.warn,{sort:1,csv:'avisos_qualidade'})});
  A.push({id:'rotina',t:'Rotina diária de atualização (checklist)',tag:'p',n:0,rot:1,
   why:'O painel é tão bom quanto a planilha do dia. Padronizar a rotina evita snapshots faltando e números defasados.',
   what:'Seguir o checklist em cada dia útil (as marcações valem para a data-base atual e zeram a cada novo dia).',
   how:['Extrair do ERP e atualizar as abas <b>HIST.</b> (saldo do fechamento do dia útil), <b>IN.PROD, OUT.PROD, IN.FOR, OUT.CL, AJUSTES, OC, OP, PENDENCIAS</b>.','Conferir que a HIST. tem a data de hoje (a “data-base” do painel é a última data da HIST.).','Salvar como <i>Cadastros*.xlsx</i> na pasta do painel (fechar o Excel) e rodar o <b>.bat</b>.','Abrir o painel, conferir a aba <b>Qualidade</b> (avisos novos?) e esta aba Operador.','Cada setor trata o bloco <b>Hoje</b> (o que mudou + tarefas) da sua aba.'],
   done:'Todos os itens marcados.',
   extra:()=>'<div class="small mut">Marque cada etapa ao concluir:</div>'+['HIST. atualizada com a data de hoje','Demais abas atualizadas (movimentos, OC, OP, pedidos, ajustes)','Planilha salva e BAT executado sem erro','Aba Qualidade e Operador conferidas','Setores avisados das tarefas urgentes'].map((t,i)=>{const k='rot|'+REFD+'|'+i;return '<label style="display:block;margin:4px 0"><input type="checkbox" data-opdone="'+k+'"'+(OPD[k]?' checked':'')+'> '+esc(t)+'</label>'}).join('')});
  return A;
}
function operPending(){try{return operActs().filter(a=>!a.rot&&a.n>0&&!OPD[a.id]).length}catch(e){return 0}}
function viewOper(){
  const A=operActs(),pend=A.filter(a=>!a.rot&&a.n>0);
  const TG={u:['URGENTE','bad'],p:['PRIORIDADE','warn'],c:['CASO POSSÍVEL','info']};
  return '<h2>Operador · qualidade da base de dados</h2>'
  +callout('Lista de atividades para <b>melhorar a base</b> a cada rodada. Cada atividade mostra o que há de errado <i>hoje</i> (contador calculado da planilha atual), por que importa, o que fazer e <b>como fazer passo a passo</b>. Depois de corrigir na planilha/ERP e rodar o BAT, os contadores diminuem sozinhos. Marque “concluída” para acompanhar (salvo neste navegador).','info')
  +'<div class="cards">'+kpi('Atividades com pendência',nf(pend.filter(a=>!OPD[a.id]).length),'de '+nf(pend.length)+' com ocorrências','warn')+kpi('Itens fora do SKU/HIST.',nf(operCalc().out.length),'sem saldo: não entram nas projeções','bad')+kpi('OPs não verificáveis',nf(operCalc().opsUnk.size),'insumo sem saldo na HIST.','warn')+kpi('Saldos negativos',nf(operCalc().neg.length),'','bad')+kpi('SKUs com saldo sem custo',nf(operCalc().semCusto.length),'ficam fora do valor de estoque','info')+'</div>'
  +A.map((a,ix)=>{const open=state.opOpen[a.id]!=null?state.opOpen[a.id]:ix===0,done=!!OPD[a.id];
    const st=a.rot?pill('rotina','info'):a.n>0?pill(nf(a.n)+' pendente(s)',a.tag==='u'?'bad':'warn'):pill('em dia ✔','ok');
    return '<details class="panel" data-act="'+a.id+'"'+(open?' open':'')+' style="'+(done?'opacity:.6':'')+'"><summary>'+(ix+1)+'. <b>'+esc(a.t)+'</b> '+pill(TG[a.tag][0],TG[a.tag][1])+' '+st+(done?' '+pill('concluída','ok'):'')+'</summary>'
     +sec('Por que importa',a.why)+sec('O que deve ser feito',a.what)+'<div style="margin:8px 0"><b>Como fazer</b><ol class="small" style="margin:4px 0 0 18px;padding:0;line-height:1.55">'+a.how.map(h=>'<li>'+h+'</li>').join('')+'</ol></div>'+sec('Como saber que terminou',a.done)
     +'<div style="margin:10px 0">'+a.extra()+'</div>'
     +(a.rot?'':'<label class="small"><input type="checkbox" data-opdone="'+a.id+'"'+(done?' checked':'')+'> Marcar atividade como concluída</label>')+'</details>'}).join('');
}
document.addEventListener('toggle',e=>{const d=e.target;if(d&&d.dataset&&d.dataset.act)state.opOpen[d.dataset.act]=d.open},true);
document.addEventListener('click',e=>{const b=e.target.closest('[data-opdl]');if(!b)return;const k=b.dataset.opdl;if(k==='sku')dlSku();else if(k==='hist')dlHist();else if(k==='custo')dlCusto()});
document.addEventListener('change',e=>{const t=e.target;if(t.dataset&&t.dataset.opdone!=null){if(t.checked)OPD[t.dataset.opdone]=1;else delete OPD[t.dataset.opdone];saveOpd();if(!/^rot\|/.test(t.dataset.opdone))render()}});

/* ------------------------------------------------------------ projeção por produto */
function pickerList(){
  const H=curH();
  const l=D.items.filter(passItem).map(i=>({i,z:(i.sk&&i.st!=null)?(()=>{const p=proj(i,'plan',H);return p.zero==null?9999:p.zero})():10000}));
  l.sort((a,b)=>a.z-b.z||(b.i.dB-a.i.dB));
  return l.slice(0,600).map(x=>x.i);
}
function viewProj(){
  const list=pickerList();
  if(!state.code||!IT.has(state.code))state.code=(list[0]||D.items[0]).c;
  const inList=list.some(i=>i.c===state.code);
  const opts=(inList?list:[IT.get(state.code),...list]).map(i=>'<option value="'+esc(i.c)+'"'+(i.c===state.code?' selected':'')+'>'+esc(i.c)+' — '+esc(i.n.slice(0,60))+(i.sk?'':' (s/ saldo)')+'</option>').join('');
  const s=state.sim;
  return '<h2>Projeção diária de estoque por produto</h2>'
  +'<div class="ctl"><div style="max-width:100%"><label>Produto (ordenado pela ruptura mais próxima · '+nf(list.length)+' listados, máx. 600)</label><select id="pcode" style="width:min(560px,calc(100vw - 28px))">'+opts+'</select></div>'
  +'<div><label>Horizonte</label><select id="phz"><option value="eom">Fim do mês ('+H_EOM+' d)</option><option value="30">30 dias</option><option value="60">60 dias</option><option value="90">90 dias</option></select></div>'
  +'<div><label>Histórico (trajetória)</label><select id="phb"><option value="mes">Mês até a data-base</option><option value="30">30 dias</option><option value="60">60 dias</option><option value="90">90 dias</option><option value="0">Sem histórico</option></select></div>'
  +'<div><label>Cenários</label><span class="nowrap"><label style="display:inline;text-transform:none;color:var(--tx)"><input type="checkbox" data-sc="plan" '+(state.scen.plan?'checked':'')+'> Planejado</label> &nbsp; <label style="display:inline;text-transform:none;color:var(--tx)"><input type="checkbox" data-sc="cons" '+(state.scen.cons?'checked':'')+'> Conservador</label> &nbsp; <label style="display:inline;text-transform:none;color:var(--tx)"><input type="checkbox" data-sc="sim" '+(state.scen.sim?'checked':'')+'> Simulado</label></span></div>'
  +'<div><button class="btn" id="pcsv">Exportar projeção CSV</button></div></div>'
  +'<details '+(state.scen.sim?'open':'')+' id="simbox"><summary>Parâmetros do cenário Simulado</summary><div class="ctl" style="margin-top:10px">'
  +'<div><label>Demanda base</label><select data-sim="dem"><option value="ytd" '+(s.dem==='ytd'?'selected':'')+'>Média do ano</option><option value="max" '+(s.dem==='max'?'selected':'')+'>Maior entre ano e 90 d</option></select></div>'
  +'<div><label>Ajuste de demanda (%)</label><input type="number" data-sim="mult" value="'+Math.round(s.mult*100)+'" min="0" step="5"></div>'
  +'<div><label>Atraso adicional OC (dias)</label><input type="number" data-sim="ocAdd" value="'+s.ocAdd+'" step="1"></div>'
  +'<div><label>Atraso adicional OP (dias)</label><input type="number" data-sim="opAdd" value="'+s.opAdd+'" step="1"></div>'
  +'<div><label>OC/OP atrasadas</label><select data-sim="late"><option value="exclude" '+(s.late==='exclude'?'selected':'')+'>Não receber</option><option value="at" '+(s.late==='at'?'selected':'')+'>Receber na data abaixo</option></select></div>'
  +'<div><label>Reprogramadas para D+</label><input type="number" data-sim="lateAt" value="'+s.lateAt+'" min="1" step="1"></div>'
  +'<div><label>Saldo inicial manual (vazio = HIST.)</label><input type="number" data-sim="stock" value="'+(s.stock==null?'':s.stock)+'" step="any"></div>'
  +'<div><label>Entrada extra: D+</label><input type="number" data-sim="exd" value="'+s.exd+'" min="1" step="1"></div>'
  +'<div><label>Entrada extra: quantidade</label><input type="number" data-sim="exq" value="'+s.exq+'" min="0" step="any"></div>'
  +'<div><button class="btn sm" id="simreset">Restaurar</button></div></div></details>'
  +'<div id="pbody"></div>';
}
function drawProj(){
  const it=IT.get(state.code);if(!it)return;const H=curH();
  const keys=['plan','cons','sim'].filter(k=>state.scen[k]);
  const res={};keys.forEach(k=>res[k]=k==='sim'?project(it,simScen(),H):proj(it,k,H));
  const main=res.plan||res.cons||res.sim||proj(it,'plan',H);
  const B=histDays(it),hist=B>0?history(it,B):null;
  const days=[];for(let t=-B;t<=H;t++)days.push(isoOff(t));
  const colors={plan:'var(--c-plan)',cons:'var(--c-cons)',sim:'var(--c-sim)'};
  const names={plan:'Planejado',cons:'Conservador',sim:'Simulado'};
  const pm=proj(it,'plan',H);
  const kp=(res.plan||pm);
  const dem=it.dB,fonte=it.dm;
  const events=[];pm.rows.forEach(r=>{if(r.oc+r.op+r.xr>0)events.push({t:r.t+B,kind:'in'});else if(r.ped+r.mat>0)events.push({t:r.t+B,kind:'out'})});
  const tipFn=i=>{const t=i-B;let s='<b>'+fd(days[i])+' ('+wd(days[i])+') · '+(t<0?'D'+t:'D+'+t)+'</b>';
    if(t<0){const r=hist.rows[i];s+='<br><span style="color:var(--info)">●</span> Saldo '+(r.real?'<b>real (snapshot HIST.)</b>':'<b>reconstruído</b>')+': <b>'+nf(r.bal,2)+'</b> '+esc(it.u);if(r.in)s+='<br>+ entradas '+nf(r.in,2);if(r.out)s+='<br>− saídas '+nf(r.out,2);return s}
    if(t===0&&hist)s+='<br><span class="mut">saldo real da HIST.</span>';
    keys.forEach(k=>{s+='<br><span style="color:'+colors[k]+'">●</span> '+names[k]+': <b>'+nf(res[k].rows[t].bal,2)+'</b> '+esc(it.u)});const r=pm.rows[t];if(t>0){if(r.oc)s+='<br>+ OC '+nf(r.oc,2);if(r.op)s+='<br>+ OP '+nf(r.op,2);if(r.xr)s+='<br>+ entrada extra '+nf(r.xr,2);if(r.ped)s+='<br>− pedidos '+nf(r.ped,2);if(r.mat)s+='<br>− materiais OP '+nf(r.mat,2);s+='<br><span class="mut">− demanda adic. '+nf(r.add,2)+'</span>'}return s};
  const mkPts=k=>{const a=new Array(B+H+1).fill(null);res[k].rows.forEach(r=>{a[r.t+B]=r.bal});return a};
  const series=keys.map(k=>({k,name:names[k],color:colors[k],dash:k==='sim',pts:mkPts(k)}));
  if(hist){const a=new Array(B+H+1).fill(null);hist.rows.forEach((r,i)=>{a[i]=r.bal});series.unshift({k:'hist',name:'Histórico',color:'var(--info)',pts:a})}
  const snaps=hist?hist.rows.map((r,i)=>r.real?{i,v:r.bal,color:'var(--info)'}:null).filter(Boolean):[];
  const model={days,series,thr:kp.thr,events,tipFn,H,todayIdx:B,snaps};
  const zrow=r=>r.zero==null?'<span class="pill p-ok">sem ruptura</span>':(r.zero===0?'<span class="pill p-bad">já em ruptura</span>':'<span class="pill p-bad">'+fd(isoOff(r.zero))+' (D+'+r.zero+')</span>');
  const crow=r=>r.crit==null?'—':(r.crit===0?'já':fd(isoOff(r.crit))+' (D+'+r.crit+')');
  const rec=recommend(it,H);
  const evRows=main.rows.filter(r=>r.t>0&&(r.oc||r.op||r.xr||r.ped||r.mat)).map(r=>{const o={};keys.forEach(k=>o[k]=res[k].rows[r.t].bal);return {r,o}});
  const scen=keys.map(k=>{const x=res[k];return '<tr><td><span class="dot" style="background:'+colors[k]+'"></span><b>'+names[k]+'</b></td><td>'+zrow(x)+'</td><td>'+crow(x)+'</td><td class="r">'+nf(x.end,2)+'</td><td class="r">'+nf(x.min,2)+'</td><td class="r">'+nf(x.short,2)+'</td><td class="r">'+nf(x.base,3)+'</td><td class="r">'+nf(x.known,2)+'</td><td class="r">'+nf(x.addTot,2)+'</td><td class="r">'+nf(x.rows.reduce((a,r)=>a+r.oc+r.op+r.xr,0),2)+'</td><td class="r">'+nf(x.lateOC+x.lateOP,2)+'</td><td class="r">'+nf(x.beyond,2)+'</td></tr>'}).join('');
  const mo=it.mo.map((v,i)=>({label:String(i+1).padStart(2,'0'),v}));
  const unk=it.st==null&&state.sim.stock==null;
  let h='';
  h+='<div class="panel"><div style="display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap"><div><h3 style="margin:0">'+esc(it.c)+' — '+esc(it.n)+'</h3><div class="small mut">UM '+esc(it.u)+' · '+esc(it.t||'sem cadastro SKU')+' · grupo '+esc(it.g||'—')+' · curva cad. '+esc(it.cv||'—')+' · ABC '+esc(it.abc||'—')+' / XYZ '+esc(it.xyz||'—')+' · origem de suprimento: '+esc(it.or)+' · fornecedores cadastrados: '+it.sup+'</div></div><div>'+clsPill(it.cls)+'</div></div></div>';
  if(unk)h+=callout('<b>Sem saldo inicial:</b> este código não está na HIST. Por isso a projeção parte de 0 e mostra apenas o efeito relativo das entradas e saídas programadas — <b>não indica ruptura real</b>. Informe um saldo no cenário Simulado para avaliar.','warn');
  h+='<div class="cards">'+kpi('Estoque inicial ('+fd(it.sd)+')',unk?'n/i':nf(kp.s0,2),esc(it.u),'info')+kpi('Demanda média/dia',nf(kp.base,3),esc(it.u)+'/dia · '+esc(fonte)+(it.d90>it.dB*1.5?' · 90 d: '+nf(it.d90,3)+' ⚠':''))+kpi('Cobertura atual',it.cov==null?(dem>0?'—':'sem demanda'):nf(it.cov,1)+' d','limites '+PRM.crit+' / '+PRM.excess+' d',CLS_TONE[it.cls]==='mut'?'':CLS_TONE[it.cls])
   +kpi('Entra na faixa crítica',crow(kp),'saldo ≤ '+nf(kp.thr,1)+' ('+PRM.crit+' d de demanda)','warn')+kpi('Ruptura projetada',kp.zero==null?'não':kp.zero===0?'já':fds(isoOff(kp.zero)),kp.zero==null?'no horizonte':'D+'+kp.zero,'bad')+kpi('Saldo final (D+'+H+')',nf(kp.end,2),'mínimo '+nf(kp.min,2)+' em '+fds(isoOff(kp.minT)),kp.end<=0?'bad':'ok')+'</div>';
  h+='<div class="panel"><h3>Trajetória do saldo: '+fd(days[0])+' → '+fd(isoOff(H))+'</h3><div class="legend">'+(hist?'<span><i style="background:var(--info)"></i>Histórico (reconstruído)</span><span style="color:var(--info)">○ snapshot real da HIST.</span>':'')+keys.map(k=>'<span><i style="background:'+colors[k]+'"></i>'+names[k]+'</span>').join('')+'<span><i style="background:var(--bad)"></i>Zero (ruptura)</span><span><i style="background:var(--warn)"></i>Limite crítico</span><span style="color:var(--ok)">▲ entrada OC/OP</span><span style="color:var(--info)">▲ demanda conhecida</span></div><div class="chart" id="pchart"></div>'+histNote(it,hist,B)+'</div>';
  h+='<div class="grid2"><div class="panel"><h3>Recomendações</h3><div class="rec">'+rec.map(r=>'<div class="it '+r.t+'">'+esc(r.x)+'</div>').join('')+'</div></div>'
   +'<div class="panel"><h3>Comparação dos cenários</h3><div class="tw"><table><thead><tr><th>Cenário</th><th>Ruptura</th><th>Faixa crítica</th><th class="r">Saldo final</th><th class="r">Mínimo</th><th class="r">Déficit máx.</th><th class="r">Dem./dia</th><th class="r">Demanda conhecida</th><th class="r">Demanda adicional</th><th class="r">Entradas contabilizadas</th><th class="r">Atrasadas (excluídas)</th><th class="r">Após horizonte</th></tr></thead><tbody>'+scen+'</tbody></table></div><div class="small mut" style="margin-top:8px"><b>Planejado:</b> datas programadas; OC/OP atrasadas fora. <b>Conservador:</b> OC deslocadas pelo atraso mediano do fornecedor, OP +'+PRM.opShift+' d (premissa), demanda = maior entre média anual e dos últimos 90 d. <b>Simulado:</b> parâmetros acima.</div></div></div>';
  h+='<div class="panel"><h3>Eventos de movimentação (cenário '+(res.plan?'planejado':names[keys[0]]||'planejado')+')</h3><div class="tw" style="max-height:340px"><table><thead><tr><th>Data</th><th class="r">D+</th><th class="r">OC (+)</th><th class="r">OP (+)</th><th class="r">Entrada extra</th><th class="r">Pedidos (−)</th><th class="r">Materiais OP (−)</th><th class="r">Dem. adicional (−)</th>'+keys.map(k=>'<th class="r">Saldo '+names[k]+'</th>').join('')+'</tr></thead><tbody>'
   +(evRows.map(({r,o})=>'<tr><td>'+fd(isoOff(r.t))+' <span class="mut">'+wd(isoOff(r.t))+'</span></td><td class="r">'+r.t+'</td><td class="r">'+(r.oc?nf(r.oc,2):'')+'</td><td class="r">'+(r.op?nf(r.op,2):'')+'</td><td class="r">'+(r.xr?nf(r.xr,2):'')+'</td><td class="r">'+(r.ped?nf(r.ped,2):'')+'</td><td class="r">'+(r.mat?nf(r.mat,2):'')+'</td><td class="r mut">'+nf(r.add,2)+'</td>'+keys.map(k=>'<td class="r"'+(o[k]<=0?' style="color:var(--bad);font-weight:700"':'')+'>'+nf(o[k],2)+'</td>').join('')+'</tr>').join('')||'<tr><td colspan="12" class="empty">Sem entradas ou demandas programadas no horizonte: o saldo evolui apenas pela demanda adicional estimada ('+nf(main.add,3)+' '+esc(it.u)+'/dia).</td></tr>')
   +'</tbody></table></div><div class="small mut" style="margin-top:6px">Demanda conhecida = pedidos pendentes + necessidade remanescente de materiais das OPs. Demanda adicional = máx(0; demanda média × horizonte − demanda conhecida) distribuída uniformemente: evita contar duas vezes o que o histórico já embute e o que já está programado.</div></div>';
  h+='<div class="grid2"><div class="panel"><h3>Ficha do item</h3><div class="tw" style="max-height:none"><table><tbody>'
   +'<tr><td>Saldo por data (HIST.)</td><td>'+(it.h.map(x=>fds(x[0])+': <b>'+nf(x[1],2)+'</b>').join(' · ')||'—')+'</td></tr>'
   +'<tr><td>Conciliação HIST. × movimentos</td><td>'+(it.rec.length?it.rec.map(x=>fds(x[0])+': Δ saldo desde o snapshot anterior '+nf(x[1],2)+' × mov. '+nf(x[2],2)+(x[4]?' (inclui ajuste '+(x[4]>0?'+':'')+nf(x[4],2)+')':'')+' → '+(Math.abs(x[3])<=PRM.tol?'<span class="pill p-ok">OK</span>':'<span class="pill p-bad">resíduo '+nf(x[3],2)+'</span>')).join('<br>'):'—')+'</td></tr>'
   +'<tr><td>Vendas / consumo (ano)</td><td>'+nf(it.sl,2)+' / '+nf(it.cn,2)+' '+esc(it.u)+' · últimos 90 d: '+nf(it.sl90,2)+' / '+nf(it.cn90,2)+'</td></tr>'
   +'<tr><td>Entradas (ano)</td><td>produção '+nf(it.ip,2)+' · fornecedores '+nf(it['if'],2)+' · últimos 30 d: '+nf(it.in30,2)+'</td></tr>'
   +'<tr><td>Última saída / entrada</td><td>'+(it.lo?fd(it.lo):'sem saída em '+RY)+' / '+(it.li?fd(it.li):'—')+(it.dso!=null?' ('+it.dso+' d sem saída)':'')+'</td></tr>'
   +'<tr><td>Lead time (L.T)</td><td>'+(it.lt!=null?nf(it.lt,1)+' d (média real emissão→entrada, '+it.ltn+' entregas)':'sem histórico do item · global '+META.globalLT+' d')+'</td></tr>'
   +'<tr><td>Custo unitário / valor em estoque</td><td>'+(it.co?money(it.co)+' ('+esc(it.cs)+') · estoque ≈ '+money(it.val):'sem custo')+' <span class="mut">tabela $ = custo</span></td></tr>'
   +'<tr><td>Giro anualizado</td><td>'+(it.giro==null?'—':nf(it.giro,1)+'×/ano')+'</td></tr></tbody></table></div></div>'
   +'<div class="panel"><h3>Saída mensal (vendas + consumo)</h3>'+columnChart(mo,'var(--pri)','Saída mensal')+'<div class="small mut">Último mês parcial. XYZ usa os '+META.fullMonths+' meses completos.</div></div></div>';
  h+='<div class="grid2"><div class="panel"><h3>OCs abertas do item</h3>'+table('p_oc',[['OC',r=>esc(r.id)],['Fornecedor',r=>esc(r.sup.slice(0,30))],['Saldo',r=>nf(r.qty,2),{a:'r',s:r=>r.qty}],['Prazo',r=>fd(r.d)+(r.z?'*':''),{s:r=>r.d}],['Status',r=>pill(prioOf(r.off)[0],prioOf(r.off)[1]),{s:r=>r.off}]],D.ocs.filter(o=>o.c===it.c),{sort:3,dir:'asc',lim:50,csv:'ocs_'+it.c})+'</div>'
   +'<div class="panel"><h3>OPs do item (produto)</h3>'+table('p_op',[['OP',r=>'<a href="#" data-op="'+r.i+'" class="mono">'+esc(r.id)+'</a>'],['Saldo',r=>nf(r.rem,2),{a:'r',s:r=>r.rem}],['Previsão',r=>fd(r.d)+(r.z?'*':''),{s:r=>r.d}],['Status',r=>pill(opStatus(r)[0],opStatus(r)[1]),{s:r=>r.off}],['Situação',r=>esc(r.st)]],D.ops.filter(o=>o.c===it.c&&o.rem>0),{sort:2,dir:'asc',lim:50,csv:'ops_'+it.c})+'</div></div>'
   +'<div class="grid2"><div class="panel"><h3>Pedidos pendentes do item</h3>'+table('p_ped',[['Pedido',r=>esc(r.id)],['Cliente',r=>esc(r.cl.slice(0,28))],['Saldo',r=>nf(r.qty,2),{a:'r',s:r=>r.qty}],['Entrega',r=>r.imm?pill('IMEDIATO','bad'):fd(r.d),{s:r=>r.imm?'0':r.d}],['Cobertura',r=>pill(r.cov,r.cov==='ATENDÍVEL'?'ok':r.cov==='EM RISCO'?'bad':'info')]],D.orders.filter(o=>o.c===it.c),{sort:3,dir:'asc',lim:50,csv:'pedidos_'+it.c})+'</div>'
   +'<div class="panel"><h3>OPs que consomem este item</h3>'+table('p_mat',[['OP',r=>'<a href="#" data-op="'+r[4]+'" class="mono">'+esc(r[2])+'</a>'],['Necessidade remanescente',r=>nf(r[1],2),{a:'r',s:r=>r[1]}],['Data',r=>fd(isoOff(r[0]))+(r[3]?'*':''),{s:r=>r[0]}],['Status',r=>pill(prioOf(r[0])[0],prioOf(r[0])[1]),{s:r=>r[0]}]],it.ev.mat,{sort:2,dir:'asc',lim:50,csv:'materiais_op_'+it.c})+'</div></div>';
  $('#pbody').innerHTML=h;
  lineChart($('#pchart'),model);
  $('#pcsv').onclick=()=>downloadCSV('projecao_'+it.c+'.csv',['Data','D+','Cenário','Saldo','OC','OP','Entrada extra','Pedidos','Materiais OP','Demanda adicional'],(hist?hist.rows.map((r,i)=>[isoOff(i-B),i-B,r.real?'Histórico (real)':'Histórico (reconstruído)',r.bal,r.in,'', '', '', '',r.out]):[]).concat(keys.flatMap(k=>res[k].rows.map(r=>[isoOff(r.t),r.t,names[k],r.bal,r.oc,r.op,r.xr,r.ped,r.mat,r.add]))));
}

/* ------------------------------------------------------------ qualidade e fórmulas */
function viewQual(){
  const tone={ok:'ok',info:'info',warn:'warn',error:'bad'};
  const sr=Object.entries(META.sheetRows).map(([k,v])=>k+': '+nf(v)).join(' · ');
  return '<h2>Qualidade dos dados, fórmulas e premissas</h2>'
  +'<div class="panel"><h3>Validações executadas na geração</h3><div class="small mut" style="margin-bottom:8px">Linhas lidas — '+esc(sr)+'</div>'+table('qual',[['Nível',r=>pill(r.level.toUpperCase(),tone[r.level]||'mut'),{s:r=>r.level}],['Verificação',r=>esc(r.title),{s:r=>r.title}],['Qtde',r=>r.count==null?'—':nf(r.count),{a:'r',s:r=>r.count}],['Detalhe',r=>esc(r.detail),{w:1}]],D.quality,{sort:0,dir:'desc',lim:100,csv:'qualidade_dados'})+'</div>'
  +'<div class="grid2"><div class="panel"><h3>Fórmulas</h3><div class="small" style="line-height:1.8">'
  +'<p><span class="fx">Saldo(t) = Saldo(t−1) + Entradas(t) − Saídas(t)</span>, com t em dias corridos a partir da data-base ('+fd(META.ref)+'), saldo inicial = última HIST.</p>'
  +'<p><b>Demanda média diária</b> = (Σ OUT.CL + Σ OUT.PROD de '+fd(META.yearStart)+' até a data-base) ÷ '+META.ndays+' dias corridos. Vendas e consumo produtivo são saídas físicas distintas do mesmo saldo e, por isso, somadas.</p>'
  +'<p><b>Saídas(t)</b> = demanda <i>conhecida</i>(t) + demanda <i>adicional</i>(t). Conhecida = pedidos pendentes (PENDENCIAS) + necessidade remanescente de materiais das OPs. Adicional = máx(0; demanda média × horizonte − Σ conhecida) ÷ horizonte. Resultado: o total de saídas nunca é menor que o histórico nem conta duas vezes o que já está programado.</p>'
  +'<p><b>Entradas</b> = OC (saldo pendente) + OP (QUANTIDADE OP − ATENDIDA) nas datas previstas. Datas zeradas = último dia do mês; prazo = hoje entra no D+1. Atrasadas (&lt; data-base) <b>não</b> entram (planejado/conservador).</p>'
  +'<p><b>Necessidade de material da OP</b> = Σ QUANTIDADE INSUMO × (saldo da OP ÷ QUANTIDADE OP), por insumo, somando linhas repetidas.</p>'
  +'<p><b>Cobertura</b> = estoque ÷ demanda diária. <b>Classes:</b> estoque ≤ 0 com demanda = Ruptura física; cobertura ≤ '+PRM.crit+' d = Crítico; '+PRM.crit+'–'+PRM.excess+' d = Saudável; &gt; '+PRM.excess+' d = Excesso; demanda 0 = Sem demanda (ou Zerado s/ demanda).</p>'
  +'<p><b>Giro anual</b> = demanda diária × 365 ÷ estoque atual. <b>ABC</b>: valor da saída anual (qtd × preço) acumulado 80/95%; sem preço = “S/ preço”. <b>XYZ</b>: coeficiente de variação da saída mensal nos meses completos (X ≤ 0,5; Y ≤ 1,0; Z &gt; 1,0).</p>'
  +'<p><b>Sugestão de reposição</b> = máx(demanda × (LT + '+PRM.target+' d); demanda conhecida) − saldo⁺ − entradas programadas na janela.</p>'
  +'<p><b>Cenários</b> — Planejado: datas programadas. Conservador: OC + atraso mediano histórico do fornecedor, OP + '+PRM.opShift+' d, demanda = máx(ano, 90 d). Simulado: parâmetros do usuário.</p></div></div>'
  +'<div class="panel"><h3>Premissas e limitações (leia antes de decidir)</h3><div class="small" style="line-height:1.8"><ul style="margin:0;padding-left:18px">'
  +'<li>Itens fora da aba SKU não têm saldo na HIST.; o saldo é <b>desconhecido</b>, nunca zero. Eles aparecem em OP/OC/Pedidos/MRP com “n/i”.</li>'
  +'<li>A HIST. tem só '+META.snapshots.length+' datas: a “evolução histórica” é curta. Os saldos são inteiros (arredondados) e a conciliação usa tolerância de '+PRM.tol+' un.</li>'
  +'<li>Sem vínculo OP ↔ apontamento de consumo, o real × teórico é feito por material em faixa; não há rendimento por OP.</li>'
  +'<li>A necessidade remanescente de insumo é proporcional ao saldo da OP; insumos já requisitados (OPs iniciadas) podem estar fora do estoque e não são identificados.</li>'
  +'<li>Pedidos de venda e consumo de OP são alocados por item; reservas e transferências entre filiais não constam da planilha; os ajustes de inventário (aba AJUSTES) entram nos movimentos, na conciliação e na reconstrução do histórico. O estoque da HIST. não é separado por filial.</li>'
  +'<li>Custos: a tabela $ é tratada como <b>custo unitário</b> (definição do negócio) e cobre parte dos SKUs; itens sem custo ficam fora dos valores. Lead time = <b>média real</b> emissão → entrada da aba L.T (prazo informado pelo fornecedor não é usado). Scorecard, “o que mudou”, tarefas do dia e recomendações da Diretoria são <b>sugestões por regra</b> e exigem confirmação das áreas. Quantidades de unidades diferentes não são somadas como KPI físico.</li>'
  +'<li>Fornecedor identificado pelo nome (OC/L.T não trazem código): homônimos podem se misturar.</li>'
  +'<li>Projeção é ferramenta de planejamento: não substitui confirmação de entrega, reserva ou programação detalhada. Estimativas estão rotuladas; nada foi inventado para suprir dado ausente.</li></ul></div></div></div>'
  +'<div class="foot">Gerado em '+esc(META.generated)+' · fonte: '+esc(META.source)+' · V'+esc(D.v)+'. Atualização: execute Atualizar_Supply_Chain_V2.bat (dois cliques) após salvar a nova planilha Cadastros*.xlsx nesta pasta.</div>';
}

/* ------------------------------------------------------------ casca, eventos, inicialização */
const TABS=[['exec','Executivo'],['estoque','Estoque'],['inventario','Acuracidade e inventário'],['pcp','PCP e Produção'],['compras','Compras'],['comercial','Comercial'],['proj','Projeção por produto'],['diretoria','Diretoria · Financeiro'],['operador','Operador'],['qualidade','Qualidade e fórmulas'],['glossario','Glossário']];
const VIEWS={exec:viewExec,estoque:viewEstoque,inventario:viewInv,pcp:viewPCP,compras:viewCompras,comercial:viewCom,proj:viewProj,diretoria:viewDir,operador:viewOper,qualidade:viewQual,glossario:viewGlos};
VIEWS.exec=()=>{const v=viewExec(),i=v.indexOf('</h2>')+5;return v.slice(0,i)+taskSummary()+v.slice(i)};
function drawNav(){
  const badge={exec:ALERTS.filter(a=>a.prio==='Alta').length,pcp:D.ops.filter(o=>o.late).length,compras:D.ocs.filter(o=>o.late).length,comercial:D.orders.filter(o=>o.cov==='EM RISCO').length,operador:operPending()};
  $('#nav').innerHTML=visibleTabs().map(([k,v])=>'<button data-tab="'+k+'" class="'+(state.tab===k?'on':'')+'">'+v+(badge[k]?'<span class="badge" title="alertas/atrasos">'+nf(badge[k])+'</span>':'')+'</button>').join('');
}
function render(){
  drawNav();$('#view').innerHTML=VIEWS[state.tab]();
  if(state.tab==='proj'){$('#phz').value=state.hz;$('#phb').value=state.hb;drawProj()}
  afterRender();
}
let rt=null;const later=()=>{clearTimeout(rt);rt=setTimeout(render,160)};
function go(tab,sub,v){state.tab=tab;if(tab==='estoque'){state.sub.est=sub||'pos';state.chip.est_cls=v||''}render();scrollTo(0,0)}
document.addEventListener('click',e=>{
  const t=e.target.closest('[data-ord],[data-tab],[data-sub],[data-chip],[data-go],[data-item],[data-sort],[data-more],[data-csv],[data-op],[data-close],#modal');if(!t)return;
  if(t.id==='modal'&&e.target!==t)return;
  if(t.dataset.ord){e.preventDefault();state.ordQ=t.dataset.ord;state.tab='comercial';render();scrollTo(0,0)}
  else if(t.dataset.tab){state.tab=t.dataset.tab;render();scrollTo(0,0)}
  else if(t.dataset.sub){state.sub[t.dataset.sub]=t.dataset.v;render()}
  else if(t.dataset.chip){state.chip[t.dataset.chip]=t.dataset.v;Object.keys(state.tbl).forEach(k=>state.tbl[k].lim=100);render()}
  else if(t.dataset.go){const g=t.dataset.go.split(':');if(g[0]==='estoque'){if(g[1]==='proj')go('estoque','rep');else go('estoque','pos',g[1])}else go(g[0])}
  else if(t.dataset.item){e.preventDefault();state.code=t.dataset.item;$('#modal').classList.remove('on');state.tab='proj';render();scrollTo(0,0)}
  else if(t.dataset.sort){const s=state.tbl[t.dataset.sort],i=+t.dataset.i;if(s.sort===i)s.dir=s.dir==='desc'?'asc':'desc';else{s.sort=i;s.dir='desc'}render()}
  else if(t.dataset.more){state.tbl[t.dataset.more].lim+=200;render()}
  else if(t.dataset.csv){csvOf(t.dataset.csv)}
  else if(t.dataset.op!=null){e.preventDefault();openOP(+t.dataset.op)}
  else if(t.dataset.close!=null||t.id==='modal'){$('#modal').classList.remove('on')}
});
document.addEventListener('keydown',e=>{if(e.key==='Escape')$('#modal').classList.remove('on')});
document.addEventListener('change',e=>{
  const t=e.target;
  if(t.id==='ordq'){state.ordQ=t.value;Object.keys(state.tbl).forEach(k=>state.tbl[k].lim=100);render()}
  else if(t.id==='bomq'){state.bomQty=Math.max(0,+t.value||0);render()}
  else if(t.dataset.chipsel){state.chip[t.dataset.chipsel]=t.value;render()}
  else if(t.id==='pcode'){state.code=t.value;drawProj()}
  else if(t.id==='phb'){state.hb=t.value;drawProj()}
  else if(t.id==='phz'){state.hz=t.value;const fh=$('#fh');if(fh)fh.value=t.value;buildAlerts();render()}
  else if(t.dataset.sc){state.scen[t.dataset.sc]=t.checked;if(t.dataset.sc==='sim'&&t.checked)$('#simbox').open=true;drawProj()}
  else if(t.dataset.sim){const k=t.dataset.sim,s=state.sim;if(k==='mult')s.mult=Math.max(0,(+t.value||0)/100);else if(k==='stock')s.stock=t.value===''?null:+t.value;else if(k==='dem'||k==='late')s[k]=t.value;else s[k]=+t.value||0;state.scen.sim=true;const cb=$('[data-sc=sim]');if(cb)cb.checked=true;drawProj()}
});
document.addEventListener('click',e=>{if(e.target.id==='simreset'){state.sim={mult:1,ocAdd:0,opAdd:0,late:'exclude',lateAt:7,stock:null,exd:7,exq:0,dem:'ytd'};render()}});
function initFilters(){
  const types=[...new Set(D.items.map(i=>i.t).filter(Boolean))].sort();
  $('#f').innerHTML='<div><label>Pesquisar SKU / descrição</label><input id="fq" type="search" placeholder="código, descrição ou grupo" autocomplete="off"></div>'
  +'<div><label>Tipo</label><select id="ft"><option value="">Todos</option>'+types.map(t=>'<option>'+esc(t)+'</option>').join('')+'</select></div>'
  +'<div><label>Classe de cobertura</label><select id="fc"><option value="">Todas</option>'+CLS_ORDER.map(c=>'<option>'+c+'</option>').join('')+'</select></div>'
  +'<div><label>Curva ABC</label><select id="fa"><option value="">Todas</option><option>A</option><option>B</option><option>C</option><option>S/ preço</option><option>Sem demanda</option></select></div>'
  +'<div><label>Escopo</label><select id="fs"><option value="sku">SKU com saldo (HIST.)</option><option value="all">Inclui itens sem saldo informado</option></select></div>'
  +'<div><label>Horizonte global</label><select id="fh"><option value="eom">Fim do mês ('+H_EOM+' d)</option><option value="30">30 dias</option><option value="60">60 dias</option><option value="90">90 dias</option></select></div>'
  +'<div><button class="btn" id="fclear">Limpar filtros</button></div>';
  const upd=()=>{state.f.q=$('#fq').value.trim().toLowerCase();state.f.type=$('#ft').value;state.f.cls=$('#fc').value;state.f.abc=$('#fa').value;state.f.scope=$('#fs').value;Object.keys(state.tbl).forEach(k=>state.tbl[k].lim=100);later()};
  ['fq','ft','fc','fa','fs'].forEach(id=>{$('#'+id).addEventListener(id==='fq'?'input':'change',upd)});
  $('#fh').addEventListener('change',e=>{state.hz=e.target.value;buildAlerts();render()});
  $('#fq').addEventListener('keydown',e=>{if(e.key==='Enter'&&state.tab==='proj'){const l=pickerList();if(l[0]){state.code=l[0].c;render()}}});
  $('#fclear').onclick=()=>{$('#fq').value='';['ft','fc','fa'].forEach(id=>$('#'+id).value='');$('#fs').value='sku';upd()};
}
function init(){
  $('#meta').innerHTML='Data-base do estoque: <b>'+fd(META.ref)+'</b>';
  $('#meta2').innerHTML='Gerado em '+esc(META.generated)+' · '+esc(META.source);
  const th=$('#theme');th.onclick=()=>{const r=document.documentElement,cur=r.getAttribute('data-theme')||(matchMedia('(prefers-color-scheme: light)').matches?'light':'dark'),nx=cur==='dark'?'light':'dark';r.setAttribute('data-theme',nx);try{localStorage.setItem('sca_theme',nx)}catch(e){}render()};
  try{const s=localStorage.getItem('sca_theme');if(s)document.documentElement.setAttribute('data-theme',s)}catch(e){}
  $('#ftoggle').onclick=()=>$('#f').classList.toggle('closed');
  if(!matchMedia('(max-width:980px)').matches)$('#f').classList.remove('closed');
  initFilters();buildAlerts();initExtras();render();
  let rz=null;addEventListener('resize',()=>{clearTimeout(rz);rz=setTimeout(()=>{if(state.tab==='proj')drawProj()},200)});
}
init();

/* ---- trajetória: saldo dos dias anteriores ---- */
function histDays(it){
  if(it.st==null||state.hb==='0')return 0;
  let n=state.hb==='mes'?(RD-1<3?7:RD-1):+state.hb;
  return Math.min(n,89);
}
// saldo(t-1)=saldo(t)-(entradas(t)-saídas(t)); âncoras = snapshots reais da HIST. (a HIST. só tem alguns dias)
function history(it,B){
  const mv={};it.hm.forEach(e=>{mv[e[0]]=e});
  const snap={};it.h.forEach(x=>{snap[offOf(x[0])]=x[1]});
  const offs=Object.keys(snap).map(Number),e0=Math.min(...offs);
  const bal={};
  for(let t=0;t<=0;t++){}
  bal[0]=it.st;
  // do primeiro snapshot até a data-base: usa snapshots; lacunas encadeadas para frente
  bal[e0]=snap[e0];
  for(let t=e0+1;t<=0;t++){const m=mv[t]||[0,0,0];bal[t]=snap[t]!=null?snap[t]:bal[t-1]+m[1]-m[2]}
  for(let t=e0;t>-B;t--){const m=mv[t]||[0,0,0];bal[t-1]=bal[t]-m[1]+m[2]}
  const rows=[];for(let t=-B;t<=0;t++){const m=mv[t]||[0,0,0];rows.push({t,bal:bal[t],in:m[1],out:m[2],real:snap[t]!=null})}
  return {rows,e0};
}
function histNote(it,hist,B){
  if(!hist)return it.st==null?'<div class="small mut">Sem histórico: item sem saldo na HIST.</div>':'';
  const r=hist.rows,first=r[0],mi=Math.min(...r.map(x=>x.bal)),ma=Math.max(...r.map(x=>x.bal));
  const days=r.filter(x=>x.in||x.out);
  return '<div class="small" style="margin-top:6px">Saldo em <b>'+fd(isoOff(first.t))+'</b>: <b>'+nf(first.bal,2)+'</b> '+esc(it.u)+(first.real?' (real)':' (reconstruído)')+' → saldo atual <b>'+nf(it.st,2)+'</b> (variação '+(it.st-first.bal>=0?'+':'')+nf(it.st-first.bal,2)+') · mínimo '+nf(mi,2)+' · máximo '+nf(ma,2)+' no período.</div>'
  +'<div class="callout '+(it.recBad?'warn':'info')+'" style="margin-top:8px">Os snapshots da HIST. só existem em '+it.h.map(x=>fds(x[0])).join(', ')+'. Antes deles, o saldo é <b>reconstruído</b> desfazendo os movimentos de cada dia (entradas IN.PROD + IN.FOR + ajustes positivos; saídas OUT.CL + OUT.PROD + ajustes negativos) a partir do snapshot real mais antigo: é uma <b>estimativa</b>, pois transferências não constam da planilha'+(it.aj&&it.aj.length?' (este item tem '+it.aj.length+' ajuste(s) de inventário já considerados: '+it.aj.slice(-5).map(a=>fds(a[0])+' '+(a[1]>0?'+':'')+nf(a[1],2)).join('; ')+(it.aj.length>5?'; …':'')+')':'')+'. '+(it.recBad?'<b>Este item não concilia nos snapshots reais</b>: trate a reconstrução com cautela.':'Neste item a variação entre os snapshots reais fecha com os movimentos (tolerância '+PRM.tol+' un.), o que dá mais confiança à reconstrução.')+'</div>'
  +(days.length?'<details style="margin-top:8px"><summary>Movimentação realizada no período ('+days.length+' dias com movimento)</summary><div class="tw" style="max-height:300px;margin-top:8px"><table><thead><tr><th>Data</th><th class="r">Entradas</th><th class="r">Saídas</th><th class="r">Saldo ao fim do dia</th><th>Origem do saldo</th></tr></thead><tbody>'+days.slice().reverse().map(x=>'<tr><td>'+fd(isoOff(x.t))+' <span class="mut">'+wd(isoOff(x.t))+'</span></td><td class="r">'+(x.in?nf(x.in,2):'')+'</td><td class="r">'+(x.out?nf(x.out,2):'')+'</td><td class="r">'+nf(x.bal,2)+'</td><td>'+(x.real?pill('real (HIST.)','ok'):pill('reconstruído','mut'))+'</td></tr>').join('')+'</tbody></table></div></details>':'');
}

</script></body></html>
'''


if __name__ == '__main__':
    sys.exit(main(sys.argv))
