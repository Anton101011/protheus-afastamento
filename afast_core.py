"""核心逻辑 · Core · Núcleo：读 Excel → 生成控制台脚本；把浏览器结果写回 Excel 副本。"""
import json
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

HERE = Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent))
SHEET, ORIG = 'Lançamentos', 'Linha original'
COLS = ['Lote', 'Matrícula', 'Colaborador', 'Código Ausência', 'Data Afastamento', 'Dias', 'Data Fim', 'CID', 'Status']
# 状态码 → 三语文字（和 afast_template.js 里的 ST / CK 一致）
ST = {'ok': ('✅ 成功', '✅ Done', '✅ Lançado'), 'exists': ('➖ 已存在', '➖ Already there', '➖ Já existia'),
      'overlap': ('⚠ 日期重叠', '⚠ Overlap', '⚠ Sobreposto'), 'fail': ('❌ 失败', '❌ Failed', '❌ Falhou')}
CK = {'ok': ('✅ 已录', '✅ Recorded', '✅ Lançado'), 'missing': ('❌ 没录', '❌ Missing', '❌ Não lançado'), 'diff': ('⚠ 不一致', '⚠ Mismatch', '⚠ Divergente'),
      'notfound': ('❓ 查不到', '❓ Not found', '❓ Não encontrado'), 'error': ('❓ 出错', '❓ Error', '❓ Erro')}
OLD = {'成功': 'ok', '已存在': 'exists', '失败': 'fail', '✅已录': 'ok', '❌没录': 'missing', '⚠不一致': 'diff', '❓查不到': 'notfound', '❓出错': 'error'}
LI = {'zh': 0, 'en': 1, 'pt': 2}
GREEN, RED, YELLOW, HEADF = (PatternFill('solid', fgColor=c) for c in ('D7F2DC', 'FFD7DC', 'FFF2CC', 'DDE7F7'))
BOLD = Font(bold=True)


def iso(v):
    if isinstance(v, datetime):
        return v.strftime('%Y-%m-%d')
    d, m, y = str(v).strip().split('/')
    return f'{y}-{m.zfill(2)}-{d.zfill(2)}'


def read_xlsx(path):
    """返回 Status = PRONTO 的记录列表。缺列时抛 ValueError。"""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    if SHEET not in wb.sheetnames:
        raise ValueError(f'sheet "{SHEET}" not found')
    rows = wb[SHEET].iter_rows(values_only=True)
    head = [str(c or '').strip() for c in next(rows)]
    if miss := [k for k in COLS if k not in head]:
        raise ValueError('missing columns: ' + ', '.join(miss))
    ix = {k: head.index(k) for k in COLS}
    orig = head.index(ORIG) if ORIG in head else None   # 拆分后的文件：行号用原总表的行号
    g = lambda row, k: str(row[ix[k]] if row[ix[k]] is not None else '').strip()
    data = [{'r': int(row[orig]) if orig is not None else r, 'lote': row[ix['Lote']], 'reg': g(row, 'Matrícula').zfill(6), 'nome': g(row, 'Colaborador'),
             'aus': g(row, 'Código Ausência').zfill(3), 'ini': iso(row[ix['Data Afastamento']]), 'fim': iso(row[ix['Data Fim']]),
             'dias': int(row[ix['Dias']]), 'cid': g(row, 'CID').upper()}
            for r, row in enumerate(rows, start=2) if g(row, 'Status') == 'PRONTO']
    wb.close()
    return data


def build_script(data, lang='zh', autorun='', ns=''):
    """模板 + 数据 + 语言 + 自动运行命令 → 控制台脚本。ns：存储名后缀（多窗口各一个，例如 '_w2'），结果互不覆盖。"""
    tpl = (HERE / 'afast_template.js').read_text(encoding='utf-8')
    rep = {'/*__DATA__*/[]': json.dumps(data, ensure_ascii=False, separators=(',', ':')), '/*__LANG__*/zh': lang, "'/*__NS__*/'": f"'{ns}'", '/*__AUTORUN__*/': autorun}
    assert re.fullmatch(r'[\w-]*', ns) and all(t in tpl for t in rep), ns
    for a, b in rep.items():
        tpl = tpl.replace(a, b)
    return tpl


def split_parts(data, n):
    """把记录分成 n 份（尽量一样多），同一个工号不拆到两份（两个窗口不会同时改同一个人）。"""
    n, cuts = max(1, min(n, len(data))), [0]
    for k in range(1, n):
        i = max(round(len(data) * k / n), cuts[-1] + 1)
        while i < len(data) and data[i]['reg'] == data[i - 1]['reg']:
            i += 1
        cuts.append(min(i, len(data)))
    cuts.append(len(data))
    return [data[a:b] for a, b in zip(cuts, cuts[1:]) if b > a]


def autorun_cmd(mode, rows=None, lote=None, frm=None, to=None, limit=None, all=False):
    """mode = 'start' | 'check' → 执行的那一行。all=True（check）：核对全部，不只是这个浏览器录过的。"""
    opt = {k: v for k, v in (('rows', rows), ('lote', lote), ('from', frm), ('to', to), ('limit', limit), ('all', all)) if v}
    return f'window.__a.{mode}({json.dumps(opt)});'


def _when(t):
    try:
        return datetime.strptime(t, '%d/%m/%Y, %H:%M:%S')
    except (TypeError, ValueError):
        return datetime.min


def seed_js(text, ns=''):
    """软件里存的进度（progress 的 json）→ 注入前执行的 JS：写回浏览器存储，只补浏览器里没有的行。"""
    d = json.loads(text) if text else {}
    keep = {k: d.get(k) or {} for k in ('results', 'check')}
    return ("(() => { const d = %s; for (const [k, s] of [['results', 'afast_results%s'], ['check', 'afast_check%s']]) { let c = {};"
            " try { c = JSON.parse(localStorage.getItem(s) || '{}'); } catch (e) {} for (const r in d[k]) if (!(r in c)) c[r] = d[k][r];"
            " localStorage.setItem(s, JSON.stringify(c)); } })();") % (json.dumps(keep, ensure_ascii=False), ns, ns)


def parse_results(text):
    """copy(__a.json()) 的内容（一段或多段 list，按顺序合并）→ (results, check)，键为 Excel 行号。
    某行核对之后又重跑过（录入时间更晚）→ 那次核对已过时，丢掉。"""
    res, chk = {}, {}
    for one in ([text] if isinstance(text, str) else text):
        obj = json.loads(one.strip().strip("'"))
        if not isinstance(obj, dict) or 'results' not in obj:
            raise ValueError('not __a.json() output')
        res.update({int(k): dict(v, status=OLD.get(v.get('status'), v.get('status'))) for k, v in obj['results'].items()})
        chk.update({int(k): dict(v, st=OLD.get(v.get('st'), v.get('st'))) for k, v in (obj.get('check') or {}).items()})
    return res, {k: v for k, v in chk.items() if not (k in res and _when(res[k].get('t')) > _when(v.get('t')))}


_PT = [   # 脚本中文说明 → 葡语（给巴西同事看）
    (r'Confirm 后出现不认识的弹窗，已停止（没动它）：', 'Janela desconhecida após Confirm, parado (não mexeu):'),
    (r'点 Confirm 后 (\d+) 秒维护页还没关，也没看到保存成功提示', r'Após Confirm a manutenção não fechou em \1 s e não apareceu a mensagem de sucesso'),
    (r'（点过 Confirm，可能已保存，请检查）', ' (Confirm foi clicado, pode ter salvo: verifique)'),
    (r'（点过 Confirm，请检查）', ' (Confirm foi clicado: verifique)'), (r'（没保存）', ' (não salvo)'),
    (r'CID (\S+) 直接输入也没成功', r'CID \1 não aceito pelo sistema (nem pela ICD, nem digitado)'),
    (r'和已有记录 Seq (\d+)（(\S+) (\S+)~(\S+)）日期重叠，没新增', r'Sobrepõe o registro Seq \1 (\2 \3–\4), nada incluído'),
    (r'系统提示同一日期/区间已有记录，没保存', 'O sistema diz que já existe registro nessa data/intervalo; não salvo'),
    (r'系统已有 (\d+) (\S+)（Sequence (\d+)），没新增', r'Já existia no sistema: \1 \2 (Sequence \3), nada incluído'),
    (r'系统里没有 (\d+) (\S+)（共 (\d+) 条记录）', r'Não existe no sistema: \1 \2 (\3 registros)'),
    (r'排除紫色后剩 (\d+) 行：', r'Linhas ativas (excluídas as roxas): \1 → '),
    (r'(\S+) 写入后显示「(.*?)」，不是预期的 (\S+)', r'\1 mostra "\2" em vez de \3'),
    (r'系统算出的结束日 (\S+) ≠ Excel 的 (\S+)', r'data fim do sistema \1 ≠ Excel \2'),
    (r'有 (\d+) 条同日记录（重复：', r'\1 registros na mesma data (duplicados: '),
    (r'天数 ', 'dias '), (r'结束 ', 'fim '),
    (r'(\d+) 天，到 ', r'\1 dias → '), (r'(\d+) 天', r'\1 dias'), (r'CID 空', 'CID -'), ('，', ', '), ('：', ': '), ('）', ')'), ('（', ' ('),
]
_ADV = [
    (r'dismissal|demiss', '离职日之后的请假系统不让录：和 RH 确认是否不录', 'Afastamento após a demissão: confirmar com o RH se não deve ser lançado'),
    (r'(剩|sobraram|left) 0|: 0 →', '只有旧调动记录：查这个人有没有新工号', 'Só registros antigos de transferência: verificar se há matrícula nova'),
    (r'排除紫色|excluídas as roxas|excluding purple', '有多条在职记录：手动选对的那条录入', 'Mais de um registro ativo: escolher o correto e lançar à mão'),
    (r'直接输入|digitar o CID|typing CID|não aceito', 'CID 系统里没有：和 RH 确认用哪个代码', 'CID inexistente no sistema: confirmar o código com o RH'),
    (r'重叠|overlap|Sobrep|sobrep', '和已有记录日期重叠：确认是不是重复的病假条', 'Datas sobrepostas: verificar se o atestado é duplicado'),
    (r'CID ".*"≠', '确认哪个 CID 对，需要时手动改', 'Confirmar o CID correto e corrigir se preciso'),
    (r'Confirm', '点过 Confirm：打开维护页看有没有存上，没有就重跑这一条', 'Confirm foi clicado: ver na manutenção se salvou; se não, rodar de novo'),
]


def to_pt(s):
    """中文说明尽量翻成葡语；本来就不是中文的原样返回。"""
    s = s or ''
    if re.search(r'[一-鿿]', s):
        for a, b in _PT:
            s = re.sub(a, b, s)
    return s


def advice(det):
    """人工审查页的建议 (中文, 葡语)。"""
    return next(((zh, pt) for pat, zh, pt in _ADV if re.search(pat, det or '')), ('人工查看', 'Verificar à mão'))


def _good(st, cs):
    return (cs == 'ok') if cs else st in ('ok', 'exists')


def summarize(res, chk, rows=None):
    """按状态计数（只算 rows 里的行）：ok / exists / overlap / fail / review（要人工看的）。"""
    out, keys = dict.fromkeys(('ok', 'exists', 'overlap', 'fail', 'review'), 0), set(res) | set(chk)
    for k in keys if rows is None else keys & set(rows):
        st, cs = (res.get(k) or {}).get('status'), (chk.get(k) or {}).get('st')
        if st in ST:
            out[st] += 1
        out['review'] += not _good(st, cs)
    return out


def _lab(table, code, li):
    return table.get(code, (code,) * 3)[li] if code else ''


def _sheet(wb, name, idx, head, widths):
    if name in wb.sheetnames:
        del wb[name]
    s = wb.create_sheet(name, idx)
    s.append(head)
    for x in s[1]:
        x.font, x.fill = BOLD, HEADF
    for i, w in enumerate(widths):
        s.column_dimensions[chr(65 + i)].width = w
    return s


def writeback(xlsx, text, lang='pt', out=None):
    """结果写到 Excel 副本（原文件不动）。text：一段或多段 copy(__a.json())。
    Lançamentos 末尾加结果列（非葡语界面再加 4 列葡语）；「Revisão manual」人工审查页（放最前）；「Resultado resumo」按 Lote；「Execução」明细。
    返回 (输出路径, 统计 dict)。"""
    res, chk = parse_results(text)
    li, src = LI[lang], Path(xlsx)
    out = Path(out) if out else src.with_name(src.stem + '_resultado.xlsx')
    if out.resolve() != src.resolve():
        shutil.copyfile(src, out)
    wb = openpyxl.load_workbook(out)
    ws = wb[SHEET]
    head = [str(c.value or '').strip() for c in ws[1]]
    cell = lambda r, k: ws.cell(r, head.index(k) + 1).value

    def col_of(name):
        if name not in head:
            head.append(name)
            ws.cell(1, len(head), name).font = BOLD
        return head.index(name) + 1
    oc = head.index(ORIG) + 1 if ORIG in head else None
    row_of = {int(ws.cell(i, oc).value): i for i in range(2, ws.max_row + 1) if ws.cell(i, oc).value} if oc else {k: k for k in range(2, ws.max_row + 1)}
    keys = sorted(k for k in set(res) | set(chk) if k in row_of)
    names = ['Resultado TOTVS', 'Detalhe TOTVS', 'Conferência', 'Detalhe conferência']
    cols = [col_of(n) for n in names] + ([col_of(n + ' (PT)') for n in names] if lang != 'pt' else [])
    stats, review, by_lote = {}, [], {}
    for k in keys:
        r, v, c = row_of[k], res.get(k) or {}, chk.get(k) or {}
        st, cs = v.get('status'), c.get('st')
        good = _good(st, cs)
        fill = GREEN if good else YELLOW if cs == 'diff' or (not cs and st == 'overlap') else RED
        vals = [_lab(ST, st, li), v.get('det', ''), _lab(CK, cs, li), c.get('det', '')]
        vals += [_lab(ST, st, 2), to_pt(vals[1]), _lab(CK, cs, 2), to_pt(vals[3])]
        for cc, val in zip(cols, vals):
            ws.cell(r, cc, val).fill = fill
        if v:
            stats[vals[0]] = stats.get(vals[0], 0) + 1
        bl = by_lote.setdefault(cell(r, 'Lote'), {})
        bl[st or '-'] = bl.get(st or '-', 0) + 1
        if not good:
            bl['rev'] = bl.get('rev', 0) + 1
            usec = cs and cs != 'ok' and st in ('ok', 'exists', None)
            tab, code = (CK, cs) if usec else (ST, st)
            review.append((k, r, f'{_lab(tab, code, li)} / {_lab(tab, code, 2)}', (c if usec else v)['det'], fill))

    rv = _sheet(wb, 'Revisão manual', 0, ['Linha', 'Lote', 'Matrícula', 'Colaborador', 'Data', 'Dias', 'CID', 'Resultado', 'Detalhe', 'Detalhe (PT)', '建议', 'Ação sugerida'],
                (7, 6, 10, 30, 11, 6, 7, 22, 42, 42, 30, 34))
    for k, r, lab, det, fill in review:
        d = cell(r, 'Data Afastamento')
        rv.append([k, cell(r, 'Lote'), cell(r, 'Matrícula'), cell(r, 'Colaborador'), d.strftime('%d/%m/%Y') if hasattr(d, 'strftime') else d,
                   cell(r, 'Dias'), cell(r, 'CID'), lab, det, to_pt(det), *advice(det)])
        for x in rv[rv.max_row]:
            x.fill, x.alignment = fill, Alignment(wrap_text=True, vertical='top')
    rv.freeze_panes = 'A2'

    order = ['ok', 'exists', 'overlap', 'fail', '-']
    sm = _sheet(wb, 'Resultado resumo', 1, ['Lote', 'Total'] + [f'{ST[s][0]} / {ST[s][2]}' if s in ST else '— / sem resultado' for s in order]
                + ['需人工审查 / Revisão manual'], (16,) * 8)
    tot = [0] * (len(order) + 2)
    for lote in sorted(by_lote, key=lambda x: (str(type(x)), x)):
        bl = by_lote[lote]
        line = [sum(bl.get(s, 0) for s in order)] + [bl.get(s, 0) for s in order] + [bl.get('rev', 0)]
        tot = [a + b for a, b in zip(tot, line)]
        sm.append([lote] + line)
    sm.append(['Total'] + tot)
    for x in sm[sm.max_row]:
        x.font = BOLD

    ex = wb['Execução'] if 'Execução' in wb.sheetnames else wb.create_sheet('Execução')
    ex.delete_rows(1, ex.max_row)
    ex.append(['Lote', 'Matrícula', 'Colaborador', 'Status', 'Detalhe', 'Data/hora', 'Linha', 'Conferência', 'Detalhe conferência', 'Data/hora conferência'])
    for k in keys:
        r, v, c = row_of[k], res.get(k) or {}, chk.get(k) or {}
        ex.append([cell(r, 'Lote'), cell(r, 'Matrícula'), cell(r, 'Colaborador'), _lab(ST, v.get('status'), li), v.get('det', ''), v.get('t', ''),
                   k, _lab(CK, c.get('st'), li), c.get('det', ''), c.get('t', '')])
    for i, w in enumerate(wb.worksheets):
        w.sheet_view.tabSelected = i == 0
    wb.active = 0
    wb.save(out)
    return out, stats


def split_xlsx(src, parts, outdir):
    """按 PRONTO 顺序切成几份：parts = [(名字, 条数或 None=剩余)]。每份复制原文件，只留自己的行，加「Linha original」列。
    返回 [(名字, 文件, 条数, 第一行, 最后一行)]。"""
    data, out, i = read_xlsx(src), [], 0
    for name, n in parts:
        chunk = data[i:i + n] if n else data[i:]
        i += len(chunk)
        if not chunk:
            continue
        a, b = chunk[0]['r'], chunk[-1]['r']
        p = Path(outdir) / f'{Path(src).stem}_{name}_{len(chunk)}.xlsx'
        shutil.copyfile(src, p)
        wb = openpyxl.load_workbook(p)
        for sn in set(wb.sheetnames) - {SHEET, 'Execução'}:
            del wb[sn]
        ws = wb[SHEET]
        oc, last = ws.max_column + 1, ws.max_row
        ws.cell(1, oc, ORIG)
        for r in range(2, last + 1):
            ws.cell(r, oc, r)
        if b < last:
            ws.delete_rows(b + 1, last - b)
        if a > 2:
            ws.delete_rows(2, a - 2)
        wb.save(p)
        out.append((name, p, len(chunk), a, b))
    return out
