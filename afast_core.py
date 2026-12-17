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
SHEET = 'Lançamentos'
ORIG = 'Linha original'
COLS = ['Lote', 'Matrícula', 'Colaborador', 'Código Ausência', 'Data Afastamento', 'Dias', 'Data Fim', 'CID', 'Status']

# 状态码 → 三语文字（和 afast_template.js 里的 ST / CK 一致）
ST = {'ok': ('✅ 成功', '✅ Done', '✅ Lançado'), 'exists': ('➖ 已存在', '➖ Already there', '➖ Já existia'),
      'overlap': ('⚠ 日期重叠', '⚠ Overlap', '⚠ Sobreposto'), 'fail': ('❌ 失败', '❌ Failed', '❌ Falhou')}
CK = {'ok': ('✅ 已录', '✅ Recorded', '✅ Lançado'), 'missing': ('❌ 没录', '❌ Missing', '❌ Não lançado'), 'diff': ('⚠ 不一致', '⚠ Mismatch', '⚠ Divergente'),
      'notfound': ('❓ 查不到', '❓ Not found', '❓ Não encontrado'), 'error': ('❓ 出错', '❓ Error', '❓ Erro')}
OLD = {'成功': 'ok', '已存在': 'exists', '失败': 'fail', '✅已录': 'ok', '❌没录': 'missing', '⚠不一致': 'diff', '❓查不到': 'notfound', '❓出错': 'error'}
LI = {'zh': 0, 'en': 1, 'pt': 2}
GREEN, RED, YELLOW = (PatternFill('solid', fgColor=c) for c in ('D7F2DC', 'FFD7DC', 'FFF2CC'))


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
    miss = [k for k in COLS if k not in head]
    if miss:
        raise ValueError('missing columns: ' + ', '.join(miss))
    ix = {k: head.index(k) for k in COLS}
    orig = head.index(ORIG) if ORIG in head else None   # 拆分后的文件：行号用原总表的行号
    data = []
    for r, row in enumerate(rows, start=2):
        if str(row[ix['Status']] or '').strip() != 'PRONTO':
            continue
        data.append({
            'r': int(row[orig]) if orig is not None else r, 'lote': row[ix['Lote']], 'reg': str(row[ix['Matrícula']]).strip().zfill(6),
            'nome': str(row[ix['Colaborador']] or '').strip(), 'aus': str(row[ix['Código Ausência']]).strip().zfill(3),
            'ini': iso(row[ix['Data Afastamento']]), 'fim': iso(row[ix['Data Fim']]), 'dias': int(row[ix['Dias']]),
            'cid': str(row[ix['CID']] or '').strip().upper(),
        })
    wb.close()
    return data


def build_script(data, lang='zh', autorun='', ns=''):
    """模板 + 数据 + 语言 + 自动运行命令 → 控制台脚本文本。
    ns：存储名后缀（多窗口同时跑时每个窗口一个，例如 '_w2'），结果互不覆盖。"""
    tpl = (HERE / 'afast_template.js').read_text(encoding='utf-8')
    for tok in ('/*__DATA__*/[]', '/*__LANG__*/zh', '/*__AUTORUN__*/', "'/*__NS__*/'"):
        assert tok in tpl, tok
    assert re.fullmatch(r'[\w-]*', ns), ns
    return (tpl.replace('/*__DATA__*/[]', json.dumps(data, ensure_ascii=False, separators=(',', ':')))
            .replace('/*__LANG__*/zh', lang).replace("'/*__NS__*/'", f"'{ns}'").replace('/*__AUTORUN__*/', autorun))


def split_parts(data, n):
    """把记录分成 n 份（尽量一样多），同一个工号不会被拆到两份（两个窗口不会同时改同一个人）。"""
    n = max(1, min(n, len(data)))
    cuts = [0]
    for k in range(1, n):
        i = max(round(len(data) * k / n), cuts[-1] + 1)
        while i < len(data) and data[i]['reg'] == data[i - 1]['reg']:
            i += 1
        cuts.append(min(i, len(data)))
    cuts.append(len(data))
    return [data[a:b] for a, b in zip(cuts, cuts[1:]) if b > a]


def autorun_cmd(mode, rows=None, lote=None, frm=None, to=None, limit=None, all=False):
    """mode = 'start' | 'check'；返回粘贴后自动执行的那一行。
    all=True（只对 check）：核对全部记录，不只是这个浏览器里录过的（新窗口 / 新电脑也能核对）。"""
    opt = {k: v for k, v in (('rows', rows), ('lote', lote), ('from', frm), ('to', to), ('limit', limit), ('all', all)) if v}
    return f'window.__a.{mode}({json.dumps(opt)});'


def _when(t):
    try:
        return datetime.strptime(t, '%d/%m/%Y, %H:%M:%S')
    except (TypeError, ValueError):
        return datetime.min


def parse_results(text):
    """解析 copy(__a.json()) 的内容 → (results, check)，键为 Excel 行号 int，状态转成状态码。
    text 可以是一段，也可以是多段（多个窗口各自导出的）组成的 list，按顺序合并。
    某行核对之后又重跑过（录入时间更晚）→ 那次核对已过时，丢掉。"""
    res, chk = {}, {}
    for one in ([text] if isinstance(text, str) else text):
        obj = json.loads(one.strip().strip("'"))
        if not isinstance(obj, dict) or 'results' not in obj:
            raise ValueError('not __a.json() output')
        res.update({int(k): dict(v, status=OLD.get(v.get('status'), v.get('status'))) for k, v in obj['results'].items()})
        chk.update({int(k): dict(v, st=OLD.get(v.get('st'), v.get('st'))) for k, v in (obj.get('check') or {}).items()})
    chk = {k: v for k, v in chk.items() if not (k in res and _when(res[k].get('t')) > _when(v.get('t')))}
    return res, chk


# 脚本中文说明 → 葡语（反写时多给一列葡语，给巴西同事看）
_PT = [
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


def to_pt(s):
    """中文说明尽量翻成葡语；本来就不是中文的原样返回。"""
    s = s or ''
    if not re.search(r'[\u4e00-\u9fff]', s):
        return s
    for a, b in _PT:
        s = re.sub(a, b, s)
    return s


def advice(det):
    """人工审查页的建议（中文 · 葡语）。"""
    d = det or ''
    for pat, zh, pt in [
        (r'dismissal|demiss', '离职日之后的请假系统不让录：和 RH 确认是否不录', 'Afastamento após a demissão: confirmar com o RH se não deve ser lançado'),
        (r'(剩|sobraram|left) 0|: 0 →', '只有旧调动记录：查这个人有没有新工号', 'Só registros antigos de transferência: verificar se há matrícula nova'),
        (r'排除紫色|excluídas as roxas|excluding purple', '有多条在职记录：手动选对的那条录入', 'Mais de um registro ativo: escolher o correto e lançar à mão'),
        (r'直接输入|digitar o CID|typing CID|não aceito', 'CID 系统里没有：和 RH 确认用哪个代码', 'CID inexistente no sistema: confirmar o código com o RH'),
        (r'重叠|overlap|Sobrep|sobrep', '和已有记录日期重叠：确认是不是重复的病假条', 'Datas sobrepostas: verificar se o atestado é duplicado'),
        (r'CID ".*"≠', '确认哪个 CID 对，需要时手动改', 'Confirmar o CID correto e corrigir se preciso'),
        (r'Confirm', '点过 Confirm：打开维护页看有没有存上，没有就重跑这一条', 'Confirm foi clicado: ver na manutenção se salvou; se não, rodar de novo'),
    ]:
        if re.search(pat, d):
            return zh, pt
    return '人工查看', 'Verificar à mão'


def summarize(res, chk, rows=None):
    """按状态计数（只算 rows 里的行）：ok / exists / overlap / fail / review（要人工看的，规则和写回时的「Revisão manual」一样）。"""
    out = {'ok': 0, 'exists': 0, 'overlap': 0, 'fail': 0, 'review': 0}
    for k in (set(res) | set(chk)):
        if rows is not None and k not in rows:
            continue
        st, cs = (res.get(k) or {}).get('status'), (chk.get(k) or {}).get('st')
        if st in out:
            out[st] += 1
        if not ((cs == 'ok') if cs else st in ('ok', 'exists')):
            out['review'] += 1
    return out


def _lab(table, code, li):
    return table.get(code, (code,) * 3)[li] if code else ''


def writeback(xlsx, text, lang='pt', out=None):
    """把结果写到 Excel 副本（原文件不动）。text：一段或多段（多个窗口）copy(__a.json()) 的内容。
    - 「Lançamentos」页：末尾加 Resultado TOTVS / Detalhe TOTVS / Conferência / Detalhe conferência，按结果上色；
      界面语言不是葡语时，再加 4 列葡语（给巴西同事看）
    - 「Revisão manual」页（放最前）：要人工看的记录 + 原因 + 建议（中文 · 葡语）
    - 「Resultado resumo」页：按 Lote 统计
    - 「Execução」页：每条处理过的记录一行
    返回 (输出路径, 统计 dict)。"""
    res, chk = parse_results(text)
    li = LI[lang]
    src = Path(xlsx)
    out = Path(out) if out else src.with_name(src.stem + '_resultado.xlsx')
    if out.resolve() != src.resolve():
        shutil.copyfile(src, out)
    wb = openpyxl.load_workbook(out)
    ws = wb[SHEET]
    head = [str(c.value or '').strip() for c in ws[1]]
    ix = {k: head.index(k) + 1 for k in ('Lote', 'Matrícula', 'Colaborador', 'Data Afastamento', 'Dias', 'CID')}

    def col_of(name):
        if name in head:
            return head.index(name) + 1
        head.append(name)
        ws.cell(1, len(head), name).font = Font(bold=True)
        return len(head)
    oc = head.index(ORIG) + 1 if ORIG in head else None
    row_of = {int(ws.cell(i, oc).value): i for i in range(2, ws.max_row + 1) if ws.cell(i, oc).value} if oc else None
    keys = sorted(k for k in set(res) | set(chk) if (row_of is None and 2 <= k <= ws.max_row) or (row_of and k in row_of))
    names = ['Resultado TOTVS', 'Detalhe TOTVS', 'Conferência', 'Detalhe conferência']
    cols = [col_of(n) for n in names]
    pcols = [col_of(n + ' (PT)') for n in names] if lang != 'pt' else []
    stats, review, by_lote = {}, [], {}
    for k in keys:
        r = row_of[k] if row_of else k
        v, c = res.get(k), chk.get(k)
        st, cs = v and v['status'], c and c['st']
        good = (cs == 'ok') if c else st in ('ok', 'exists')
        fill = GREEN if good else (YELLOW if cs == 'diff' or (not c and st == 'overlap') else RED)
        vals = [_lab(ST, st, li), (v or {}).get('det', ''), _lab(CK, cs, li), (c or {}).get('det', '')]
        pvals = [_lab(ST, st, 2), to_pt(vals[1]), _lab(CK, cs, 2), to_pt(vals[3])]
        for cc, val in list(zip(cols, vals)) + list(zip(pcols, pvals)):
            ws.cell(r, cc, val).fill = fill
        if v:
            stats[vals[0]] = stats.get(vals[0], 0) + 1
        lote = ws.cell(r, ix['Lote']).value
        bl = by_lote.setdefault(lote, {})
        bl[st or '-'] = bl.get(st or '-', 0) + 1
        if not good:
            bl['rev'] = bl.get('rev', 0) + 1
            usec = c and cs != 'ok' and st in ('ok', 'exists', None)
            det = (c if usec else v)['det']
            review.append((k, r, f"{_lab(CK, cs, li) if usec else _lab(ST, st, li)} / {_lab(CK, cs, 2) if usec else _lab(ST, st, 2)}", det, fill))

    B, HF = Font(bold=True), PatternFill('solid', fgColor='DDE7F7')
    for name in ('Revisão manual', 'Resultado resumo'):
        if name in wb.sheetnames:
            del wb[name]
    rv = wb.create_sheet('Revisão manual', 0)
    rv.append(['Linha', 'Lote', 'Matrícula', 'Colaborador', 'Data', 'Dias', 'CID', 'Resultado', 'Detalhe', 'Detalhe (PT)', '建议', 'Ação sugerida'])
    for x in rv[1]:
        x.font, x.fill = B, HF
    for k, r, lab, det, fill in review:
        d = ws.cell(r, ix['Data Afastamento']).value
        zh, pt = advice(det)
        rv.append([k, ws.cell(r, ix['Lote']).value, ws.cell(r, ix['Matrícula']).value, ws.cell(r, ix['Colaborador']).value,
                   d.strftime('%d/%m/%Y') if hasattr(d, 'strftime') else d, ws.cell(r, ix['Dias']).value, ws.cell(r, ix['CID']).value,
                   lab, det, to_pt(det), zh, pt])
        for x in rv[rv.max_row]:
            x.fill, x.alignment = fill, Alignment(wrap_text=True, vertical='top')
    for col, w in zip('ABCDEFGHIJKL', (7, 6, 10, 30, 11, 6, 7, 22, 42, 42, 30, 34)):
        rv.column_dimensions[col].width = w
    rv.freeze_panes = 'A2'

    sm = wb.create_sheet('Resultado resumo', 1)
    order = ['ok', 'exists', 'overlap', 'fail', '-']
    sm.append(['Lote', 'Total'] + [f'{ST[s][0]} / {ST[s][2]}' if s in ST else '— / sem resultado' for s in order] + ['需人工审查 / Revisão manual'])
    for x in sm[1]:
        x.font, x.fill = B, HF
    tot = [0] * (len(order) + 2)
    for lote in sorted(by_lote, key=lambda x: (str(type(x)), x)):
        bl = by_lote[lote]
        line = [sum(bl.get(s, 0) for s in order)] + [bl.get(s, 0) for s in order] + [bl.get('rev', 0)]
        tot = [a + b for a, b in zip(tot, line)]
        sm.append([lote] + line)
    sm.append(['Total'] + tot)
    for x in sm[sm.max_row]:
        x.font = B
    for col in 'ABCDEFGH':
        sm.column_dimensions[col].width = 16

    ex = wb['Execução'] if 'Execução' in wb.sheetnames else wb.create_sheet('Execução')
    ex.delete_rows(1, ex.max_row)
    ex.append(['Lote', 'Matrícula', 'Colaborador', 'Status', 'Detalhe', 'Data/hora', 'Linha', 'Conferência', 'Detalhe conferência', 'Data/hora conferência'])
    for k in keys:
        r = row_of[k] if row_of else k
        v, c = res.get(k) or {}, chk.get(k) or {}
        ex.append([ws.cell(r, ix['Lote']).value, ws.cell(r, ix['Matrícula']).value, ws.cell(r, ix['Colaborador']).value,
                   _lab(ST, v.get('status'), li), v.get('det', ''), v.get('t', ''), k, _lab(CK, c.get('st'), li), c.get('det', ''), c.get('t', '')])
    for w in wb.worksheets:
        w.sheet_view.tabSelected = False
    wb.active = 0
    wb.worksheets[0].sheet_view.tabSelected = True
    wb.save(out)
    return out, stats


def split_xlsx(src, parts, outdir):
    """按 PRONTO 记录顺序切成几份：parts = [(名字, 条数或 None=剩余), …]。
    每份复制原文件（保留格式），「Lançamentos」只留自己的行，末尾加「Linha original」列（原总表行号）。
    返回 [(名字, 文件, 条数, 第一行, 最后一行)]。"""
    data = read_xlsx(src)
    out, i = [], 0
    for name, n in parts:
        chunk = data[i:i + n] if n else data[i:]
        i += len(chunk)
        if not chunk:
            continue
        a, b = chunk[0]['r'], chunk[-1]['r']
        p = Path(outdir) / f'{Path(src).stem}_{name}_{len(chunk)}.xlsx'
        shutil.copyfile(src, p)
        wb = openpyxl.load_workbook(p)
        for sn in wb.sheetnames:
            if sn not in (SHEET, 'Execução'):
                del wb[sn]
        ws = wb[SHEET]
        oc = ws.max_column + 1
        ws.cell(1, oc, ORIG)
        for r in range(2, ws.max_row + 1):
            ws.cell(r, oc, r)
        last = ws.max_row
        if b < last:
            ws.delete_rows(b + 1, last - b)
        if a > 2:
            ws.delete_rows(2, a - 2)
        wb.save(p)
        out.append((name, p, len(chunk), a, b))
    return out


if __name__ == '__main__':   # python afast_core.py <xlsx> <out.js> [zh|en|pt]
    d = read_xlsx(sys.argv[1])
    Path(sys.argv[2]).write_text(build_script(d, sys.argv[3] if len(sys.argv) > 3 else 'zh'), encoding='utf-8')
    print(len(d), sys.argv[2])
