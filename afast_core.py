"""核心逻辑 · Core · Núcleo：读 Excel → 生成控制台脚本；把浏览器结果写回 Excel 副本。"""
import json
import shutil
import sys
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import PatternFill

HERE = Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent))
SHEET = 'Lançamentos'
COLS = ['Lote', 'Matrícula', 'Colaborador', 'Código Ausência', 'Data Afastamento', 'Dias', 'Data Fim', 'CID', 'Status']

# 状态码 → 三语文字（和 afast_template.js 里的 ST / CK 一致）
ST = {'ok': ('✅ 成功', '✅ Done', '✅ Lançado'), 'exists': ('➖ 已存在', '➖ Already there', '➖ Já existia'), 'fail': ('❌ 失败', '❌ Failed', '❌ Falhou')}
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
    data = []
    for r, row in enumerate(rows, start=2):
        if str(row[ix['Status']] or '').strip() != 'PRONTO':
            continue
        data.append({
            'r': r, 'lote': row[ix['Lote']], 'reg': str(row[ix['Matrícula']]).strip().zfill(6),
            'nome': str(row[ix['Colaborador']] or '').strip(), 'aus': str(row[ix['Código Ausência']]).strip().zfill(3),
            'ini': iso(row[ix['Data Afastamento']]), 'fim': iso(row[ix['Data Fim']]), 'dias': int(row[ix['Dias']]),
            'cid': str(row[ix['CID']] or '').strip().upper(),
        })
    wb.close()
    return data


def build_script(data, lang='zh', autorun=''):
    """模板 + 数据 + 语言 + 自动运行命令 → 控制台脚本文本。"""
    tpl = (HERE / 'afast_template.js').read_text(encoding='utf-8')
    for tok in ('/*__DATA__*/[]', '/*__LANG__*/zh', '/*__AUTORUN__*/'):
        assert tok in tpl, tok
    return (tpl.replace('/*__DATA__*/[]', json.dumps(data, ensure_ascii=False, separators=(',', ':')))
            .replace('/*__LANG__*/zh', lang).replace('/*__AUTORUN__*/', autorun))


def autorun_cmd(mode, rows=None, lote=None, frm=None, to=None, limit=None):
    """mode = 'start' | 'check'；返回粘贴后自动执行的那一行。"""
    opt = {k: v for k, v in (('rows', rows), ('lote', lote), ('from', frm), ('to', to), ('limit', limit)) if v}
    return f'window.__a.{mode}({json.dumps(opt)});'


def parse_results(text):
    """解析 copy(__a.json()) 的内容 → (results, check)，键为 Excel 行号 int，状态转成状态码。"""
    obj = json.loads(text.strip())
    if not isinstance(obj, dict) or 'results' not in obj:
        raise ValueError('not __a.json() output')
    res = {int(k): dict(v, status=OLD.get(v.get('status'), v.get('status'))) for k, v in obj['results'].items()}
    chk = {int(k): dict(v, st=OLD.get(v.get('st'), v.get('st'))) for k, v in (obj.get('check') or {}).items()}
    return res, chk


def writeback(xlsx, text, lang='pt', out=None):
    """把结果写到 Excel 副本（原文件不动）：
    - 「Execução」页：每条处理过的记录一行（Lote/Matrícula/Colaborador/Status/Detalhe/Data/hora + Linha/Conferência…）
    - 「Lançamentos」页：末尾加两列 Resultado TOTVS / Conferência，并按结果上色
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
    ix = {k: head.index(k) + 1 for k in ('Lote', 'Matrícula', 'Colaborador')}

    def col_of(name):
        if name in head:
            return head.index(name) + 1
        head.append(name)
        ws.cell(1, len(head), name)
        return len(head)
    c_res, c_det, c_chk, c_cdet = (col_of(n) for n in ('Resultado TOTVS', 'Detalhe TOTVS', 'Conferência', 'Detalhe conferência'))
    stats = {}
    for r in sorted(set(res) | set(chk)):
        v, c = res.get(r), chk.get(r)
        if v:
            lab = ST.get(v['status'], (v['status'],) * 3)[li]
            ws.cell(r, c_res, lab)
            ws.cell(r, c_det, v.get('det', ''))
            stats[lab] = stats.get(lab, 0) + 1
        if c:
            ws.cell(r, c_chk, CK.get(c['st'], (c['st'],) * 3)[li])
            ws.cell(r, c_cdet, c.get('det', ''))
        good = (c['st'] == 'ok') if c else (v and v['status'] in ('ok', 'exists'))
        fill = GREEN if good else (YELLOW if c and c['st'] == 'diff' else RED)
        for k in (c_res, c_det, c_chk, c_cdet):
            ws.cell(r, k).fill = fill

    ex = wb['Execução'] if 'Execução' in wb.sheetnames else wb.create_sheet('Execução')
    ex.delete_rows(1, ex.max_row)
    ex.append(['Lote', 'Matrícula', 'Colaborador', 'Status', 'Detalhe', 'Data/hora', 'Linha', 'Conferência', 'Detalhe conferência', 'Data/hora conferência'])
    for r in sorted(set(res) | set(chk)):
        v, c = res.get(r) or {}, chk.get(r) or {}
        ex.append([ws.cell(r, ix['Lote']).value, ws.cell(r, ix['Matrícula']).value, ws.cell(r, ix['Colaborador']).value,
                   ST.get(v.get('status'), ('',) * 3)[li] if v else '', v.get('det', ''), v.get('t', ''), r,
                   CK.get(c.get('st'), ('',) * 3)[li] if c else '', c.get('det', ''), c.get('t', '')])
    wb.save(out)
    return out, stats


if __name__ == '__main__':   # python afast_core.py <xlsx> <out.js> [zh|en|pt]
    d = read_xlsx(sys.argv[1])
    Path(sys.argv[2]).write_text(build_script(d, sys.argv[3] if len(sys.argv) > 3 else 'zh'), encoding='utf-8')
    print(len(d), sys.argv[2])
