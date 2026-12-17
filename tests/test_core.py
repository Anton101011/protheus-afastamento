"""假数据测试（不含任何真实员工信息）：python -m pytest tests -q"""
import json
import subprocess
import sys
from datetime import datetime
from pathlib import Path

import openpyxl
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import afast_core as core  # noqa: E402

HEAD = ['Lote', 'Matrícula', 'Colaborador', 'Tipo LG', 'Código Ausência', 'Código Verba', 'Data Afastamento', 'Dias', 'Data Fim',
        'Nº Sequência', 'CID', 'Motivo Afast. (03)', 'Status', 'Avisos', 'Linha CSV']


@pytest.fixture
def xlsx(tmp_path):
    wb = openpyxl.Workbook()
    wb.active.title = 'Resumo'
    ws = wb.create_sheet('Lançamentos')
    ws.append(HEAD)
    ws.append([1, '000101', 'FULANO A', 'x', '004', '103', datetime(2026, 11, 28), 4, datetime(2026, 12, 1), '1', 'r51', '03', 'PRONTO', None, 1])
    ws.append([1, '102', 'FULANO B', 'x', 4, '103', '20/11/2026', 5, '24/11/2026', '1', None, '03', 'PRONTO', None, 2])
    ws.append([2, '000103', 'FULANO C', 'x', '004', '103', datetime(2026, 11, 2), 1, datetime(2026, 11, 2), '1', 'B301', '03', 'ERRO', None, 3])
    ws.append([2, '000104', 'FULANO D', 'x', '004', '103', datetime(2026, 11, 3), 2, datetime(2026, 11, 4), '1', 'B301', '03', 'PRONTO', None, 4])
    ex = wb.create_sheet('Execução')
    ex.append(['Lote', 'Matrícula', 'Colaborador', 'Status', 'Detalhe', 'Data/hora'])
    p = tmp_path / 'fila.xlsx'
    wb.save(p)
    return p


def test_read(xlsx):
    d = core.read_xlsx(xlsx)
    assert [x['r'] for x in d] == [2, 3, 5]          # ERRO skipped
    assert d[0] == {'r': 2, 'lote': 1, 'reg': '000101', 'nome': 'FULANO A', 'aus': '004', 'ini': '2026-11-28', 'fim': '2026-12-01', 'dias': 4, 'cid': 'R51'}
    assert d[1]['reg'] == '000102' and d[1]['aus'] == '004' and d[1]['ini'] == '2026-11-20' and d[1]['cid'] == ''


def test_missing_column(tmp_path):
    wb = openpyxl.Workbook()
    wb.active.title = 'Lançamentos'
    wb.active.append(['Lote', 'Matrícula'])
    wb.save(tmp_path / 'x.xlsx')
    with pytest.raises(ValueError, match='CID'):
        core.read_xlsx(tmp_path / 'x.xlsx')


@pytest.mark.parametrize('lang', ['zh', 'en', 'pt'])
def test_build_script(xlsx, lang, tmp_path):
    js = core.build_script(core.read_xlsx(xlsx), lang, core.autorun_cmd('start', frm=3, limit=10))
    assert '/*__' not in js
    assert f"const LANG = '{lang}'" in js
    assert 'window.__a.start({"from": 3, "limit": 10});' in js
    f = tmp_path / 'a.js'
    f.write_text(js, encoding='utf-8')
    subprocess.run(['node', '--check', str(f)], check=True)


def test_autorun():
    assert core.autorun_cmd('check') == 'window.__a.check({});'
    assert core.autorun_cmd('start', rows=[3, 5]) == 'window.__a.start({"rows": [3, 5]});'


def test_writeback(xlsx, tmp_path):
    text = json.dumps({'tool': 'protheus-afastamento', 'v': 6,
                       'results': {'2': {'r': 2, 'status': 'ok', 'det': 'Seq 012', 't': 't1'}, '3': {'r': 3, 'status': '失败', 'det': 'boom', 't': 't2'}},
                       'check': {'3': {'st': '❌没录', 'det': 'none', 't': 't3'}, '5': {'st': 'diff', 'det': 'days', 't': 't4'}}})
    out, stats = core.writeback(xlsx, text, 'pt')
    assert out.name == 'fila_resultado.xlsx' and stats == {'✅ Lançado': 1, '❌ Falhou': 1}
    wb = openpyxl.load_workbook(out)
    ws = wb['Lançamentos']
    head = [c.value for c in ws[1]]
    assert head[-4:] == ['Resultado TOTVS', 'Detalhe TOTVS', 'Conferência', 'Detalhe conferência']
    assert ws.cell(2, len(head) - 3).value == '✅ Lançado'
    assert ws.cell(3, len(head) - 1).value == '❌ Não lançado'
    assert ws.cell(5, len(head) - 1).value == '⚠ Divergente'
    ex = [list(r) for r in wb['Execução'].iter_rows(values_only=True)]
    assert ex[0][:6] == ['Lote', 'Matrícula', 'Colaborador', 'Status', 'Detalhe', 'Data/hora']
    assert [r[6] for r in ex[1:]] == [2, 3, 5]
    assert ex[1][:6] == [1, '000101', 'FULANO A', '✅ Lançado', 'Seq 012', 't1']
    # 原文件不动 · original untouched
    assert 'Resultado TOTVS' not in [c.value for c in openpyxl.load_workbook(xlsx)['Lançamentos'][1]]
    # 再写一次不会重复加列 · idempotent
    out2, _ = core.writeback(out, text, 'zh', out)
    assert [c.value for c in openpyxl.load_workbook(out2)['Lançamentos'][1]].count('Resultado TOTVS') == 1


def test_bad_json(xlsx):
    with pytest.raises(Exception):
        core.writeback(xlsx, 'hello', 'zh')


def test_split_and_writeback(xlsx, tmp_path):
    parts = core.split_xlsx(xlsx, [('A', 1), ('B', None)], tmp_path)
    assert [(n, k, a, b) for n, _, k, a, b in parts] == [('A', 1, 2, 2), ('B', 2, 3, 5)]
    pb = parts[1][1]
    d = core.read_xlsx(pb)
    assert [x['r'] for x in d] == [3, 5] and d[1]['reg'] == '000104'      # 原总表行号
    assert openpyxl.load_workbook(pb).sheetnames == ['Lançamentos', 'Execução']
    text = json.dumps({'results': {'5': {'status': 'ok', 'det': 'd5', 't': ''}, '2': {'status': 'ok', 'det': 'not mine', 't': ''}}})
    out, stats = core.writeback(pb, text, 'zh')
    ws = openpyxl.load_workbook(out)['Lançamentos']
    head = [c.value for c in ws[1]]
    assert ws.cell(4, head.index('Resultado TOTVS') + 1).value == '✅ 成功'    # 第 5 行在拆分文件里是第 4 行
    assert stats == {'✅ 成功': 1}


def test_overlap_label(xlsx):
    text = json.dumps({'results': {'2': {'status': 'overlap', 'det': 'Seq 001', 't': ''}}})
    out, stats = core.writeback(xlsx, text, 'en')
    assert stats == {'⚠ Overlap': 1}
    ws = openpyxl.load_workbook(out)['Lançamentos']
    head = [c.value for c in ws[1]]
    assert ws.cell(2, head.index('Resultado TOTVS') + 1).fill.fgColor.rgb.endswith('FFF2CC')


# ---------- v7 ----------
def _rec(r, reg):
    return {'r': r, 'lote': 1, 'reg': reg, 'nome': 'X', 'aus': '004', 'ini': '2026-11-01', 'fim': '2026-11-01', 'dias': 1, 'cid': ''}


def test_split_parts_keeps_person_together():
    regs = ['000001', '000002', '000002', '000002', '000003', '000004', '000004', '000005']
    d = [_rec(i + 2, g) for i, g in enumerate(regs)]
    parts = core.split_parts(d, 3)
    assert sum(len(p) for p in parts) == len(d) and [x for p in parts for x in p] == d     # 不丢不重、顺序不变
    for a, b in zip(parts, parts[1:]):
        assert a[-1]['reg'] != b[0]['reg']                                                 # 同一个人不拆开
    assert core.split_parts(d, 1) == [d] and len(core.split_parts(d, 99)) <= len(d)
    assert core.split_parts([_rec(2, '1'), _rec(3, '1'), _rec(4, '1')], 2) == [[_rec(2, '1'), _rec(3, '1'), _rec(4, '1')]]


def test_build_script_ns(xlsx, tmp_path):
    d = core.read_xlsx(xlsx)
    js = core.build_script(d, 'zh', '', ns='_w2')
    assert "const NS = '_w2'" in js and '/*__NS__*/' not in js
    assert "const NS = ''" in core.build_script(d, 'zh')
    with pytest.raises(AssertionError):
        core.build_script(d, 'zh', '', ns="x'; alert(1)//")
    f = tmp_path / 'a.js'
    f.write_text(js, encoding='utf-8')
    subprocess.run(['node', '--check', str(f)], check=True)


def test_parse_merge_and_stale_check():
    a = json.dumps({'results': {'2': {'status': 'fail', 'det': 'x', 't': '16/12/2026, 10:00:00'}},
                    'check': {'2': {'st': 'missing', 'det': 'none', 't': '16/12/2026, 11:00:00'}}})
    b = json.dumps({'results': {'2': {'status': 'ok', 'det': 'y', 't': '16/12/2026, 12:00:00'}, '3': {'status': 'ok', 'det': 'z', 't': ''}},
                    'check': {'3': {'st': 'ok', 'det': 'fine', 't': '16/12/2026, 13:00:00'}}})
    res, chk = core.parse_results([a, b])
    assert res[2]['status'] == 'ok' and 2 not in chk          # 核对之后重跑成功 → 旧核对作废
    assert chk[3]['st'] == 'ok'
    res, chk = core.parse_results(a)
    assert chk[2]['st'] == 'missing'                          # 核对更晚 → 保留


def test_to_pt_and_advice():
    assert core.to_pt('系统已有 004 11/28/2026（Sequence 036），没新增') == 'Já existia no sistema: 004 11/28/2026 (Sequence 036), nada incluído'
    assert core.to_pt('Seq 001, 11/21/2026, 2 天 → 11/22/2026') == 'Seq 001, 11/21/2026, 2 dias → 11/22/2026'
    assert core.to_pt('already English') == 'already English'
    assert 'RH' in core.advice('CID U109 直接输入也没成功')[0]
    assert 'demissão' in core.advice('Unable to register leave with date later than employee dismissal')[1]


def test_writeback_v7_sheets(xlsx):
    t1 = json.dumps({'results': {'2': {'status': 'ok', 'det': 'Seq 001, 11/28/2026, 4 天 → 12/01/2026', 't': ''}}})
    t2 = json.dumps({'results': {'3': {'status': 'overlap', 'det': '和已有记录 Seq 001（004 11/20/2026~11/21/2026）日期重叠，没新增', 't': ''},
                                 '5': {'status': 'fail', 'det': 'CID B301 直接输入也没成功: ', 't': ''}}})
    out, stats = core.writeback(xlsx, [t1, t2], 'zh')
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames[:2] == ['Revisão manual', 'Resultado resumo']
    ws = wb['Lançamentos']; head = [c.value for c in ws[1]]
    assert ws.cell(2, head.index('Resultado TOTVS (PT)') + 1).value == '✅ Lançado'
    assert ws.cell(2, head.index('Detalhe TOTVS (PT)') + 1).value == 'Seq 001, 11/28/2026, 4 dias → 12/01/2026'
    rv = list(wb['Revisão manual'].iter_rows(min_row=2, values_only=True))
    assert [r[0] for r in rv] == [3, 5]
    assert 'Sobrepõe' in rv[0][9] and 'RH' in rv[1][10]
    sm = list(wb['Resultado resumo'].iter_rows(values_only=True))
    assert sm[-1] == ('Total', 3, 1, 0, 1, 1, 0, 2)
    # 葡语界面不重复加葡语列
    out2, _ = core.writeback(xlsx, [t1, t2], 'pt', xlsx.with_name('pt.xlsx'))
    assert not any(str(c.value).endswith('(PT)') for c in openpyxl.load_workbook(out2)['Lançamentos'][1])


def test_summarize():
    res = {2: {'status': 'ok'}, 3: {'status': 'fail'}, 4: {'status': 'exists'}, 5: {'status': 'overlap'}}
    chk = {4: {'st': 'diff'}, 6: {'st': 'ok'}}
    assert core.summarize(res, chk) == {'ok': 1, 'exists': 1, 'overlap': 1, 'fail': 1, 'review': 3}
    assert core.summarize(res, chk, rows={2, 3}) == {'ok': 1, 'exists': 0, 'overlap': 0, 'fail': 1, 'review': 1}
