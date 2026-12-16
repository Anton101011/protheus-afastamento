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
