"""AI 助手：切片、检索、行明细、两类接口（本地假服务器，不联网）、key 加密。"""
import json
import sys
import threading
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import ai  # noqa: E402


def test_chunks():
    cs = ai.chunks('# T\nintro\n## A\n' + 'x' * 900 + '\n\n' + 'y' * 300 + '\n## B\nb text')
    assert any(c.startswith('## A') for c in cs) and any('b text' in c for c in cs)
    assert all(len(c) <= 820 for c in cs)


@pytest.fixture(scope='module')
def idx():
    return ai.Index(ai.chunks(ai.KB.read_text(encoding='utf-8')))


@pytest.mark.parametrize('q, word', [('日期重叠怎么办', '重叠'), ('o que fazer quando aparece sobreposto?', 'obrep'),
                                     ('window minimized, does it keep running?', 'inimi'), ('断线了怎么办', '断线'),
                                     ('CID U10.9 不在系统里', 'CID')])
def test_search(idx, q, word):
    assert word in idx.search(q, k=1)[0]


def test_row_context():
    data = [{'r': 288, 'lote': 3, 'reg': '035000', 'nome': 'FULANA', 'aus': '004', 'ini': '2026-12-01', 'fim': '2026-12-02', 'dias': 2, 'cid': 'U109'}]
    res = {288: {'status': 'fail', 'det': 'CID U109 直接输入也没成功'}}
    for q in ('第288行为啥失败', 'why did row 288 fail', 'linha 288?', '035000 怎么了'):
        c = ai.row_context(q, res, {}, data)
        assert '288' in c and 'U109' in c and 'fail' in c
    assert ai.row_context('你好', res, {}, data) == ''


class Fake(BaseHTTPRequestHandler):
    seen = []
    status = 200

    def do_POST(self):
        body = json.loads(self.rfile.read(int(self.headers['content-length'])))
        Fake.seen.append((self.path, {k.lower(): v for k, v in self.headers.items()}, body))
        if Fake.status != 200:
            out = {'type': 'error', 'error': {'type': 'authentication_error', 'message': 'invalid x-api-key'}} if 'messages' in self.path and 'chat' not in self.path \
                else {'error': {'message': 'Incorrect API key'}}
        elif self.path.endswith('/chat/completions'):
            out = {'choices': [{'message': {'role': 'assistant', 'content': 'oa answer'}}]}
        else:
            out = {'id': 'msg_1', 'type': 'message', 'role': 'assistant', 'model': body['model'], 'stop_reason': 'end_turn', 'stop_sequence': None,
                   'content': [{'type': 'text', 'text': 'claude answer'}], 'usage': {'input_tokens': 1, 'output_tokens': 1}}
        raw = json.dumps(out).encode()
        self.send_response(Fake.status)
        self.send_header('content-type', 'application/json')
        self.send_header('content-length', str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)

    def log_message(self, *a):
        pass


@pytest.fixture
def server():
    s = HTTPServer(('127.0.0.1', 0), Fake)
    threading.Thread(target=s.serve_forever, daemon=True).start()
    Fake.seen, Fake.status = [], 200
    yield f'http://127.0.0.1:{s.server_port}'
    s.shutdown()


def test_anthropic(server):
    cfg = {'provider': 'Anthropic (Claude)', 'base_url': server, 'model': 'claude-opus-5-5', 'key': 'k1'}
    assert ai.ask(cfg, 'q?', 'CTX', 'zh') == 'claude answer'
    path, h, body = Fake.seen[-1]
    assert path.startswith('/v1/messages') and 'k1' in (h.get('x-api-key', '') + h.get('authorization', '')) and 'server-side-fallback-2026-07-01' in h['anthropic-beta']
    assert body['model'] == 'claude-opus-5-5' and body['fallbacks'] == 'default' and 'CTX' in body['messages'][-1]['content']
    assert '中文' in body['system']


def test_openai_compatible(server):
    cfg = {'provider': 'DeepSeek', 'base_url': server + '/v1', 'model': 'deepseek-chat', 'key': 'k2'}
    assert ai.ask(cfg, 'pergunta', 'CTX', 'pt', history=[('q0', 'a0')]) == 'oa answer'
    path, h, body = Fake.seen[-1]
    assert path == '/v1/chat/completions' and h['authorization'] == 'Bearer k2'
    assert body['model'] == 'deepseek-chat' and body['messages'][0]['role'] == 'system' and 'português' in body['messages'][0]['content']
    assert [m['content'] for m in body['messages'][1:3]] == ['q0', 'a0']


@pytest.mark.parametrize('prov', ['Anthropic (Claude)', 'OpenAI'])
def test_bad_key(server, prov):
    Fake.status = 401
    with pytest.raises(ai.AIError):
        ai.ask({'provider': prov, 'base_url': server + ('' if prov.startswith('A') else '/v1'), 'model': 'm', 'key': 'bad'}, 'q', '', 'en')


def test_no_key():
    with pytest.raises(ai.AIError):
        ai.ask({'provider': 'OpenAI', 'key': ''}, 'q', '', 'zh')


def test_dpapi():
    s = ai.protect('sk-secret-1')
    assert 'sk-secret' not in s and ai.unprotect(s) == 'sk-secret-1' and ai.unprotect('') == ''
