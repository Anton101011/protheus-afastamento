"""AI 助手：知识库切片 + 本地 BM25 检索 + 行明细 → 问所选服务商（Anthropic SDK / OpenAI 兼容接口）。key 用 Windows DPAPI 加密存本机。"""
import base64
import ctypes
import json
import math
import re
import sys
import unicodedata
import urllib.error
import urllib.request
from ctypes import wintypes
from pathlib import Path

KB = Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent)) / 'kb' / 'kb.md'
# 名字 → (接口, base URL, 默认模型)；模型名在设置里可改
PROVIDERS = {
    'Anthropic (Claude)': ('anthropic', '', 'claude-opus-5-5'),
    'OpenAI': ('openai', 'https://api.openai.com/v1', 'gpt-5'),
    'DeepSeek': ('openai', 'https://api.deepseek.com/v1', 'deepseek-chat'),
    '通义千问 Qwen': ('openai', 'https://dashscope.aliyuncs.com/compatible-mode/v1', 'qwen-plus'),
    'Kimi (Moonshot)': ('openai', 'https://api.moonshot.cn/v1', 'kimi-latest'),
    '智谱 GLM': ('openai', 'https://open.bigmodel.cn/api/paas/v4', 'glm-4-plus'),
    'Google Gemini': ('openai', 'https://generativelanguage.googleapis.com/v1beta/openai', 'gemini-2.5-flash'),
    'OpenAI 兼容（自定义）': ('openai', '', ''),
}
STOP = set('的了吗呢吧啊么怎办什为何这那是在我你他请能会要')   # 虚词：不参与检索
LANG_NAME = {'zh': '简体中文', 'en': 'English', 'pt': 'português do Brasil'}


class AIError(Exception):
    pass


# ---------- 切片 + 检索 ----------
def chunks(text, size=800):
    """按 ## 标题切；一段太长再按空行切，每片 ≤ size 字（带上标题）。"""
    out = []
    for sec in re.split(r'\n(?=## )', text):
        head = sec.split('\n', 1)[0] if sec.startswith('## ') else ''
        cur = ''
        for para in re.split(r'\n\s*\n', sec):
            for i in range(0, len(para), size - 20):
                piece = para[i:i + size - 20]
                if cur and len(cur) + len(piece) > size:
                    out.append(cur)
                    cur = head + '\n' if head and not piece.startswith(head) else ''
                cur += piece + '\n'
        if cur.strip():
            out.append(cur.strip())
    return out


def tokens(s):
    """拉丁词：小写去重音、取前 6 字母（sobreposto ≈ sobreposição）；中文：二元组（单字太常见，会把「怎么办」这类虚词算进去）。"""
    s = unicodedata.normalize('NFKD', s.lower())
    s = ''.join(c for c in s if not unicodedata.combining(c))
    out = [w[:6] for w in re.findall(r'[a-z0-9]+(?:\.[0-9]+)?', s)]
    for run in re.findall(r'[一-鿿]+', s):
        out += [g for g in (run[i:i + 2] for i in range(len(run) - 1)) if not set(g) & STOP] or [run]
    return out


class Index:
    """BM25（k1=1.5, b=0.75）。"""
    def __init__(self, docs):
        self.docs = docs
        self.tf = [{} for _ in docs]
        for d, tf in zip(docs, self.tf):
            for t in tokens(d):
                tf[t] = tf.get(t, 0) + 1
        self.len = [sum(tf.values()) for tf in self.tf]
        self.avg = sum(self.len) / max(1, len(docs))
        df = {}
        for tf in self.tf:
            for t in tf:
                df[t] = df.get(t, 0) + 1
        self.idf = {t: math.log(1 + (len(docs) - n + 0.5) / (n + 0.5)) for t, n in df.items()}

    def search(self, q, k=4):
        qt = set(tokens(q))
        score = [sum(self.idf.get(t, 0) * tf[t] * 2.5 / (tf[t] + 1.5 * (0.25 + 0.75 * n / self.avg)) for t in qt if t in tf)
                 for tf, n in zip(self.tf, self.len)]
        best = sorted(range(len(self.docs)), key=lambda i: -score[i])[:k]
        return [self.docs[i] for i in best if score[i] > 0]


def row_context(q, res, chk, data):
    """问句里提到的行号（第 N 行 / row N / linha N）或 6 位工号 → 那几行的 Excel 内容 + 结果 + 核对。"""
    rows = {int(x) for a, b in re.findall(r'第\s*(\d+)\s*行|\b(?:row|linha|line)\s*(\d+)', q, re.I) for x in (a, b) if x}
    regs = set(re.findall(r'\b(\d{6})\b', q))
    hit = [d for d in data if d['r'] in rows or d['reg'] in regs][:10]
    return '\n'.join(json.dumps({'excel': d, 'result': res.get(d['r']), 'check': chk.get(d['r'])}, ensure_ascii=False) for d in hit)


# ---------- 问模型 ----------
def system_prompt(lang):
    return (f'You are the in-app support assistant of "Protheus Leave File auto-fill", a desktop tool that enters sick-leave records into TOTVS Protheus. '
            f'Answer in {LANG_NAME[lang]}, briefly and concretely (steps, not essays). Use only the knowledge-base excerpts and row data given with the question; '
            f'if they do not cover it, say so and suggest asking HR or the tool owner. Never invent Protheus screens or data.')


def ask(cfg, question, context, lang, history=()):
    """cfg = {'provider', 'base_url', 'model', 'key'}；history = [(问, 答)…]。返回回答文本，出错抛 AIError（带可读原因）。"""
    kind, base, model = PROVIDERS.get(cfg.get('provider'), PROVIDERS['OpenAI 兼容（自定义）'])
    base, model, key = cfg.get('base_url') or base, cfg.get('model') or model, cfg.get('key') or ''
    if not key or not model:
        raise AIError('no API key / model — ⚙')
    msgs = [m for q, a in history for m in ({'role': 'user', 'content': q}, {'role': 'assistant', 'content': a})]
    msgs.append({'role': 'user', 'content': f'<context>\n{context}\n</context>\n\n{question}'})
    return (_anthropic if kind == 'anthropic' else _openai)(base, model, key, system_prompt(lang), msgs)


def _anthropic(base, model, key, system, msgs):
    import anthropic
    client = anthropic.Anthropic(api_key=key, base_url=base or None, timeout=120, max_retries=2)
    try:
        r = client.beta.messages.create(model=model, max_tokens=16000, system=system, messages=msgs,
                                        betas=['server-side-fallback-2026-07-01'], fallbacks='default')   # 拒答时服务端自动换模型
    except anthropic.AuthenticationError:
        raise AIError('API key invalid (401)')
    except anthropic.PermissionDeniedError:
        raise AIError('API key has no permission (403)')
    except anthropic.NotFoundError:
        raise AIError(f'model "{model}" not found (404)')
    except anthropic.RateLimitError:
        raise AIError('rate limited (429), try again later')
    except anthropic.APIStatusError as e:
        raise AIError(f'HTTP {e.status_code}: {e.message}')
    except anthropic.APIConnectionError as e:
        raise AIError(f'network error: {e}')
    if r.stop_reason == 'refusal':
        raise AIError('the model declined to answer')
    return ''.join(b.text for b in r.content if b.type == 'text').strip()


def _openai(base, model, key, system, msgs):
    if not base:
        raise AIError('base URL missing — ⚙')
    body = json.dumps({'model': model, 'messages': [{'role': 'system', 'content': system}] + msgs}).encode()
    req = urllib.request.Request(base.rstrip('/') + '/chat/completions', body, {'Content-Type': 'application/json', 'Authorization': f'Bearer {key}'})
    try:
        with urllib.request.urlopen(req, timeout=120) as r:
            return json.loads(r.read())['choices'][0]['message']['content'].strip()
    except urllib.error.HTTPError as e:
        try:
            msg = json.loads(e.read()).get('error', {}).get('message', '')
        except Exception:
            msg = ''
        raise AIError(f'HTTP {e.code}: {msg}'.strip(': '))
    except (urllib.error.URLError, OSError, KeyError, ValueError) as e:
        raise AIError(f'network error: {e}')


# ---------- key 加密（Windows DPAPI：只有这个 Windows 用户能解开） ----------
class _Blob(ctypes.Structure):
    _fields_ = [('n', wintypes.DWORD), ('p', ctypes.POINTER(ctypes.c_char))]


def _dpapi(data, protect):
    src, out = _Blob(len(data), ctypes.cast(ctypes.create_string_buffer(data, len(data)), ctypes.POINTER(ctypes.c_char))), _Blob()
    fn = ctypes.windll.crypt32.CryptProtectData if protect else ctypes.windll.crypt32.CryptUnprotectData
    if not fn(ctypes.byref(src), None, None, None, None, 0, ctypes.byref(out)):
        raise AIError('DPAPI failed')
    try:
        return ctypes.string_at(out.p, out.n)
    finally:
        ctypes.windll.kernel32.LocalFree(out.p)


def protect(s):
    return base64.b64encode(_dpapi(s.encode(), True)).decode() if s else ''


def unprotect(s):
    try:
        return _dpapi(base64.b64decode(s), False).decode() if s else ''
    except Exception:
        return ''
