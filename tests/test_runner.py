"""自动驾驶状态机：真实浏览器（headless）+ 本地假页面 + 假脚本（和真脚本一样的 ready/progress/start 接口）。"""
import json
import sys
import time
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import cdp  # noqa: E402
import runner  # noqa: E402

BR = cdp.find_browsers()
pytestmark = pytest.mark.skipif(not BR, reason='no Chrome/Edge')
PAGE = (Path(__file__).parent / 'fixture.html').as_uri()
# 假脚本：每 0.3 秒做完一行，结果存 localStorage（刷新后还在），已做的跳过——和真脚本一样
FAKE = """(() => { const DATA = [2, 3, 4, 5, 6]; const K = 'fake_res';
  const res = JSON.parse(localStorage.getItem(K) || '{}'); const ctl = { running: false, cur: null, last: 'start', mode: '' };
  const starts = (window.__starts = (window.__starts || 0));
  window.__a = { ready: () => !!document.getElementById('grid'),
    progress: () => { const counts = {}; let done = 0; for (const r of DATA) if (res[r]) { done++; counts[res[r].status] = (counts[res[r].status] || 0) + 1; }
      return { running: ctl.running, mode: ctl.mode, last: ctl.last, cur: ctl.cur, n: DATA.length, done, counts, json: JSON.stringify({ results: res, check: {} }) }; },
    start: async () => { if (ctl.running) return; ctl.running = true; ctl.mode = 'start';
      const dups = JSON.parse(localStorage.getItem('dups') || '0');
      for (const r of DATA) { if (res[r]) continue; if (ctl.stop) break; ctl.cur = r; await new Promise((ok) => setTimeout(ok, 300));
        if (res[r]) localStorage.setItem('dups', JSON.stringify(dups + 1));
        res[r] = { r, status: r === 4 ? 'fail' : 'ok', det: 'x', t: '' }; localStorage.setItem(K, JSON.stringify(res)); }
      ctl.running = false; ctl.mode = ''; ctl.cur = null; ctl.stop = false; },
    stop: () => { ctl.stop = true; } }; })();"""


def wait(w, cond, t=20):
    end = time.time() + t
    while time.time() < end:
        if cond():
            return True
        time.sleep(0.1)
    raise AssertionError(f'timeout: state={w.state} prog={w.prog} log={w.log}')


@pytest.fixture
def worker(tmp_path):
    w = runner.Worker(1, FAKE, 'window.__a.start({});', next(iter(BR.values())), tmp_path / 'p', cdp.free_port(), PAGE, tick=0.3, stall=2, headless=True)
    w.start()
    yield w
    w.stop()
    w.close_browser()


def test_run_to_done(worker):
    wait(worker, lambda: worker.state == 'done')
    assert worker.prog['done'] == 5 and worker.prog['counts'] == {'ok': 4, 'fail': 1}
    assert set(json.loads(worker.prog['json'])['results']) == {'2', '3', '4', '5', '6'}
    ev = [e for _, e, _ in worker.log]
    assert ev[:3] == ['open', 'inject', 'start'] and ev[-1] == 'done'


def test_reload_reinjects_and_resumes(worker):
    wait(worker, lambda: (worker.prog or {}).get('done', 0) >= 2)
    worker.tab.eval('location.reload()')                       # 像 Protheus 刷新 / 掉线后重新进来
    wait(worker, lambda: worker.state == 'done')
    ev = [e for _, e, _ in worker.log]
    assert 'reinject' in ev and ev.count('start') == 2
    assert worker.tab.eval("localStorage.getItem('dups')") is None   # 没有哪一行做两次
    worker.close_browser()
    assert worker.proc.wait(10) is not None                            # 重连过也要能关掉自己开的浏览器


def test_pause_resume(worker):
    wait(worker, lambda: worker.state == 'running')
    worker.pause()
    wait(worker, lambda: worker.state == 'paused' and not worker.prog['running'])
    n = worker.prog['done']
    time.sleep(1)
    assert worker.prog['done'] == n and worker.prog['done'] < 5
    worker.resume()
    wait(worker, lambda: worker.state == 'done')


def test_browser_closed_is_disconnected(worker):
    wait(worker, lambda: worker.state == 'running')
    worker.tab.proc.kill()
    wait(worker, lambda: worker.state == 'disconnected')
    assert 'disconnected' in [e for _, e, _ in worker.log]
    worker.reopen()                                           # 点「打开」：同一个资料夹重开，结果还在，接着做
    wait(worker, lambda: worker.state == 'done')


def test_login_page(tmp_path):
    w = runner.Worker(2, FAKE, 'window.__a.start({});', next(iter(BR.values())), tmp_path / 'q', cdp.free_port(), 'about:blank', tick=0.3, headless=True)
    w.start()
    try:
        wait(w, lambda: w.state == 'login')                    # 没有 Leave File 主表格 → 等登录
    finally:
        w.stop()
        w.close_browser()


def test_real_template_injects(tmp_path):
    import afast_core as core
    rec = {'r': 2, 'lote': 1, 'reg': '000001', 'nome': 'X', 'aus': '004', 'ini': '2026-11-01', 'fim': '2026-11-01', 'dias': 1, 'cid': ''}
    w = runner.Worker(3, core.build_script([rec], 'pt', ns='_w3'), 'window.__a.start({});', next(iter(BR.values())), tmp_path / 'r', cdp.free_port(), PAGE,
                      tick=0.3, headless=True)
    w.start()
    try:
        wait(w, lambda: w.state == 'login' and 'inject' in [e for _, e, _ in w.log])   # 真脚本注入成功；没有 Leave File 表格 → 等登录
        assert w.tab.eval('window.__a.progress().n') == 1
    finally:
        w.stop()
        w.close_browser()


def test_attach_only_does_not_launch(tmp_path):
    w = runner.Worker(4, FAKE, 'window.__a.start({});', next(iter(BR.values())), tmp_path / 's', cdp.free_port(), PAGE, tick=0.2, launch=False)
    w.start()
    try:
        wait(w, lambda: w.state == 'disconnected', 5)
        assert w.tab is None and 'open' not in [e for _, e, _ in w.log]
    finally:
        w.stop()


def test_open_only_waits_for_go(tmp_path):
    # 「打开浏览器」：页面就绪也不自己开跑（登录要几分钟），点「开始」后才跑
    w = runner.Worker(5, FAKE, 'window.__a.start({});', next(iter(BR.values())), tmp_path / 't', cdp.free_port(), PAGE, tick=0.2, headless=True, armed=False)
    w.start()
    try:
        wait(w, lambda: w.state == 'ready')
        time.sleep(1.5)
        assert w.state == 'ready' and w.prog['done'] == 0 and not w.prog['running']
        assert 'start' not in [e for _, e, _ in w.log]
        w.go()
        wait(w, lambda: w.state == 'done')
        assert w.prog['done'] == 5 and w.armed
    finally:
        w.stop()
        w.close_browser()
