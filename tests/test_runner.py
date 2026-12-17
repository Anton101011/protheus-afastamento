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


def test_browser_closed_is_paused(worker):
    wait(worker, lambda: worker.state == 'running')
    worker.tab.proc.kill()
    wait(worker, lambda: worker.state == 'paused' and worker.tab is None)   # 浏览器关了 → 自动「已暂停」
    assert 'browser_closed' in [e for _, e, _ in worker.log]
    worker.open_browser()                                     # 卡片「打开浏览器」：重开、就绪，但还是暂停
    wait(worker, lambda: worker.tab is not None and worker.prog and worker.state == 'paused' and worker.page_url)
    n = worker.prog['done']
    time.sleep(1)
    assert worker.state == 'paused' and worker.prog['done'] == n and not worker.prog['running']
    worker.resume()                                           # 「续跑」：同一个资料夹，结果还在，接着做
    wait(worker, lambda: worker.state == 'done')
    assert worker.tab.eval("localStorage.getItem('dups')") is None


def test_resume_with_browser_closed_opens_and_runs(worker):
    wait(worker, lambda: worker.state == 'running')
    worker.tab.proc.kill()
    wait(worker, lambda: worker.state == 'paused' and worker.tab is None)
    worker.resume()                                           # 浏览器关着直接点「续跑」：先打开，就绪后接着跑
    wait(worker, lambda: worker.state == 'done')


def test_seed_restores_saved_progress(tmp_path):
    # 浏览器里的存储没了（新资料夹 / 换浏览器）：用软件里存的进度先写回去，已做的不重做
    seed = "localStorage.setItem('fake_res', JSON.stringify({2: {r: 2, status: 'ok'}, 3: {r: 3, status: 'exists'}}))"
    w = runner.Worker(6, FAKE, 'window.__a.start({});', next(iter(BR.values())), tmp_path / 'u', cdp.free_port(), PAGE, tick=0.2, headless=True,
                      armed=False, seed=seed)
    w.start()
    try:
        wait(w, lambda: w.state == 'ready')
        assert w.prog['done'] == 2
    finally:
        w.stop()
        w.close_browser()


def test_restored_paused_stays_paused(tmp_path):
    # 关软件 = 全部暂停；再打开（连回还开着的浏览器）也不自己跑
    w = runner.Worker(7, FAKE, 'window.__a.start({});', next(iter(BR.values())), tmp_path / 'v', cdp.free_port(), PAGE, tick=0.2, headless=True, paused=True)
    w.start()
    try:
        wait(w, lambda: w.prog and w.state == 'paused')
        time.sleep(1)
        assert w.prog['done'] == 0 and 'start' not in [e for _, e, _ in w.log]
    finally:
        w.stop()
        w.close_browser()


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
        wait(w, lambda: w.state == 'paused', 5)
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


def test_real_template_seed(tmp_path):
    # 真脚本 + core.seed_js：软件里存的结果写回浏览器，注入后进度里就有；浏览器里已有的不被覆盖
    import afast_core as core
    recs = [{'r': r, 'lote': 1, 'reg': '00000' + str(r), 'nome': 'X', 'aus': '004', 'ini': '2026-11-01', 'fim': '2026-11-01', 'dias': 1, 'cid': ''} for r in (2, 3, 4)]
    saved = json.dumps({'results': {'2': {'r': 2, 'status': 'ok', 'det': 'from app', 't': ''}, '3': {'r': 3, 'status': 'fail', 'det': 'from app', 't': ''}}, 'check': {}})
    pre = "localStorage.setItem('afast_results_w8', JSON.stringify({3: {r: 3, status: 'ok', det: 'in browser', t: ''}}))"
    w = runner.Worker(8, core.build_script(recs, 'pt', ns='_w8'), 'window.__a.start({});', next(iter(BR.values())), tmp_path / 'w', cdp.free_port(), PAGE,
                      tick=0.3, headless=True, seed=pre + ';' + core.seed_js(saved, '_w8'))
    w.start()
    try:
        wait(w, lambda: 'inject' in [e for _, e, _ in w.log])
        p = w.tab.eval('window.__a.progress()')
        got = json.loads(p['json'])['results']
        assert p['done'] == 2 and got['2']['det'] == 'from app' and got['3']['det'] == 'in browser'
    finally:
        w.stop()
        w.close_browser()
