"""真实浏览器测试（headless，本地假页面，不碰 Protheus）：python -m pytest tests/test_cdp.py -q"""
import sys
import time
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import cdp  # noqa: E402

BR = cdp.find_browsers()
pytestmark = pytest.mark.skipif(not BR, reason='no Chrome/Edge')
PAGE = (Path(__file__).parent / 'fixture.html').as_uri()


def test_find_browsers():
    assert set(BR) <= {'chrome', 'edge'} and all(Path(p).exists() for p in BR.values())


@pytest.fixture
def tab(tmp_path):
    port = cdp.free_port()
    t = cdp.Tab.launch(next(iter(BR.values())), port, tmp_path / 'prof', PAGE, headless=True)
    yield t
    t.close()


def test_eval_focus_reload_close(tab):
    assert tab.eval('1+1') == 2
    assert tab.eval('Promise.resolve(7)', await_promise=True) == 7
    with pytest.raises(cdp.CDPError):
        tab.eval('nope()')
    tab.focus_emulation()
    assert tab.eval('document.hasFocus()') is True
    assert tab.url().endswith('fixture.html')
    tab.eval('window.x = 5')
    tab.eval('location.reload()')
    time.sleep(1)
    assert tab.eval('typeof window.x') == 'undefined'          # 刷新后页面状态没了
    t2 = cdp.Tab.attach(tab.port)
    assert t2 and t2.eval('2*3') == 6                          # 再连一次也行
    tab.close()
    assert not tab.alive() and cdp.Tab.attach(tab.port) is None


def test_minimize(tmp_path):
    t = cdp.Tab.launch(next(iter(BR.values())), cdp.free_port(), tmp_path / 'p2', PAGE, headless=False, offscreen=True)
    try:
        t.show('minimized')
        assert t.window_state() == 'minimized'
        t.focus_emulation()
        assert t.eval('document.hasFocus()') is True           # 最小化也当成有焦点
        t.show('normal')
        assert t.window_state() == 'normal'
    finally:
        t.close()


def test_flags_allow_local_webagent():
    # Protheus 网页要连本机 WebAgent（ws://127.0.0.1:21021）；新配置下 Chrome 会拦截“本机网络访问”
    feats = [f for f in cdp.FLAGS if f.startswith('--disable-features=')]
    assert len(feats) == 1 and 'LocalNetworkAccessChecks' in feats[0].split('=', 1)[1].split(',')
