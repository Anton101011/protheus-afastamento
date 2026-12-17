"""三语 HTML 手册：和软件里的叫法一致、截图内嵌、互相链接、生成物是最新的。"""
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'manual'))
import make  # noqa: E402
from texts import TX  # noqa: E402

LI = {'zh': 0, 'en': 1, 'pt': 2}


def test_manual_matches_ui_labels():
    for lang, i in LI.items():
        html = make.page(lang)
        pills = re.findall(r'<span class="pill \w+">(.*?)</span>', html)      # 状态表：和卡片上显示的完全一样
        assert pills == [TX['st_' + k][i] for k in ('connecting', 'login', 'ready', 'running', 'paused', 'stalled', 'stopped', 'done')], lang
        for k in ('open_b', 'b_go', 'b_resume', 'limit', 'm_check', 'write', 'ai_t'):
            assert TX[k][i] in html, (lang, k, TX[k][i])
        assert html.count('data:image/jpeg;base64,') == 4
        assert all(f'manual_{x}.html' in html for x in LI)
        assert '://' not in html                      # 不带任何网址（内部系统地址不进手册）


def test_built_manuals_are_current():
    for lang in LI:
        assert (make.HERE / 'out' / f'manual_{lang}.html').read_text(encoding='utf-8') == make.page(lang), 'run: python manual/make.py'
