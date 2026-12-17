"""Protheus 请假录入 v8 — 选 Excel → 分窗口 → 工具自己开浏览器录入/核对（后台、断点续跑）→ 汇总 Excel；右侧 AI 助手。"""
import json
import os
import queue
import subprocess
import sys
import threading
import time
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox

import ttkbootstrap as tb

import afast_core as core
import ai
import cdp
import runner
from texts import TX

RES = Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent))
_U = RES / 'default_url.txt'   # 可选：本机放一个登录网址，打包时带进 exe（不进仓库）
DEFAULT_URL = _U.read_text(encoding='utf-8').strip() if _U.exists() else 'about:blank'
APPDIR = Path(os.environ.get('PA_APPDIR') or Path(os.environ.get('APPDATA', Path.home())) / 'ProtheusAfastamento')
CFG, SESSION = APPDIR / 'settings.json', APPDIR / 'session.json'
LANGS = {'中文': 'zh', 'English': 'en', 'Português': 'pt'}
BG, CARD, LINE, INK, MUTED, ACCENT, OK, WARN, BAD, SOFT = '#F5F7FB', '#FFFFFF', '#E6E9F0', '#0F172A', '#64748B', '#2563EB', '#16A34A', '#D97706', '#DC2626', '#EEF2FF'
UI = 'Microsoft YaHei UI'
F_T, F_H, F_B, F_S, F_N = (UI, 15, 'bold'), (UI, 11, 'bold'), (UI, 10), (UI, 9), ('Segoe UI Semibold', 17)
PILL = {'idle': MUTED, 'connecting': ACCENT, 'login': WARN, 'ready': OK, 'running': ACCENT, 'paused': MUTED, 'stalled': BAD, 'stopped': WARN, 'done': OK, 'manual': OK}
AUTOSAVE = 180           # 运行中每 3 分钟自动写一次汇总 Excel
GOOD, MID = {'ok', 'exists'}, {'overlap', 'diff'}


def load_json(p, base):
    try:
        return {**base, **json.loads(p.read_text(encoding='utf-8'))}
    except Exception:
        return base


def save_json(p, obj):
    APPDIR.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(obj, ensure_ascii=False), encoding='utf-8')


def to_clip(text, path):
    path.write_text(text, encoding='utf-8')
    subprocess.run(['powershell', '-NoProfile', '-Command', f"Get-Content -Raw -Encoding UTF8 -LiteralPath '{path}' | Set-Clipboard"],
                   check=True, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))


def mmss(s):
    s = int(s)
    return f'{s // 3600}:{s // 60 % 60:02d}:{s % 60:02d}' if s >= 3600 else f'{s // 60}:{s % 60:02d}'


class App:
    def __init__(self, root):
        import locale
        loc = (locale.getlocale()[0] or '').lower()
        self.root, self.cfg = root, load_json(CFG, {'lang': 'zh' if loc.startswith(('zh', 'chinese')) else 'pt' if loc.startswith(('pt', 'portuguese')) else 'en',
                                                     'xlsx': '', 'browser': '', 'ai': {'provider': 'Anthropic (Claude)'}})
        self.browsers = cdp.find_browsers()
        self.data, self.parts, self.workers, self.last, self.rt = None, [], {}, None, {}
        self.adv_open = self.ai_open = False
        self.hidden, self.cards = set(), {}
        self.wsig, self.wt, self.writing, self.wdone = None, time.time(), False, None   # 自动写汇总
        self.chat, self.q, self.idx = [], queue.Queue(), None
        self.vars = {k: tk.StringVar(value=d) for k, d in (('mode', 'start'), ('win', '1'), ('from', ''), ('to', ''), ('lote', ''), ('limit', ''), ('rows', ''),
                                                           ('browser', self.cfg['browser'] if self.cfg['browser'] in self.browsers else next(iter(self.browsers), '')))}
        root.geometry('1320x860')
        root.minsize(1120, 720)
        root.configure(bg=BG)
        root.protocol('WM_DELETE_WINDOW', self.on_close)
        if self.cfg['xlsx'] and Path(self.cfg['xlsx']).exists():
            self.load(self.cfg['xlsx'], quiet=True)
            s = load_json(SESSION, {})
            if s.get('xlsx') == self.cfg['xlsx']:
                self.parts, self.last = s.get('parts', []), s.get('last')
                for k, v in s.get('vars', {}).items():     # 窗口数、范围、每窗最多也恢复：再点「开始」不会被当成重新分配
                    if k in self.vars and k != 'browser':
                        self.vars[k].set(v)
                for p in self.parts:
                    if p.get('started'):
                        self.start_worker(p, launch=False, arm=p.get('armed', True))     # 工具重开：连回还开着的浏览器
        self.build()
        self.tick()

    def t(self, k):
        return TX[k][core.LI[self.cfg['lang']]]

    def lab(self, parent, text, font=F_S, fg=MUTED, bg=CARD, **kw):
        return tk.Label(parent, text=text, font=font, fg=fg, bg=bg, **kw)

    def card(self, parent, **kw):
        return tk.Frame(parent, bg=CARD, highlightbackground=LINE, highlightthickness=1, **kw)

    def seg(self, parent, var, items, cmd=None):
        f = tk.Frame(parent, bg=CARD)
        for val, label in items:
            tb.Radiobutton(f, text=label, value=val, variable=var, bootstyle='primary-outline-toolbutton', command=cmd).pack(side='left')
        return f

    # ---------- 布局 ----------
    def build(self):
        for w in self.root.winfo_children():
            w.destroy()
        self.root.title(self.t('title'))
        top = tk.Frame(self.root, bg=CARD, highlightbackground=LINE, highlightthickness=1)
        top.pack(fill='x')
        try:
            self._logo = tk.PhotoImage(file=str(RES / 'icon.png')).subsample(7, 7)
            tk.Label(top, image=self._logo, bg=CARD).pack(side='left', padx=(22, 10), pady=10)
        except tk.TclError:
            pass
        tt = tk.Frame(top, bg=CARD)
        tt.pack(side='left')
        self.lab(tt, self.t('title'), F_T, INK).pack(anchor='w')
        self.lab(tt, self.t('sub')).pack(anchor='w')
        rt = tk.Frame(top, bg=CARD)
        rt.pack(side='right', padx=22)
        tb.Button(rt, text='💬  ' + self.t('ai_t'), bootstyle='primary' if self.ai_open else 'primary-outline', command=self.toggle_ai).pack(side='right')
        tb.Button(rt, text='⚙', bootstyle='secondary-outline', width=3, command=self.settings).pack(side='right', padx=8)
        tb.Button(rt, text='?  ' + self.t('help'), bootstyle='secondary-outline', command=self.help).pack(side='right')
        lang = tk.StringVar(value=self.cfg['lang'])
        self.seg(rt, lang, [(v, k[:2] if v != 'zh' else '中') for k, v in LANGS.items()], lambda: self.set_lang(lang.get())).pack(side='right', padx=8)

        self.status = self.lab(self.root, self.t('ready'), bg=BG, anchor='w', padx=24, pady=5)
        self.status.pack(side='bottom', fill='x')
        self.build_footer()
        mid = tk.Frame(self.root, bg=BG)
        mid.pack(fill='both', expand=True)
        if self.ai_open:
            self.build_ai(mid)
        body = tk.Frame(mid, bg=BG)
        body.pack(side='left', fill='both', expand=True, padx=24, pady=(14, 0))
        self.lab(body, self.t('steps'), F_S, ACCENT, SOFT, anchor='w', padx=14, pady=7).pack(fill='x', pady=(0, 12))

        c = self.card(body, padx=20, pady=14)      # Excel + 运行设置，一张卡
        c.pack(fill='x', pady=(0, 12))
        r1 = tk.Frame(c, bg=CARD)
        r1.pack(fill='x')
        tb.Button(r1, text=self.t('change') if self.data else self.t('pick'), bootstyle='secondary-outline' if self.data else 'primary', command=self.pick).pack(side='left')
        info = tk.Frame(r1, bg=CARD)       # 文件名 + 下面一行小字统计：第一行留给按钮
        info.pack(side='left', padx=12)
        self.lab(info, Path(self.cfg['xlsx']).name if self.data else self.t('nofile'), F_H if self.data else F_B, INK if self.data else MUTED).pack(anchor='w')
        tb.Button(r1, text=self.t('start'), bootstyle='primary', width=10, command=self.start_all).pack(side='right')
        tb.Button(r1, text=self.t('open_b'), bootstyle='primary-outline', command=lambda: self.start_all(False)).pack(side='right', padx=(0, 8))
        if self.data:
            d = self.data
            self.lab(info, f"{len(d)} {self.t('stat_n')} · {len({x['lote'] for x in d})} {self.t('stat_l')} · {sum(1 for x in d if not x['cid'])} {self.t('stat_c')} · "
                         f"{self.t('stat_r')} {d[0]['r']}–{d[-1]['r']}").pack(anchor='w')
            sel = self.selection(quiet=True)
            rng = self.t('adv_sel').format(n=len(sel)) if sel is not None and len(sel) != len(d) else self.t('adv_all').format(n=len(d))
            tb.Button(r1, text=f"{self.t('adv')}: {rng} {'▴' if self.adv_open else '▾'}", bootstyle='link', command=self.toggle_adv).pack(side='left')
        tk.Frame(c, bg=LINE, height=1).pack(fill='x', pady=12)
        r2 = tk.Frame(c, bg=CARD)
        r2.pack(fill='x')
        for key, var, items in (('mode', 'mode', [('start', self.t('m_start')), ('check', self.t('m_check'))]), ('win', 'win', [(str(i), f' {i} ') for i in range(1, 7)]),
                                ('browser', 'browser', [(k, k.capitalize()) for k in self.browsers])):
            self.lab(r2, self.t(key)).pack(side='left', padx=(0, 8))
            self.seg(r2, self.vars[var], items).pack(side='left', padx=(0, 20))
        if self.adv_open:
            adv = tk.Frame(c, bg=BG, padx=12, pady=9)
            adv.pack(fill='x', pady=(12, 0))
            for k, w in (('from', 7), ('to', 7), ('lote', 6), ('limit', 6), ('rows', 26)):
                self.lab(adv, self.t(k), bg=BG).pack(side='left', padx=(0, 4))
                e = tb.Entry(adv, textvariable=self.vars[k], width=w)
                e.pack(side='left', padx=(0, 14))
                e.bind('<FocusOut>', lambda ev: self.build())

        grid = tk.Frame(body, bg=BG)
        grid.pack(fill='both', expand=True)
        if not self.parts:
            self.lab(grid, self.t('w_none'), F_B, MUTED, BG).pack(pady=60)
        self.cards = {}
        cols = 3 if len(self.parts) > 2 else max(1, len(self.parts))
        for i, p in enumerate(self.parts):
            self.win_card(grid, p).grid(row=i // cols, column=i % cols, padx=(0, 12), pady=(0, 12), sticky='nsew')
        for i in range(cols):
            grid.columnconfigure(i, weight=1, uniform='w')
        self.refresh()

    def win_card(self, parent, p):
        c = self.card(parent, padx=16, pady=12)
        w = {'frame': c}
        hd = tk.Frame(c, bg=CARD)
        hd.pack(fill='x')
        self.lab(hd, self.t('w_t').format(k=p['k']), F_H, INK).pack(side='left')
        w['pill'] = self.lab(hd, '', F_S, padx=8, pady=1)
        w['pill'].pack(side='left', padx=10)
        mb = tb.Menubutton(hd, text='⋯', bootstyle='secondary-outline')
        m = tk.Menu(mb, tearoff=0, font=F_B)
        for k, fn in (('m_copy', self.copy_part), ('m_paste', self.paste_part), ('m_log', self.show_log)):
            m.add_command(label=self.t(k), command=lambda fn=fn: fn(p))
        mb['menu'] = m
        mb.pack(side='right')
        w['bar'] = tb.Progressbar(c, bootstyle='success', maximum=p['n'])
        w['bar'].pack(fill='x', pady=(10, 6))
        w['l1'] = self.lab(c, '', F_B, INK, anchor='w')
        w['l1'].pack(fill='x')
        for k in ('l2', 'l3'):
            w[k] = self.lab(c, '', anchor='w')
            w[k].pack(fill='x')
        bt = tk.Frame(c, bg=CARD)
        bt.pack(fill='x', pady=(8, 0))
        w['main'] = tb.Button(bt, bootstyle='primary', width=8)
        w['main'].pack(side='left')
        w['vis'] = tb.Button(bt, bootstyle='secondary-outline', width=8)
        w['vis'].pack(side='left', padx=8)
        self.cards[p['k']] = w
        return c

    def build_footer(self):
        bar = tk.Frame(self.root, bg=CARD, highlightbackground=LINE, highlightthickness=1)
        bar.pack(side='bottom', fill='x')
        f = tk.Frame(bar, bg=CARD)
        f.pack(fill='x', padx=24, pady=11)
        self.lab(f, self.t('total'), F_H, INK).pack(side='left')
        self.f_bar = tb.Progressbar(f, bootstyle='success-striped', length=260)
        self.f_bar.pack(side='left', padx=12)
        self.f_txt = self.lab(f, '', F_B, INK)
        self.f_txt.pack(side='left')
        tb.Button(f, text=self.t('write'), bootstyle='success', command=self.write).pack(side='right')
        if any(w.state in ('running', 'login', 'connecting', 'stalled') for w in self.workers.values()):
            tb.Button(f, text=self.t('pause_all'), bootstyle='secondary-outline', command=lambda: [w.pause() for w in self.workers.values()]).pack(side='right', padx=10)
        if self.last:
            tb.Button(f, text=self.t('open'), bootstyle='secondary-outline', command=lambda: os.startfile(self.last[0])).pack(side='right', padx=10)
        self.f_cnt = self.lab(f, '', F_B)
        self.f_cnt.pack(side='right', padx=16)

    def build_ai(self, parent):
        d = tk.Frame(parent, bg=CARD, highlightbackground=LINE, highlightthickness=1, width=400)
        d.pack(side='right', fill='y')
        d.pack_propagate(False)
        self.lab(d, self.t('ai_t'), F_H, INK).pack(anchor='w', padx=18, pady=(14, 0))
        self.lab(d, self.t('ai_hint'), wraplength=360, justify='left').pack(anchor='w', padx=18, pady=(2, 8))
        qs = tk.Frame(d, bg=CARD)
        qs.pack(fill='x', padx=14)
        for q in self.t('ai_q'):
            tb.Button(qs, text=q, bootstyle='secondary-outline', command=lambda q=q: self.ask(q)).pack(fill='x', pady=2)
        ent = tk.Frame(d, bg=CARD)
        ent.pack(side='bottom', fill='x', padx=14, pady=14)
        e = tb.Entry(ent, font=F_B)
        e.pack(side='left', fill='x', expand=True)
        e.bind('<Return>', lambda ev: (self.ask(e.get()), e.delete(0, 'end')))
        tb.Button(ent, text=self.t('ai_send'), bootstyle='primary', command=lambda: (self.ask(e.get()), e.delete(0, 'end'))).pack(side='left', padx=(8, 0))
        self.chat_box = tk.Text(d, wrap='char' if self.cfg['lang'] == 'zh' else 'word', font=F_B, bg=CARD, fg=INK, relief='flat', padx=16, pady=8, spacing3=6)
        self.chat_box.pack(fill='both', expand=True)
        self.chat_box.tag_configure('me', foreground=ACCENT, font=(UI, 10, 'bold'))
        self.chat_box.tag_configure('err', foreground=BAD)
        self.render_chat()

    # ---------- 每秒刷新：只改文字/进度，不重建 ----------
    def tick(self):
        try:
            while True:
                i, item = self.q.get_nowait()
                self.chat[i] = item
                self.render_chat()
        except queue.Empty:
            pass
        self.refresh()
        self.autosave()
        self.root.after(1000, self.tick)

    def refresh(self):
        tot = tot_n = 0
        cnt = {'ok': 0, 'mid': 0, 'bad': 0}
        for p in self.parts:
            w, card, now = self.workers.get(p['k']), self.cards.get(p['k']), time.time()
            if w and w.prog:
                p['res'], p['got'], p['counts'], p['log'] = w.prog['json'], w.prog['done'], w.prog['counts'], w.log[-200:]
            if w:
                p['armed'], p['paused'] = w.armed, w.paused
                if w.page_url and self.cfg.get('url') != w.page_url:
                    self.cfg['url'] = w.page_url
                    save_json(CFG, self.cfg)
            st = w.state if w else 'manual' if p['res'] else 'idle'
            if st == 'paused' and not w.tab and p['n'] and p['got'] >= p['n']:
                st = 'done'                   # 做完了才关的浏览器
            c = {'ok': 0, 'mid': 0, 'bad': 0}
            for code, n in (p.get('counts') or {}).items():
                c['ok' if code in GOOD else 'mid' if code in MID else 'bad'] += n
            for k in cnt:
                cnt[k] += c[k]
            tot, tot_n = tot + p['got'], tot_n + p['n']
            if not card:
                continue
            col = PILL[st]
            card['pill'].configure(text=self.t('st_' + st), fg=col, bg={OK: '#DCFCE7', BAD: '#FEE2E2', WARN: '#FEF3C7', ACCENT: SOFT}.get(col, '#F1F5F9'))
            card['frame'].configure(highlightbackground=col if st in ('done', 'stalled') else LINE)
            card['bar'].configure(value=p['got'])
            cur = (w.prog or {}).get('cur') if w and st in ('running', 'stalled') else None
            card['l1'].configure(text=f"{p['got']}/{p['n']}   ✅ {c['ok']}   ⚠ {c['mid']}   ❌ {c['bad']}")
            card['l2'].configure(text=self.t('w_rows').format(a=p['a'], b=p['b']) + (' · ' + self.t('w_cur').format(r=cur) if cur else ''))
            eta = ''
            if st == 'running':
                t0, d0 = self.rt.setdefault(p['k'], (now, p['got']))
                rate = (p['got'] - d0) / max(1, now - t0)
                eta = self.t('w_eta').format(e=mmss(now - t0), r=mmss((p['n'] - p['got']) / rate) if rate else '…')
            card['l3'].configure(text=eta)
            act = 'b_open' if st in ('idle', 'manual') else 'b_go' if st == 'ready' or (st == 'login' and not w.armed) else 'b_resume' if st in ('paused', 'stopped') else 'b_pause'
            card['main'].configure(text=self.t(act), state='disabled' if st == 'done' else 'normal', command=lambda p=p, a=act: self.act(p, a))
            hid = p['k'] in self.hidden
            if w and not w.tab and st != 'done':      # 浏览器关着：这里变成「打开浏览器」（只打开去登录，暂停的仍暂停）
                card['vis'].configure(text=self.t('open_b'), state='normal', command=lambda p=p: self.open_browser(p))
            else:
                card['vis'].configure(text=self.t('b_show' if hid else 'b_hide'), state='normal' if w and w.tab else 'disabled', command=lambda p=p: self.toggle_vis(p))
        if hasattr(self, 'f_bar'):
            self.f_bar.configure(maximum=max(1, tot_n), value=tot)
            self.f_txt.configure(text=f'{tot}/{tot_n}' if tot_n else '')
            self.f_cnt.configure(text=f"✅ {cnt['ok']}   ⚠ {cnt['mid']}   ❌ {cnt['bad']}" if tot_n else '')
        if self.parts and int(time.time()) % 5 == 0:
            self.save_session()

    # ---------- 动作 ----------
    def set_status(self, s, color=MUTED):
        self.status.configure(text=s, fg=color)

    def set_lang(self, lang):
        self.cfg['lang'] = lang
        save_json(CFG, self.cfg)
        self.build()

    def toggle_adv(self):
        self.adv_open = not self.adv_open
        self.build()

    def toggle_ai(self):
        self.ai_open = not self.ai_open
        self.build()

    def pick(self):
        p = filedialog.askopenfilename(filetypes=[('Excel', '*.xlsx *.xlsm')], initialdir=str(Path(self.cfg['xlsx']).parent) if self.cfg['xlsx'] else None)
        if p and self.load(p):
            for w in self.workers.values():
                w.stop()
            self.parts, self.last, self.workers = [], None, {}
            self.save_session()
            self.build()

    def load(self, p, quiet=False):
        try:
            self.data = core.read_xlsx(p)
        except Exception as e:
            self.data = None
            if not quiet:
                messagebox.showerror(self.t('title'), f'{p}\n\n{e}')
            return False
        self.cfg['xlsx'] = p
        save_json(CFG, self.cfg)
        return True

    def selection(self, quiet=False):
        if not self.data:
            return None
        v = {k: x.get().strip() for k, x in self.vars.items()}
        try:
            num = {k: int(v[k]) if v[k] else None for k in ('from', 'to', 'lote', 'limit')}
            rows = {int(x) for x in v['rows'].replace(',', ' ').split()}
        except ValueError:
            return None if quiet else messagebox.showwarning(self.t('title'), self.t('bad_num'))
        self.limit = num['limit']
        return [d for d in self.data if (not rows or d['r'] in rows) and (not num['lote'] or d['lote'] == num['lote'])
                and (not num['from'] or d['r'] >= num['from']) and (not num['to'] or d['r'] <= num['to'])]

    def start_all(self, arm=True):
        """arm=False：只打开浏览器等登录；arm=True：开始（还没开的先打开，就绪后马上跑）。"""
        if not self.data:
            return messagebox.showwarning(self.t('title'), self.t('no_xlsx'))
        sel = self.selection()
        if not sel:
            return sel is None or messagebox.showwarning(self.t('title'), self.t('none_sel').format(a=self.data[0]['r'], b=self.data[-1]['r']))
        mode, chunks = self.vars['mode'].get(), core.split_parts(sel, int(self.vars['win'].get()))
        cmd = core.autorun_cmd(mode, limit=self.limit, all=mode == 'check')
        if [(p['rows'], p.get('cmd'), p.get('lang')) for p in self.parts] != [([x['r'] for x in ch], cmd, self.cfg['lang']) for ch in chunks]:
            if any(p['got'] for p in self.parts) and not messagebox.askyesno(self.t('title'), self.t('regen')):
                return
            for w in self.workers.values():
                w.stop()
            self.workers, self.last, self.rt, self.parts = {}, None, {}, []
            for k, ch in enumerate(chunks, 1):
                ns, path = '' if len(chunks) == 1 else f'_w{k}', APPDIR / f'script_w{k}.js'
                APPDIR.mkdir(parents=True, exist_ok=True)
                path.write_text(core.build_script(ch, self.cfg['lang'], ns=ns), encoding='utf-8')
                self.parts.append({'k': k, 'rows': [x['r'] for x in ch], 'a': ch[0]['r'], 'b': ch[-1]['r'], 'n': len(ch), 'ns': ns, 'path': str(path),
                                   'cmd': cmd, 'lang': self.cfg['lang'], 'res': None, 'got': 0})
        if not self.browsers:
            messagebox.showwarning(self.t('title'), self.t('no_browser'))
        else:
            self.cfg['browser'] = self.vars['browser'].get()
            save_json(CFG, self.cfg)
            for p in self.parts:
                self.start_worker(p, arm=arm)
        self.save_session()
        self.build()

    def seed(self, p):
        return core.seed_js(p['res'], p['ns']) if p.get('res') else ''

    def open_browser(self, p):
        w = self.workers.get(p['k'])
        if w and w.is_alive():
            w.seed = self.seed(p)
            w.open_browser()
        else:
            self.start_worker(p, arm=False)

    def start_worker(self, p, launch=True, arm=True):
        w = self.workers.get(p['k'])
        if w and w.is_alive():
            w.seed = self.seed(p)
            w.reopen()
            return arm and (w.resume() if w.armed else w.go())
        exe = self.browsers.get(self.cfg.get('browser')) or next(iter(self.browsers.values()), None)
        if not exe:
            return
        w = self.workers[p['k']] = runner.Worker(p['k'], Path(p['path']).read_text(encoding='utf-8'), p['cmd'], exe, APPDIR / 'profiles' / f"w{p['k']}",
                                                 9300 + p['k'], self.cfg.get('url') or DEFAULT_URL, launch=launch, armed=arm,
                                                 paused=p.get('paused', False) and not launch, seed=self.seed(p))
        w.log = list(p.get('log') or [])
        w.start()
        p['started'], p['armed'] = True, arm

    def act(self, p, a):
        w = self.workers.get(p['k'])
        if a == 'b_pause' and w:
            w.pause()
        elif a == 'b_go' and w:
            w.go()
        else:
            self.start_worker(p)

    def toggle_vis(self, p):
        self.hidden ^= {p['k']}
        w = self.workers.get(p['k'])
        if w:
            (w.hide if p['k'] in self.hidden else w.show)()

    def copy_part(self, p):
        to_clip(Path(p['path']).read_text(encoding='utf-8') + '\n' + p['cmd'], APPDIR / 'clip.js')
        self.set_status('✓ ' + self.t('w_copied').format(k=p['k']), OK)

    def paste_part(self, p):
        try:
            s = self.root.clipboard_get().strip().strip("'")
            res, chk = core.parse_results(s)
        except Exception as e:
            return messagebox.showerror(self.t('title'), self.t('bad_json') + str(e))
        mine = (set(res) | set(chk)) & set(p['rows'])
        if not mine:
            return messagebox.showerror(self.t('title'), self.t('w_wrong').format(k=p['k']))
        p['res'], p['got'] = s, len(mine)
        p['counts'] = {}
        for r in mine:
            code = (chk.get(r) or {}).get('st') or res[r]['status']
            p['counts'][code] = p['counts'].get(code, 0) + 1
        self.save_session()
        self.refresh()
        self.set_status(f"✓ {self.t('w_t').format(k=p['k'])} · {len(mine)}/{p['n']}", OK)

    def show_log(self, p):
        w = tb.Toplevel(self.root)
        w.title(f"{self.t('m_log')} · {self.t('w_t').format(k=p['k'])}")
        w.geometry('560x420')
        tx = tk.Text(w, font=('Consolas', 10), relief='flat', padx=14, pady=10)
        w_ = self.workers.get(p['k'])
        tx.insert('1.0', '\n'.join(f'{t}  {e:<12} {d}' for t, e, d in (w_.log if w_ else p.get('log') or [])) or '—')
        tx.configure(state='disabled')
        tx.pack(fill='both', expand=True)

    def write(self):
        chunks = [p['res'] for p in self.parts if p['res']]
        if not chunks:
            return messagebox.showwarning(self.t('title'), self.t('no_res'))
        try:
            out, _ = core.writeback(self.cfg['xlsx'], chunks, self.cfg['lang'])
        except Exception as e:
            return messagebox.showerror(self.t('title'), f'{e}\n\nExcel?')
        res, chk = core.parse_results(chunks)
        self.last = (str(out), core.summarize(res, chk, {r for p in self.parts for r in p['rows']}))
        self.save_session()
        self.build()
        self.set_status('✓ ' + self.t('written').format(p=out), OK)

    def autosave(self):
        """运行中每 3 分钟、全部完成时，后台写汇总 Excel（只在有新结果时）。写不进去（Excel 开着）→ 定时的只提示，最后一次弹窗重试。"""
        if self.wdone:
            final, out, err = self.wdone
            self.wdone, self.writing = None, False
            if err is None:
                first = self.last is None
                res, chk = core.parse_results([p['res'] for p in self.parts if p['res']])
                self.last = (str(out), core.summarize(res, chk, {r for p in self.parts for r in p['rows']}))
                self.save_session()
                if first or final:
                    self.build()
                self.set_status('✓ ' + self.t('autosaved').format(t=time.strftime('%H:%M')), OK)
            else:
                self.wsig = None
                if final and messagebox.askretrycancel(self.t('title'), self.t('locked_final').format(p=Path(self.cfg['xlsx']).stem + '_resultado.xlsx')):
                    self.wt = 0
                elif not final:
                    self.set_status('⚠ ' + self.t('locked'), WARN)
            return
        chunks = [p['res'] for p in self.parts if p['res']]
        sig = tuple(p['got'] for p in self.parts)
        if self.writing or not chunks or sig == self.wsig:
            return
        states = [w.state for w in self.workers.values()]
        final = bool(self.parts) and all(p['n'] and p['got'] >= p['n'] for p in self.parts)
        if not final and not ('running' in states and time.time() - self.wt >= AUTOSAVE):
            return
        self.writing, self.wsig, self.wt = True, sig, time.time()
        xlsx, lang = self.cfg['xlsx'], self.cfg['lang']

        def job():
            try:
                self.wdone = (final, core.writeback(xlsx, chunks, lang)[0], None)
            except Exception as e:
                self.wdone = (final, None, e)
        threading.Thread(target=job, daemon=True).start()

    def on_close(self):
        """关软件 = 全部暂停（当前这条做完再停，浏览器留着），存好进度、写一次汇总再关。"""
        for w in self.workers.values():
            if w.armed and w.state != 'done' and not w.paused:
                w.pause()
        self.refresh()
        chunks = [p['res'] for p in self.parts if p['res']]
        if chunks and tuple(p['got'] for p in self.parts) != self.wsig and not self.writing:
            try:
                core.writeback(self.cfg['xlsx'], chunks, self.cfg['lang'])
            except Exception:
                pass                          # Excel 开着写不进去：进度已存，下次打开再写
        self.save_session()
        for w in self.workers.values():
            w.stop()
        self.root.destroy()

    def save_session(self):
        save_json(SESSION, {'xlsx': self.cfg['xlsx'], 'parts': self.parts, 'last': self.last, 'vars': {k: v.get() for k, v in self.vars.items()}})

    # ---------- AI ----------
    def render_chat(self):
        if not self.ai_open:
            return
        b = self.chat_box
        b.configure(state='normal')
        b.delete('1.0', 'end')
        for who, text in self.chat:
            b.insert('end', (self.t('ai_you') if who == 'me' else 'AI') + '\n', 'me' if who == 'me' else '')
            b.insert('end', text + '\n\n', 'err' if who == 'err' else '')
        b.configure(state='disabled')
        b.see('end')

    def ask(self, q):
        q = q.strip()
        if not q:
            return
        cfg = dict(self.cfg['ai'], key=ai.unprotect(self.cfg['ai'].get('key', '')))
        if not cfg['key']:
            self.chat += [('me', q), ('err', self.t('ai_nokey'))]
            return self.render_chat()
        self.idx = self.idx or ai.Index(ai.chunks(ai.KB.read_text(encoding='utf-8')))
        chunks = [p['res'] for p in self.parts if p['res']]
        res, chk = core.parse_results(chunks) if chunks else ({}, {})
        prog = [{'window': p['k'], 'rows': f"{p['a']}-{p['b']}", 'done': p['got'], 'of': p['n'], 'counts': p.get('counts'),
                 'state': self.workers[p['k']].state if p['k'] in self.workers else None} for p in self.parts]
        ctx = '\n\n'.join(self.idx.search(q)) + '\n\nwindows: ' + json.dumps(prog, ensure_ascii=False) + '\n' + ai.row_context(q, res, chk, self.data or [])
        hist = [(a[1], b[1]) for a, b in zip(self.chat[::2], self.chat[1::2]) if a[0] == 'me' and b[0] == 'ai'][-4:]
        self.chat += [('me', q), ('ai', self.t('ai_wait'))]
        i = len(self.chat) - 1      # 回答填回自己那一格（连问两句也不会错位）
        self.render_chat()

        def job():
            try:
                self.q.put((i, ('ai', ai.ask(cfg, q, ctx, self.cfg['lang'], hist))))
            except Exception as e:
                self.q.put((i, ('err', str(e))))
        threading.Thread(target=job, daemon=True).start()

    def help(self):
        """按当前语言打开 HTML 使用手册（打包在 exe 里）。"""
        name = f"manual_{self.cfg['lang']}.html"
        f = next((d / name for d in (RES / 'manual', RES / 'manual' / 'out') if (d / name).exists()), RES / 'manual' / name)   # exe 里 / 源码里
        if f.exists():
            os.startfile(f)
        else:
            messagebox.showwarning(self.t('title'), str(f))

    def settings(self):
        w = tb.Toplevel(self.root)
        w.title(self.t('set_t'))
        w.geometry('560x330')
        f = tk.Frame(w, bg=CARD, padx=22, pady=18)
        f.pack(fill='both', expand=True)
        a = self.cfg['ai']
        v = {k: tk.StringVar(value=a.get(k, '')) for k in ('provider', 'base_url', 'model')}
        v['key'] = tk.StringVar(value=ai.unprotect(a.get('key', '')))

        def fill(_=None):
            _, base, model = ai.PROVIDERS[v['provider'].get()]
            v['base_url'].set(base)
            v['model'].set(model)
        for i, (k, lk) in enumerate((('provider', 'set_prov'), ('base_url', 'set_url'), ('model', 'set_model'), ('key', 'set_key'))):
            self.lab(f, self.t(lk)).grid(row=i, column=0, sticky='w', pady=5)
            e = tb.Combobox(f, textvariable=v[k], values=list(ai.PROVIDERS), state='readonly', width=44) if k == 'provider' else \
                tb.Entry(f, textvariable=v[k], width=46, show='•' if k == 'key' else '')
            e.grid(row=i, column=1, sticky='we', padx=(12, 0))
            if k == 'provider':
                e.bind('<<ComboboxSelected>>', fill)
        if not a.get('model'):
            fill()
        self.lab(f, self.t('set_note'), wraplength=500, justify='left').grid(row=4, column=0, columnspan=2, sticky='w', pady=(12, 10))

        def save():
            self.cfg['ai'] = {**{k: v[k].get().strip() for k in ('provider', 'base_url', 'model')}, 'key': ai.protect(v['key'].get().strip())}
            save_json(CFG, self.cfg)
            w.destroy()
        tb.Button(f, text=self.t('save'), bootstyle='primary', command=save).grid(row=5, column=1, sticky='e')


def selftest(xlsx, outdir):
    """exe 自检：读 Excel → 三语脚本 → 分 3 份 → 两份假结果合并写回 → 知识库检索。"""
    out = Path(outdir)
    out.mkdir(parents=True, exist_ok=True)
    d = core.read_xlsx(xlsx)
    for lg in ('zh', 'en', 'pt'):
        (out / f'script_{lg}.js').write_text(core.build_script(d, lg, core.autorun_cmd('start', limit=1)), encoding='utf-8')
    parts = core.split_parts(d, 3)
    for k, part in enumerate(parts, 1):
        (out / f'script_w{k}.js').write_text(core.build_script(part, 'zh', core.autorun_cmd('check', all=True), ns=f'_w{k}'), encoding='utf-8')
    fake = [json.dumps({'results': {str(p[0]['r']): {'status': 'ok', 'det': 'selftest', 't': ''}}, 'check': {}}) for p in parts]
    p, s = core.writeback(xlsx, fake, 'zh', out / 'selftest_resultado.xlsx')
    hit = ai.Index(ai.chunks(ai.KB.read_text(encoding='utf-8'))).search('sobreposto', 1)[0][:20]
    (out / 'selftest.txt').write_text(f'OK {len(d)} parts={[len(x) for x in parts]} {p} {s} browsers={sorted(cdp.find_browsers())} kb={hit}', encoding='utf-8')


if __name__ == '__main__':
    if len(sys.argv) == 4 and sys.argv[1] == '--selftest':
        selftest(sys.argv[2], sys.argv[3])
    else:
        root = tb.Window(themename='bootstrap-light')
        try:
            root.iconbitmap(str(RES / 'icon.ico'))
        except tk.TclError:
            pass
        App(root)
        try:
            import pyi_splash     # exe 启动画面：界面出来就关掉
            pyi_splash.close()
        except ImportError:
            pass
        root.mainloop()
