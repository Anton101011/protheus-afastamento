"""自动驾驶：每个窗口一个后台线程。连接 → 注入脚本 → 等登录 → 开跑 → 每隔几秒读进度；刷新/掉线自动重注入续跑，全程记事件日志。"""
import threading
import time
from datetime import datetime

import cdp

# state: connecting 连接中 | login 等登录 | ready 已就绪（等点开始） | running 运行中 | paused 已暂停（浏览器关了也算：tab 为 None） | stalled 卡住 | stopped 中途停了 | done 完成


class Worker(threading.Thread):
    def __init__(self, k, script, cmd, exe, profile, port, url='about:blank', tick=3, stall=180, headless=False, launch=True, armed=True, paused=False, seed=''):
        """launch=False：只连回已经开着的浏览器（工具重开时），连不上就显示断线，不自己开新窗口。
        armed=False：只打开、等登录，页面就绪也不开跑，等 go()。paused=True：关软件时暂停的，重开后仍暂停。
        seed：注入前先执行的 JS（把软件里存的进度写回浏览器存储，已做的行不重做）。"""
        super().__init__(daemon=True)
        self.k, self.script, self.cmd, self.exe, self.profile, self.port, self.url = k, script, cmd, exe, profile, port, url
        self.tick, self.stall, self.headless = tick, stall, headless
        self.state, self.prog, self.log, self.tab, self.page_url, self.proc = 'connecting', None, [], None, None, None
        self._quit = self._issued = self._injected = self._closed = False
        self._paused, self.seed = paused, seed
        self._open, self._last_change, self._sig, self.armed = launch, time.time(), None, armed

    @property
    def paused(self):
        return self._paused

    def ev(self, event, detail=''):
        self.log.append((datetime.now().strftime('%d/%m %H:%M:%S'), event, detail))

    # ---------- 界面按钮 ----------
    def pause(self):
        self._paused = True
        self._js('window.__a && window.__a.stop()')
        self.ev('pause')

    def go(self):
        self.armed, self._paused, self._issued, self._open = True, False, False, True
        self.ev('go')

    def resume(self):
        """续跑：浏览器关着就先打开，就绪后接着跑。"""
        self._paused = self._issued = False
        self.armed = self._open = True
        self.ev('resume')

    def reopen(self):
        self._open = True

    def open_browser(self):
        """只打开浏览器（去登录），暂停的仍暂停。"""
        self._open = True
        self.ev('open_browser')

    def hide(self):
        self._js_tab(lambda t: t.show('minimized'))

    def show(self):
        self._js_tab(lambda t: t.show('normal'))

    def stop(self):
        """只停这个线程；浏览器里的脚本照常跑完（工具重开后能再连上）。"""
        self._quit = True

    def close_browser(self):
        """只关自己开的浏览器（重连过也认得：进程记在 self.proc）。"""
        self._quit = True
        if self.tab:
            self.tab.close()
        if self.proc and self.proc.poll() is None:
            self.proc.kill()

    def _js(self, js):
        return self._js_tab(lambda t: t.eval(js))

    def _js_tab(self, fn):
        try:
            return fn(self.tab) if self.tab else None
        except cdp.CDPError:
            return None

    # ---------- 主循环 ----------
    def run(self):
        while not self._quit:
            try:
                self.step()
            except cdp.CDPError as e:
                if self.tab and not self.tab.alive():
                    self.tab, self.state, self._open, self._paused = None, 'paused', False, self._paused or self.armed   # 浏览器关了 → 自动暂停
                    self.ev('browser_closed', str(e)[:120])
                else:
                    self.tab = None   # 标签页换了 / 连接断了：下一轮重连
            time.sleep(self.tick)

    def step(self):
        if not self.tab:
            self.tab = cdp.Tab.attach(self.port)
            if self.tab:
                self.tab.proc = self.proc
            else:
                if not self._open:
                    self.state = 'paused'          # 浏览器没开 / 关了
                    self._paused = self._paused or self.armed
                    return
                self.tab = cdp.Tab.launch(self.exe, self.port, self.profile, self.url, self.headless)
                self.proc = self.tab.proc
                self.ev('open')
            self._open = True
            self.tab.focus_emulation()
        t = self.tab
        if not t.eval('!!(window.__a && window.__a.progress)'):
            try:
                if self.seed:
                    t.eval(self.seed)
                t.eval(self.script)
            except cdp.CDPError:     # 登录页等（还没进 Protheus）
                self.state = 'login'
                return
            self.ev('reinject' if self._injected else 'inject')
            self._injected, self._issued = True, False
        if not t.eval('window.__a.ready()'):
            self.state = 'login'
            return
        if not self.page_url:
            self.page_url = t.url()
        p = self.prog = t.eval('window.__a.progress()')
        sig = (p['done'], p['cur'])
        if sig != self._sig:
            self._sig, self._last_change = sig, time.time()
        if p['running']:
            if time.time() - self._last_change > self.stall:
                if self.state != 'stalled':
                    self.ev('stalled', f"row {p['cur']}")
                self.state = 'stalled'
            else:
                self.state = 'paused' if self._paused else 'running'
        elif self._paused:
            self.state = 'paused'
        elif not self.armed:
            self.state = 'ready'
        elif not self._issued:
            t.eval(self.cmd)
            self._issued, self.state, self._last_change = True, 'running', time.time()
            self.ev('start', f"{p['done']}/{p['n']}")
        elif self.state not in ('done', 'stopped'):
            self.state = 'done' if p['done'] >= p['n'] else 'stopped'
            self.ev(self.state, f"{p['done']}/{p['n']}")
