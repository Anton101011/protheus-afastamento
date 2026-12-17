"""用 Chrome DevTools Protocol 驱动 Chrome / Edge：开窗口、执行脚本、模拟焦点、最小化。只关自己开的浏览器。"""
import itertools
import json
import os
import subprocess
import threading
import time
import urllib.request

import websocket

PATHS = {'chrome': [r'%ProgramFiles%\Google\Chrome\Application\chrome.exe', r'%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe',
                    r'%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe'],
         'edge': [r'%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe', r'%ProgramFiles%\Microsoft\Edge\Application\msedge.exe']}
# 后台不节流：窗口最小化 / 被挡住也照常跑
FLAGS = ['--no-first-run', '--no-default-browser-check', '--disable-background-timer-throttling', '--disable-renderer-backgrounding',
         '--disable-backgrounding-occluded-windows', '--disable-features=CalculateNativeWinOcclusion,LocalNetworkAccessChecks']


class CDPError(Exception):
    pass


def find_browsers():
    """已安装的浏览器 {'chrome': 路径, 'edge': 路径}。"""
    out = {}
    for k, ps in PATHS.items():
        p = next((p for p in map(os.path.expandvars, ps) if os.path.exists(p)), None)
        if p:
            out[k] = p
    return out


def free_port():
    import socket
    with socket.socket() as s:
        s.bind(('127.0.0.1', 0))
        return s.getsockname()[1]


def _http(port, path, method='GET'):
    req = urllib.request.Request(f'http://127.0.0.1:{port}{path}', method=method)
    with urllib.request.urlopen(req, timeout=2) as r:
        return json.loads(r.read())


class Tab:
    def __init__(self, port, proc=None):
        self.port, self.proc, self.ids, self.lock = port, proc, itertools.count(1), threading.Lock()
        pages = [t for t in _http(port, '/json/list') if t['type'] == 'page' and not t['url'].startswith('devtools://')]
        t = pages[0] if pages else _http(port, '/json/new?about:blank', 'PUT')
        self.ws = websocket.create_connection(t['webSocketDebuggerUrl'], timeout=30, suppress_origin=True)
        self.target = t['id']

    @classmethod
    def launch(cls, exe, port, profile, url='about:blank', headless=False, offscreen=False):
        args = [exe, f'--remote-debugging-port={port}', f'--user-data-dir={profile}', *FLAGS]
        args += ['--headless=new'] if headless else []
        args += ['--window-position=-2400,0'] if offscreen else []
        proc = subprocess.Popen(args + [url], creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        for _ in range(100):
            try:
                return cls(port, proc)
            except (OSError, ValueError, IndexError, KeyError):
                time.sleep(0.2)
        proc.kill()
        raise CDPError(f'browser did not open port {port}')

    @classmethod
    def attach(cls, port):
        """连上已经开着的（例如工具重启后）；连不上 → None。"""
        try:
            return cls(port)
        except Exception:
            return None

    def send(self, method, timeout=30, **params):
        if not self.lock.acquire(timeout=timeout + 5):   # 界面线程和后台线程共用一个连接；拿不到锁也不无限等
            raise CDPError(f'{method}: busy')
        try:
            return self._send(method, timeout, params)
        finally:
            self.lock.release()

    def _send(self, method, timeout, params):
        i = next(self.ids)
        try:
            self.ws.settimeout(timeout)
            self.ws.send(json.dumps({'id': i, 'method': method, 'params': params}))
            while True:
                m = json.loads(self.ws.recv())
                if m.get('id') == i:
                    break
        except Exception as e:
            raise CDPError(f'{method}: {e}') from e
        if 'error' in m:
            raise CDPError(f"{method}: {m['error'].get('message')}")
        return m.get('result', {})

    def eval(self, js, await_promise=False, timeout=30):
        r = self.send('Runtime.evaluate', timeout, expression=js, returnByValue=True, awaitPromise=await_promise)
        if 'exceptionDetails' in r:
            d = r['exceptionDetails']
            raise CDPError((d.get('exception') or {}).get('description') or d.get('text'))
        return r['result'].get('value')

    def url(self):
        return self.eval('location.href')

    def focus_emulation(self):
        """等于 DevTools 里的「Emulate a focused page」：页面一直当自己有焦点。"""
        self.send('Emulation.setFocusEmulationEnabled', enabled=True)

    def _win(self):
        return self.send('Browser.getWindowForTarget', targetId=self.target)

    def show(self, state):
        """'minimized' 藏到任务栏后台跑 / 'normal' 拿出来看。"""
        self.send('Browser.setWindowBounds', windowId=self._win()['windowId'], bounds={'windowState': state})

    def window_state(self):
        return self._win()['bounds']['windowState']

    def alive(self):
        if self.proc and self.proc.poll() is not None:
            return False
        try:
            return bool(_http(self.port, '/json/version'))
        except Exception:
            return False

    def close(self):
        """只关自己开的浏览器：先正常退出（登录状态写进资料夹），10 秒不退再强关。"""
        if self.proc:
            try:
                self.send('Browser.close', timeout=5)
                self.proc.wait(10)
            except Exception:
                self.proc.kill()
        try:
            self.ws.close()
        except Exception:
            pass
