"""Protheus 请假录入工具 · Leave File Auto-Fill · Lançamento de Afastamentos — 桌面程序（中文 / English / Português）

1. 选 Excel（「Lançamentos」页，Status = PRONTO）
2. 选模式和窗口数 → 生成脚本 → 每个窗口复制一份粘贴到 Protheus 网页的 F12 控制台（自动开始）
3. 控制台 copy(__a.json()) → 粘贴回来 → 写回 Excel 副本（原文件不动）
"""
import json
import os
import subprocess
import sys
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext

import ttkbootstrap as tb

import afast_core as core

RES = Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent))
APPDIR = Path(os.environ.get('APPDATA', Path.home())) / 'ProtheusAfastamento'
CFG = APPDIR / 'settings.json'
F = ('Microsoft YaHei UI', 10)
FB = ('Microsoft YaHei UI', 11, 'bold')
LANGS = {'中文': 'zh', 'English': 'en', 'Português': 'pt'}

# key → (中文, English, Português)
TX = {
    'title': ('Protheus 请假录入', 'Protheus Leave File', 'Afastamentos Protheus'),
    'sub': ('Leave File 批量录入 · 核对 · 汇总', 'Leave File bulk entry · check · summary', 'Lançamento em lote · conferência · resumo'),
    'lang': ('语言', 'Language', 'Idioma'),
    'help_b': ('使用说明', 'How to use', 'Como usar'),
    'help_t': ('使用说明', 'How to use', 'Como usar'),
    's1': ('Excel 名单', 'Excel list', 'Planilha'),
    's1d': ('「Lançamentos」页，只做 Status = PRONTO', 'Sheet "Lançamentos", only Status = PRONTO', 'Aba "Lançamentos", só Status = PRONTO'),
    'pick': ('选择 Excel', 'Choose Excel', 'Escolher Excel'),
    'change': ('更换', 'Change', 'Trocar'),
    'nofile': ('还没选文件', 'No file yet', 'Nenhum arquivo'),
    'loaded': ('{f}：{n} 条 PRONTO（Excel 第 {a}~{b} 行，{l} 批，{c} 条没有 CID）', '{f}: {n} PRONTO records (Excel rows {a}–{b}, {l} lotes, {c} without CID)',
               '{f}: {n} registros PRONTO (linhas {a}–{b}, {l} lotes, {c} sem CID)'),
    'stat_n': ('条记录', 'records', 'registros'), 'stat_l': ('批次', 'lotes', 'lotes'), 'stat_c': ('无 CID', 'no CID', 'sem CID'), 'stat_r': ('Excel 行号', 'Excel rows', 'linhas'),
    's2': ('分配到浏览器窗口', 'Split across browser windows', 'Dividir entre janelas'),
    's2d': ('按人分份，每个 Chrome 窗口粘贴一份，结果互不覆盖', 'Split by person, one script per Chrome window, results never clash',
            'Divide por pessoa, um script por janela do Chrome, sem misturar resultados'),
    'mode': ('做什么', 'Action', 'Ação'),
    'm_start': ('录入', 'Enter', 'Lançar'), 'm_check': ('核对（只看不改）', 'Check (read-only)', 'Conferir (só leitura)'),
    'win': ('窗口数', 'Windows', 'Janelas'),
    'adv': ('范围', 'Range', 'Intervalo'),
    'adv_all': ('全部 {n} 条', 'all {n}', 'todos os {n}'),
    'adv_sel': ('已选 {n} 条', '{n} selected', '{n} selecionados'),
    'from': ('从第', 'From row', 'Da linha'), 'to': ('到第', 'to', 'até'),
    'lote': ('批次', 'Lote', 'Lote'), 'limit': ('每窗最多', 'Max per window', 'Máx. por janela'),
    'rows': ('只做这些行', 'Only rows', 'Só as linhas'),
    'gen': ('生成脚本', 'Build scripts', 'Gerar scripts'),
    'tip': ('每个窗口：英文登录 Protheus → Leave File → F12 → Ctrl+Shift+P「Emulate a focused page」→ 粘贴回车。跑完在控制台输入 copy(__a.json())，回来点「粘贴结果」。',
            'Each window: log in to Protheus in English → Leave File → F12 → Ctrl+Shift+P "Emulate a focused page" → paste, Enter. When done run copy(__a.json()) and click "Paste result" here.',
            'Cada janela: Protheus em inglês → Leave File → F12 → Ctrl+Shift+P "Emular uma página em foco" → colar, Enter. No fim rode copy(__a.json()) e clique "Colar resultado" aqui.'),
    'w_t': ('窗口 {k}', 'Window {k}', 'Janela {k}'),
    'w_rows': ('第 {a}–{b} 行 · {n} 条', 'rows {a}–{b} · {n}', 'linhas {a}–{b} · {n}'),
    'w_copy': ('复制脚本', 'Copy script', 'Copiar script'),
    'w_paste': ('粘贴结果', 'Paste result', 'Colar resultado'),
    'w_wait': ('等待结果', 'Waiting for result', 'Aguardando'),
    'w_got': ('已收到 {m}/{n} 条', 'received {m}/{n}', 'recebidos {m}/{n}'),
    'w_copied': ('窗口 {k} 的脚本已复制，去 Chrome 粘贴', 'Window {k} script copied: paste it in Chrome', 'Script da janela {k} copiado: cole no Chrome'),
    'w_cmd': ('复制 copy(__a.json())', 'Copy copy(__a.json())', 'Copiar copy(__a.json())'),
    'w_none': ('选好做什么和窗口数，点「生成脚本」：每个窗口会出现一张卡片', 'Pick the action and the number of windows, then "Build scripts": one card per window appears', 'Escolha a ação e o número de janelas e clique "Gerar scripts": aparece um cartão por janela'),
    'w_wrong': ('这段结果里没有窗口 {k} 的行（可能是别的窗口的，或者剪贴板被覆盖了）', 'This result has no rows of window {k} (another window? clipboard overwritten?)',
                'Este resultado não tem linhas da janela {k} (outra janela? área de transferência sobrescrita?)'),
    's3': ('汇总', 'Summary', 'Resumo'),
    's3d': ('合并所有窗口的结果，写成一份 Excel（中葡双语 + 人工审查页）', 'Merge all windows into one Excel (with Portuguese + manual review sheet)',
            'Junta todas as janelas numa planilha (com português + aba de revisão manual)'),
    'write': ('生成汇总 Excel', 'Build summary Excel', 'Gerar planilha resumo'),
    'open': ('打开', 'Open', 'Abrir'),
    'k_ok': ('成功', 'done', 'lançados'), 'k_exists': ('已存在', 'already there', 'já existiam'), 'k_overlap': ('日期重叠', 'overlap', 'sobrepostos'),
    'k_fail': ('失败', 'failed', 'falhas'), 'k_review': ('需人工看', 'need a look', 'revisar'),
    'written': ('已生成（原文件没动）：{p}', 'Written (original untouched): {p}', 'Gerado (original intacto): {p}'),
    'no_xlsx': ('请先选择 Excel', 'Choose the Excel file first', 'Escolha a planilha primeiro'),
    'no_res': ('还没有任何窗口的结果', 'No window results yet', 'Nenhum resultado ainda'),
    'bad_num': ('行号 / 批次 / 条数要填数字', 'Rows / lote / max must be numbers', 'Linhas / lote / máx. devem ser números'),
    'bad_json': ('剪贴板里不是 copy(__a.json()) 的结果：', 'The clipboard is not copy(__a.json()) output: ', 'A área de transferência não é o resultado de copy(__a.json()): '),
    'none_sel': ('这个范围里没有记录（本文件的行号是 {a}~{b}）', 'No records in this range (this file uses rows {a}–{b})', 'Nenhum registro neste intervalo (este arquivo usa as linhas {a}–{b})'),
    'regen': ('重新生成会清掉已粘贴的结果，继续吗？', 'Building again clears the pasted results. Continue?', 'Gerar de novo apaga os resultados colados. Continuar?'),
    'ready': ('就绪', 'Ready', 'Pronto'),
    'got_w': ('已收到 {m}/{n} 个窗口的结果', 'results from {m}/{n} windows', 'resultados de {m}/{n} janelas'),
    'help': ("""每条记录脚本会做：搜工号 → 选绿色行（紫色是转岗旧记录，不选）→ Maintenance → 翻完所有记录，已有同代码同开始日就跳过（防重复）
→ 新增一行 → Absence Code → Leave Dt.（关账提示点 Yes）→ Days No.（核对结束日 = Excel Data Fim）→ CID（为空跳过；F3 → 搜索 → 第一行 → OK）→ Confirm → Success 点 Close。

使用：
1. 浏览器打开 Protheus → Leave File 主页面；搜索框左边 ||| 选 Registration。
2. 本工具选 Excel → 生成脚本 → 窗口卡片上「复制脚本」→ F12 → Console → 粘贴回车 → 用鼠标点一下网页空白处（网页需要焦点，切到别的窗口会暂停）。
   · Protheus 登录时语言选 English（脚本只认英文界面）；脚本只粘贴一次（重贴前先按 F5）。
   · 切到别的窗口也继续跑：F12 里按 Ctrl+Shift+P，输入 focus，选「模拟页面处于焦点 / Emulate a focused page」（葡语 Chrome：Emular uma página em foco）。开发者工具不要关。
   · 固定窗口：点 Chrome 后按 Win+← 固定在左半屏（或放第二个显示器）。不要最小化、不要被完全挡住、不要切标签页；屏幕不能熄灭/锁屏，电脑不能睡眠。
3. 建议先测 1~10 条，没问题再全部。中途停止：__a.stop()（做完当前这条才停）。再次运行会跳过已成功/已存在的。
4. 出错时：这条记为失败，不保存关掉维护页，继续下一条；弹窗也会自己关（Close/OK；「有未保存的修改」点 Exit page，绝不点 Save）。只有试 4 次都回不到主页面才整体停下（⛔）——看页面处理，不保存点 Close，再运行。
5. 检查：选「检查」模式，只打开维护页核对，不改任何数据。
6. 窗口数：选 2~6 会按人分成几份（同一个人只在一份里），每个 Chrome 窗口粘贴一份，结果分开存、互不覆盖。
7. 汇总：每个窗口跑完在控制台输入 copy(__a.json()) → 回本工具点那个窗口卡片上的「粘贴结果」→ 全部收到后点「生成汇总 Excel」→ 生成 <原名>_resultado.xlsx：「Revisão manual」人工审查页（原因 + 建议，中葡）、「Resultado resumo」按批次汇总、Lançamentos 末尾结果列（另加葡语列），绿=好 红=要看 黄=不一致。

控制台命令：__a.start({from:4, limit:10})  __a.check({from:2, to:13})  __a.stop()  __a.summary()  copy(__a.report())  copy(__a.json())
结果存在浏览器 localStorage，换电脑/换浏览器不共享。""",
             """For each record the script: searches the registration → picks the GREEN row (purple = old transfer record, never) → Maintenance → reads all records and skips if the same code + start date already exists
→ adds a row → Absence Code → Leave Dt. (closed-period warning → Yes) → Days No. (checks End Leav.Dt. = Excel Data Fim) → CID (empty → skip; F3 → search → first row → OK) → Confirm → Success → Close.

How to use:
1. Open Protheus → Leave File main page; set the search box (||| at its left) to Registration.
2. Here: choose the Excel → Build scripts → "Copy script" on a window card → F12 → Console → paste, Enter → click an empty spot of the page (it needs focus; switching windows pauses it).
   · Log in to Protheus with language English (the script only knows the English UI); paste the script once (press F5 before pasting again).
   · To keep running while you use other windows: in F12 press Ctrl+Shift+P, type focus, choose "Emulate a focused page" (Portuguese Chrome: Emular uma página em foco). Keep DevTools open.
   · Fix the window: click Chrome and press Win+← to snap it to the left half (or use a second monitor). Do not minimize it, cover it completely or switch tabs; the screen must not turn off/lock and the PC must not sleep.
3. Test 1–10 records first, then all. Stop: __a.stop() (after the current record). Running again skips done / already-there records.
4. On an error the record is marked failed, the maintenance page is closed without saving and the run goes on; popups are closed too (Close/OK; "changes not saved" → Exit page, never Save). It only stops (⛔) if it cannot get back to the main page after 4 tries — handle it, Close without saving, run again.
5. Check mode only opens the maintenance page and compares; nothing is changed.
6. Windows: 2–6 splits the list by person (one employee is never in two parts); paste one script per Chrome window; results are kept apart.
7. Summary: when a window finishes run copy(__a.json()) → here click "Paste result" on that window's card → when all are in, "Build summary Excel" → <name>_resultado.xlsx with a "Revisão manual" review sheet (reason + advice), "Resultado resumo" per lote and result columns in Lançamentos (green = ok, red = look, yellow = mismatch).

Console: __a.start({from:4, limit:10})  __a.check({from:2, to:13})  __a.stop()  __a.summary()  copy(__a.report())  copy(__a.json())
Results live in the browser's localStorage (not shared between browsers/computers).""",
             """Para cada registro o script: pesquisa a matrícula → escolhe a linha VERDE (roxo = registro antigo de transferência, nunca) → Maintenance → lê todos os registros e pula se o mesmo código + data de início já existe
→ inclui uma linha → Absence Code → Leave Dt. (aviso de período fechado → Sim) → Days No. (confere End Leav.Dt. = Data Fim do Excel) → CID (vazio → pula; F3 → pesquisa → primeira linha → OK) → Confirm → Sucesso → Close.

Como usar:
1. Abra o Protheus → tela principal Leave File; na pesquisa (||| à esquerda) escolha Registration/Matrícula.
2. Aqui: escolha o Excel → Gerar scripts → "Copiar script" no cartão da janela → F12 → Console → colar, Enter → clique numa área vazia da página (precisa de foco; trocar de janela pausa).
   · Entre no Protheus com o idioma English (o script só conhece a tela em inglês); cole o script uma vez só (aperte F5 antes de colar de novo).
   · Para continuar rodando enquanto usa outras janelas: no F12 aperte Ctrl+Shift+P, digite foco e escolha "Emular uma página em foco" (Chrome em inglês: Emulate a focused page). Não feche o DevTools.
   · Fixe a janela: clique no Chrome e aperte Win+← para prendê-lo na metade esquerda (ou use um segundo monitor). Não minimize, não cubra a janela inteira, não troque de aba; a tela não pode apagar/bloquear e o PC não pode suspender.
3. Teste 1–10 registros antes de rodar tudo. Parar: __a.stop() (após o registro atual). Rodar de novo pula os já feitos.
4. Em caso de erro o registro fica como falha, a manutenção é fechada sem salvar e o script segue; as janelas também são fechadas (Close/OK; "alterações não salvas" → Exit page, nunca Save). Só para tudo (⛔) se não conseguir voltar à tela principal em 4 tentativas — resolva, Close sem salvar, rode de novo.
5. Conferir: só abre a manutenção e compara, não altera nada.
6. Janelas: 2–6 divide a lista por pessoa (um funcionário nunca fica em duas partes); cole um script por janela do Chrome; os resultados ficam separados.
7. Resumo: quando a janela terminar rode copy(__a.json()) → aqui clique "Colar resultado" no cartão dessa janela → com todas recebidas, "Gerar planilha resumo" → <nome>_resultado.xlsx com a aba "Revisão manual" (motivo + ação sugerida), "Resultado resumo" por lote e as colunas de resultado em Lançamentos (verde = ok, vermelho = verificar, amarelo = divergente).

Console: __a.start({from:4, limit:10})  __a.check({from:2, to:13})  __a.stop()  __a.summary()  copy(__a.report())  copy(__a.json())
Os resultados ficam no localStorage do navegador (não são compartilhados entre navegadores/computadores)."""),
}


def default_lang():
    """第一次打开：系统是中文 → 中文，葡语 → 葡语，其他 → 英语"""
    import locale
    loc = (locale.getlocale()[0] or '').lower()
    return 'zh' if loc.startswith(('zh', 'chinese')) else 'pt' if loc.startswith(('pt', 'portuguese')) else 'en'


def load_cfg():
    base = {'lang': default_lang(), 'xlsx': ''}
    try:
        return {**base, **json.loads(CFG.read_text(encoding='utf-8'))}
    except Exception:
        return base


def save_cfg(cfg):
    APPDIR.mkdir(parents=True, exist_ok=True)
    CFG.write_text(json.dumps(cfg, ensure_ascii=False, indent=1), encoding='utf-8')


def to_clip(text, path):
    path.write_text(text, encoding='utf-8')
    subprocess.run(['powershell', '-NoProfile', '-Command', f"Get-Content -Raw -Encoding UTF8 -LiteralPath '{path}' | Set-Clipboard"],
                   check=True, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))


def ints(s):
    return [int(x) for x in s.replace(',', ' ').split()]


# ---------- 界面：浅灰底 + 白卡片 + 一个主色（参照 Linear / Vercel 这类工具：少字、一眼看懂下一步） ----------
BG, CARD, LINE, INK, MUTED, ACCENT, OK_C, WARN_C, BAD_C = '#F4F6FA', '#FFFFFF', '#E4E7EC', '#101828', '#667085', '#2563EB', '#16A34A', '#D97706', '#DC2626'
UI = 'Microsoft YaHei UI'
F_T, F_H, F_B, F_S, F_N = (UI, 15, 'bold'), (UI, 12, 'bold'), (UI, 10), (UI, 9), ('Segoe UI Semibold', 18)
SESSION = APPDIR / 'session.json'


class App:
    def __init__(self, root):
        self.root = root
        self.cfg = load_cfg()
        self.data = None
        self.parts = []           # [{'k', 'rows':[r…], 'a', 'b', 'n', 'ns', 'path', 'res'(粘贴的结果文本或 None)}]
        self.last = None          # 最近一次汇总：(路径, 统计)
        self.adv_open = False
        root.geometry('1240x860')
        root.minsize(1080, 700)
        root.configure(bg=BG)
        self.vars = {k: tk.StringVar(value=d) for k, d in (('mode', 'start'), ('win', '1'), ('from', ''), ('to', ''), ('lote', ''), ('limit', ''), ('rows', ''))}
        if self.cfg['xlsx'] and Path(self.cfg['xlsx']).exists():
            self.load(self.cfg['xlsx'], quiet=True)
            self.restore()
        self.build()

    def t(self, k):
        return TX[k][core.LI[self.cfg['lang']]]

    # ---------- 小部件 ----------
    def card(self, parent, n, title, desc):
        c = tk.Frame(parent, bg=CARD, highlightbackground=LINE, highlightthickness=1)
        c.pack(fill='x', pady=(0, 14))
        hd = tk.Frame(c, bg=CARD)
        hd.pack(fill='x', padx=20, pady=(14, 0))
        tk.Label(hd, text=str(n), font=('Segoe UI Semibold', 10), bg=ACCENT, fg='white', width=2).pack(side='left')
        tk.Label(hd, text=title, font=F_H, bg=CARD, fg=INK).pack(side='left', padx=(10, 8))
        tk.Label(hd, text=desc, font=F_S, bg=CARD, fg=MUTED).pack(side='left')
        body = tk.Frame(c, bg=CARD)
        body.pack(fill='x', padx=20, pady=(10, 14))
        return hd, body

    def seg(self, parent, var, items, cmd=None):
        """分段按钮（像 iOS 的 segmented control）：点一下就选中，不用下拉/滚动。"""
        f = tk.Frame(parent, bg=CARD)
        for val, label in items:
            tb.Radiobutton(f, text=label, value=val, variable=var, bootstyle='primary-outline-toolbutton', command=cmd).pack(side='left')
        return f

    def tile(self, parent, val, label, color=ACCENT):
        b = tk.Frame(parent, bg=BG, padx=14, pady=6)
        b.pack(side='left', padx=(0, 10))
        tk.Label(b, text=str(val), font=F_N, bg=BG, fg=color).pack(anchor='w')
        tk.Label(b, text=label, font=F_S, bg=BG, fg=MUTED).pack(anchor='w')

    # ---------- 布局 ----------
    def build(self):
        for w in self.root.winfo_children():
            w.destroy()
        self.root.title(self.t('title'))
        top = tk.Frame(self.root, bg=CARD, highlightbackground=LINE, highlightthickness=1)
        top.pack(fill='x')
        try:
            self._logo = tk.PhotoImage(file=str(RES / 'icon.png')).subsample(7, 7)
            tk.Label(top, image=self._logo, bg=CARD).pack(side='left', padx=(22, 10), pady=12)
        except tk.TclError:
            pass
        tt = tk.Frame(top, bg=CARD)
        tt.pack(side='left')
        tk.Label(tt, text=self.t('title'), font=F_T, bg=CARD, fg=INK).pack(anchor='w')
        tk.Label(tt, text=self.t('sub'), font=F_S, bg=CARD, fg=MUTED).pack(anchor='w')
        rt = tk.Frame(top, bg=CARD)
        rt.pack(side='right', padx=22)
        tb.Button(rt, text='?  ' + self.t('help_b'), bootstyle='secondary-outline', command=self.show_help).pack(side='right')
        lang = tb.Combobox(rt, values=list(LANGS), state='readonly', width=10)
        lang.set(next(k for k, v in LANGS.items() if v == self.cfg['lang']))
        lang.bind('<<ComboboxSelected>>', lambda e: self.set_lang(LANGS[lang.get()]))
        lang.pack(side='right', padx=10)

        self.status = tk.Label(self.root, text=self.t('ready'), anchor='w', font=F_S, bg=BG, fg=MUTED, padx=24, pady=6)
        self.status.pack(side='bottom', fill='x')
        self.footer(tk.Frame(self.root, bg=CARD, highlightbackground=LINE, highlightthickness=1))
        body = tk.Frame(self.root, bg=BG)
        body.pack(fill='both', expand=True, padx=24, pady=(18, 0))

        # 1 Excel
        hd, b1 = self.card(body, 1, self.t('s1'), self.t('s1d'))
        row = tk.Frame(b1, bg=CARD)
        row.pack(fill='x')
        left = tk.Frame(row, bg=CARD)
        left.pack(side='left', fill='y')
        tb.Button(left, text=self.t('change') if self.data else self.t('pick'), bootstyle='primary' if not self.data else 'secondary-outline',
                  command=self.pick).pack(anchor='w')
        tk.Label(left, text=Path(self.cfg['xlsx']).name if self.data else self.t('nofile'), font=F_B, bg=CARD,
                 fg=INK if self.data else MUTED, wraplength=380, justify='left').pack(anchor='w', pady=(8, 0))
        if self.data:
            d = self.data
            tiles = tk.Frame(row, bg=CARD)
            tiles.pack(side='right')
            for val, k in ((len(d), 'stat_n'), (len({x['lote'] for x in d}), 'stat_l'), (sum(1 for x in d if not x['cid']), 'stat_c'), (f"{d[0]['r']}–{d[-1]['r']}", 'stat_r')):
                self.tile(tiles, val, self.t(k))

        # 2 分配
        hd, b2 = self.card(body, 2, self.t('s2'), self.t('s2d'))
        ctl = tk.Frame(b2, bg=CARD)
        ctl.pack(fill='x')
        tk.Label(ctl, text=self.t('mode'), font=F_S, bg=CARD, fg=MUTED).pack(side='left', padx=(0, 8))
        self.seg(ctl, self.vars['mode'], [('start', self.t('m_start')), ('check', self.t('m_check'))]).pack(side='left')
        tk.Label(ctl, text=self.t('win'), font=F_S, bg=CARD, fg=MUTED).pack(side='left', padx=(28, 8))
        self.seg(ctl, self.vars['win'], [(str(i), f' {i} ') for i in range(1, 7)]).pack(side='left')
        sel = self.selection(quiet=True)
        rng = self.t('adv_sel').format(n=len(sel)) if sel is not None and self.data and len(sel) != len(self.data) else self.t('adv_all').format(n=len(self.data or []))
        tb.Button(ctl, text=f"{self.t('adv')}: {rng}  {'▴' if self.adv_open else '▾'}", bootstyle='link', command=self.toggle_adv).pack(side='left', padx=(24, 0))
        tb.Button(ctl, text=self.t('gen'), bootstyle='primary', command=self.gen).pack(side='right')
        if self.adv_open:
            adv = tk.Frame(b2, bg=BG, padx=12, pady=10)
            adv.pack(fill='x', pady=(12, 0))
            for k, w in (('from', 7), ('to', 7), ('lote', 6), ('limit', 6), ('rows', 26)):
                tk.Label(adv, text=self.t(k), font=F_S, bg=BG, fg=MUTED).pack(side='left', padx=(0, 4))
                e = tb.Entry(adv, textvariable=self.vars[k], width=w)
                e.pack(side='left', padx=(0, 14))
                e.bind('<FocusOut>', lambda ev: self.build())
        if self.parts:
            tr = tk.Frame(b2, bg=CARD)
            tr.pack(fill='x', pady=(12, 6))
            tk.Label(tr, text=self.t('tip'), font=F_S, bg=CARD, fg=MUTED, wraplength=900, justify='left').pack(side='left')
            tb.Button(tr, text=self.t('w_cmd'), bootstyle='link', command=lambda: self.clip_small('copy(__a.json())')).pack(side='right')
            grid = tk.Frame(b2, bg=CARD)
            grid.pack(fill='x')
            cols = 3 if len(self.parts) > 1 else 1
            for i, p in enumerate(self.parts):
                self.win_card(grid, p).grid(row=i // cols, column=i % cols, padx=(0, 12), pady=(0, 10), sticky='nsew')
            for c in range(cols):
                grid.columnconfigure(c, weight=1, uniform='w')
        else:
            tk.Label(b2, text=self.t('w_none'), font=F_S, bg=CARD, fg=MUTED).pack(anchor='w', pady=(14, 0))


    def footer(self, bar):
        """第 3 步固定在窗口底部：收到几个窗口的结果 + 生成汇总 + 统计数字。"""
        bar.pack(side='bottom', fill='x')
        inner = tk.Frame(bar, bg=CARD)
        inner.pack(fill='x', padx=24, pady=12)
        tk.Label(inner, text='3', font=('Segoe UI Semibold', 10), bg=ACCENT, fg='white', width=2).pack(side='left')
        tk.Label(inner, text=self.t('s3'), font=F_H, bg=CARD, fg=INK).pack(side='left', padx=(10, 8))
        got = sum(1 for p in self.parts if p['res'])
        tk.Label(inner, text=self.t('got_w').format(m=got, n=len(self.parts)) if self.parts else self.t('s3d'), font=F_S, bg=CARD,
                 fg=OK_C if self.parts and got == len(self.parts) else MUTED).pack(side='left')
        tb.Button(inner, text=self.t('write'), bootstyle='success', command=self.write).pack(side='right')
        if self.last:
            tb.Button(inner, text=self.t('open'), bootstyle='secondary-outline', command=self.open_out).pack(side='right', padx=10)
            st = self.last[1]
            for k, color in (('review', BAD_C if st['review'] else MUTED), ('fail', BAD_C), ('overlap', WARN_C), ('exists', ACCENT), ('ok', OK_C)):
                b = tk.Frame(inner, bg=CARD)
                b.pack(side='right', padx=12)
                tk.Label(b, text=str(st[k]), font=('Segoe UI Semibold', 15), bg=CARD, fg=color).pack(side='left')
                tk.Label(b, text=' ' + self.t('k_' + k), font=F_S, bg=CARD, fg=MUTED).pack(side='left', pady=(5, 0))

    def win_card(self, parent, p):
        got = p['res'] is not None
        c = tk.Frame(parent, bg=CARD, highlightbackground=OK_C if got else LINE, highlightthickness=2 if got else 1, padx=14, pady=9)
        hd = tk.Frame(c, bg=CARD)
        hd.pack(fill='x')
        tk.Label(hd, text=self.t('w_t').format(k=p['k']), font=(UI, 11, 'bold'), bg=CARD, fg=INK).pack(side='left')
        tk.Label(hd, text='●', font=F_S, bg=CARD, fg=OK_C if got else '#CBD5E1').pack(side='right')
        st = self.t('w_got').format(m=p['got'], n=p['n']) if got else self.t('w_wait')
        tk.Label(hd, text=st, font=F_S, bg=CARD, fg=OK_C if got else MUTED).pack(side='right', padx=4)
        tk.Label(c, text=self.t('w_rows').format(a=p['a'], b=p['b'], n=p['n']), font=F_S, bg=CARD, fg=MUTED).pack(anchor='w', pady=(1, 7))
        bt = tk.Frame(c, bg=CARD)
        bt.pack(fill='x')
        tb.Button(bt, text=self.t('w_copy'), bootstyle='primary', command=lambda: self.copy_part(p)).pack(side='left')
        tb.Button(bt, text=self.t('w_paste'), bootstyle='success-outline' if not got else 'success', command=lambda: self.paste_part(p)).pack(side='left', padx=8)
        return c

    def show_help(self):
        w = tb.Toplevel(self.root)
        w.title(self.t('help_t'))
        try:
            w.iconbitmap(str(RES / 'icon.ico'))
        except tk.TclError:
            pass
        w.geometry('760x640')
        w.configure(bg=CARD)
        tx = scrolledtext.ScrolledText(w, wrap='char' if self.cfg['lang'] == 'zh' else 'word', font=(UI, 10), relief='flat', bg=CARD, fg=INK,
                                       padx=22, pady=18, spacing1=2, spacing3=4)
        tx.insert('1.0', self.t('help'))
        tx.configure(state='disabled')
        tx.pack(fill='both', expand=True)

    def set_status(self, s, color=MUTED):
        self.status.configure(text=s, fg=color)

    def set_lang(self, lang):
        self.cfg['lang'] = lang
        save_cfg(self.cfg)
        self.build()

    def toggle_adv(self):
        self.adv_open = not self.adv_open
        self.build()

    # ---------- 1 ----------
    def pick(self):
        p = filedialog.askopenfilename(filetypes=[('Excel', '*.xlsx *.xlsm')], initialdir=str(Path(self.cfg['xlsx']).parent) if self.cfg['xlsx'] else None)
        if p:
            self.load(p)
            self.parts, self.last = [], None
            self.save_session()
            self.build()

    def load(self, p, quiet=False):
        try:
            self.data = core.read_xlsx(p)
        except Exception as e:
            self.data = None
            if not quiet:
                messagebox.showerror(self.t('title'), f'{p}\n\n{e}')
            return
        self.cfg['xlsx'] = p
        save_cfg(self.cfg)

    # ---------- 2 ----------
    def selection(self, quiet=False):
        if not self.data:
            return None
        v = {k: x.get().strip() for k, x in self.vars.items()}
        try:
            num = {k: int(v[k]) if v[k] else None for k in ('from', 'to', 'lote')}
            rows = set(ints(v['rows'])) or None
        except ValueError:
            if not quiet:
                messagebox.showwarning(self.t('title'), self.t('bad_num'))
            return None
        return [d for d in self.data if (not rows or d['r'] in rows) and (not num['lote'] or d['lote'] == num['lote'])
                and (not num['from'] or d['r'] >= num['from']) and (not num['to'] or d['r'] <= num['to'])]

    def gen(self):
        if not self.data:
            return messagebox.showwarning(self.t('title'), self.t('no_xlsx'))
        sel = self.selection()
        if sel is None:
            return
        if not sel:
            return messagebox.showwarning(self.t('title'), self.t('none_sel').format(a=self.data[0]['r'], b=self.data[-1]['r']))
        try:
            limit = int(self.vars['limit'].get()) if self.vars['limit'].get().strip() else None
        except ValueError:
            return messagebox.showwarning(self.t('title'), self.t('bad_num'))
        if any(p['res'] for p in self.parts) and not messagebox.askyesno(self.t('title'), self.t('regen')):
            return
        mode, win = self.vars['mode'].get(), int(self.vars['win'].get())
        auto = core.autorun_cmd(mode, limit=limit, all=mode == 'check')
        APPDIR.mkdir(parents=True, exist_ok=True)
        self.parts, self.last = [], None
        chunks = core.split_parts(sel, win)
        for k, part in enumerate(chunks, 1):
            ns = '' if len(chunks) == 1 else f'_w{k}'
            path = APPDIR / f'script_w{k}.js'
            path.write_text(core.build_script(part, self.cfg['lang'], auto, ns=ns), encoding='utf-8')
            self.parts.append({'k': k, 'rows': [x['r'] for x in part], 'a': part[0]['r'], 'b': part[-1]['r'], 'n': len(part),
                               'ns': ns, 'path': str(path), 'res': None, 'got': 0})
        self.save_session()
        self.build()
        self.copy_part(self.parts[0])

    def copy_part(self, p):
        to_clip(Path(p['path']).read_text(encoding='utf-8'), Path(p['path']))
        self.set_status('✓ ' + self.t('w_copied').format(k=p['k']), OK_C)

    def clip_small(self, s):
        self.root.clipboard_clear()
        self.root.clipboard_append(s)
        self.set_status('✓ ' + s, OK_C)

    def paste_part(self, p):
        try:
            s = self.root.clipboard_get().strip().strip("'")
            res, chk = core.parse_results(s)
        except tk.TclError:
            return messagebox.showerror(self.t('title'), self.t('bad_json'))
        except Exception as e:
            return messagebox.showerror(self.t('title'), self.t('bad_json') + str(e))
        mine = (set(res) | set(chk)) & set(p['rows'])
        if not mine:
            return messagebox.showerror(self.t('title'), self.t('w_wrong').format(k=p['k']))
        p['res'], p['got'] = s, len(mine)
        self.save_session()
        self.build()
        self.set_status('✓ ' + self.t('w_t').format(k=p['k']) + ' · ' + self.t('w_got').format(m=len(mine), n=p['n']), OK_C)

    # ---------- 3 ----------
    def write(self):
        if not self.cfg['xlsx']:
            return messagebox.showwarning(self.t('title'), self.t('no_xlsx'))
        chunks = [p['res'] for p in self.parts if p['res']]
        if not chunks:
            return messagebox.showwarning(self.t('title'), self.t('no_res'))
        try:
            out, _ = core.writeback(self.cfg['xlsx'], chunks, self.cfg['lang'])
        except PermissionError as e:
            return messagebox.showerror(self.t('title'), f'{e}\n\nExcel?')
        except Exception as e:
            return messagebox.showerror(self.t('title'), self.t('bad_json') + str(e))
        res, chk = core.parse_results(chunks)
        self.last = (str(out), core.summarize(res, chk, {r for p in self.parts for r in p['rows']}))
        self.save_session()
        self.build()
        self.set_status('✓ ' + self.t('written').format(p=out), OK_C)

    def open_out(self):
        if self.last and Path(self.last[0]).exists():
            os.startfile(self.last[0])

    # ---------- 会话：关掉再打开，分好的窗口和粘贴的结果都还在 ----------
    def save_session(self):
        APPDIR.mkdir(parents=True, exist_ok=True)
        SESSION.write_text(json.dumps({'xlsx': self.cfg['xlsx'], 'parts': self.parts, 'last': self.last}, ensure_ascii=False), encoding='utf-8')

    def restore(self):
        try:
            s = json.loads(SESSION.read_text(encoding='utf-8'))
        except Exception:
            return
        if s.get('xlsx') == self.cfg['xlsx'] and all(Path(p['path']).exists() for p in s.get('parts', [])):
            self.parts, self.last = s.get('parts', []), s.get('last')


def selftest(xlsx, outdir):
    """exe 自检：读 Excel → 生成三种语言脚本 → 多窗口分 3 份 → 用两份假结果合并写回。"""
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
    (out / 'selftest.txt').write_text(f'OK {len(d)} parts={[len(x) for x in parts]} {p} {s}', encoding='utf-8')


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
        root.mainloop()
