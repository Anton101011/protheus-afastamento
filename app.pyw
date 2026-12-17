"""Protheus 请假录入工具 · Leave File Auto-Fill · Lançamento de Afastamentos — 桌面程序（中文 / English / Português）

1. 选 Excel（「Lançamentos」页，Status = PRONTO）
2. 选范围 → 复制脚本 → 粘贴到 Protheus 网页的 F12 控制台（自动开始录入或检查）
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
    'title': ('Protheus 请假录入工具', 'Protheus Leave File Auto-Fill', 'Lançamento de Afastamentos Protheus'),
    'lang': ('语言', 'Language', 'Idioma'),
    's1': ('1. Excel 名单', '1. Excel list', '1. Planilha Excel'),
    'pick': ('选择 Excel…', 'Choose Excel…', 'Escolher Excel…'),
    'need': ('需要「Lançamentos」页，列：Lote、Matrícula、Colaborador、Código Ausência、Data Afastamento、Dias、Data Fim、CID、Status（只做 PRONTO）',
             'Needs sheet "Lançamentos" with: Lote, Matrícula, Colaborador, Código Ausência, Data Afastamento, Dias, Data Fim, CID, Status (PRONTO only)',
             'Precisa da aba "Lançamentos" com: Lote, Matrícula, Colaborador, Código Ausência, Data Afastamento, Dias, Data Fim, CID, Status (só PRONTO)'),
    'loaded': ('{f}：{n} 条 PRONTO（Excel 第 {a}~{b} 行，{l} 批，{c} 条没有 CID）', '{f}: {n} PRONTO records (Excel rows {a}–{b}, {l} lotes, {c} without CID)',
               '{f}: {n} registros PRONTO (linhas {a}–{b}, {l} lotes, {c} sem CID)'),
    's2': ('2. 生成脚本', '2. Build the script', '2. Gerar o script'),
    'mode': ('做什么', 'Action', 'Ação'),
    'm_start': ('录入（成功/已存在的自动跳过）', 'Enter records (done ones are skipped)', 'Lançar (já feitos são pulados)'),
    'm_check': ('检查（只看不改）', 'Check (read-only)', 'Conferir (só leitura)'),
    'm_load': ('只加载，不自动开始', 'Load only, do not start', 'Só carregar, sem iniciar'),
    'from': ('从第', 'From row', 'Da linha'), 'to': ('到第', 'to row', 'até'), 'row': ('行', '', ''),
    'lote': ('批次 Lote', 'Lote', 'Lote'), 'limit': ('最多几条', 'Max records', 'Máx. registros'),
    'rows': ('或只做这些行（空格分隔）', 'Or only these rows (space-separated)', 'Ou só estas linhas (separadas por espaço)'),
    'copy': ('复制脚本', 'Copy script', 'Copiar script'),
    'copied': ('已复制到剪贴板（{n} 条，{k} KB），也存在：\n{p}\n\n到 Protheus「Leave File」主页面 → F12 → Console → 粘贴回车 → 用鼠标点一下网页空白处。',
               'Copied to the clipboard ({n} records, {k} KB), also saved to:\n{p}\n\nOn the Protheus "Leave File" main page → F12 → Console → paste, Enter → click an empty spot of the page.',
               'Copiado ({n} registros, {k} KB), salvo também em:\n{p}\n\nNa tela principal "Leave File" do Protheus → F12 → Console → colar, Enter → clique numa área vazia da página.'),
    's3': ('3. 结果写回 Excel', '3. Write results back to Excel', '3. Gravar resultado no Excel'),
    'copy_cmd': ('复制命令 copy(__a.json())', 'Copy command copy(__a.json())', 'Copiar comando copy(__a.json())'),
    'write': ('写回 Excel', 'Write to Excel', 'Gravar no Excel'),
    'written': ('已写入副本（原文件没动）：\n{p}\n\n{s}', 'Written to a copy (original untouched):\n{p}\n\n{s}', 'Gravado numa cópia (original intacto):\n{p}\n\n{s}'),
    'open': ('打开文件夹', 'Open folder', 'Abrir pasta'),
    'no_xlsx': ('请先选择 Excel', 'Choose the Excel file first', 'Escolha a planilha primeiro'),
    'bad_num': ('行号 / 批次 / 条数要填数字', 'Rows / lote / max must be numbers', 'Linhas / lote / máx. devem ser números'),
    'bad_json': ('内容不是 copy(__a.json()) 的结果：', 'This is not copy(__a.json()) output: ', 'Isto não é o resultado de copy(__a.json()): '),
    'none_sel': ('这个范围里没有记录。\n\n这个文件的行号是 {a}~{b}（原总表的行号，看 Excel 的「Linha original」列）。\n「从第 / 到第」留空 = 全部。',
                 'No records in this range.\n\nThis file uses row numbers {a}–{b} (original sheet rows, see the "Linha original" column).\nLeave From/To empty = all.',
                 'Nenhum registro neste intervalo.\n\nEste arquivo usa as linhas {a}–{b} (linhas da planilha original, coluna "Linha original").\nDeixe "Da linha / até" vazio = todos.'),
    'range_hint': ('（本文件 {a}~{b}，留空 = 全部）', '(this file: {a}–{b}; empty = all)', '(este arquivo: {a}–{b}; vazio = todos)'),
    'help_t': ('说明', 'Help', 'Ajuda'),
    'sub': ('Leave File 批量录入 · 核对 · 写回 Excel', 'Leave File bulk entry · check · Excel write-back', 'Lançamento em lote · conferência · retorno ao Excel'),
    'win': ('同时开几个窗口', 'Browser windows in parallel', 'Janelas em paralelo'),
    'win_hint': ('多于 1 个时：按人分成几份，每个窗口粘贴一份，结果互不覆盖', 'More than 1: split by person, paste one script per window; results never clash',
                 'Mais de 1: divide por pessoa, um script por janela; os resultados não se misturam'),
    'part': ('第 {k} 份：第 {a}~{b} 行，{n} 条', 'Part {k}: rows {a}–{b}, {n} records', 'Parte {k}: linhas {a}–{b}, {n} registros'),
    'copy_k': ('复制', 'Copy', 'Copiar'),
    'parts_t': ('已生成 {n} 份脚本：每个 Chrome 窗口登录 Protheus（English）→ Leave File → F12 → 粘贴其中一份。第 1 份已在剪贴板。',
                '{n} scripts ready: in each Chrome window log in to Protheus (English) → Leave File → F12 → paste one of them. Part 1 is on the clipboard.',
                '{n} scripts prontos: em cada janela do Chrome entre no Protheus (English) → Leave File → F12 → cole um deles. A parte 1 já está na área de transferência.'),
    'k_copied': ('第 {k} 份已复制到剪贴板', 'Part {k} copied to the clipboard', 'Parte {k} copiada'),
    'add': ('粘贴并添加', 'Paste & add', 'Colar e adicionar'),
    'clear': ('清空', 'Clear', 'Limpar'),
    'chunks': ('已添加 {n} 份结果，共 {m} 条（多个窗口的结果会合并）', '{n} result sets added, {m} records (results from several windows are merged)',
               '{n} resultados adicionados, {m} registros (os de várias janelas são juntados)'),
    'chunks0': ('还没有结果：在每个窗口控制台运行 copy(__a.json())，回到这里点「粘贴并添加」', 'No results yet: run copy(__a.json()) in each window, then "Paste & add" here',
                'Nenhum resultado: rode copy(__a.json()) em cada janela e clique "Colar e adicionar"'),
    'ready': ('就绪', 'Ready', 'Pronto'),
    'stat_n': ('条记录', 'records', 'registros'), 'stat_l': ('批次', 'lotes', 'lotes'), 'stat_c': ('无 CID', 'no CID', 'sem CID'), 'stat_r': ('行号', 'rows', 'linhas'),
    'help': ("""每条记录脚本会做：搜工号 → 选绿色行（紫色是转岗旧记录，不选）→ Maintenance → 翻完所有记录，已有同代码同开始日就跳过（防重复）
→ 新增一行 → Absence Code → Leave Dt.（关账提示点 Yes）→ Days No.（核对结束日 = Excel Data Fim）→ CID（为空跳过；F3 → 搜索 → 第一行 → OK）→ Confirm → Success 点 Close。

使用：
1. 浏览器打开 Protheus → Leave File 主页面；搜索框左边 ||| 选 Registration。
2. 本工具选 Excel、选范围 → 复制脚本 → F12 → Console → 粘贴回车 → 用鼠标点一下网页空白处（网页需要焦点，切到别的窗口会暂停）。
   · Protheus 登录时语言选 English（脚本只认英文界面）；脚本只粘贴一次（重贴前先按 F5）。
   · 切到别的窗口也继续跑：F12 里按 Ctrl+Shift+P，输入 focus，选「模拟页面处于焦点 / Emulate a focused page」（葡语 Chrome：Emular uma página em foco）。开发者工具不要关。
   · 固定窗口：点 Chrome 后按 Win+← 固定在左半屏（或放第二个显示器）。不要最小化、不要被完全挡住、不要切标签页；屏幕不能熄灭/锁屏，电脑不能睡眠。
3. 建议先测 1~10 条，没问题再全部。中途停止：__a.stop()（做完当前这条才停）。再次运行会跳过已成功/已存在的。
4. 出错时：这条记为失败，不保存关掉维护页，继续下一条；弹窗也会自己关（Close/OK；「有未保存的修改」点 Exit page，绝不点 Save）。只有试 4 次都回不到主页面才整体停下（⛔）——看页面处理，不保存点 Close，再运行。
5. 检查：选「检查」模式，只打开维护页核对，不改任何数据。
6. 多窗口：「同时开几个窗口」选 2~6，按人分成几份，每个 Chrome 窗口粘贴一份，结果分开存、互不覆盖；同一个人只会在一份里。
7. 写回：每个窗口 copy(__a.json()) → 本工具「粘贴并添加」（几个窗口就添加几次）→「写回 Excel」→ 生成 <原名>_resultado.xlsx：最前面「Revisão manual」人工审查页（原因 + 建议，中葡）、「Resultado resumo」按批次汇总、Lançamentos 末尾结果列（另加葡语列），绿=好 红=要看 黄=不一致。

控制台命令：__a.start({from:4, limit:10})  __a.check({from:2, to:13})  __a.stop()  __a.summary()  copy(__a.report())  copy(__a.json())
结果存在浏览器 localStorage，换电脑/换浏览器不共享。""",
             """For each record the script: searches the registration → picks the GREEN row (purple = old transfer record, never) → Maintenance → reads all records and skips if the same code + start date already exists
→ adds a row → Absence Code → Leave Dt. (closed-period warning → Yes) → Days No. (checks End Leav.Dt. = Excel Data Fim) → CID (empty → skip; F3 → search → first row → OK) → Confirm → Success → Close.

How to use:
1. Open Protheus → Leave File main page; set the search box (||| at its left) to Registration.
2. Here: choose the Excel and the range → Copy script → F12 → Console → paste, Enter → click an empty spot of the page (it needs focus; switching windows pauses it).
   · Log in to Protheus with language English (the script only knows the English UI); paste the script once (press F5 before pasting again).
   · To keep running while you use other windows: in F12 press Ctrl+Shift+P, type focus, choose "Emulate a focused page" (Portuguese Chrome: Emular uma página em foco). Keep DevTools open.
   · Fix the window: click Chrome and press Win+← to snap it to the left half (or use a second monitor). Do not minimize it, cover it completely or switch tabs; the screen must not turn off/lock and the PC must not sleep.
3. Test 1–10 records first, then all. Stop: __a.stop() (after the current record). Running again skips done / already-there records.
4. On an error the record is marked failed, the maintenance page is closed without saving and the run goes on; popups are closed too (Close/OK; "changes not saved" → Exit page, never Save). It only stops (⛔) if it cannot get back to the main page after 4 tries — handle it, Close without saving, run again.
5. Check mode only opens the maintenance page and compares; nothing is changed.
6. Several windows: set "Browser windows in parallel" to 2–6; the list is split by person, paste one script per Chrome window; results are kept apart.
7. Write back: copy(__a.json()) in each window → here "Paste & add" (once per window) → "Write to Excel" → <name>_resultado.xlsx with a "Revisão manual" review sheet (reason + advice), "Resultado resumo" per lote, and result columns in Lançamentos (green = ok, red = look, yellow = mismatch).

Console: __a.start({from:4, limit:10})  __a.check({from:2, to:13})  __a.stop()  __a.summary()  copy(__a.report())  copy(__a.json())
Results live in the browser's localStorage (not shared between browsers/computers).""",
             """Para cada registro o script: pesquisa a matrícula → escolhe a linha VERDE (roxo = registro antigo de transferência, nunca) → Maintenance → lê todos os registros e pula se o mesmo código + data de início já existe
→ inclui uma linha → Absence Code → Leave Dt. (aviso de período fechado → Sim) → Days No. (confere End Leav.Dt. = Data Fim do Excel) → CID (vazio → pula; F3 → pesquisa → primeira linha → OK) → Confirm → Sucesso → Close.

Como usar:
1. Abra o Protheus → tela principal Leave File; na pesquisa (||| à esquerda) escolha Registration/Matrícula.
2. Aqui: escolha o Excel e o intervalo → Copiar script → F12 → Console → colar, Enter → clique numa área vazia da página (precisa de foco; trocar de janela pausa).
   · Entre no Protheus com o idioma English (o script só conhece a tela em inglês); cole o script uma vez só (aperte F5 antes de colar de novo).
   · Para continuar rodando enquanto usa outras janelas: no F12 aperte Ctrl+Shift+P, digite foco e escolha "Emular uma página em foco" (Chrome em inglês: Emulate a focused page). Não feche o DevTools.
   · Fixe a janela: clique no Chrome e aperte Win+← para prendê-lo na metade esquerda (ou use um segundo monitor). Não minimize, não cubra a janela inteira, não troque de aba; a tela não pode apagar/bloquear e o PC não pode suspender.
3. Teste 1–10 registros antes de rodar tudo. Parar: __a.stop() (após o registro atual). Rodar de novo pula os já feitos.
4. Em caso de erro o registro fica como falha, a manutenção é fechada sem salvar e o script segue; as janelas também são fechadas (Close/OK; "alterações não salvas" → Exit page, nunca Save). Só para tudo (⛔) se não conseguir voltar à tela principal em 4 tentativas — resolva, Close sem salvar, rode de novo.
5. Conferir: só abre a manutenção e compara, não altera nada.
6. Várias janelas: em "Janelas em paralelo" escolha 2–6; a lista é dividida por pessoa, cole um script por janela do Chrome; os resultados ficam separados.
7. Gravar: copy(__a.json()) em cada janela → aqui "Colar e adicionar" (uma vez por janela) → "Gravar no Excel" → <nome>_resultado.xlsx com a aba "Revisão manual" (motivo + ação sugerida), "Resultado resumo" por lote e as colunas de resultado em Lançamentos (verde = ok, vermelho = verificar, amarelo = divergente).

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


# ---------- 界面配色（科技风：深色顶栏 + 浅色卡片） ----------
NAVY, ACCENT, MUTED, CARD_BG = '#0B1220', '#2563EB', '#64748B', '#FFFFFF'
FT = ('Microsoft YaHei UI', 16, 'bold')
FS = ('Microsoft YaHei UI', 9)
FN = ('Segoe UI Semibold', 18)


class App:
    def __init__(self, root):
        self.root = root
        self.cfg = load_cfg()
        self.data = None
        self.chunks = []          # 粘贴进来的 copy(__a.json())（可多份，多窗口）
        self.parts = []           # 多窗口时生成的几份脚本 [(路径, 第一行, 最后一行, 条数)]
        root.geometry('1280x820')
        root.minsize(1100, 720)
        self.build()
        if self.cfg['xlsx'] and Path(self.cfg['xlsx']).exists():
            self.load(self.cfg['xlsx'])

    def t(self, k):
        return TX[k][core.LI[self.cfg['lang']]]

    # ---------- 布局 ----------
    def card(self, parent, step, title):
        outer = tb.Frame(parent, padding=(18, 14), bootstyle='light')
        outer.pack(fill='x', pady=(0, 12))
        hd = tb.Frame(outer, bootstyle='light')
        hd.pack(fill='x', pady=(0, 8))
        tk.Label(hd, text=f' {step} ', font=('Segoe UI Semibold', 11), bg=ACCENT, fg='white').pack(side='left')
        tk.Label(hd, text=title, font=('Microsoft YaHei UI', 12, 'bold'), bg=self.bg_light, fg=NAVY).pack(side='left', padx=10)
        body = tb.Frame(outer, bootstyle='light')
        body.pack(fill='x')
        return body

    def build(self):
        keep = {k: v.get() for k, v in getattr(self, 'vars', {}).items()}
        for w in self.root.winfo_children():
            w.destroy()
        self.root.title(self.t('title'))
        self.bg_light = tb.Style().colors.get('light') if hasattr(tb.Style().colors, 'get') else '#F8F9FA'
        # 顶栏
        top = tk.Frame(self.root, bg=NAVY, height=64)
        top.pack(fill='x')
        top.pack_propagate(False)
        try:
            self._logo = tk.PhotoImage(file=str(RES / 'icon.png')).subsample(6, 6)
            tk.Label(top, image=self._logo, bg=NAVY).pack(side='left', padx=(18, 10))
        except tk.TclError:
            pass
        tt = tk.Frame(top, bg=NAVY)
        tt.pack(side='left', pady=8)
        tk.Label(tt, text=self.t('title'), font=FT, bg=NAVY, fg='white').pack(anchor='w')
        tk.Label(tt, text=self.t('sub'), font=FS, bg=NAVY, fg='#94A3B8').pack(anchor='w')
        lf = tk.Frame(top, bg=NAVY)
        lf.pack(side='right', padx=18)
        lang = tb.Combobox(lf, values=list(LANGS), state='readonly', width=11)
        lang.set(next(k for k, v in LANGS.items() if v == self.cfg['lang']))
        lang.bind('<<ComboboxSelected>>', lambda e: self.set_lang(LANGS[lang.get()]))
        lang.pack(side='right')
        tk.Label(lf, text=self.t('lang'), font=FS, bg=NAVY, fg='#CBD5E1').pack(side='right', padx=6)
        # 状态栏
        self.status = tk.Label(self.root, text=self.t('ready'), anchor='w', font=FS, bg='#E2E8F0', fg='#334155', padx=14, pady=4)
        self.status.pack(side='bottom', fill='x')

        body = tb.Frame(self.root, padding=(16, 14, 16, 8))
        body.pack(fill='both', expand=True)
        left = tb.Frame(body)
        left.pack(side='left', fill='both', expand=True)
        right = tb.Frame(body, padding=(14, 0, 0, 0))
        right.pack(side='left', fill='both')
        nb = tb.Notebook(right)
        nb.pack(fill='both', expand=True)
        hp = tb.Frame(nb, padding=8)
        nb.add(hp, text='  ' + self.t('help_t') + '  ')
        hl = scrolledtext.ScrolledText(hp, wrap='char' if self.cfg['lang'] == 'zh' else 'word', font=F, width=50, relief='flat', borderwidth=0, padx=6, pady=6)
        hl.insert('1.0', self.t('help'))
        hl.configure(state='disabled')
        hl.pack(fill='both', expand=True)

        # 1 Excel
        c1 = self.card(left, '1', self.t('s1'))
        r1 = tb.Frame(c1, bootstyle='light')
        r1.pack(fill='x')
        tb.Button(r1, text=self.t('pick'), command=self.pick, bootstyle='primary').pack(side='left')
        self.info = tk.Label(r1, text=self.t('need'), fg=MUTED, bg=self.bg_light, font=FS, wraplength=560, justify='left')
        self.info.pack(side='left', padx=12, fill='x', expand=True)
        self.stats = tb.Frame(c1, bootstyle='light')
        self.stats.pack(fill='x', pady=(10, 0))

        # 2 生成脚本
        self.vars = {k: tk.StringVar(value=keep.get(k, d)) for k, d in
                     (('mode', 'start'), ('from', ''), ('to', ''), ('lote', ''), ('limit', '10'), ('rows', ''), ('win', '1'))}
        c2 = self.card(left, '2', self.t('s2'))
        mf = tb.Frame(c2, bootstyle='light')
        mf.pack(anchor='w')
        for m in ('start', 'check', 'load'):
            tb.Radiobutton(mf, text=self.t('m_' + m), value=m, variable=self.vars['mode'], bootstyle='primary-outline-toolbutton').pack(side='left', padx=(0, 6))
        rf = tb.Frame(c2, bootstyle='light')
        rf.pack(anchor='w', pady=(10, 0))
        for k in ('from', 'to'):
            tk.Label(rf, text=self.t(k), bg=self.bg_light).pack(side='left', padx=(0, 4))
            tb.Entry(rf, textvariable=self.vars[k], width=7).pack(side='left')
            tk.Label(rf, text=self.t('row'), bg=self.bg_light).pack(side='left', padx=(3, 12))
        self.rhint = tk.Label(rf, text='', fg=MUTED, bg=self.bg_light, font=FS)
        self.rhint.pack(side='left', padx=(0, 12))
        for k in ('lote', 'limit'):
            tk.Label(rf, text=self.t(k), bg=self.bg_light).pack(side='left', padx=(0, 4))
            tb.Entry(rf, textvariable=self.vars[k], width=7).pack(side='left', padx=(0, 12))
        r2 = tb.Frame(c2, bootstyle='light')
        r2.pack(anchor='w', pady=(8, 0))
        tk.Label(r2, text=self.t('rows'), bg=self.bg_light).pack(side='left')
        tb.Entry(r2, textvariable=self.vars['rows'], width=34).pack(side='left', padx=6)
        r3 = tb.Frame(c2, bootstyle='light')
        r3.pack(fill='x', pady=(10, 0))
        tk.Label(r3, text=self.t('win'), bg=self.bg_light).pack(side='left')
        tb.Spinbox(r3, from_=1, to=6, textvariable=self.vars['win'], width=4, state='readonly').pack(side='left', padx=6)
        tk.Label(r3, text=self.t('win_hint'), fg=MUTED, bg=self.bg_light, font=FS).pack(side='left', padx=6)
        tb.Button(c2, text='  ' + self.t('copy') + '  ', command=self.copy_script, bootstyle='success').pack(anchor='w', pady=(12, 0))
        self.parts_box = tb.Frame(c2, bootstyle='light')
        self.parts_box.pack(fill='x')

        # 3 写回
        c3 = self.card(left, '3', self.t('s3'))
        b3 = tb.Frame(c3, bootstyle='light')
        b3.pack(fill='x')
        tb.Button(b3, text=self.t('copy_cmd'), command=lambda: self.clip_small('copy(__a.json())'), bootstyle='secondary-outline').pack(side='left')
        tb.Button(b3, text=self.t('add'), command=self.add_chunk, bootstyle='primary').pack(side='left', padx=8)
        tb.Button(b3, text=self.t('clear'), command=self.clear_chunks, bootstyle='secondary-outline').pack(side='left')
        tb.Button(b3, text=self.t('open'), command=self.open_dir, bootstyle='secondary-outline').pack(side='right')
        tb.Button(b3, text='  ' + self.t('write') + '  ', command=self.write, bootstyle='success').pack(side='right', padx=8)
        self.chunk_lbl = tk.Label(c3, text='', fg=MUTED, bg=self.bg_light, font=FS, anchor='w', justify='left')
        self.chunk_lbl.pack(fill='x', pady=(8, 0))
        self.show_chunks()
        if self.data is not None:
            self.show_info()

    def set_status(self, s):
        self.status.configure(text=s)

    def set_lang(self, lang):
        self.cfg['lang'] = lang
        save_cfg(self.cfg)
        self.build()

    # ---------- 1 ----------
    def pick(self):
        p = filedialog.askopenfilename(filetypes=[('Excel', '*.xlsx *.xlsm')], initialdir=str(Path(self.cfg['xlsx']).parent) if self.cfg['xlsx'] else None)
        if p:
            self.load(p)

    def load(self, p):
        try:
            self.data = core.read_xlsx(p)
        except Exception as e:
            self.data = None
            messagebox.showerror(self.t('title'), f'{p}\n\n{e}')
            return
        self.cfg['xlsx'] = p
        save_cfg(self.cfg)
        self.show_info()

    def show_info(self):
        d = self.data
        a, b = (d[0]['r'], d[-1]['r']) if d else ('-', '-')
        self.info.configure(fg=NAVY, text=Path(self.cfg['xlsx']).name)
        for w in self.stats.winfo_children():
            w.destroy()
        for val, k in ((len(d), 'stat_n'), (len({x['lote'] for x in d}), 'stat_l'), (sum(1 for x in d if not x['cid']), 'stat_c'), (f'{a}–{b}', 'stat_r')):
            box = tk.Frame(self.stats, bg='white', highlightbackground='#E2E8F0', highlightthickness=1, padx=16, pady=6)
            box.pack(side='left', padx=(0, 10))
            tk.Label(box, text=str(val), font=FN, bg='white', fg=ACCENT).pack(anchor='w')
            tk.Label(box, text=self.t(k), font=FS, bg='white', fg=MUTED).pack(anchor='w')
        if d:
            self.rhint.configure(text=self.t('range_hint').format(a=a, b=b))
        self.set_status(self.t('loaded').format(f=Path(self.cfg['xlsx']).name, n=len(d), a=a, b=b,
                                                l=len({x['lote'] for x in d}), c=sum(1 for x in d if not x['cid'])))

    # ---------- 2 ----------
    def copy_script(self):
        if not self.data:
            return messagebox.showwarning(self.t('title'), self.t('no_xlsx'))
        v = {k: x.get().strip() for k, x in self.vars.items()}
        try:
            num = {k: int(v[k]) if v[k] else None for k in ('from', 'to', 'lote', 'limit')}
            rows = ints(v['rows']) or None
            win = max(1, min(6, int(v['win'] or 1)))
        except ValueError:
            return messagebox.showwarning(self.t('title'), self.t('bad_num'))
        sel = [d for d in self.data if (not rows or d['r'] in rows) and (not num['lote'] or d['lote'] == num['lote'])
               and (not num['from'] or d['r'] >= num['from']) and (not num['to'] or d['r'] <= num['to'])]
        if not sel:
            return messagebox.showwarning(self.t('title'), self.t('none_sel').format(a=self.data[0]['r'], b=self.data[-1]['r']))
        APPDIR.mkdir(parents=True, exist_ok=True)
        for w in self.parts_box.winfo_children():
            w.destroy()
        self.parts = []
        if win == 1:
            # 一个窗口：脚本里放全部数据（结果按行号累计），范围只体现在自动运行命令里
            chk_all = v['mode'] == 'check' and not (rows or num['lote'] or num['from'] or num['to'])
            auto = '' if v['mode'] == 'load' else core.autorun_cmd(v['mode'], rows, num['lote'], num['from'], num['to'], num['limit'], all=chk_all)
            js = core.build_script(self.data, self.cfg['lang'], auto)
            p = APPDIR / 'script.js'
            to_clip(js, p)
            self.set_status(self.t('copied').format(n=len(sel), k=len(js) // 1024, p=p).split('\n')[0])
            return messagebox.showinfo(self.t('title'), self.t('copied').format(n=len(sel), k=len(js) // 1024, p=p))
        # 多个窗口：按人分份，每份只带自己的数据和自己的存储名
        auto = '' if v['mode'] == 'load' else core.autorun_cmd(v['mode'], limit=num['limit'], all=v['mode'] == 'check')
        for k, part in enumerate(core.split_parts(sel, win), 1):
            p = APPDIR / f'script_w{k}.js'
            p.write_text(core.build_script(part, self.cfg['lang'], auto, ns=f'_w{k}'), encoding='utf-8')
            self.parts.append((p, part[0]['r'], part[-1]['r'], len(part)))
        tk.Label(self.parts_box, text=self.t('parts_t').format(n=len(self.parts)), fg=NAVY, bg=self.bg_light, font=FS,
                 wraplength=640, justify='left').pack(anchor='w', pady=(10, 4))
        grid = tb.Frame(self.parts_box, bootstyle='light')
        grid.pack(anchor='w')
        for k, (p, a, b, n) in enumerate(self.parts, 1):   # 每行 3 个按钮，最多 2 行，不把第 3 步挤出窗口
            tb.Button(grid, text=f'{self.t("copy_k")} · ' + self.t('part').format(k=k, a=a, b=b, n=n), bootstyle='primary-outline',
                      command=lambda k=k: self.copy_part(k)).grid(row=(k - 1) // 3, column=(k - 1) % 3, padx=(0, 6), pady=2, sticky='w')
        self.copy_part(1)

    def copy_part(self, k):
        p = self.parts[k - 1][0]
        to_clip(p.read_text(encoding='utf-8'), p)
        self.set_status(self.t('k_copied').format(k=k) + f'  ·  {p}')

    # ---------- 3 ----------
    def clip_small(self, s):
        self.root.clipboard_clear()
        self.root.clipboard_append(s)
        self.set_status(s)

    def add_chunk(self):
        try:
            s = self.root.clipboard_get().strip().strip("'")
            core.parse_results(s)
        except tk.TclError:
            s = ''
        except Exception as e:
            return messagebox.showerror(self.t('title'), self.t('bad_json') + str(e))
        if not s:
            return messagebox.showerror(self.t('title'), self.t('bad_json'))
        if s not in self.chunks:
            self.chunks.append(s)
        self.show_chunks()

    def clear_chunks(self):
        self.chunks = []
        self.show_chunks()

    def show_chunks(self):
        if not self.chunks:
            return self.chunk_lbl.configure(text=self.t('chunks0'))
        res, chk = core.parse_results(self.chunks)
        self.chunk_lbl.configure(text=self.t('chunks').format(n=len(self.chunks), m=len(set(res) | set(chk))))

    def write(self):
        if not self.cfg['xlsx']:
            return messagebox.showwarning(self.t('title'), self.t('no_xlsx'))
        if not self.chunks:
            return messagebox.showwarning(self.t('title'), self.t('chunks0'))
        try:
            out, stats = core.writeback(self.cfg['xlsx'], self.chunks, self.cfg['lang'])
        except PermissionError as e:
            return messagebox.showerror(self.t('title'), f'{e}\n\nExcel?')
        except Exception as e:
            return messagebox.showerror(self.t('title'), self.t('bad_json') + str(e))
        self.last_out = out
        self.set_status(str(out))
        messagebox.showinfo(self.t('title'), self.t('written').format(p=out, s='\n'.join(f'{k}: {v}' for k, v in stats.items())))

    def open_dir(self):
        p = getattr(self, 'last_out', None) or (Path(self.cfg['xlsx']) if self.cfg['xlsx'] else APPDIR)
        subprocess.run(['explorer', '/select,', str(p)] if Path(p).is_file() else ['explorer', str(p)])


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
