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
from tkinter import filedialog, messagebox, scrolledtext, ttk

import afast_core as core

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
    'wb_hint': ('在控制台运行 copy(__a.json())，然后把内容粘贴到下面：', 'Run copy(__a.json()) in the console, then paste it below:',
                'Rode copy(__a.json()) no console e cole o conteúdo abaixo:'),
    'copy_cmd': ('复制命令 copy(__a.json())', 'Copy command copy(__a.json())', 'Copiar comando copy(__a.json())'),
    'paste': ('从剪贴板粘贴', 'Paste from clipboard', 'Colar da área de transferência'),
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
6. 写回：控制台 copy(__a.json()) → 本工具「从剪贴板粘贴」→「写回 Excel」→ 生成 <原名>_resultado.xlsx（Execução 页 + Lançamentos 末尾 4 列，绿=好 红=要看 黄=不一致）。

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
6. Write back: console copy(__a.json()) → here "Paste from clipboard" → "Write to Excel" → creates <name>_resultado.xlsx (Execução sheet + 4 columns at the end of Lançamentos; green = ok, red = look, yellow = mismatch).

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
6. Gravar: console copy(__a.json()) → aqui "Colar" → "Gravar no Excel" → gera <nome>_resultado.xlsx (aba Execução + 4 colunas no fim de Lançamentos; verde = ok, vermelho = verificar, amarelo = divergente).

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


class App:
    def __init__(self, root):
        self.root = root
        self.cfg = load_cfg()
        self.data = None
        root.geometry('1180x760')
        self.build()
        if self.cfg['xlsx'] and Path(self.cfg['xlsx']).exists():
            self.load(self.cfg['xlsx'])

    def t(self, k):
        return TX[k][core.LI[self.cfg['lang']]]

    def build(self):
        keep = {k: v.get() for k, v in getattr(self, 'vars', {}).items()}
        jtxt = self.json.get('1.0', 'end') if hasattr(self, 'json') else ''
        for w in self.root.winfo_children():
            w.destroy()
        self.root.title(self.t('title'))
        top = ttk.Frame(self.root, padding=(12, 8, 12, 0))
        top.pack(fill='x')
        ttk.Label(top, text=self.t('title'), font=('Microsoft YaHei UI', 14, 'bold')).pack(side='left')
        lang = ttk.Combobox(top, values=list(LANGS), state='readonly', width=10)
        lang.set(next(k for k, v in LANGS.items() if v == self.cfg['lang']))
        lang.bind('<<ComboboxSelected>>', lambda e: self.set_lang(LANGS[lang.get()]))
        lang.pack(side='right')
        ttk.Label(top, text=self.t('lang')).pack(side='right', padx=4)

        body = ttk.Frame(self.root)
        body.pack(fill='both', expand=True)
        left = ttk.Frame(body, padding=12)
        left.pack(side='left', fill='both', expand=True)
        right = ttk.LabelFrame(body, text=self.t('help_t'), padding=6)
        right.pack(side='left', fill='both', expand=True, padx=(0, 12), pady=12)
        hl = scrolledtext.ScrolledText(right, wrap='word', font=F, width=52)
        hl.insert('1.0', self.t('help'))
        hl.configure(state='disabled')
        hl.pack(fill='both', expand=True)

        # 1
        ttk.Label(left, text=self.t('s1'), font=FB).pack(anchor='w')
        ttk.Button(left, text=self.t('pick'), command=self.pick).pack(anchor='w', pady=4)
        self.info = ttk.Label(left, text=self.t('need'), foreground='#666', wraplength=560, font=F)
        self.info.pack(anchor='w', pady=(0, 10))
        # 2
        self.vars = {k: tk.StringVar(value=keep.get(k, d)) for k, d in
                     (('mode', 'start'), ('from', ''), ('to', ''), ('lote', ''), ('limit', '10'), ('rows', ''))}
        ttk.Label(left, text=self.t('s2'), font=FB).pack(anchor='w')
        mf = ttk.Frame(left)
        mf.pack(anchor='w', pady=2)
        for m in ('start', 'check', 'load'):
            ttk.Radiobutton(mf, text=self.t('m_' + m), value=m, variable=self.vars['mode']).pack(side='left', padx=(0, 10))
        rf = ttk.Frame(left)
        rf.pack(anchor='w', pady=4)
        for k, lab in (('from', 'from'), ('to', 'to')):
            ttk.Label(rf, text=self.t(lab)).pack(side='left', padx=(0, 2))
            ttk.Entry(rf, textvariable=self.vars[k], width=6).pack(side='left')
            ttk.Label(rf, text=self.t('row')).pack(side='left', padx=(2, 10))
        self.rhint = ttk.Label(rf, text='', foreground='#666')
        self.rhint.pack(side='left', padx=(0, 10))
        for k in ('lote', 'limit'):
            ttk.Label(rf, text=self.t(k)).pack(side='left', padx=(0, 2))
            ttk.Entry(rf, textvariable=self.vars[k], width=6).pack(side='left', padx=(0, 10))
        r2 = ttk.Frame(left)
        r2.pack(anchor='w', pady=2)
        ttk.Label(r2, text=self.t('rows')).pack(side='left')
        ttk.Entry(r2, textvariable=self.vars['rows'], width=34).pack(side='left', padx=4)
        ttk.Button(left, text=self.t('copy'), command=self.copy_script).pack(anchor='w', pady=(6, 12))
        # 3
        ttk.Label(left, text=self.t('s3'), font=FB).pack(anchor='w')
        ttk.Label(left, text=self.t('wb_hint'), font=F).pack(anchor='w')
        b3 = ttk.Frame(left)
        b3.pack(anchor='w', pady=4)
        ttk.Button(b3, text=self.t('copy_cmd'), command=lambda: self.clip_small('copy(__a.json())')).pack(side='left')
        ttk.Button(b3, text=self.t('paste'), command=self.paste).pack(side='left', padx=6)
        self.json = scrolledtext.ScrolledText(left, height=7, font=('Consolas', 9))
        self.json.insert('1.0', jtxt.strip())
        self.json.pack(fill='both', expand=True)
        b4 = ttk.Frame(left)
        b4.pack(anchor='w', pady=6)
        ttk.Button(b4, text=self.t('write'), command=self.write).pack(side='left')
        ttk.Button(b4, text=self.t('open'), command=self.open_dir).pack(side='left', padx=6)
        if self.data is not None:
            self.show_info()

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
        self.info.configure(foreground='#000', text=self.t('loaded').format(
            f=Path(self.cfg['xlsx']).name, n=len(d), a=d[0]['r'] if d else '-', b=d[-1]['r'] if d else '-',
            l=len({x['lote'] for x in d}), c=sum(1 for x in d if not x['cid'])))
        if d:
            self.rhint.configure(text=self.t('range_hint').format(a=d[0]['r'], b=d[-1]['r']))

    # ---------- 2 ----------
    def copy_script(self):
        if not self.data:
            return messagebox.showwarning(self.t('title'), self.t('no_xlsx'))
        v = {k: x.get().strip() for k, x in self.vars.items()}
        try:
            num = {k: int(v[k]) if v[k] else None for k in ('from', 'to', 'lote', 'limit')}
            rows = ints(v['rows']) or None
        except ValueError:
            return messagebox.showwarning(self.t('title'), self.t('bad_num'))
        sel = [d for d in self.data if (not rows or d['r'] in rows) and (not num['lote'] or d['lote'] == num['lote'])
               and (not num['from'] or d['r'] >= num['from']) and (not num['to'] or d['r'] <= num['to'])]
        if not sel:
            return messagebox.showwarning(self.t('title'), self.t('none_sel').format(a=self.data[0]['r'], b=self.data[-1]['r']))
        auto = '' if v['mode'] == 'load' else core.autorun_cmd(v['mode'], rows, num['lote'], num['from'], num['to'], num['limit'])
        # 脚本里放全部数据（结果按行号累计），范围只体现在自动运行命令里
        js = core.build_script(self.data, self.cfg['lang'], auto)
        APPDIR.mkdir(parents=True, exist_ok=True)
        p = APPDIR / 'script.js'
        to_clip(js, p)
        messagebox.showinfo(self.t('title'), self.t('copied').format(n=len(sel), k=len(js) // 1024, p=p))

    # ---------- 3 ----------
    def clip_small(self, s):
        self.root.clipboard_clear()
        self.root.clipboard_append(s)

    def paste(self):
        try:
            s = self.root.clipboard_get()
        except tk.TclError:
            s = ''
        self.json.delete('1.0', 'end')
        self.json.insert('1.0', s.strip().strip("'"))

    def write(self):
        if not self.cfg['xlsx']:
            return messagebox.showwarning(self.t('title'), self.t('no_xlsx'))
        text = self.json.get('1.0', 'end').strip().strip("'")
        try:
            out, stats = core.writeback(self.cfg['xlsx'], text, self.cfg['lang'])
        except PermissionError as e:
            return messagebox.showerror(self.t('title'), f'{e}\n\nExcel?')
        except Exception as e:
            return messagebox.showerror(self.t('title'), self.t('bad_json') + str(e))
        self.last_out = out
        messagebox.showinfo(self.t('title'), self.t('written').format(p=out, s='\n'.join(f'{k}: {v}' for k, v in stats.items())))

    def open_dir(self):
        p = getattr(self, 'last_out', None) or (Path(self.cfg['xlsx']) if self.cfg['xlsx'] else APPDIR)
        subprocess.run(['explorer', '/select,', str(p)] if Path(p).is_file() else ['explorer', str(p)])


def selftest(xlsx, outdir):
    """exe 自检：读 Excel → 生成三种语言脚本 → 用假结果写回。"""
    out = Path(outdir)
    out.mkdir(parents=True, exist_ok=True)
    d = core.read_xlsx(xlsx)
    for lg in ('zh', 'en', 'pt'):
        (out / f'script_{lg}.js').write_text(core.build_script(d, lg, core.autorun_cmd('start', limit=1)), encoding='utf-8')
    fake = json.dumps({'results': {str(d[0]['r']): {'status': 'ok', 'det': 'selftest', 't': ''}}, 'check': {}})
    p, s = core.writeback(xlsx, fake, 'pt', out / 'selftest_resultado.xlsx')
    (out / 'selftest.txt').write_text(f'OK {len(d)} {p} {s}', encoding='utf-8')


if __name__ == '__main__':
    if len(sys.argv) == 4 and sys.argv[1] == '--selftest':
        selftest(sys.argv[2], sys.argv[3])
    else:
        root = tk.Tk()
        try: root.iconbitmap(str(Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent)) / 'icon.ico'))
        except tk.TclError: pass
        App(root)
        root.mainloop()
