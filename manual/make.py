"""生成三语 HTML 使用手册：manual/out/manual_{zh,en,pt}.html（单文件，截图内嵌，可直接发人）。
python manual/make.py   截图在 manual/img/{lang}_{1_ready,2_running,3_paused,4_done}.jpg（测试数据，无个人信息）。"""
import base64
from pathlib import Path

HERE = Path(__file__).resolve().parent
LANGS = [('zh', '中文'), ('en', 'English'), ('pt', 'Português')]
GREEN, BLUE, AMBER, RED, GREY = 'ok', 'run', 'warn', 'bad', 'mute'

C = {
    'zh': {
        'html': 'zh-CN', 'title': 'Protheus 请假录入 · 使用手册', 'h1': 'Protheus 请假录入', 'ver': '使用手册 · v8',
        'lead': '把 Excel 里 Status = PRONTO 的病假条，自动录进 Protheus → Personnel Management → Leave File。你只需要登录，剩下的它自己做。',
        'toc': ['上手', '卡片状态', '中断与续跑', '结果', '常见问题', 'AI 助手'],
        'once_t': '第一次用之前（只做一次）',
        'once': ['Protheus 登录页语言选 <b>English</b>：脚本按英文界面工作。',
                 '打开 Leave File 后，员工列表右上方搜索框左边点 <b>|||</b>，选 <b>Registration</b>（按工号搜）。',
                 '先小试：「范围」里「每窗最多」填 <b>5</b>，窗口选 1，跑完到 Protheus 里核对这 5 条，没问题再全跑。'],
        'steps_t': '三步上手',
        'steps': [('选 Excel', '点「选择 Excel」，选你的名单。上方显示条数、批次和 Excel 行号。'),
                  ('点「打开浏览器」，登录', '工具会打开浏览器窗口。用 English 登录，打开 Leave File。登录慢没关系，<b>不会自己开跑</b>。卡片变绿色「已就绪」就说明准备好了。'),
                  ('点「▶ 开始」', '所有窗口一起跑。也可以点某张卡片上的「开始」只跑那一个。之后可以去干别的，窗口点「隐藏」也照样跑。')],
        'cap1': '打开浏览器并登录后：每个窗口一张卡片，绿色「已就绪」= 可以开始',
        'cap2': '运行中：每张卡片显示进度、✅ 成功 / ⚠ 要看 / ❌ 失败、正在第几行、剩余时间',
        'win_t': '多窗口', 'win': '人多或条数多时选 2–6 个窗口：名单自动平均分，每个窗口各做一段，互不干扰。每条约 40–80 秒，窗口越多越快。',
        'cards_t': '卡片状态', 'cards_h': ['状态', '意思', '你要做什么'],
        'cards': [(BLUE, '打开中…', '正在打开浏览器', '等几秒'),
                  (AMBER, '等登录 · 打开 Leave File', '还没登录，或没在 Leave File 页面', '在那个浏览器窗口里登录（English）并打开 Leave File'),
                  (GREEN, '已就绪', '已登录、页面准备好', '点「开始」'),
                  (BLUE, '运行中', '正在一条条录入', '不用管；想停就点「暂停」'),
                  (GREY, '已暂停', '你点了暂停，或关了浏览器 / 关了软件', '点「续跑」；浏览器关了先点「打开浏览器」'),
                  (RED, '卡住了 · 点「显示」看看', '3 分钟没进展，多半有弹窗', '点「显示」看页面，处理后自动继续'),
                  (AMBER, '中途停了 · 点「续跑」', '脚本停在半路（如页面出错）', '点「续跑」'),
                  (GREEN, '完成', '这一段全部做完', '无')],
        'int_t': '中断与续跑：不会丢，也不会重做',
        'int': [('关了浏览器', '卡片自动变「已暂停」，按钮变成「续跑」和「打开浏览器」。点「打开浏览器」→ 登录 → 点「续跑」；或直接点「续跑」，打开就绪后接着跑。'),
                ('关了软件', '所有窗口自动暂停（当前这条做完再停），浏览器留着，同时保存一次汇总 Excel。再打开软件：卡片是「已暂停」，窗口数和范围都恢复，点「续跑」或「开始」继续。'),
                ('Protheus 刷新 / 超时回到登录页', '重新登录并打开 Leave File，工具自动接着跑。'),
                ('从哪里接着跑', '从最后做完的那一行。每做完一行浏览器里就存一次，软件里也每 5 秒存一份，续跑前会写回去，已做的永远不重做。')],
        'cap3': '窗口 1 的浏览器被关掉：自动「已暂停」，可以「续跑」或「打开浏览器」',
        'warn': '电脑不能睡眠或锁屏：运行期间把 设置 → 系统 → 电源 里的「关闭屏幕」「睡眠」设为「从不」。',
        'res_t': '结果：汇总 Excel 自动保存',
        'res': '运行中每 3 分钟、全部完成时，自动在你的 Excel 旁边生成 <b>&lt;原名&gt;_resultado.xlsx</b>（原文件不动）。底部会显示「已自动保存 · 时间」，点「打开」查看。也可以随时点「生成汇总 Excel」。',
        'cap4': '全部完成：卡片绿色「完成」，底部显示汇总已自动保存',
        'st_h': ['结果', '意思'],
        'st': [('✅ 成功', '新增并保存成功'), ('➖ 已存在', '系统里已有同代码、同开始日，没新增（防重复）'),
               ('⚠ 日期重叠', '和已有记录日期重叠，系统不让录：和 RH 确认是不是重复病假条'), ('❌ 失败', '没保存，原因写在说明里，看「Revisão manual」页')],
        'sheets': 'Excel 里：<b>Revisão manual</b> 需要人工看的（原因 + 建议）· <b>Resultado resumo</b> 按批次统计 · <b>Lançamentos</b> 末尾加结果列（绿 = 好，红 = 要看，黄 = 重叠 / 不一致）· <b>Execução</b> 每条明细。',
        'check': '「做什么」选「核对（只看不改）」：只读 Protheus、不改任何东西，查哪些已录、没录、不一致。',
        'faq_t': '常见问题',
        'faq': [('结果文件写不进去？', '多半是 _resultado.xlsx 正在 Excel 里开着。运行中会在底部提示并自动重试；全部完成时会弹窗，关掉 Excel 点「重试」。'),
                ('CID 找不到（如 U10.9、U07.2）？', 'Protheus 的 ICD 表里没有这些 U 码，记为失败。和 RH 确认用哪个代码，手动录。'),
                ('提示离职日之后不能录？', '系统不允许录离职日之后的请假，记为失败，和 RH 确认是否不录。'),
                ('弹窗要我点吗？', '不用。关账期点 Yes、成功点 Close、「有未保存修改」点 Exit page（绝不点 Save），都是自动的。'),
                ('浏览器提示连不上 WebAgent？', '工具打开的浏览器已处理好，正常不会出现。如果出现，关掉所有黑色 web-agent 窗口，刷新页面。'),
                ('用 Chrome 还是 Edge？', '都可以，在「浏览器」里选。每个窗口用自己的独立资料夹，不影响你平时的浏览器。'),
                ('事件日志在哪？', '卡片右上角 ⋯ →「事件日志」：打开、注入、开始、暂停、断开、续跑都有时间记录。')],
        'ai_t': 'AI 助手',
        'ai': '右上角「AI 助手」：直接问「日期重叠怎么办」「第 288 行为什么失败」。先在 ⚙ 里选服务商（Claude、OpenAI、DeepSeek、通义、Kimi、智谱、Gemini 或自定义）并填 key。key 加密只存在本机。<br><b>隐私：</b>问到某一行或某个工号时，会把那一行的工号、姓名、日期、结果发给你选的服务商。',
        'fb_t': '备用：手动粘贴', 'fb': '公司不允许工具控制浏览器时：卡片 ⋯ →「复制脚本（手动粘贴备用）」→ 浏览器 F12 → Console 粘贴回车；跑完输入 <code>copy(__a.json())</code>，回到卡片 ⋯ →「粘贴结果」。',
        'foot': '有问题：问右上角的 AI 助手，或联系安排你使用本工具的同事。',
    },
    'en': {
        'html': 'en', 'title': 'Protheus Leave File · User manual', 'h1': 'Protheus Leave File', 'ver': 'User manual · v8',
        'lead': 'Enters the sick-leave rows with Status = PRONTO from your Excel into Protheus → Personnel Management → Leave File. You log in; it does the rest.',
        'toc': ['Start', 'Card status', 'Interruptions', 'Results', 'FAQ', 'AI assistant'],
        'once_t': 'Before the first run (once)',
        'once': ['On the Protheus login page choose <b>English</b>: the script works with the English UI.',
                 'In Leave File, click <b>|||</b> at the left of the search box above the employee list and choose <b>Registration</b>.',
                 'Try small first: in Range set Max per window to <b>5</b>, 1 window; check those 5 in Protheus, then run everything.'],
        'steps_t': 'Three steps',
        'steps': [('Choose the Excel', 'Click Choose Excel and pick your list. The count, lotes and Excel rows are shown.'),
                  ('Open browser, log in', 'The tool opens browser windows. Log in in English and open Leave File. Take your time: <b>nothing runs yet</b>. A green Ready card means it is set.'),
                  ('Click ▶ Start', 'All windows run. Or click Start on one card to run just that one. You can work on other things; Hide a window and it keeps running.')],
        'cap1': 'After Open browser and login: one card per window; green Ready = good to go',
        'cap2': 'Running: each card shows progress, ✅ done / ⚠ to check / ❌ failed, current row and time left',
        'win_t': 'Several windows', 'win': 'Choose 2–6 windows for long lists: the list is split evenly, each window does its own part. About 40–80 s per record, so more windows finish sooner.',
        'cards_t': 'Card status', 'cards_h': ['Status', 'Meaning', 'What to do'],
        'cards': [(BLUE, 'Opening…', 'The browser is starting', 'Wait a few seconds'),
                  (AMBER, 'Log in · open Leave File', 'Not logged in or not on Leave File', 'Log in (English) in that window and open Leave File'),
                  (GREEN, 'Ready', 'Logged in, page ready', 'Click Start'),
                  (BLUE, 'Running', 'Entering records one by one', 'Nothing; Pause to stop'),
                  (GREY, 'Paused', 'You paused, or closed the browser / the tool', 'Resume; if the browser is closed, Open browser first'),
                  (RED, 'Stalled · click Show', 'No progress for 3 min, usually a popup', 'Show the window; it continues once handled'),
                  (AMBER, 'Stopped early · Resume', 'The script stopped midway', 'Resume'),
                  (GREEN, 'Done', 'This part is finished', 'Nothing')],
        'int_t': 'Interruptions: nothing is lost or redone',
        'int': [('Browser closed', 'The card turns Paused with Resume and Open browser. Open browser → log in → Resume; or just Resume and it runs once ready.'),
                ('Tool closed', 'All windows pause after the current row, browsers stay open, the summary Excel is saved. Reopen the tool: cards are Paused, windows and range are restored; Resume or Start.'),
                ('Protheus reloads / session timeout', 'Log in again and open Leave File; the tool carries on.'),
                ('Where it resumes', 'From the last finished row. Each row is saved in the browser at once and in the tool every 5 s, and written back before resuming: done rows are never redone.')],
        'cap3': 'Window 1 browser closed: automatically Paused, with Resume and Open browser',
        'warn': 'The PC must not sleep or lock while running: Settings → System → Power, set screen off and sleep to Never.',
        'res_t': 'Results: the summary Excel saves itself',
        'res': 'Every 3 minutes while running, and when all is done, <b>&lt;name&gt;_resultado.xlsx</b> is written next to your Excel (the original is untouched). The footer shows the save time; click Open. Build summary Excel works any time.',
        'cap4': 'All done: green Done cards; the footer confirms the auto-save',
        'st_h': ['Result', 'Meaning'],
        'st': [('✅ Done', 'Added and saved'), ('➖ Already there', 'Same code and start date already exist; not added (no duplicates)'),
               ('⚠ Overlap', 'Dates overlap an existing record; Protheus refuses it. Check with HR whether it is a duplicate'), ('❌ Failed', 'Not saved; the reason is in the Revisão manual sheet')],
        'sheets': 'In the Excel: <b>Revisão manual</b> rows to review (reason + suggestion) · <b>Resultado resumo</b> per lote · <b>Lançamentos</b> result columns (green = ok, red = check, yellow = overlap / mismatch) · <b>Execução</b> details.',
        'check': 'Action = Check (read-only) only reads Protheus and changes nothing: recorded, missing or mismatched.',
        'faq_t': 'FAQ',
        'faq': [('The result file cannot be written?', 'Usually _resultado.xlsx is open in Excel. While running the footer says so and it retries; at the end a dialog asks you to close Excel and Retry.'),
                ('CID not found (e.g. U10.9, U07.2)?', 'U-codes are not in the Protheus ICD table: marked failed. Confirm the code with HR and enter it by hand.'),
                ('Leave after the dismissal date?', 'Protheus does not accept it: marked failed. Check with HR.'),
                ('Do I click the popups?', 'No. Closed period → Yes, Success → Close, unsaved changes → Exit page (never Save): all automatic.'),
                ('WebAgent connection error?', 'The browsers the tool opens are set up for it. If it appears, close all black web-agent windows and reload the page.'),
                ('Chrome or Edge?', 'Either; pick it under Browser. Each window has its own profile and does not touch your normal browser.'),
                ('Where is the log?', 'Card ⋯ → Event log: open, inject, start, pause, disconnect and resume with times.')],
        'ai_t': 'AI assistant',
        'ai': 'AI assistant (top right): ask "what about overlaps?" or "why did row 288 fail?". Pick a provider in ⚙ (Claude, OpenAI, DeepSeek, Qwen, Kimi, GLM, Gemini or custom) and enter the key; it is encrypted and stays on this PC.<br><b>Privacy:</b> when you ask about a row or a registration, that row\'s registration, name, dates and result are sent to the chosen provider.',
        'fb_t': 'Fallback: manual paste', 'fb': 'If tools may not control the browser: card ⋯ → Copy script (manual fallback) → F12 → Console, paste, Enter; when done type <code>copy(__a.json())</code> and use card ⋯ → Paste result.',
        'foot': 'Questions: ask the AI assistant, or the colleague who set you up with this tool.',
    },
    'pt': {
        'html': 'pt-BR', 'title': 'Afastamentos Protheus · Manual', 'h1': 'Afastamentos Protheus', 'ver': 'Manual do usuário · v8',
        'lead': 'Lança no Protheus → Personnel Management → Leave File os atestados com Status = PRONTO da sua planilha. Você só faz o login; o resto ela faz sozinha.',
        'toc': ['Começar', 'Status do cartão', 'Interrupções', 'Resultado', 'Dúvidas', 'Assistente IA'],
        'once_t': 'Antes da primeira vez (só uma vez)',
        'once': ['Na tela de login do Protheus escolha <b>English</b>: o script funciona com o Protheus em inglês.',
                 'No Leave File, clique em <b>|||</b> à esquerda do campo de pesquisa (acima da lista) e escolha <b>Registration</b>.',
                 'Teste pequeno primeiro: em Intervalo, Máx. por janela = <b>5</b>, 1 janela; confira os 5 no Protheus e depois rode tudo.'],
        'steps_t': 'Três passos',
        'steps': [('Escolha o Excel', 'Clique em Escolher Excel e selecione sua lista. Aparecem os registros, lotes e linhas.'),
                  ('Abrir navegador e entrar', 'A ferramenta abre as janelas do navegador. Entre em inglês e abra o Leave File. Sem pressa: <b>nada roda ainda</b>. Cartão verde Pronto = tudo certo.'),
                  ('Clique em ▶ Iniciar', 'Todas as janelas rodam. Ou clique Iniciar em um cartão para rodar só ele. Pode usar o PC para outras coisas; Ocultar a janela não para nada.')],
        'cap1': 'Depois de Abrir navegador e entrar: um cartão por janela; verde Pronto = pode iniciar',
        'cap2': 'Rodando: progresso, ✅ lançados / ⚠ verificar / ❌ falhas, linha atual e tempo restante',
        'win_t': 'Várias janelas', 'win': 'Para listas grandes escolha 2–6 janelas: a lista é dividida por igual e cada janela faz a sua parte. Cerca de 40–80 s por registro; mais janelas, mais rápido.',
        'cards_t': 'Status do cartão', 'cards_h': ['Status', 'Significa', 'O que fazer'],
        'cards': [(BLUE, 'Abrindo…', 'O navegador está abrindo', 'Aguarde alguns segundos'),
                  (AMBER, 'Entre · abra o Leave File', 'Sem login ou fora do Leave File', 'Entre (English) nessa janela e abra o Leave File'),
                  (GREEN, 'Pronto', 'Logado e página pronta', 'Clique Iniciar'),
                  (BLUE, 'Rodando', 'Lançando um por um', 'Nada; Pausar para parar'),
                  (GREY, 'Pausado', 'Você pausou, ou fechou o navegador / a ferramenta', 'Retomar; se o navegador fechou, Abrir navegador antes'),
                  (RED, 'Travado · clique Mostrar', '3 min sem progresso, geralmente uma janela', 'Mostrar a janela; continua sozinho depois'),
                  (AMBER, 'Parou · Retomar', 'O script parou no meio', 'Retomar'),
                  (GREEN, 'Concluído', 'Esta parte terminou', 'Nada')],
        'int_t': 'Interrupções: nada se perde, nada é refeito',
        'int': [('Fechou o navegador', 'O cartão fica Pausado, com Retomar e Abrir navegador. Abrir navegador → entrar → Retomar; ou só Retomar, que abre e continua quando estiver pronto.'),
                ('Fechou a ferramenta', 'Todas as janelas pausam depois do registro atual, os navegadores ficam abertos e a planilha resumo é salva. Ao abrir de novo: cartões Pausado, janelas e intervalo restaurados; Retomar ou Iniciar.'),
                ('Protheus recarregou / sessão expirou', 'Entre de novo e abra o Leave File; a ferramenta continua.'),
                ('De onde continua', 'Do último registro concluído. Cada linha é salva no navegador na hora e na ferramenta a cada 5 s, e regravada antes de retomar: nada é lançado duas vezes.')],
        'cap3': 'Navegador da janela 1 fechado: Pausado automaticamente, com Retomar e Abrir navegador',
        'warn': 'O PC não pode suspender nem bloquear: Configurações → Sistema → Energia, desligar tela e suspender = Nunca.',
        'res_t': 'Resultado: a planilha resumo é salva sozinha',
        'res': 'A cada 3 minutos e ao concluir, é gravado <b>&lt;nome&gt;_resultado.xlsx</b> ao lado do seu Excel (o original não muda). O rodapé mostra a hora; clique Abrir. Gerar planilha resumo funciona a qualquer momento.',
        'cap4': 'Tudo concluído: cartões verdes e o rodapé confirma o salvamento',
        'st_h': ['Resultado', 'Significa'],
        'st': [('✅ Lançado', 'Incluído e salvo'), ('➖ Já existia', 'Mesmo código e data de início já existem; não incluído (sem duplicidade)'),
               ('⚠ Sobreposto', 'Datas sobrepostas a um registro existente; o Protheus recusa. Verificar com o RH se é duplicado'), ('❌ Falhou', 'Não salvo; o motivo está na aba Revisão manual')],
        'sheets': 'No Excel: <b>Revisão manual</b> o que revisar (motivo + sugestão) · <b>Resultado resumo</b> por lote · <b>Lançamentos</b> colunas de resultado (verde = ok, vermelho = verificar, amarelo = sobreposto / divergente) · <b>Execução</b> detalhes.',
        'check': 'Ação = Conferir (só leitura) apenas lê o Protheus, sem alterar nada: lançado, não lançado ou divergente.',
        'faq_t': 'Dúvidas',
        'faq': [('O arquivo de resultado não grava?', 'Geralmente o _resultado.xlsx está aberto no Excel. Durante a execução o rodapé avisa e tenta de novo; no fim aparece uma janela: feche o Excel e clique Repetir.'),
                ('CID não encontrado (ex.: U10.9, U07.2)?', 'Códigos U não existem na tabela ICD do Protheus: falha. Confirme o código com o RH e lance à mão.'),
                ('Afastamento depois da demissão?', 'O Protheus não aceita: falha. Confirme com o RH.'),
                ('Preciso clicar nas janelas?', 'Não. Período fechado → Yes, Success → Close, alterações não salvas → Exit page (nunca Save): tudo automático.'),
                ('Erro de conexão com o WebAgent?', 'Os navegadores abertos pela ferramenta já estão preparados. Se aparecer, feche as janelas pretas web-agent e recarregue a página.'),
                ('Chrome ou Edge?', 'Qualquer um; escolha em Navegador. Cada janela tem seu próprio perfil e não mexe no seu navegador normal.'),
                ('Onde fica o registro?', 'Cartão ⋯ → Registro de eventos: abrir, injetar, iniciar, pausar, desconectar e retomar com horário.')],
        'ai_t': 'Assistente IA',
        'ai': 'Assistente IA (canto superior direito): pergunte "o que fazer com sobreposição?" ou "por que a linha 288 falhou?". Escolha o provedor em ⚙ (Claude, OpenAI, DeepSeek, Qwen, Kimi, GLM, Gemini ou personalizado) e informe a chave; ela é criptografada e fica só neste PC.<br><b>Privacidade:</b> ao perguntar sobre uma linha ou matrícula, a matrícula, o nome, as datas e o resultado dessa linha são enviados ao provedor escolhido.',
        'fb_t': 'Alternativa: colar à mão', 'fb': 'Se a empresa não permitir que a ferramenta controle o navegador: cartão ⋯ → Copiar script (alternativa manual) → F12 → Console, colar, Enter; no fim digite <code>copy(__a.json())</code> e use cartão ⋯ → Colar resultado.',
        'foot': 'Dúvidas: pergunte ao Assistente IA ou ao colega que passou a ferramenta para você.',
    },
}

CSS = """
:root{--bg:#F5F7FB;--card:#fff;--line:#E6E9F0;--ink:#0F172A;--mute:#64748B;--acc:#2563EB;--soft:#EEF2FF;--ok:#16A34A;--warn:#D97706;--bad:#DC2626}
*{box-sizing:border-box}html{scroll-behavior:smooth}
body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.65 "Segoe UI","Microsoft YaHei UI","PingFang SC",system-ui,sans-serif}
header{background:var(--card);border-bottom:1px solid var(--line);position:sticky;top:0;z-index:5}
.bar{max-width:980px;margin:auto;padding:12px 24px;display:flex;align-items:center;gap:14px}
.logo{width:34px;height:34px;border-radius:9px;background:var(--acc);display:grid;place-items:center;color:#fff;font-weight:700}
.bar b{font-size:16px}.bar small{color:var(--mute);margin-left:8px}
.bar nav{margin-left:auto;display:flex;gap:4px}
.bar nav a{padding:5px 12px;border:1px solid var(--acc);color:var(--acc);text-decoration:none;font-size:13px}
.bar nav a.on{background:var(--acc);color:#fff}
.bar nav a:first-child{border-radius:6px 0 0 6px}.bar nav a:last-child{border-radius:0 6px 6px 0}
main{max-width:980px;margin:auto;padding:28px 24px 60px}
.hero h1{font-size:30px;margin:0 0 6px;letter-spacing:-.5px}.hero p{color:var(--mute);font-size:16px;margin:0 0 16px;max-width:720px}
.toc{display:flex;flex-wrap:wrap;gap:8px;margin-bottom:8px}
.toc a{background:var(--card);border:1px solid var(--line);border-radius:999px;padding:4px 14px;color:var(--ink);text-decoration:none;font-size:13px}
.toc a:hover{border-color:var(--acc);color:var(--acc)}
section{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:26px 28px;margin-top:20px}
h2{font-size:20px;margin:0 0 14px}h3{font-size:15px;margin:18px 0 6px}
.note{background:var(--soft);border-radius:10px;padding:14px 18px;margin:0 0 18px}
.note b.t{display:block;color:var(--acc);margin-bottom:4px}.note ol{margin:0;padding-left:20px}
.steps{display:grid;grid-template-columns:repeat(3,1fr);gap:14px}
.step{border:1px solid var(--line);border-radius:12px;padding:16px}
.step i{font-style:normal;display:inline-grid;place-items:center;width:28px;height:28px;border-radius:50%;background:var(--acc);color:#fff;font-weight:700;margin-bottom:8px}
.step>b{display:block;margin-bottom:4px}.step p{margin:0;color:var(--mute);font-size:14px}
figure{margin:18px 0 4px}figure img{width:100%;border:1px solid var(--line);border-radius:10px;box-shadow:0 6px 24px rgba(15,23,42,.08);display:block}
figcaption{color:var(--mute);font-size:13px;margin-top:8px;text-align:center}
table{width:100%;border-collapse:collapse;font-size:14px}th{text-align:left;color:var(--mute);font-weight:600;border-bottom:1px solid var(--line);padding:8px 10px}
td{border-bottom:1px solid var(--line);padding:9px 10px;vertical-align:top}tr:last-child td{border-bottom:0}
.pill{display:inline-block;padding:2px 10px;border-radius:6px;font-size:13px;white-space:nowrap}
.pill.ok{background:#DCFCE7;color:var(--ok)}.pill.run{background:var(--soft);color:var(--acc)}.pill.warn{background:#FEF3C7;color:var(--warn)}
.pill.bad{background:#FEE2E2;color:var(--bad)}.pill.mute{background:#F1F5F9;color:var(--mute)}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:12px}
.item{border:1px solid var(--line);border-radius:12px;padding:14px 16px}.item>b{display:block;margin-bottom:4px}.item p{margin:0;color:#334155;font-size:14px}
.alert{border-left:4px solid var(--warn);background:#FFFBEB;padding:10px 14px;border-radius:6px;margin-top:16px;font-size:14px}
details{border-bottom:1px solid var(--line);padding:10px 0}details:last-child{border-bottom:0}summary{cursor:pointer;font-weight:600}details p{margin:6px 0 0;color:#334155}
code{background:#F1F5F9;padding:1px 6px;border-radius:4px;font-size:13px}
footer{color:var(--mute);text-align:center;font-size:13px;margin-top:28px}
@media(max-width:760px){.steps,.grid2{grid-template-columns:1fr}.bar small{display:none}}
@media print{header{position:static}section{break-inside:avoid}}
"""


def img(lang, n):
    data = base64.b64encode((HERE / 'img' / f'{lang}_{n}.jpg').read_bytes()).decode()
    return f'data:image/jpeg;base64,{data}'


def page(lang):
    c = C[lang]
    ids = ['start', 'cards', 'resume', 'results', 'faq', 'ai']
    fig = lambda n, cap: f'<figure><img src="{img(lang, n)}" alt="{cap}"><figcaption>{cap}</figcaption></figure>'
    nav = ''.join(f'<a href="manual_{k}.html"{" class=on" if k == lang else ""}>{name}</a>' for k, name in LANGS)
    toc = ''.join(f'<a href="#{i}">{t}</a>' for i, t in zip(ids, c['toc']))
    once = ''.join(f'<li>{x}</li>' for x in c['once'])
    steps = ''.join(f'<div class=step><i>{i}</i><b>{t}</b><p>{d}</p></div>' for i, (t, d) in enumerate(c['steps'], 1))
    cards = ''.join(f'<tr><td><span class="pill {k}">{s}</span></td><td>{m}</td><td>{d}</td></tr>' for k, s, m, d in c['cards'])
    ints = ''.join(f'<div class=item><b>{t}</b><p>{d}</p></div>' for t, d in c['int'])
    sts = ''.join(f'<tr><td style="white-space:nowrap">{s}</td><td>{m}</td></tr>' for s, m in c['st'])
    faq = ''.join(f'<details><summary>{q}</summary><p>{a}</p></details>' for q, a in c['faq'])
    th = lambda hs: '<tr>' + ''.join(f'<th>{h}</th>' for h in hs) + '</tr>'
    return f"""<!DOCTYPE html>
<html lang="{c['html']}"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{c['title']}</title><style>{CSS}</style></head><body>
<header><div class=bar><div class=logo>+</div><b>{c['h1']}</b><small>{c['ver']}</small><nav>{nav}</nav></div></header>
<main>
<div class=hero><h1>{c['h1']}</h1><p>{c['lead']}</p><div class=toc>{toc}</div></div>
<section id=start><h2>{c['steps_t']}</h2>
<div class=note><b class=t>{c['once_t']}</b><ol>{once}</ol></div>
<div class=steps>{steps}</div>
{fig('1_ready', c['cap1'])}{fig('2_running', c['cap2'])}
<h3>{c['win_t']}</h3><p>{c['win']}</p></section>
<section id=cards><h2>{c['cards_t']}</h2><table>{th(c['cards_h'])}{cards}</table></section>
<section id=resume><h2>{c['int_t']}</h2><div class=grid2>{ints}</div>{fig('3_paused', c['cap3'])}<div class=alert>{c['warn']}</div></section>
<section id=results><h2>{c['res_t']}</h2><p>{c['res']}</p>{fig('4_done', c['cap4'])}
<table>{th(c['st_h'])}{sts}</table><p>{c['sheets']}</p><p>{c['check']}</p></section>
<section id=faq><h2>{c['faq_t']}</h2>{faq}</section>
<section id=ai><h2>{c['ai_t']}</h2><p>{c['ai']}</p><h3>{c['fb_t']}</h3><p>{c['fb']}</p></section>
<footer>{c['foot']}</footer>
</main></body></html>
"""


if __name__ == '__main__':
    (HERE / 'out').mkdir(exist_ok=True)
    for lang, _ in LANGS:
        f = HERE / 'out' / f'manual_{lang}.html'
        f.write_text(page(lang), encoding='utf-8')
        print(f, f.stat().st_size // 1024, 'KB')
