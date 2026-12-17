# Protheus 请假录入 · Leave File Auto-Fill · Lançamento de Afastamentos — 知识库 / knowledge base / base de conhecimento

## 这个工具做什么 · What it does · O que faz
把 Excel「Lançamentos」页里 Status = PRONTO 的病假条（atestados / afastamentos）自动录进 TOTVS Protheus → Personnel Management → Leave File。
每条：搜工号 → 选绿色行（紫色/粉色 br_pink 是调动旧记录，不选）→ Maintenance → 翻完所有记录防重复 → 新增一行 → Absence Code → Leave Dt.（关账提示点 Yes）→ Days No.（核对结束日 = Excel Data Fim）→ CID（空就跳过；F3 → ICD 搜索 → 第一行 → OK）→ Confirm → Success 点 Close。
EN: enters PRONTO sick-leave rows into Protheus Leave File: search registration → green row → Maintenance → duplicate check → new row → code, date, days, CID → Confirm.
PT: lança os atestados PRONTO no Leave File do Protheus: pesquisa a matrícula → linha verde → Maintenance → confere duplicado → nova linha → código, data, dias, CID → Confirm.

## 三步用法 · 3 steps · 3 passos
1. 选 Excel（只做 Status = PRONTO）。
2. 选「录入」或「核对（只看不改）」和窗口数（1–6），点「打开浏览器」。工具会自己打开浏览器窗口，在每个窗口里用 English 登录 Protheus 并打开 Leave File（登录慢也没关系，不会自己开跑），卡片变成「已就绪」后点「开始」（或卡片上的「开始」）就开跑，不用 F12、不用粘贴。直接点「开始」也行：就绪后马上自动跑。
3. 全部完成后点「生成汇总 Excel」：原文件不动，生成 <原名>_resultado.xlsx。
EN: 1 choose Excel · 2 choose Enter/Check and windows, Open browser; log in to Protheus in English and open Leave File in each window; when cards say Ready, click Start (or just Start: it runs as soon as ready) · 3 Build summary Excel.
PT: 1 escolha o Excel · 2 escolha Lançar/Conferir e o número de janelas, Abrir navegador; entre no Protheus em inglês e abra o Leave File em cada janela; com os cartões em Pronto, clique Iniciar (ou só Iniciar: roda assim que estiver pronto) · 3 Gerar planilha resumo.

## 为什么要英文界面 · English UI · Idioma inglês
脚本按英文界面的列名和按钮工作（Registration、Name、Maintenance、Confirm）。登录 Protheus 时语言要选 English，否则卡片会一直显示「等登录 / 请打开 Leave File」。
EN: the script needs the English Protheus UI; otherwise the card stays on "waiting for login". PT: o script só funciona com o Protheus em inglês (English); senão o cartão fica em "aguardando login".

## 后台运行、最小化 · Background, minimized window · Segundo plano, minimizada
自动驾驶模式下工具会模拟「页面在焦点」并关闭后台节流：窗口可以点「隐藏」最小化到任务栏，或被别的窗口挡住，照样跑；不用再在 DevTools 里勾 Emulate a focused page。电脑不能睡眠、不能锁屏断网（建议同时开「不息屏工具」）。
EN: in autopilot the window can be hidden/minimized or covered and keeps running; the PC must not sleep. PT: no piloto automático a janela pode ficar minimizada ou coberta e continua rodando; o PC não pode suspender.

## 断线、关浏览器、关工具、卡住 · Closed browser, closing the tool, reload, stalled · Navegador fechado, fechar a ferramenta, recarregar, travado
每 3 秒存一次进度和事件日志（卡片 ⋯ → 日志）。
- 页面刷新 / Protheus 超时回到登录页：重新登录并打开 Leave File，工具自动重新注入脚本，从断点继续，已完成的不重做。
- 浏览器窗口被关掉：卡片自动变「已暂停」。点卡片上的「打开浏览器」重新打开（只打开、不开跑），登录并打开 Leave File 后点「续跑」；也可以直接点「续跑」，打开后就绪就接着跑。已做完的行不重做（浏览器里每行都存，工具里也每 5 秒存一份，续跑前会写回浏览器）。
- 3 分钟没进展：显示「卡住」。点「显示」看看页面是不是有弹窗；处理后会自动继续。
- 关掉本工具 = 全部暂停：每个窗口做完当前这条就停，浏览器窗口留着，同时写一次汇总 Excel。再打开工具，卡片显示「已暂停」，点「续跑」或「开始」继续；浏览器已经关了就先点「打开浏览器」。
- 汇总 Excel 自动保存：运行中每 3 分钟写一次 <原名>_resultado.xlsx（有新结果才写），全部完成再写最终版；文件在 Excel 里开着写不进去时会提示，关掉 Excel 后自动重试。
EN: progress is saved every 3 s; after reload/login the tool re-injects and resumes; closed browser → "Paused": Open browser on the card, log in, Resume (or just Resume); closing the tool pauses all windows after the current row and keeps the browsers; the summary Excel is auto-saved every 3 min while running and when all is done; no progress 3 min → "stalled", Show the window. PT: o progresso é salvo a cada 3 s; depois de recarregar/entrar de novo, continua de onde parou; navegador fechado → "Pausado": Abrir navegador no cartão, entre, Retomar (ou só Retomar); fechar a ferramenta pausa todas as janelas depois da linha atual e mantém os navegadores; a planilha resumo é salva a cada 3 min e ao concluir; 3 min sem progresso → "travado", Mostrar a janela.

## 多窗口 · Several windows · Várias janelas
窗口数 2–6：按人分份（同一个工号只在一份里），每份一个独立浏览器窗口和独立结果存储，互不覆盖。每个窗口第一次需要单独登录。可以选 Chrome 或 Edge。
EN: 2–6 windows split by person; each window is its own browser profile; log in once in each; Chrome or Edge. PT: 2–6 janelas dividem por pessoa; cada uma tem seu perfil; entre uma vez em cada; Chrome ou Edge.

## 结果状态 · Result status · Status do resultado
✅ 成功 Done Lançado：新增并保存成功。➖ 已存在 Already there Já existia：系统已有同代码同开始日，没新增（防重复）。⚠ 日期重叠 Overlap Sobreposto：和已有记录日期区间重叠，系统不让录，跳过，需要人工确认是不是重复病假条。❌ 失败 Failed Falhou：没保存，看说明。
核对：✅ 已录、❌ 没录 Missing Não lançado、⚠ 不一致 Mismatch Divergente（天数/结束日/CID 和 Excel 不同）、❓ 查不到 Not found Não encontrado。

## 日期重叠怎么办 · Overlap · Sobreposição
系统提示 Different entry for the same date or leave interval is not allowed → 记为 ⚠ 日期重叠 / sobreposto，没新增。一般是同一段时间已有另一张病假条：和 RH 确认是不是重复；如果确实要录，先手动调整已有记录。
EN: overlapping dates with an existing record → not added; check with HR whether it is a duplicate. PT: datas sobrepostas a um registro existente → não incluído; verificar com o RH se o atestado é duplicado.

## CID 找不到 · CID not found · CID inexistente
CID 用 F3 → ICD 搜索（带点，比如 A08.3），比对时忽略点。U10.9、U07.2 这类 U 码系统 ICD 表里没有 → 记失败，需人工和 RH 确认用哪个代码。CID 为空就跳过不填。
EN: U-codes (U10.9, U07.2) are not in the ICD table → failed, confirm the code with HR. PT: códigos U (U10.9, U07.2) não existem na tabela ICD → falha; confirmar o código com o RH.

## 离职后的请假 · After dismissal · Após demissão
提示 Unable to register leave with date later than employee dismissal → 系统不让录离职日之后的请假，记失败，和 RH 确认是否不录。
PT: afastamento após a demissão não é aceito → falha; confirmar com o RH.

## 弹窗怎么处理 · Popups · Janelas
脚本自动处理：关账期 closed period → Yes；Success record changed → Close；There are changes not saved → Exit page（绝不点 Save）；不认识的弹窗 → 关掉、这条记失败、继续下一条。只有试 4 次都回不到主页面才停下（⛔），这时点「显示」手动不保存关掉维护页，再点「续跑」。
EN: popups are handled automatically; it never clicks Save on "changes not saved". PT: as janelas são tratadas automaticamente; nunca clica em Save em "alterações não salvas".

## 重跑和失败重试 · Retry · Repetir
已成功 / 已存在 / 重叠的不会重做。偶发失败（Confirm 没反应、回读不对）在最后自动再试一次；CID、弹窗提示、选行这类每次都一样的不重试。暂停 = 当前这条做完后停；续跑从没做的继续。
EN: done rows are never redone; transient failures get one automatic retry. PT: registros feitos nunca são refeitos; falhas ocasionais têm uma nova tentativa automática.

## 汇总 Excel · Summary Excel · Planilha resumo
「Revisão manual」人工审查页（原因 + 建议，中葡）、「Resultado resumo」按批次统计、「Lançamentos」末尾结果列（非葡语界面另加 (PT) 葡语列），绿 = 好、红 = 要看、黄 = 不一致/重叠；「Execução」每条明细。原 Excel 不动。
PT: aba "Revisão manual" (motivo + ação sugerida), "Resultado resumo" por lote, colunas de resultado em Lançamentos; verde = ok, vermelho = verificar, amarelo = divergente.

## 备用：手动粘贴 · Fallback: manual paste · Alternativa: colar
如果公司策略禁止工具控制浏览器：卡片 ⋯ → 复制脚本 → 浏览器 F12 → Console 粘贴回车（要在 DevTools 里 Ctrl+Shift+P 选 Emulate a focused page）；跑完输入 copy(__a.json())，回到卡片 ⋯ → 粘贴结果。
EN: card ⋯ → Copy script → paste in F12 Console; when done copy(__a.json()) → card ⋯ → Paste result. PT: cartão ⋯ → Copiar script → colar no Console (F12); no fim copy(__a.json()) → cartão ⋯ → Colar resultado.

## AI 助手与隐私 · AI assistant and privacy · Assistente de IA e privacidade
⚙ 设置里选服务商（Anthropic Claude、OpenAI、DeepSeek、通义、Kimi、智谱、Gemini 或自定义 OpenAI 兼容地址），填 key 和模型。key 用 Windows 加密只存在本机。问到某一行（第 288 行 / row 288 / linha 288）或工号时，会把那一行的工号、姓名、日期、结果发给所选服务商。
PT: a chave fica criptografada só neste PC; ao perguntar sobre uma linha, matrícula, nome, datas e resultado dessa linha são enviados ao provedor escolhido.
