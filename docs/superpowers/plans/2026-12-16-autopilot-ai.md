# v8 自动驾驶 + AI 助手 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 工具自己开浏览器窗口、注入脚本、实时读进度、断线续跑；内置多服务商 AI 助手（本地切片检索）；现有 UI+逻辑减半。

**Architecture:** `cdp.py` 用 Chrome DevTools Protocol（websocket-client）驱动 Chrome/Edge；`runner.py` 每窗口一个线程做「连接→注入→就绪→开跑→轮询」状态机并写事件日志；`ai.py` = 知识库切片 + BM25 + Anthropic / OpenAI 兼容聊天；`app.pyw` 只做界面。

**Tech Stack:** Python 3 + tkinter/ttkbootstrap 2.2.8、openpyxl、websocket-client、urllib；PyInstaller onefile；node 测试脚本。

**Spec:** `docs/superpowers/specs/2026-12-16-autopilot-ai-design.md`

## Global Constraints
- 真实数据 / Protheus 主机地址 / API key 永不进仓库；网址、key 只存 `%APPDATA%\ProtheusAfastamento`（key 用 DPAPI 加密）。
- 录入逻辑不动；模板只加 `ready()`、`progress()`、`ctl.cur`。
- 三语 zh/en/pt：界面、浏览器面板、结果、Excel、AI 回答跟随所选语言。
- `app.pyw + afast_core.py` 合计 ≤ 420 行（现 838）；保留：选 Excel、范围、模式、1–6 窗口、复制脚本/粘贴结果备用、汇总 Excel、会话恢复、--selftest。
- 每窗口：端口 `9300+k`，资料夹 `APPDIR/profiles/w{k}`，NS `_w{k}`（1 窗口时 NS 为空，兼容旧结果）。
- 只停止自己启动的浏览器进程。

## Review Focus
1. 用户手动关掉浏览器窗口 → 卡片显示「断线」，点「打开」能用同一资料夹重开并续跑（test_runner: 关闭 → 状态 disconnected → 重开 → 继续）。
2. 页面刷新 / Protheus 超时回到登录页 → `__a` 丢失 → 自动重注入，显示「待登录」，登录后续跑（test_runner: reload 后 reinject）。
3. 同一行不能被两个窗口或两次 start 同时做 → runner 只在 `!running` 时调 start；`split_parts` 不拆同一工号（已有测试）。
4. AI 没配 key / 网络错 / 401 → 助手里显示可读错误，不崩（test_ai: 401 → 抛出带消息的 AIError）。
5. Chrome 未安装但 Edge 有（或反之）→ 下拉只列已安装的；都没有 → 卡片提示并退回「复制脚本」（test_cdp: find_browsers 返回存在的路径）。

---

### Task 1: 模板加只读接口
**Files:** Modify `afast_template.js`（`ctl` 定义处、start/check 循环里记 `ctl.cur`、`window.__a` 导出）；Test: `tests/test_progress.mjs`
**Produces:** `__a.ready(): boolean`（`!!mainGrid()`）；`__a.progress(): {running, mode, cur, n, done, counts:{status:count}, json}`（`json` = `json()` 字符串，`done` = 本份 DATA 中已有结果/核对的行数，`mode` = 'start'|'check'|''）。
- [ ] 测试：node 载入模板（2 条 DATA、localStorage 预置 1 条 ok），断言 `progress().done===1`、`counts.ok===1`、`running===false`、`ready()===false`（无 DOM 网格）。
- [ ] 实现；版本号 v8.0；跑 `node tests/test_progress.mjs` 与旧的 3 个 mjs 测试全过。

### Task 2: core 精简（≤ 200 行）
**Files:** Modify `afast_core.py`；Test: `tests/test_core.py`（现有 16 个保持通过）
- 合并 writeback 内重复的表头/上色代码；`_PT` 和 `advice` 规则表保持（行为由测试锁定）；删 `__main__` 块。公开函数签名不变：`read_xlsx, build_script, split_parts, autorun_cmd, parse_results, to_pt, advice, summarize, writeback, split_xlsx`。
- [ ] `pytest -q` 16 passed；`wc -l` ≤ 200。

### Task 3: cdp.py
**Files:** Create `cdp.py`；Test: `tests/test_cdp.py`（真实 Chrome/Edge headless + 本地 `tests/fixture.html`）
**Produces:**
- `find_browsers() -> dict[str, str]`（'chrome'/'edge' → exe 路径，只含存在的）
- `class Tab`: `Tab.launch(exe, port, profile, url='about:blank', headless=False) -> Tab`；`Tab.attach(port) -> Tab|None`（连现有端口上第一个 page 标签）；`.eval(js, await_promise=False, timeout=30) -> any`（异常抛 `CDPError`）；`.url() -> str`；`.focus_emulation()`；`.show(state: 'minimized'|'normal')`；`.alive() -> bool`；`.close()`（只关自己启动的进程）。
- 启动参数：`--remote-debugging-port`, `--user-data-dir`, `--no-first-run`, `--no-default-browser-check`, `--disable-background-timer-throttling`, `--disable-renderer-backgrounding`, `--disable-backgrounding-occluded-windows`。
- [ ] 测试：launch headless → eval `1+1`==2 → `document.hasFocus()` 在 focus_emulation 后为 True → reload 后 attach 仍可 eval → close 后 `alive()` False。
- [ ] 实现，测试通过。

### Task 4: runner.py
**Files:** Create `runner.py`；Test: `tests/test_runner.py`（真实浏览器 + `tests/fixture.html` 里的假 `__a`：start 每 0.2s 完成一行、写 localStorage）
**Consumes:** `Tab`、`core.build_script`
**Produces:** `class Worker(threading.Thread)`: `Worker(k, script:str, cmd:str, exe, profile, port, url, on_update)`；`.state` ∈ `connecting|login|running|paused|stalled|disconnected|done`；`.prog`（最近 progress dict）；`.log: list[(time, event, detail)]`；`.pause()` / `.resume()` / `.hide()` / `.show()` / `.stop()`。循环 3 s（测试可传 `tick=0.3`）；结果 `STALL=180` s 无变化且 running → stalled。
- [ ] 测试：假页面 3 行 → 状态到 done、`prog.done==3`、log 含 start/done；中途 reload → log 含 reinject 且最终 done 且没有重复行；关闭浏览器进程 → disconnected。
- [ ] 实现，测试通过。

### Task 5: ai.py
**Files:** Create `ai.py`、`kb/kb.md`（三语知识库：流程、弹窗/错误规则、状态含义、窗口/后台/断线、汇总 Excel、常见问题）；Test: `tests/test_ai.py`
**Produces:**
- `chunks(text) -> list[str]`（按 `##` 标题切，过长再按段落切 ≤ 800 字）
- `class Index(docs)`: `.search(q, k=4) -> list[str]`（BM25，词 = 拉丁词小写 + 中文字符二元组）
- `row_context(q, res, chk, data) -> str`（问句里的行号 `第N行|row N|linha N` 或 6 位工号 → 该行 Excel 字段 + 结果 + 核对）
- `PROVIDERS = {name: (kind, base_url, default_model)}`：Anthropic、OpenAI、DeepSeek、通义、Kimi、智谱、Gemini、自定义
- `ask(cfg, question, context, lang) -> str`；错误抛 `AIError(msg)`
- `protect(s)/unprotect(s)`（DPAPI，base64）
- [ ] 测试：chunks 切分；中文问「重叠怎么办」top1 命中重叠段；葡语问「sobreposto」同样命中；row_context 命中第 288 行；本地假 HTTP 服务器校验 Anthropic 与 OpenAI 请求格式并返回答案；401 → AIError；DPAPI 往返。
- [ ] 实现，测试通过。

### Task 6: app.pyw 重写（≤ 220 行）
**Files:** Modify `app.pyw`；`build_exe.py`（加 kb、cdp/runner/ai 隐式导入）；`requirements.txt`（websocket-client）
- 单页：顶栏（logo、标题、语言、⚙、💬）；①Excel 行内卡片；②模式 / 窗口数 / 浏览器 / 范围 / 「开始全部」；窗口卡片网格（标题、状态胶囊、进度条、`第 r 行 · m/n · ✅ ⚠ ❌ · 用时 · 剩余`、按钮 打开/暂停/续跑、隐藏/显示、⋯菜单：复制脚本、粘贴结果、日志）；③页脚总进度 + 生成汇总 + 打开。
- 右侧 AI 抽屉：预置问题按钮 3 个、对话、输入框；设置对话框：服务商、base URL、模型、key（DPAPI）、隐私说明。
- 3 步提示条替代使用说明。worker 结果通过 `root.after` 回到 UI 线程；每次更新写 session.json（含每窗口结果 JSON + 日志）。
- 移除 help 大段文本及其 TX 键。
- [ ] `--selftest` 仍可跑；UI 截图检查 1/4/6 窗口、zh/pt、助手抽屉。

### Task 7: 端到端 + 打包 + 文档
- [ ] 全部测试：`pytest -q`、4 个 node 测试。
- [ ] UI 驱动测试（harness，沙盒 APPDIR）：选 test xlsx → 2 窗口 → 用 fixture URL 开跑 → 卡片到 done → 生成汇总 Excel → 截图。
- [ ] PyInstaller 构建；exe `--selftest`；exe 截图。
- [ ] README 更新 v8；提交推送；复制到桌面两个文件夹 + 重打 ALESSANDRA zip。
