# v8 设计：自动驾驶 + AI 助手 + 精简 UI

## 为什么
v7.1 要人手动把脚本贴进 DevTools、手动贴回结果；窗口要前台、不能被挡；看不到进度；断了不知道到哪；使用说明没人看。
目标：拆好后一键开跑、后台跑、实时进度、断了自动续、有问题直接问 AI。

## 目标
1. **自动驾驶**：工具自己开浏览器窗口（每窗口可选 Chrome / Edge），注入脚本、开跑、读进度。
2. **实时进度**：每窗口卡片 = 进度条、当前行、✅/⚠/❌ 计数、已用时间、预计剩余、状态（待登录 / 运行中 / 暂停 / 断线 / 卡住 / 完成）。总进度在页脚。
3. **后台**：模拟「页面在焦点」（不再需要 DevTools 勾选）、关闭后台节流；窗口可一键「隐藏」（最小化）/「显示」。
4. **断线记录与续跑**：每次轮询把结果存进 session.json；事件日志（开始、断线、重连、卡住、完成，带时间与行号）。页面刷新/重新登录后自动重新注入，从断点继续（已完成的行跳过——沿用脚本原有逻辑）。
5. **AI 助手**：右侧抽屉，随时问。本地切片检索（中/英/葡关键词 + 字符二元组 BM25）知识库 + 问到行号/工号时附上该行结果明细 + 汇总计数。
   - 服务商：Anthropic；OpenAI 兼容（OpenAI、DeepSeek、通义 DashScope、Kimi、智谱、Gemini、自定义 base URL）。设置里填 服务商 / key / 模型。key 用 Windows DPAPI 加密存在本机。
   - 用户已同意 AI 可以看结果明细（工号、姓名、日期），会发给所选服务商；设置里写明这一点。
6. **语言一致**：界面、浏览器面板、结果说明、汇总 Excel、AI 回答 跟随所选语言（zh/en/pt）。
7. **使用说明**：删掉大段文字；改成 3 步提示条 + AI 助手（预置几个常见问题按钮）。
8. **精简**：现有 app.pyw + afast_core.py（838 行）压到约 420 行，功能不变；新模块（cdp.py、ai.py、kb）另算，也写精简。

## 非目标 / 反目标
- 不用 Playwright（太重）。不做向量检索（很多服务商没有 embedding）。
- 不自动登录 Protheus、不存密码。
- 不改脚本的录入逻辑（v7 已在生产验证），只加 2 个只读小接口。
- 真实数据、主机地址、key 永不进仓库。
- 保留「复制脚本 / 粘贴结果」作为备用（公司策略哪天禁用调试端口时还能用）。

## 方案（已选）
- 浏览器：A. Chrome DevTools Protocol（`--remote-debugging-port` + 每窗口独立 `--user-data-dir` + `--disable-background-timer-throttling --disable-renderer-backgrounding --disable-backgrounding-occluded-windows`），Python `websocket-client`。否决 B Playwright（+100MB）、C 浏览器回传本地端口（仍需手贴，Chrome 本地网络权限弹窗）。
- AI：A. 本地 BM25 切片检索 + 多服务商聊天接口（urllib，无额外依赖）。否决 B 向量检索。

## 怎么做
- **cdp.py**：`Browser(kind, k)` 启动/连接、找 Protheus 标签页、`eval(js)`、`Emulation.setFocusEmulationEnabled`、最小化/还原（`Browser.setWindowBounds`）。端口 9300+k，资料夹 `APPDIR/profiles/w{k}`。记住每窗口上次的网址（只存本机）。
- **运行循环**（每窗口一个线程，每 3 秒）：
  1. 没连上 → 「断线」，重连。
  2. `window.__a` 不存在 → 注入脚本（不带 autorun）。
  3. `__a.ready()` 为假 → 「待登录 / 请打开 Leave File（英文界面）」。
  4. 就绪且任务未完成且没在跑 → `__a.start(范围)` 或 `__a.check(...)`。
  5. 读 `__a.progress()` → 更新卡片、存 session；结果 60 秒没变化且在运行 → 「卡住」提示。
- **脚本加两个只读接口**：`ready()`（主表格在）、`progress()`（running、当前行、各状态计数、结果 JSON）。`ctl.cur` 记录当前行。focus 等待在 CDP 焦点模拟下自然通过。
- **UI**：单页。顶栏（标题、语言、⚙设置、💬助手）；① Excel 卡片；② 模式 + 窗口数 + 「开始全部」；窗口卡片网格；③ 页脚：总进度 + 生成汇总 Excel。卡片小菜单里有「复制脚本 / 粘贴结果」备用。
- **测试**：pytest（core、检索、AI 请求构造与解析用本地假服务器、DPAPI 往返）；node（脚本 ready/progress）；**真实 Chrome 端到端**：用本地仿真页 + 假 `__a`，验证 启动→注入→开跑→进度→刷新后重新注入续跑→隐藏/显示；exe 自检；UI 截图。

## 留给实现时决定
卡片具体视觉、轮询/卡住阈值、知识库条目措辞、默认模型名（取各家当前主力型号，可改）。
