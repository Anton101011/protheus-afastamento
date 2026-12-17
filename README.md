# Protheus Leave File — auto-fill · 请假录入 · Lançamento de Afastamentos

Fills sick-leave records (afastamentos / atestados) into **TOTVS Protheus → Personnel Management → Leave File** from an Excel list, one employee at a time, by running a script in the browser console of your own logged-in session. A desktop tool (Windows, 中文 / English / Português) opens the browser windows itself, injects the script, shows live progress, resumes after a disconnect, writes the results back to Excel and has a built-in AI assistant.

把 Excel 里的请假记录自动录入 Protheus「Leave File」：桌面工具生成脚本 → 粘贴到浏览器控制台运行 → 结果写回 Excel。
Lança os afastamentos de uma planilha no Protheus "Leave File": a ferramenta gera o script → cole no console do navegador → grava o resultado no Excel.

## What the script does per record · 每条记录 · Cada registro

1. Search the registration (Matrícula) → pick the **green** (active) row, never purple (old transfer record)
2. **Maintenance** → page through all records; if the same absence code + start date already exists → skip (no duplicates)
3. Add a row (last row + ArrowDown) → **Absence Code** → **Leave Dt.** (closed-period warning → Yes) → **Days No.**, check that End Leav.Dt. = Excel *Data Fim*
4. **CID** (Int.Cod.Des.): empty → skip; otherwise F3 → Standard Query ICD → search → first row → OK
5. **Confirm** → "Success record changed" → Close

On an error the record is marked failed, the maintenance page is closed without saving and the run continues; dates that overlap an existing leave are skipped (⚠ overlap). Popups are handled too (Close/OK; "changes not saved" → Exit page, never Save), so the run goes on; it only stops if it cannot get back to the main page after 4 tries. At the end, transient failures (Confirm with no answer, a cell read back wrong) get **one automatic retry**; popup, row-choice and CID failures are not retried. A read-only **check** mode re-opens each record and compares days / end date / CID and flags duplicates.

## Input · 输入 · Entrada

Excel sheet `Lançamentos` with columns `Lote, Matrícula, Colaborador, Código Ausência, Data Afastamento, Dias, Data Fim, CID, Status`; only `Status = PRONTO` rows are used.

## Use · 使用 · Uso (v8 autopilot)

1. `ProtheusAfastamento.exe` (or `python app.pyw`) → choose the Excel → pick **Enter / Check (read-only)**, the number of windows (1–6) and the browser (Chrome / Edge) → **Start**.
2. The tool opens one browser window per part, each with its own profile (`%APPDATA%\ProtheusAfastamento\profiles\wN`). The first time, log in to Protheus **in English** and open the Leave File main page in each window; the tool injects the script and starts by itself. No F12, no paste.
3. Each window has a card: status, progress bar, current row, ✅ / ⚠ / ❌ counts, elapsed and remaining time, **Pause / Resume**, **Hide / Show** (minimize to the taskbar — it keeps running), ⋯ → event log.
4. When everything is done: **Build summary Excel** (bottom bar) → `<name>_resultado.xlsx` (the original file is untouched):
   - `Revisão manual` (first sheet): records that need a person, with the reason and suggested action (中文 · Português)
   - `Resultado resumo`: counts per lote
   - `Lançamentos`: 4 result columns (+ 4 Portuguese columns when the tool is not in Portuguese), green = ok, red = look, yellow = mismatch
   - `Execução`: one row per processed record

### How the autopilot works · 自动驾驶 · Piloto automático

- Chrome / Edge are started with `--remote-debugging-port` (9300 + window) and a separate `--user-data-dir`; the tool talks to them over the DevTools protocol (`cdp.py`). Focus is emulated (`Emulation.setFocusEmulationEnabled`) and background throttling is off, so windows may be minimized or covered.
- Every 3 s each window is polled (`__a.progress()`); results are saved in `session.json` together with an event log (open, inject, start, pause, stalled, disconnected, done…).
- Page reload / Protheus timeout → after you log in again the script is re-injected and continues (done rows are skipped). Browser closed → card shows **Disconnected** → **Open** resumes with the same profile. No progress for 3 min → **Stalled** → **Show** the window.
- Closing the tool does not stop the browsers; reopening it reconnects to them.
- Only the browsers the tool started are ever closed by it.
- Fallback when remote debugging is not allowed: ⋯ → **Copy script** → paste in F12 → Console (turn on *Emulate a focused page*), then `copy(__a.json())` → ⋯ → **Paste result**.

### AI assistant · AI 助手 · Assistente de IA

💬 opens a side panel. Questions are answered from the built-in knowledge base (`kb/kb.md`, chunked by heading, local BM25 search over zh / en / pt) plus, when the question names a row (`第 288 行`, `row 288`, `linha 288`) or a registration, that row's Excel data and result. Providers (⚙): Anthropic Claude (official SDK, default `claude-opus-5-5` with server-side refusal fallback), or any OpenAI-compatible API (OpenAI, DeepSeek, Qwen, Kimi, GLM, Gemini, custom base URL). The key is encrypted with Windows DPAPI and stays on the PC. Row questions send that row (registration, name, dates, result) to the chosen provider.

### Keep it running · 保持运行 · Manter rodando

- **Log in to Protheus in English** — the script only knows the English UI.
- The PC must not sleep or lose the network while running (Settings → System → Power → "Never").
- Expect about 40–80 s per record per window.

Console commands: `__a.start({from: 4, limit: 10})`, `__a.check({from: 2, to: 13})`, `__a.stop()`, `__a.summary()`, `copy(__a.report())`, `copy(__a.json())`. Results are kept in the browser's localStorage, so re-running skips records already done.

CLI: `python build.py <xlsx> <out.js> [zh|en|pt]`

## Page facts that made it work (webapp 10.2.5)

- Components live in shadow DOM (`wa-tgrid`, `wa-text-input`, `wa-button`, `wa-dialog`); DOM row order ≠ visual order; the grid is virtualized (PageDown to reach the end).
- While the server works the window's `wa-dialog` has `[blocked]` and clicks are dropped ("blocked by window") → wait before every click.
- Date cells: the input shows MM/DD/YYYY but the component value must be DD/MM/YYYY.
- Number cells: only `host.selectAll(); host.insertKey(ch)` reaches the component.
- The ICD magnifier ignores synthetic clicks; F3 in the cell opens the standard query.

## Build & test

```
pip install -r requirements.txt   # openpyxl, ttkbootstrap, websocket-client, anthropic (+ pyinstaller to build the exe)
python -m pytest tests -q      # fake data only; test_cdp / test_runner start a headless Chrome/Edge on a local page
for t in tests/*.mjs; do node $t; done
python build_exe.py            # → dist/ProtheusAfastamento.exe ; check: ProtheusAfastamento.exe --selftest <xlsx> <dir>
# optional: put your Protheus login URL in default_url.txt (git-ignored) and the built exe opens it in new browser windows
python manual/make.py          # → manual/out/manual_{zh,en,pt}.html (single-file user manuals, opened by the ? Manual button)
```

Never commit real employee data: generated scripts, spreadsheets and probes are git-ignored.
