# Protheus Leave File — auto-fill · 请假录入 · Lançamento de Afastamentos

Fills sick-leave records (afastamentos / atestados) into **TOTVS Protheus → Personnel Management → Leave File** from an Excel list, one employee at a time, by running a script in the browser console of your own logged-in session. A desktop tool (Windows, 中文 / English / Português) builds the script and writes the results back to Excel.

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

## Use · 使用 · Uso

1. `ProtheusAfastamento.exe` (or `python app.pyw`) → choose the Excel → pick **Enter / Check** and the number of windows (1–6) → **Build scripts** → one card per window with **Copy script**
2. Protheus → Leave File main page → F12 → Console → paste → Enter → click an empty spot on the page (it needs focus)
3. When a window finishes: console `copy(__a.json())` → tool: **Paste result** on that window's card (a result from another window is refused) → **Build summary Excel** (bottom bar, shows the counts) → `<name>_resultado.xlsx` (the original file is untouched):
   - `Revisão manual` (first sheet): records that need a person, with the reason and suggested action (中文 · Português)
   - `Resultado resumo`: counts per lote
   - `Lançamentos`: 4 result columns (+ 4 Portuguese columns when the tool is not in Portuguese), green = ok, red = look, yellow = mismatch
   - `Execução`: one row per processed record

### Several browser windows · 多窗口 · Várias janelas

Set **Browser windows in parallel** to 2–6. The list is split by person (one employee is never in two parts), each part gets its own script and its own localStorage key (`afast_results_w1`, `_w2`…), so windows never overwrite each other. Paste one part per Chrome window (each logged in, focus emulation on), then paste each window's `copy(__a.json())` on its card and build the summary once. The split and the pasted results are kept if the tool is closed. Check mode on a fresh window checks every record (`check({all: true})`).

### Keep it running · 保持运行 · Manter rodando

- **Log in to Protheus in English.** The script only knows the English UI (on another language it stops at once with ⛔). Paste the script **once**; press F5 before pasting again.
- **Emulate a focused page** — lets you use other windows while the script runs. In DevTools (F12) press `Ctrl+Shift+P`, type `focus` (or `foco`), pick the option, keep DevTools open:

  | Chrome UI | Option | Panel |
  |---|---|---|
  | English | Emulate a focused page | Rendering |
  | Português | Emular uma página em foco | Renderização |
  | 中文 | 模拟页面处于焦点（Emulate a focused page） | Rendering |

- **Fix the window position.** Chrome pauses hidden pages, focus emulation or not. Click Chrome and press `Win + ←` to snap it to half of the screen (or give it a second monitor) and work in the other half. Do **not** minimize it, cover it completely or switch tabs.
- **Screen and power.** The screen must not turn off or lock and the PC must not sleep (Settings → System → Power → "Never" while running).
- Expect about 40–80 s per record (≈ 2.5–3.5 h for 200).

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
pip install -r requirements.txt   # openpyxl, ttkbootstrap (+ pyinstaller to build the exe)
python -m pytest tests -q      # fake data only
node tests/test_js.mjs && node tests/test_overlap.mjs && node tests/test_ns.mjs
python build_exe.py            # → dist/ProtheusAfastamento.exe ; check: ProtheusAfastamento.exe --selftest <xlsx> <dir>
```

Never commit real employee data: generated scripts, spreadsheets and probes are git-ignored.
