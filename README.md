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

Errors on the main page are logged and the run continues; errors inside the maintenance page stop the run so a person can look. A read-only **check** mode re-opens each record and compares days / end date / CID and flags duplicates.

## Input · 输入 · Entrada

Excel sheet `Lançamentos` with columns `Lote, Matrícula, Colaborador, Código Ausência, Data Afastamento, Dias, Data Fim, CID, Status`; only `Status = PRONTO` rows are used.

## Use · 使用 · Uso

1. `ProtheusAfastamento.exe` (or `python app.pyw`) → choose the Excel → choose range / mode → **Copy script**
2. Protheus → Leave File main page → F12 → Console → paste → Enter → click an empty spot on the page (it needs focus)
3. Console: `copy(__a.json())` → tool: **Paste** → **Write to Excel** → `<name>_resultado.xlsx` (sheet `Execução` + 4 status columns in `Lançamentos`; the original file is untouched)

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
python -m pytest tests -q      # fake data only
node tests/test_js.mjs
python build_exe.py            # → dist/ProtheusAfastamento.exe ; check: ProtheusAfastamento.exe --selftest <xlsx> <dir>
```

Never commit real employee data: generated scripts, spreadsheets and probes are git-ignored.
