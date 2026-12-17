// Protheus Leave File (Afastamentos) — auto-fill  v8.0   ·  中文 / English / Português
// 每条记录 · Each record · Cada registro:
//   搜工号 search → 绿色行 green row → Maintenance → 防重复 no duplicates → 新增一行 new row → Absence Code
//   → Leave Dt. (closed period → Yes) → Days No. (End Leav.Dt. = Excel Data Fim) → CID (F3 → ICD → 1st row → OK) → Confirm
// 用法 · Usage · Uso (console, Leave File main page):
//   await __a.start({ rows: [3] }) / ({ limit: 10 }) / ({ lote: 1 }) / ({ from: 2, to: 50 }) / ()
//   await __a.check() / ({ from: 2, to: 13 })     只看不改 · read-only · só confere
//   __a.stop()   __a.summary()   copy(__a.report())   copy(__a.json())  → 桌面工具反写 Excel · write back · gravar no Excel
(() => {
  const DATA = /*__DATA__*/[];   // {r, lote, reg, nome, aus, ini, fim, dias, cid}
  const LANG = '/*__LANG__*/zh'.replace(/^\/\*__LANG__\*\//, '');
  const T = (zh, en, pt) => ({ zh, en, pt })[LANG] ?? zh;

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const txt = (e) => (e?.innerText || e?.textContent || '').trim().replace(/\s+/g, ' ');
  const deepAll = (root = document, out = []) => { for (const e of root.querySelectorAll('*')) { out.push(e); if (e.shadowRoot) deepAll(e.shadowRoot, out); } return out; };
  const vis = (e) => { const b = e.getBoundingClientRect(); return b.width > 0 && b.height > 0; };
  const heads = (g) => [...(g.shadowRoot?.querySelectorAll('thead th') || [])].map(txt);
  const waitFor = async (fn, ms, step = 200) => { const t0 = Date.now(); for (;;) { const v = fn(); if (v) return v; if (Date.now() - t0 > ms) return null; await sleep(step); } };
  const norm = (s) => (s || '').toUpperCase().replace(/\s+/g, ' ').trim();
  const L = (...a) => console.log('[a]', ...a);
  class Stop extends Error {}

  const fire = (el, type, detail = 1) => { const b = el.getBoundingClientRect();
    el.dispatchEvent(new MouseEvent(type, { bubbles: true, cancelable: true, composed: true, view: window, detail,
      clientX: b.left + b.width / 2, clientY: b.top + b.height / 2, button: 0, buttons: type === 'mousedown' ? 1 : 0 })); };
  const click1 = (el) => { fire(el, 'mousedown'); fire(el, 'mouseup'); fire(el, 'click'); };
  const dbl = (el) => { click1(el); fire(el, 'mousedown', 2); fire(el, 'mouseup', 2); fire(el, 'click', 2); fire(el, 'dblclick', 2); };
  const KC = { Enter: 13, ArrowDown: 40, PageDown: 34, PageUp: 33, F3: 114, Escape: 27 };
  const key = (el, k) => { for (const t of ['keydown', 'keypress', 'keyup']) el.dispatchEvent(new KeyboardEvent(t, { key: k, code: k, keyCode: KC[k], which: KC[k], bubbles: true, cancelable: true, composed: true })); };
  const cap = (el) => (el.getAttribute('caption') || '').replace(/<[^>]+>/g, '').trim();
  const button = (re) => deepAll().filter((x) => x.tagName === 'WA-BUTTON' && vis(x)).find((x) => re.test(cap(x) || txt(x)));
  const inner = (b) => b.shadowRoot?.querySelector('button') || b;

  // ---------- 弹窗 popups：最里层、看得见、没被挡住、有文字的 wa-dialog ----------
  const dialogs = () => deepAll().filter((x) => x.tagName === 'WA-DIALOG' && vis(x));
  const leaf = () => { const ds = dialogs(); return ds.filter((x) => { const s = new Set(deepAll(x)); return !ds.some((y) => y !== x && s.has(y)); }); };
  const dlgText = (d) => deepAll(d).filter((x) => x.shadowRoot || !x.children.length).map((x) => txt(x.shadowRoot || x)).join(' ').replace(/\s+/g, ' ').slice(0, 300);
  const popup = () => leaf().find((d) => !d.hasAttribute('blocked') && !deepAll(d).some((x) => x.tagName === 'WA-TGRID') && /[A-Za-z]{3}/.test(dlgText(d)));

  // ---------- 主页面 main page ----------
  const mainGrid = () => deepAll().filter((x) => x.tagName === 'WA-TGRID' && vis(x)).find((g) => { const h = heads(g); return h.includes('Registration') && h.includes('Name'); });
  const mainRows = () => { const g = mainGrid(); if (!g) return []; const h = heads(g);
    return [...g.shadowRoot.querySelectorAll('tbody tr')].map((tr) => {
      const st = [...tr.querySelectorAll('[style*="url"]'), ...tr.querySelectorAll('img')].map((e) => (e.getAttribute('style') || '') + ' ' + (e.getAttribute('src') || '')).join(' ');
      return { tr, reg: txt(tr.children[h.indexOf('Registration')]), branch: txt(tr.children[h.indexOf('Branch')]), name: txt(tr.children[h.indexOf('Name')]),
        legend: (st.match(/([\w-]+)\.(png|gif|svg)/i) || [])[1] || '' };
    }).filter((r) => r.reg); };
  const searchParts = () => {
    const tis = deepAll().filter((x) => x.tagName === 'WA-TEXT-INPUT' && x.shadowRoot?.querySelector('input') && vis(x));
    const gb = mainGrid()?.getBoundingClientRect();
    const h = tis.find((x) => /^(Search|Pesquis\w*) \(/i.test(x.shadowRoot.querySelector('input').placeholder || '')) ||
      (gb && tis.find((x) => { const b = x.getBoundingClientRect(); return b.bottom <= gb.top + 5 && gb.top - b.bottom < 80 && b.left > gb.left + gb.width / 2; }));
    const el = h?.shadowRoot.querySelector('input');
    const btn = h?.querySelector('button.button-image');
    return { h, el, btn };
  };
  // 页面被锁（服务器处理中）时点击会被丢掉 "blocked by window" → 先等解锁
  async function mainIdle(ms = 15000) {
    const t0 = Date.now(); await sleep(300);
    while (Date.now() - t0 < ms) { const g = mainGrid(), dg = g && dialogOf(g); if (dg && !dg.hasAttribute('blocked') && !popup()) break; await sleep(150); }
    await sleep(500);
  }
  async function search(reg) {
    const only = () => { const rs = mainRows(); return rs.length && rs.every((r) => r.reg === reg); };
    const now_ = () => mainRows().map((r) => r.reg).join(',') || T('空', 'empty', 'vazio');
    for (let i = 1; i <= 3; i++) {
      await mainIdle();
      const { h, el, btn } = searchParts();
      if (!el || !btn) throw new Stop(T('没找到搜索框或放大镜（是不是在 Leave File 主页面？）', 'Search box not found (are you on the Leave File main page?)', 'Campo de pesquisa não encontrado (está na tela principal do Leave File?)'));
      if (!/Registration|Matr/i.test(el.placeholder)) throw new Stop(T(`搜索框现在按「${el.placeholder}」搜，请点搜索框左边 ||| 改成 Registration`, `Search box is set to "${el.placeholder}"; click ||| at its left and choose Registration`, `A pesquisa está por "${el.placeholder}"; clique em ||| à esquerda e escolha Registration/Matrícula`));
      el.focus();
      try { h.value = reg; } catch (e) { /* ignore */ }
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(el, reg);
      el.dispatchEvent(new Event('input', { bubbles: true, composed: true }));
      el.dispatchEvent(new Event('change', { bubbles: true, composed: true }));
      btn.focus();
      await waitFor(() => el.value !== reg && norm(el.value) === reg, 3000);
      await sleep(300);
      if (norm(el.value) === reg) {
        btn.click();
        if (await waitFor(only, 10000, 250)) { await sleep(800); if (only()) return mainRows(); }
      }
      if (i < 3) L(T(`  搜索 ${reg} 后列表还是「${now_()}」，第 ${i + 1} 次重搜`, `  after searching ${reg} the list still shows "${now_()}", retry ${i + 1}`, `  após pesquisar ${reg} a lista ainda mostra "${now_()}", tentativa ${i + 1}`));
    }
    throw new Stop(T(`搜索 ${reg} 3 次，列表里都没有只出现这个工号（现在是：${now_()}；可能系统里没有这个人）`, `searched ${reg} 3 times, the list never showed only this registration (now: ${now_()}; maybe not in the system)`, `pesquisou ${reg} 3 vezes e a lista não mostrou só esta matrícula (agora: ${now_()}; talvez não exista no sistema)`));
  }
  // 绿色 = 在职（选它）；紫/粉 = 转岗前的旧记录（不选）
  const isOld = (lg) => /pink|violet|violeta|roxo|purple|lilas/i.test(lg);

  // ---------- 维护页 maintenance grid ----------
  const mGrid = () => deepAll().filter((x) => /^WA-(TGRID|TGETDADOS)$/.test(x.tagName) && vis(x)).find((g) => heads(g).includes('Absence Code'));
  const col = (name) => heads(mGrid()).indexOf(name);
  const mRows = () => [...mGrid().shadowRoot.querySelectorAll('tbody tr')].filter((tr) => /^\d{3}$/.test(txt(tr.children[col('Sequence')])));
  // 没有任何记录的员工：维护页只有一行空白行（Sequence 空）→ 用 NEW 指代这一行；填写后系统可能给它编号，那时它是表里唯一的一行
  const NEW = '(new)';
  const allRows = () => [...mGrid().shadowRoot.querySelectorAll('tbody tr')].filter((tr) => tr.children[col('Sequence')] && tr.children[col('Absence Code')]);
  const newRow = () => { const rs = allRows(); return rs.find((tr) => !txt(tr.children[col('Sequence')])) || (rs.length === 1 ? rs[0] : undefined); };
  // 同一个编号可能有两份 DOM 行（一份是隐藏的旧行）→ 优先用看得见的那行
  const cellOf = (seq, name) => { if (seq === NEW) return newRow()?.children[col(name)];
    const rs = mRows().filter((tr) => txt(tr.children[col('Sequence')]) === seq); return (rs.find(vis) || rs[0])?.children[col(name)]; };
  const cellTxt = (seq, name) => txt(cellOf(seq, name));
  const scroller = () => mGrid().shadowRoot.querySelector('.horizontal-scroll') || mGrid();
  const dialogOf = (el) => { for (let e = el; e; e = e.parentNode || e.host) if (e.tagName === 'WA-DIALOG') return e; return null; };
  async function mIdle(ms = 15000) {
    const t0 = Date.now(); await sleep(300);
    while (Date.now() - t0 < ms) { const dg = mGrid() && dialogOf(mGrid()); if (dg && !dg.hasAttribute('blocked')) break; await sleep(150); }
    await sleep(300);
  }
  async function openEditor(seq, name) {
    for (let i = 1; i <= 3; i++) {
      await mIdle();
      let cell = cellOf(seq, name);
      if (!cell) return null;
      try { cell.scrollIntoView({ block: 'nearest', inline: 'center' }); } catch (e) { /* ignore */ }
      await sleep(300);
      click1(cell); await mIdle();
      cell = cellOf(seq, name); dbl(cell);
      const cb = cell.getBoundingClientRect();
      const find = () => deepAll().filter((x) => x.tagName === 'INPUT' && vis(x)).find((x) => {
        const b = x.getBoundingClientRect(); return Math.abs(b.top - cb.top) < 25 && b.left < cb.right && b.right > cb.left; });
      let ed = await waitFor(find, 3000);
      if (!ed) { L(T(`  ${name}：双击没打开输入框，改按 Enter`, `  ${name}: double-click opened no editor, pressing Enter`, `  ${name}: duplo clique não abriu o campo, tentando Enter`)); await mIdle(); key(scroller(), 'Enter'); ed = await waitFor(find, 4000); }
      if (ed) return ed;
      if (i < 3) L(T(`  ${name}：还是没打开，第 ${i + 1} 次重试`, `  ${name}: still closed, retry ${i + 1}`, `  ${name}: ainda fechado, tentativa ${i + 1}`));
    }
    return null;
  }
  // v = 输入框显示值；hv = 组件内部值（日期组件内部是 DD/MM/YYYY，显示是 MM/DD/YYYY）
  async function typeInto(ed, v, hv = v) {
    ed.focus();
    const host = ed.getRootNode().host;
    try { if (host && hv !== null) host.value = hv; } catch (e) { /* ignore */ }
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(ed, v);
    ed.dispatchEvent(new Event('input', { bubbles: true, composed: true }));
    ed.dispatchEvent(new Event('change', { bubbles: true, composed: true }));
    await sleep(200);
    L(`  ${v} → input「${ed.value}」/ component「${host?.value ?? '-'}」→ Enter`);
    key(ed, 'Enter');
  }
  // 数字格：只有组件自己的 selectAll + insertKey 能写进去
  async function typeNum(ed, v) {
    const host = ed.getRootNode().host;
    if (typeof host?.insertKey !== 'function') throw new Stop(T('数字框组件没有 insertKey 方法', 'number field has no insertKey method', 'campo numérico sem método insertKey'));
    ed.focus(); await sleep(150);
    host.selectAll?.(); await sleep(100);
    for (const ch of v) { host.insertKey(ch); await sleep(80); }
    await sleep(300);
    const hv = String(host.value ?? '').trim();
    if (ed.value.trim() !== v || hv !== v) throw new Stop(T(`天数框里是「${ed.value}」/ 组件「${hv}」，不是 ${v}，没按 Enter`, `Days field shows "${ed.value}" / component "${hv}", not ${v}; Enter not pressed`, `Campo Dias mostra "${ed.value}" / componente "${hv}", não ${v}; Enter não pressionado`));
    L(`  ${v} → input「${ed.value.trim()}」/ component「${hv}」→ Enter`);
    key(ed, 'Enter');
  }
  async function setCell(seq, name, v, check, onPopup, hv = v) {
    const ed = await openEditor(seq, name);
    if (!ed) throw new Stop(T(`${name}：双击后没出现输入框`, `${name}: no editor after double-click`, `${name}: campo não abriu após duplo clique`));
    if (hv === 'num') await typeNum(ed, v); else await typeInto(ed, v, hv);
    const t0 = Date.now();
    while (Date.now() - t0 < 10000) {
      await sleep(300);
      const p = popup();
      if (p) { await sleep(500); if (!(await onPopup(p))) throw new Stop(T(`${name}=${v} 后出现不认识的弹窗，已停止（没动它）：`, `${name}=${v}: unknown popup, stopped (left untouched): `, `${name}=${v}: janela desconhecida, parado (sem clicar): `) + dlgText(p)); continue; }
      if (check(cellTxt(seq, name))) return;
    }
    throw new Stop(T(`${name} 写入后显示「${cellTxt(seq, name)}」，不是预期的 ${v}`, `${name} shows "${cellTxt(seq, name)}" instead of ${v}`, `${name} mostra "${cellTxt(seq, name)}" em vez de ${v}`));
  }
  const noPopup = async () => false;
  // 关账期间提示 closed period → Yes
  const closedYes = async (p) => {
    if (!/closed period/i.test(dlgText(p))) return false;
    const b = deepAll(p).filter((x) => x.tagName === 'WA-BUTTON' && vis(x)).find((x) => /^(yes|sim)$/i.test(cap(x) || txt(x)));
    if (!b) return false;
    L(T('关账期间提示 → 点 Yes', 'closed period warning → Yes', 'aviso de período fechado → Sim'));
    click1(inner(b));
    await waitFor(() => !popup(), 6000);
    return true;
  };

  // ---------- CID (Int.Cod.Des.)：F3 → Standard Query - ICD → 搜索 → 第一行 → OK ----------
  const isIcd = (x) => x.tagName === 'WA-TGRID' && vis(x) && heads(x).some((h) => /^I\.?C\.?D\.?$/i.test(h));
  const icdDlg = () => dialogs().filter((d) => deepAll(d).some(isIcd)).sort((a, b) => deepAll(a).length - deepAll(b).length)[0];
  const icdGrid = (d) => deepAll(d).find(isIcd);
  const icdRows = (d) => { const g = icdGrid(d); if (!g) return []; const ci = heads(g).findIndex((h) => /^I\.?C\.?D\.?$/i.test(h));
    return [...g.shadowRoot.querySelectorAll('tbody tr')].filter((tr) => vis(tr) && txt(tr.children[ci]))
      .sort((a, b) => a.getBoundingClientRect().top - b.getBoundingClientRect().top)
      .map((tr) => ({ tr, code: txt(tr.children[ci]), sel: tr.classList.contains('selected-row') || tr.classList.contains('lost-selected-row') })); };
  // 关掉 ICD 窗口（Cancel/Close 按钮 → 右上角 × → Esc）
  async function closeIcd() {
    for (let i = 0; i < 3 && icdDlg(); i++) {
      const d = icdDlg();
      const b = deepAll(d).filter((x) => x.tagName === 'WA-BUTTON' && vis(x)).find((x) => /^(cancel|cancelar|close|fechar|sair)$/i.test(cap(x) || txt(x)))
        || deepAll(d).filter((x) => vis(x) && (/^[×✕xX]$/.test(txt(x)) || /close|fechar/i.test(x.getAttribute?.('aria-label') || '') || /(^|\s)(close|btn-close)(\s|$)/i.test(x.className?.baseVal ?? x.className ?? ''))).pop();
      if (b) click1(inner(b)); else { const t = deepAll(d).find((x) => x.tagName === 'INPUT' && vis(x)) || d; key(t, 'Escape'); }
      if (await waitFor(() => !icdDlg(), 4000)) break;
      key(document.activeElement || d, 'Escape');
      await waitFor(() => !icdDlg(), 3000);
    }
    await sleep(500);
    return !icdDlg();
  }
  async function setCid(seq, cid) {
    try { return await setCidIcd(seq, cid); }
    catch (e) {
      if (!(e instanceof Stop) || !icdDlg() || popup()) throw e;
      // ICD 窗口里搜不到 → 关掉窗口，直接在格子里输入代码（系统会自己校验）
      L(T(`  ${e.message} → 关掉 ICD 窗口，改为直接在格子里输入 ${cid}`, `  ${e.message} → closing ICD, typing ${cid} straight into the cell`, `  ${e.message} → fechando a ICD, digitando ${cid} direto na célula`));
      if (!(await closeIcd())) throw e;
      await mIdle();
      const key3 = (c) => norm(c).replace(/\./g, ''), want = key3(cid);
      const q = want.length > 3 ? `${want.slice(0, 3)}.${want.slice(3)}` : want;
      const ed = await openEditor(seq, 'Int.Cod.Des.');
      if (!ed) throw e;
      await typeInto(ed, q);
      const got = await waitFor(() => { if (popup()) return 'popup'; const v = cellTxt(seq, 'Int.Cod.Des.'); return key3(v).startsWith(want) ? v : null; }, 8000);
      if (got === 'popup' || !got) {
        const p = popup();
        if (p) { const b = deepAll(p).filter((x) => x.tagName === 'WA-BUTTON' && vis(x)).find((x) => /^(close|fechar|ok)$/i.test(cap(x) || txt(x))); if (b) { click1(inner(b)); await waitFor(() => !popup(), 6000); } }
        throw new Stop(T(`CID ${cid} 直接输入也没成功`, `typing CID ${cid} directly did not work either`, `digitar o CID ${cid} direto também não funcionou`) + (p ? ': ' + dlgText(p) : ''));
      }
      await sleep(500);
      if (popup()) throw new Stop(T('填 CID 后出现弹窗，已停止：', 'popup after CID, stopped: ', 'janela após CID, parado: ') + dlgText(popup()));
      L(T(`  直接输入成功：${got}`, `  typed directly: ${got}`, `  digitado direto: ${got}`));
      return got;
    }
  }
  async function setCidIcd(seq, cid) {
    let ed = await openEditor(seq, 'Int.Cod.Des.');
    if (!ed) throw new Stop(T('Int.Cod.Des.：没出现输入框', 'Int.Cod.Des.: no editor', 'Int.Cod.Des.: campo não abriu'));
    // 在输入框按 F3（TOTVS 标准查询快捷键）打开 ICD；没反应 → 等空闲后重新双击格子再按 F3 → 最后试放大镜
    const f3 = () => { ed.focus(); for (const t of ['keydown', 'keyup']) ed.dispatchEvent(new KeyboardEvent(t, { key: 'F3', code: 'F3', keyCode: 114, which: 114, bubbles: true, cancelable: true, composed: true })); };
    const lupa = () => ed.getRootNode().host?.querySelector('button.button-image');
    let d = null;
    for (let i = 1; i <= 3 && !d; i++) {
      if (i > 1) {
        L(T(`  F3 没打开 ICD 窗口，第 ${i} 次尝试`, `  F3 did not open ICD, attempt ${i}`, `  F3 não abriu a ICD, tentativa ${i}`));
        await mIdle(); await sleep(1000);
        if (!ed.isConnected || !vis(ed)) { ed = await openEditor(seq, 'Int.Cod.Des.'); if (!ed) break; }
      }
      f3();
      d = await waitFor(icdDlg, 8000);
      if (!d && i === 3 && lupa()) { const b = lupa(); b.focus(); click1(b); b.click(); d = await waitFor(icdDlg, 8000); }
    }
    if (!d) throw new Stop(T('按 F3 没打开 Standard Query - ICD 窗口', 'F3 did not open Standard Query - ICD', 'F3 não abriu a Consulta Padrão - ICD'));
    await sleep(1000);
    const tis = deepAll(d).filter((x) => x.tagName === 'WA-TEXT-INPUT' && vis(x) && x.shadowRoot?.querySelector('input'));
    const sh = tis.find((x) => /search|pesquis/i.test(x.shadowRoot.querySelector('input').placeholder || '')) || tis.find((x) => x.querySelector('button.button-image'));
    const sel = sh?.shadowRoot.querySelector('input');
    const ib = sel?.getBoundingClientRect();
    const sbtn = sh?.querySelector('button.button-image') || (ib && deepAll(d).filter((x) => x.tagName === 'BUTTON' && vis(x))
      .find((x) => { const b = x.getBoundingClientRect(); return Math.abs(b.top - ib.top) < 25 && b.left >= ib.left + ib.width / 2 && b.left - ib.right < 40; }));
    if (!sel) throw new Stop(T('ICD 窗口里没找到搜索框', 'no search box in the ICD window', 'campo de pesquisa não encontrado na ICD'));
    // Excel 的 CID 不带点（B301），系统是 B30.1 → 搜索用带点的写法，比较时去掉点
    const key3 = (c) => norm(c).replace(/\./g, '');
    const want = key3(cid);
    const q = want.length > 3 ? `${want.slice(0, 3)}.${want.slice(3)}` : want;
    // 搜索后结果：第一行匹配；或被选中（定位到）的那一行匹配
    const hit = () => { const rs = icdRows(d), ok = (r) => r && key3(r.code).startsWith(want); return ok(rs[0]) ? rs[0] : rs.find((r) => r.sel && ok(r)); };
    for (let i = 1; i <= 3; i++) {
      await mIdle(); await waitFor(() => !dialogOf(sel)?.hasAttribute('blocked'), 8000);
      sel.focus();
      try { sh.value = q; } catch (e) { /* ignore */ }
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(sel, q);
      sel.dispatchEvent(new Event('input', { bubbles: true, composed: true }));
      sel.dispatchEvent(new Event('change', { bubbles: true, composed: true }));
      // 让输入框失去焦点，Protheus 才收下这个值；再点放大镜
      sel.dispatchEvent(new FocusEvent('blur', { composed: true })); sel.dispatchEvent(new FocusEvent('focusout', { bubbles: true, composed: true }));
      if (sbtn) { sbtn.focus(); await sleep(1200); click1(sbtn); } else { await sleep(800); key(sel, 'Enter'); }
      if (await waitFor(hit, 8000)) break;
      await waitFor(() => !dialogOf(sel)?.hasAttribute('blocked'), 8000);
      sel.focus(); key(sel, 'Enter');
      if (await waitFor(hit, 8000)) break;
      L(T(`  ICD 搜索 ${cid} 后第一行是「${icdRows(d)[0]?.code || '空'}」，第 ${i + 1} 次重试`, `  ICD search ${cid}: first row "${icdRows(d)[0]?.code || ''}", retry ${i + 1}`, `  ICD pesquisa ${cid}: primeira linha "${icdRows(d)[0]?.code || ''}", tentativa ${i + 1}`));
    }
    await sleep(800);
    const rs = icdRows(d), first = hit();
    if (!first) throw new Stop(T(`ICD 里搜不到 ${cid}（第一行是「${rs[0]?.code || '空'}」），没点 OK`, `${cid} not found in ICD (first row "${rs[0]?.code || ''}"), OK not clicked`, `${cid} não encontrado na ICD (primeira linha "${rs[0]?.code || ''}"), OK não clicado`));
    if (!first.sel) { click1(first.tr.children[0]); await sleep(800); }
    L(T(`  ICD 选第一行：${first.code}`, `  ICD first row: ${first.code}`, `  ICD primeira linha: ${first.code}`));
    const ok = deepAll(d).filter((x) => x.tagName === 'WA-BUTTON' && vis(x)).find((x) => /^ok$/i.test(cap(x) || txt(x)));
    if (!ok) throw new Stop(T('ICD 窗口里没找到 OK 按钮', 'no OK button in ICD window', 'botão OK não encontrado na ICD'));
    click1(inner(ok));
    if (!(await waitFor(() => !icdDlg(), 8000))) throw new Stop(T('点 OK 后 ICD 窗口没关', 'ICD window did not close after OK', 'a ICD não fechou após OK'));
    await sleep(800);
    if (vis(ed) && ed.isConnected) key(ed, 'Enter');
    const got = await waitFor(() => { const v = cellTxt(seq, 'Int.Cod.Des.'); return key3(v).startsWith(want) ? v : null; }, 8000);
    if (!got) throw new Stop(T(`Int.Cod.Des. 最后显示「${cellTxt(seq, 'Int.Cod.Des.')}」，不是 ${cid}`, `Int.Cod.Des. shows "${cellTxt(seq, 'Int.Cod.Des.')}", not ${cid}`, `Int.Cod.Des. mostra "${cellTxt(seq, 'Int.Cod.Des.')}", não ${cid}`));
    const p = popup(); if (p) throw new Stop(T('填 CID 后出现弹窗，已停止：', 'popup after CID, stopped: ', 'janela após CID, parado: ') + dlgText(p));
    return got;
  }

  // ---------- 一条记录 one record ----------
  const P = { phase: '' };   // 'main' = 主页面（失败可继续下一条）；'maint' = 维护页开着（失败就整体停）
  async function closeMaint() {
    const cb = button(/^(close|fechar)$/i);
    if (!cb) throw new Stop(T('没找到 Close 按钮', 'Close button not found', 'botão Close/Fechar não encontrado'));
    click1(inner(cb));
    if (!(await waitFor(() => !mGrid() || popup(), 15000))) throw new Stop(T('点 Close 后维护页没关', 'maintenance did not close after Close', 'manutenção não fechou após Close'));
    const p = popup(); if (p) throw new Stop(T('点 Close 后出现弹窗：', 'popup after Close: ', 'janela após Close: ') + dlgText(p));
    await waitFor(() => mainGrid(), 10000); await sleep(800);
  }
  // 出错后尽量回到主页面（不保存）：关 ICD / 关弹窗 / 点 Close，最多 4 次；回到主页面返回 true，继续下一条
  async function bailOut() {
    for (let i = 1; i <= 4; i++) {
      L(T(`  ↩ 不保存退出维护页，第 ${i} 次`, `  ↩ leaving maintenance without saving, attempt ${i}`, `  ↩ saindo da manutenção sem salvar, tentativa ${i}`));
      try {
        if (icdDlg()) await closeIcd();
        const p = popup();
        if (p) {
          const t = dlgText(p), bs = deepAll(p).filter((x) => x.tagName === 'WA-BUTTON' && vis(x)), by = (re) => bs.find((x) => re.test(cap(x) || txt(x)));
          L(T('  弹窗：', '  popup: ', '  janela: ') + t);
          // 问「不保存退出/放弃修改？」→ Yes；问「要保存吗？」→ No；其他提示 → Close/OK
          // 「There are changes not saved in the form!」→ Exit page（绝不点 Save / Continue editing）
          const b = /without sav|sem salvar|not saved|não salv|discard|descart|abandon|lose|perder/i.test(t) ? by(/^(yes|sim|exit page|exit|sair( da página| da pagina)?|abandonar|descartar|discard)$/i)
            : /save|salvar|gravar/i.test(t) ? by(/^(no|não|nao)$/i) : by(/^(close|fechar|ok)$/i);
          if (b) { click1(inner(b)); await waitFor(() => !popup(), 6000); await sleep(800); } else key(document.activeElement || document.body, 'Escape');
        } else if (mGrid()) {
          // 格子编辑框里留着系统不认的值（比如 CID）时 Close 没反应 → 先清空编辑框再按 Esc
          let a = document.activeElement; while (a?.shadowRoot?.activeElement) a = a.shadowRoot.activeElement;
          if (a?.tagName === 'INPUT' && a.value) {
            Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(a, '');
            a.dispatchEvent(new Event('input', { bubbles: true, composed: true })); key(a, 'Escape'); await sleep(800);
          }
          document.activeElement?.blur?.(); await mIdle();
          const cb = button(/^(close|fechar)$/i); if (cb) click1(inner(cb));
          await waitFor(() => !mGrid() || popup(), 15000);
        }
        if (!mGrid() && !popup() && await waitFor(() => mainGrid(), 10000)) { await sleep(800); P.phase = 'main'; return true; }
      } catch (e) { /* 再试 */ }
      await sleep(1000);
    }
    return false;
  }
  async function openPerson(d) {
    P.phase = 'main';
    if (mGrid()) throw new Stop(T('维护页还开着（上一条没处理完？），请先处理后再运行', 'maintenance page is still open; handle it first', 'a manutenção ainda está aberta; resolva antes de continuar'));
    const rs = await search(d.reg);
    const cand = rs.filter((r) => !isOld(r.legend));
    if (cand.length !== 1) return ['fail', T(`排除紫色后剩 ${cand.length} 行：`, `${cand.length} rows left after excluding purple: `, `${cand.length} linhas após excluir roxo: `) + rs.map((r) => r.branch + ' ' + (r.legend || '?')).join(' ; ')];
    await mainIdle();
    click1(cand[0].tr.children[heads(mainGrid()).indexOf('Registration')]);
    await mainIdle();
    // Maintenance（页面忙时点击会被丢掉：先等空闲，没打开就再点，最多 3 次）
    for (let i = 0; i < 3 && !mGrid(); i++) {
      if (i) { L(T(`  维护页没出现，第 ${i + 1} 次点 Maintenance`, `  maintenance not open, click ${i + 1}`, `  manutenção não abriu, clique ${i + 1}`)); await mainIdle(); if (mGrid()) break; }
      const mb = button(/^(maintenance|manuten\w*)$/i);
      if (!mb) throw new Stop(T('没找到 Maintenance 按钮', 'Maintenance button not found', 'botão Maintenance/Manutenção não encontrado'));
      click1(inner(mb));
      await waitFor(() => mGrid() && allRows().length, 10000);
    }
    if (mGrid()) P.phase = 'maint';   // 维护页一打开就算「维护页里」：之后出错整体停，不会把后面每条都记失败
    if (!(await waitFor(() => mGrid() && allRows().length, 10000))) {
      const p = popup();
      throw new Stop(p ? T('点 Maintenance 后出现弹窗：', 'popup after Maintenance: ', 'janela após Maintenance: ') + dlgText(p) : T('维护页（Absence Code 表格）没出现', 'maintenance page (Absence Code grid) did not open', 'a tela de manutenção (grade Absence Code) não abriu'));
    }
    P.phase = 'maint';
    await sleep(1500);
    const seqs = () => mRows().map((tr) => txt(tr.children[col('Sequence')]));
    if (!mRows().length) {
      if (!newRow()) throw new Stop(T('维护页里既没有记录也没有空白行', 'maintenance page has no records and no blank row', 'a manutenção não tem registros nem linha em branco'));
      L(T('  这个员工还没有任何记录，直接填空白行', '  no records yet for this employee, filling the blank row', '  colaborador sem registros, preenchendo a linha em branco'));
      return { seen: new Map(), seqs, fresh: true };
    }
    // 记录多时只显示一屏：PageDown 翻到底，边翻边记
    const seen = new Map();
    const c = (tr, n) => txt(tr.children[col(n)]);
    const grab = () => { for (const tr of mRows()) seen.set(c(tr, 'Sequence'), { aus: c(tr, 'Absence Code'), dt: c(tr, 'Leave Dt.'), dias: c(tr, 'Days No.'), fim: c(tr, 'End Leav.Dt.'), cid: c(tr, 'Int.Cod.Des.') }); };
    grab();
    await mIdle(); click1(mRows()[0].children[col('Sequence')]); await mIdle();
    for (let i = 0, same = 0; i < 200 && same < 2; i++) {
      const before = seqs().join(',');
      key(scroller(), 'PageDown'); await mIdle(); grab();
      same = seqs().join(',') === before ? same + 1 : 0;
    }
    L(T(`  维护页共 ${seen.size} 条记录`, `  ${seen.size} records on the maintenance page`, `  ${seen.size} registros na manutenção`));
    return { seen, seqs };
  }
  const lastVisualSeq = () => { const rs = mRows().filter(vis).sort((a, b) => a.getBoundingClientRect().top - b.getBoundingClientRect().top); return rs.length ? txt(rs.at(-1).children[col('Sequence')]) : null; };

  // 「Different entry for the same date or leave interval is not allowed」：和已有记录日期重叠 → 不新增，跳过这条
  const OVL = /different entry for the same date|leave interval is not allowed|mesma data|intervalo de afastamento/i;
  const ymd = (s) => { const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(s || ''); return m ? `${m[3]}-${m[1]}-${m[2]}` : ''; };   // MM/DD/YYYY → YYYY-MM-DD
  async function run(d) {
    P.confirmed = false;
    try { return await run0(d); }
    catch (e) {
      if (P.phase !== 'maint') throw e;
      const p = await waitFor(() => { const x = popup(); return x && OVL.test(dlgText(x)) ? x : null; }, 3000);
      if (!p) {
        // 没有弹窗 → 不保存、点 Close 关掉维护页，这条记失败，继续下一条（有不认识的弹窗才整体停）
        if (popup() || !(e instanceof Stop)) throw e;
        L(T(`  ⚠ ${e.message} → 不保存关闭维护页，继续下一条`, `  ⚠ ${e.message} → closing without saving, next record`, `  ⚠ ${e.message} → fechando sem salvar, próximo registro`));
        try { if (icdDlg() && !(await closeIcd())) throw e; document.activeElement?.blur?.(); await mIdle(); await closeMaint(); } catch (e2) { throw e; }
        P.phase = 'main';
        return ['fail', e.message + (P.confirmed ? T('（点过 Confirm，可能已保存，请检查）', ' (Confirm was clicked, may be saved: check)', ' (Confirm foi clicado, pode ter salvo: verifique)') : T('（没保存）', ' (not saved)', ' (não salvo)'))];
      }
      L(T('  系统提示：这段日期已有请假记录 → 关提示、不保存关维护页，跳过这条', '  system: another leave already covers these dates → close the message, close without saving, skip', '  sistema: já existe afastamento nessas datas → fechar a mensagem, sair sem salvar, pular'));
      const b = deepAll(p).filter((x) => x.tagName === 'WA-BUTTON' && vis(x)).find((x) => /^(close|fechar|ok)$/i.test(cap(x) || txt(x)));
      if (!b) throw e;
      click1(inner(b)); await waitFor(() => !popup(), 6000); await sleep(800); await mIdle();
      await closeMaint(); P.phase = 'main';
      return ['overlap', T('系统提示同一日期/区间已有记录，没保存', 'system says another entry already covers this date/interval; not saved', 'o sistema diz que já existe registro nessa data/intervalo; não salvo')];
    }
  }
  async function run0(d) {
    const [y, m, dd] = d.ini.split('-');
    const mdy = `${m}/${dd}/${y}`;
    const [fy, fm, fd] = d.fim.split('-');
    const fimMdy = `${fm}/${fd}/${fy}`;
    const o = await openPerson(d);
    if (Array.isArray(o)) return o;
    const { seen, seqs, fresh } = o;

    // 防重复：同代码、同开始日已存在 → 不新增
    const dupSeq = [...seen].find(([, v]) => v.aus === d.aus && v.dt === mdy)?.[0];
    if (!dupSeq) {
      // 和已有任何记录的日期区间重叠（结束日空就按开始日一天算）→ 系统不让录，提前跳过
      const ov = [...seen].find(([, v]) => { const a = ymd(v.dt); if (!a) return false; const b = ymd(v.fim) || a; return a <= d.fim && b >= d.ini; });
      if (ov) { const [sq, v] = ov; await closeMaint(); P.phase = 'main';
        return ['overlap', T(`和已有记录 Seq ${sq}（${v.aus} ${v.dt}~${v.fim}）日期重叠，没新增`, `overlaps existing Seq ${sq} (${v.aus} ${v.dt}–${v.fim}), nothing added`, `sobrepõe o registro Seq ${sq} (${v.aus} ${v.dt}–${v.fim}), nada incluído`)]; }
    }
    if (dupSeq) { await closeMaint(); P.phase = 'main'; return ['exists', T(`系统已有 ${d.aus} ${mdy}（Sequence ${dupSeq}），没新增`, `system already has ${d.aus} ${mdy} (Sequence ${dupSeq}), nothing added`, `o sistema já tem ${d.aus} ${mdy} (Sequência ${dupSeq}), nada incluído`)]; }

    // 新增一行：翻到底 → 点屏幕上最低的一行 → 向下箭头
    // 已有一行空白行（有编号但代码/日期都空，没记录的员工常见）→ 直接填它；当前行空着时按向下箭头不会新增
    const blank = [...seen].find(([, v]) => !v.aus && !v.dt.replace(/[\s/]/g, ''))?.[0];
    if (blank) L(T(`  已有空白行 Seq ${blank}，直接填这一行`, `  blank row Seq ${blank} already there, filling it`, `  já existe a linha em branco Seq ${blank}, preenchendo-a`));
    let newSeq = fresh ? NEW : blank || null;
    for (let i = 0; i < 3 && !newSeq; i++) {
      for (let k = 0; k < 3; k++) { key(scroller(), 'PageDown'); await mIdle(); }
      const last = lastVisualSeq();
      if (!last) throw new Stop(T('找不到表格最后一行', 'last grid row not found', 'última linha da grade não encontrada'));
      try { cellOf(last, 'Sequence').scrollIntoView({ block: 'nearest' }); } catch (e) { /* ignore */ }
      await mIdle(); click1(cellOf(last, 'Sequence')); await mIdle();
      key(scroller(), 'ArrowDown');
      newSeq = await waitFor(() => seqs().find((s) => !seen.has(s) && !cellTxt(s, 'Absence Code')), 4000);
      if (!newSeq) L(T(`  点最后一行 ${last} 后按向下箭头没出现新行，第 ${i + 2} 次重试`, `  no new row after ArrowDown on ${last}, retry ${i + 2}`, `  nenhuma linha nova após seta para baixo em ${last}, tentativa ${i + 2}`));
    }
    if (!newSeq) throw new Stop(T('点最后一行后按向下箭头没出现新行', 'ArrowDown on the last row added no new row', 'a seta para baixo na última linha não criou linha nova'));

    await setCell(newSeq, 'Absence Code', d.aus, (v) => v === d.aus && !!cellTxt(newSeq, 'Description'), noPopup);
    await setCell(newSeq, 'Leave Dt.', mdy, (v) => v === mdy, closedYes, `${dd}/${m}/${y}`);
    await setCell(newSeq, 'Days No.', String(d.dias), (v) => v === String(d.dias) && !!cellTxt(newSeq, 'End Leav.Dt.').replace(/[\s/]/g, ''), noPopup, 'num');
    const fimSys = cellTxt(newSeq, 'End Leav.Dt.');
    if (fimSys !== fimMdy) throw new Stop(T(`系统算出的结束日 ${fimSys} ≠ Excel 的 ${fimMdy}`, `system end date ${fimSys} ≠ Excel ${fimMdy}`, `data fim do sistema ${fimSys} ≠ Excel ${fimMdy}`));
    const cidSys = d.cid ? await setCid(newSeq, d.cid) : '';
    const seqShow = newSeq === NEW ? (cellTxt(NEW, 'Sequence') || NEW) : newSeq;

    // Confirm：Success record changed → Close；关账提示 → Yes；其他弹窗 → 停
    await mIdle();
    const cf = button(/^(confirm|confirmar)$/i);
    P.confirmed = true;
    if (!cf) throw new Stop(T('没找到 Confirm 按钮', 'Confirm button not found', 'botão Confirm/Confirmar não encontrado'));
    click1(inner(cf));
    let saved = false;
    const t0 = Date.now();
    while (Date.now() - t0 < 60000) {
      await sleep(400);
      const p = popup();
      if (p) {
        await sleep(500);
        if (/success record|registro alterado|sucesso/i.test(dlgText(p))) {
          saved = true;
          const b = deepAll(p).filter((x) => x.tagName === 'WA-BUTTON' && vis(x)).find((x) => /^(close|fechar)$/i.test(cap(x) || txt(x)));
          if (!b) throw new Stop(T('保存成功提示里没找到 Close 按钮', 'no Close button in the success message', 'botão Close não encontrado na mensagem de sucesso'));
          click1(inner(b)); await waitFor(() => !popup(), 8000); await sleep(800);
          continue;
        }
        if (await closedYes(p)) continue;
        throw new Stop(T('Confirm 后出现不认识的弹窗，已停止（没动它）：', 'unknown popup after Confirm, stopped (left untouched): ', 'janela desconhecida após Confirm, parado (sem clicar): ') + dlgText(p));
      }
      if (!mGrid() && mainGrid()) break;
      if (saved && mGrid() && Date.now() - t0 > 3000) { await mIdle(); if (mGrid() && !popup()) { await closeMaint(); break; } }
    }
    if (mGrid()) throw new Stop(saved ? T('已保存成功，但维护页关不掉', 'saved, but the maintenance page will not close', 'salvo, mas a manutenção não fecha') : T('点 Confirm 后 60 秒维护页还没关，也没看到保存成功提示', 'maintenance still open 60 s after Confirm, no success message', 'manutenção aberta 60 s após Confirm, sem mensagem de sucesso'));
    if (!saved) L(T('  ⚠ 没看到 Success record changed 提示，但维护页已关', '  ⚠ no success message seen, but the page closed', '  ⚠ sem mensagem de sucesso, mas a tela fechou'));
    P.phase = 'main';
    await sleep(1000);
    return ['ok', `Seq ${seqShow}, ${mdy}, ${d.dias} ${T('天', 'days', 'dias')} → ${fimSys}${cidSys ? ', CID ' + cidSys : ', CID -'}`];
  }

  // ---------- 检查（只看不改） check (read-only) ----------
  async function checkOne(d) {
    const [y, m, dd] = d.ini.split('-'); const mdy = `${m}/${dd}/${y}`;
    const [fy, fm, fd] = d.fim.split('-'); const fimMdy = `${fm}/${fd}/${fy}`;
    const o = await openPerson(d);
    if (Array.isArray(o)) return ['notfound', o[1]];
    const hit = [...o.seen].filter(([, v]) => v.aus === d.aus && v.dt === mdy);
    await closeMaint(); P.phase = 'main';
    if (!hit.length) return ['missing', T(`系统里没有 ${d.aus} ${mdy}（共 ${o.seen.size} 条记录）`, `no ${d.aus} ${mdy} in the system (${o.seen.size} records)`, `sem ${d.aus} ${mdy} no sistema (${o.seen.size} registros)`)];
    const [seq, v] = hit[0];
    const k3 = (x) => norm(x).replace(/\./g, '');
    const bad = [];
    if (v.dias !== String(d.dias)) bad.push(`${T('天数', 'days', 'dias')} ${v.dias}≠${d.dias}`);
    if (v.fim !== fimMdy) bad.push(`${T('结束', 'end', 'fim')} ${v.fim}≠${fimMdy}`);
    if (d.cid && !k3(v.cid).startsWith(k3(d.cid))) bad.push(`CID "${v.cid}"≠${d.cid}`);
    if (hit.length > 1) bad.push(T(`有 ${hit.length} 条同日记录（重复：`, `${hit.length} records on the same date (duplicates: `, `${hit.length} registros na mesma data (duplicados: `) + hit.map((h) => h[0]).join(',') + ')');
    return bad.length ? ['diff', `Seq ${seq}: ${bad.join('; ')}`] : ['ok', `Seq ${seq}, ${v.dt} ${v.dias} ${T('天', 'days', 'dias')} → ${v.fim}${v.cid ? ', CID ' + v.cid : ''}`];
  }

  // ---------- 批量 batch ----------
  // 状态码（和语言无关）；旧版本存的中文状态自动转换
  const ST = { ok: T('✅ 成功', '✅ Done', '✅ Lançado'), exists: T('➖ 已存在', '➖ Already there', '➖ Já existia'), overlap: T('⚠ 日期重叠', '⚠ Overlap', '⚠ Sobreposto'), fail: T('❌ 失败', '❌ Failed', '❌ Falhou') };
  const CK = { ok: T('✅ 已录', '✅ Recorded', '✅ Lançado'), missing: T('❌ 没录', '❌ Missing', '❌ Não lançado'), diff: T('⚠ 不一致', '⚠ Mismatch', '⚠ Divergente'),
    notfound: T('❓ 查不到', '❓ Not found', '❓ Não encontrado'), error: T('❓ 出错', '❓ Error', '❓ Erro') };
  const OLD = { '成功': 'ok', '已存在': 'exists', '失败': 'fail', '✅已录': 'ok', '❌没录': 'missing', '⚠不一致': 'diff', '❓查不到': 'notfound', '❓出错': 'error' };
  // 多窗口同时跑：每个窗口的脚本用自己的存储名（桌面工具生成时填 NS），互不覆盖
  const NS = '/*__NS__*/'.replace(/^\/\*__NS__\*\//, '');
  const STORE = 'afast_results' + NS, CSTORE = 'afast_check' + NS;
  const loadS = (k) => { try { return JSON.parse(localStorage.getItem(k) || '{}'); } catch (e) { return {}; } };
  const results = loadS(STORE), cres = loadS(CSTORE);
  for (const v of Object.values(results)) v.status = OLD[v.status] || v.status;
  for (const v of Object.values(cres)) v.st = OLD[v.st] || v.st;
  const save = () => localStorage.setItem(STORE, JSON.stringify(results));
  const csave = () => localStorage.setItem(CSTORE, JSON.stringify(cres));
  save(); csave();
  const now = () => new Date().toLocaleString('pt-BR');
  const ctl = { stopping: false, running: false, mode: '', last: 'start', cur: null };
  const DONE = ['ok', 'exists', 'overlap'];   // 重叠的也不再重跑，但会列在「需要人工看」里

  const pick = ({ rows, lote, from, to } = {}) => DATA.filter((d) => (!rows || rows.includes(d.r)) && (!lote || d.lote === lote) && (!from || d.r >= from) && (!to || d.r <= to));
  // 脚本按英文界面的列名/按钮工作；葡语等界面找不到主表格 → 马上停，别把每条都记成失败
  function uiOk() {
    if (mainGrid()) return true;
    L(T('⛔ 没找到 Leave File 主页面的表格（要有 Registration / Name 列）。脚本只支持英文界面：请退出 Protheus，登录时语言选 English，再打开 Leave File。',
      '⛔ Leave File main grid (Registration / Name columns) not found. The script needs the English UI: log out and log in again choosing English, then open Leave File.',
      '⛔ Grade principal do Leave File (colunas Registration / Name) não encontrada. O script só funciona com o Protheus em inglês: saia, entre de novo escolhendo o idioma English e abra Leave File.'));
    return false;
  }
  async function focus() {
    if (!uiOk()) return false;
    if (document.hasFocus()) return true;
    L(T('请用鼠标点一下网页空白处（网页需要焦点）…', 'Click an empty spot on the web page (it needs focus)…', 'Clique numa área vazia da página (ela precisa de foco)…'));
    if (!(await waitFor(() => document.hasFocus(), 30000, 200))) { L(T('网页没获得焦点，取消', 'page never got focus, cancelled', 'a página não recebeu foco, cancelado')); return false; }
    await sleep(500); return true;
  }
  async function keepFocus() {
    if (document.hasFocus()) return;
    L(T('⚠ 网页失去焦点，暂停。点一下网页空白处继续', '⚠ page lost focus, paused. Click the page to continue', '⚠ a página perdeu o foco, pausado. Clique na página para continuar'));
    while (!document.hasFocus() && !ctl.stopping) await sleep(300);
    await sleep(800);
  }

  async function start({ rows, lote, from, to, limit = Infinity } = {}) {
    if (ctl.running) return L(T('已经在运行', 'already running', 'já está rodando'));
    if (window.__a?.ctl !== ctl) return L(T('这是旧的一份脚本，请用最新粘贴的那份', 'this is an old copy; use the latest paste', 'esta é uma cópia antiga; use a última colada'));
    if (prev?.running) { L(T('等上一份脚本停下…', 'waiting for the previous copy to stop…', 'aguardando a cópia anterior parar…')); while (prev.running) await sleep(500); }
    const list = pick({ rows, lote, from, to });
    const todo = list.filter((d) => !DONE.includes(results[d.r]?.status));
    L(T(`选中 ${list.length} 条，已完成 ${list.length - todo.length} 条跳过，待做 ${todo.length} 条`, `${list.length} selected, ${list.length - todo.length} already done (skipped), ${todo.length} to do`, `${list.length} selecionados, ${list.length - todo.length} já feitos (pulados), ${todo.length} a fazer`));
    if (!todo.length || !(await focus())) return;
    ctl.running = true; ctl.stopping = false; ctl.mode = ctl.last = 'start';
    let n = 0; const t0 = Date.now();
    // 偶发失败（Confirm 没反应、回读不对…）最后自动再试一次；弹窗提示 / 选行 / CID 这类每次都一样的不重试
    const again = (d) => results[d.r]?.status === 'fail' && !/Help:|br_|CID/.test(results[d.r].det || '');
    try {
      for (const [round, list2] of [[1, todo], [2, null]]) {
        const items = list2 || todo.filter(again);
        if (round === 2) { if (ctl.stopping || n >= limit || !items.length) break;
          L(T(`第二轮：${items.length} 条偶发失败再试一次`, `round 2: retrying ${items.length} transient failures`, `2ª rodada: tentando de novo ${items.length} falhas ocasionais`)); }
      for (const d of items) {
        if (ctl.stopping || n >= limit) break;
        await keepFocus(); ctl.cur = d.r;
        const t1 = Date.now();
        L(`▶ ${T('第', 'row', 'linha')} ${d.r} ${d.reg} ${d.nome}: ${d.ini} ${d.dias} ${T('天', 'days', 'dias')} ${d.cid || '(CID -)'}`);
        let st, det;
        try { [st, det] = await run(d); }
        catch (e) {
          st = 'fail'; det = e.message || String(e);
          if (!(e instanceof Stop)) console.error(e);
          if (P.phase === 'maint' && await bailOut()) {
            det += P.confirmed ? T('（点过 Confirm，请检查）', ' (Confirm was clicked: check)', ' (Confirm foi clicado: verifique)') : T('（没保存）', ' (not saved)', ' (não salvo)');
          } else if (P.phase === 'maint') {
            results[d.r] = { r: d.r, reg: d.reg, nome: d.nome, status: st, det, t: now() }; save();
            L(`  ⛔ ${det}`);
            L(T('⛔ 维护页还开着，整体停止。请看页面处理（不保存就点 Close），再运行 __a.start() 会从这条继续',
              '⛔ maintenance page still open, stopped. Handle it (Close without saving), then __a.start() resumes here',
              '⛔ a manutenção ainda está aberta, parado. Resolva (Close sem salvar) e rode __a.start() para continuar daqui'));
            ctl.stopping = true; break;
          }
        }
        results[d.r] = { r: d.r, reg: d.reg, nome: d.nome, status: st, det, t: now() }; save();
        if (round === 1) n++;
        L(`  ${ST[st]}: ${det} (${Math.round((Date.now() - t1) / 1000)} s)`);
      }
      }
    } finally { ctl.running = false; ctl.stopping = false; ctl.mode = ''; ctl.cur = null; }
    L(T(`结束：本次处理 ${n} 条，用时 ${Math.round((Date.now() - t0) / 1000)} 秒`, `finished: ${n} processed in ${Math.round((Date.now() - t0) / 1000)} s`, `fim: ${n} processados em ${Math.round((Date.now() - t0) / 1000)} s`));
    summary();
  }
  function summary() {
    const mine = DATA.map((d) => results[d.r]).filter(Boolean);   // 只算这份脚本的行（同一浏览器里别的批次不混进来）
    const c = {}; for (const v of mine) c[ST[v.status] || v.status] = (c[ST[v.status] || v.status] || 0) + 1;
    L(T(`累计结果（共 ${DATA.length} 条）：`, `totals (${DATA.length} records):`, `totais (${DATA.length} registros):`), JSON.stringify(c));
    const bad = mine.filter((v) => !['ok', 'exists'].includes(v.status));
    if (bad.length) L(T('需要人工看：', 'needs a look:', 'verificar:') + '\n' + bad.map((v) => `  ${T('第', 'row', 'linha')} ${v.r} ${v.reg} ${v.nome}: ${v.det}`).join('\n'));
    return c;
  }
  function report() {
    const lines = [['Linha', 'Lote', 'Matrícula', 'Colaborador', 'Status', 'Detalhe', 'Data/hora', T('检查', 'Check', 'Conferência'), T('检查说明', 'Check detail', 'Detalhe conferência')].join('\t')];
    for (const d of DATA) { const v = results[d.r], c = cres[d.r]; if (v || c) lines.push([d.r, d.lote, d.reg, d.nome, v ? ST[v.status] : '', v?.det || '', v?.t || '', c ? CK[c.st] : '', c?.det || ''].join('\t')); }
    return lines.join('\n');
  }
  // 给桌面工具反写 Excel 用 · for the desktop tool · para a ferramenta gravar no Excel
  const json = () => { const own = (o) => Object.fromEntries(DATA.filter((d) => o[d.r]).map((d) => [d.r, o[d.r]]));
    return JSON.stringify({ tool: 'protheus-afastamento', v: 7, ns: NS, results: own(results), check: own(cres) }); };
  async function check({ rows, lote, from, to, limit = Infinity, all = false } = {}) {
    if (ctl.running) return L(T('已经在运行', 'already running', 'já está rodando'));
    let list = pick({ rows, lote, from, to });
    if (!rows && !lote && !from && !to && !all) list = list.filter((d) => results[d.r]);
    L(T(`检查 ${list.length} 条（只看不改）`, `checking ${list.length} (read-only)`, `conferindo ${list.length} (só leitura)`));
    if (!list.length || !(await focus())) return;
    ctl.running = true; ctl.stopping = false; ctl.mode = ctl.last = 'check'; let n = 0;
    try {
      for (const d of list) {
        if (ctl.stopping || n >= limit) break;
        await keepFocus(); ctl.cur = d.r;
        let st, det;
        try { [st, det] = await checkOne(d); }
        catch (e) {
          st = 'error'; det = e.message || String(e); if (!(e instanceof Stop)) console.error(e);
          if (P.phase === 'maint' && !(await bailOut())) { cres[d.r] = { st, det, t: now() }; csave(); L(`  ⛔ ${det}`); L(T('⛔ 维护页还开着，停止。请手动 Close 后再运行', '⛔ maintenance page still open, stopped. Close it manually, then run again', '⛔ manutenção aberta, parado. Feche manualmente e rode de novo')); break; }
        }
        cres[d.r] = { st, det, t: now() }; csave(); n++;
        L(`  ${CK[st]} ${T('第', 'row', 'linha')} ${d.r} ${d.reg} ${d.nome}: ${det}`);
      }
    } finally { ctl.running = false; ctl.mode = ''; ctl.cur = null; csave(); }
    const c = {}; for (const d of list) { const v = cres[d.r]; if (v) c[CK[v.st]] = (c[CK[v.st]] || 0) + 1; }
    L(T('检查结果：', 'check result:', 'resultado da conferência:'), JSON.stringify(c));
    const bad = list.filter((d) => cres[d.r] && cres[d.r].st !== 'ok');
    if (bad.length) L(T('需要看：', 'needs a look:', 'verificar:') + '\n' + bad.map((d) => `  ${T('第', 'row', 'linha')} ${d.r} ${d.reg} ${d.nome}: ${CK[cres[d.r].st]} ${cres[d.r].det}`).join('\n'));
  }
  // 重复粘贴：让上一份脚本停下（否则两份同时操作页面）
  const prev = window.__a?.ctl;
  if (prev?.running) { window.__a.stop(); L(T('⚠ 上一份脚本还在运行，已让它停下。等它停了（看到「结束」）再运行；最好先按 F5 刷新再粘贴一次。', '⚠ a previous copy is still running and was told to stop. Wait for it to finish (or press F5 and paste once).', '⚠ uma cópia anterior ainda está rodando e recebeu ordem de parar. Espere terminar (ou aperte F5 e cole uma vez só).')); }
  // 桌面工具（自动驾驶）每几秒读一次：只读，不改任何东西
  const progress = () => { const src = ctl.last === 'check' ? cres : results, key = ctl.last === 'check' ? 'st' : 'status', counts = {};
    let done = 0; for (const d of DATA) { const v = src[d.r]; if (v) { done++; counts[v[key]] = (counts[v[key]] || 0) + 1; } }
    return { running: ctl.running, mode: ctl.mode, last: ctl.last, cur: ctl.cur, n: DATA.length, done, counts, json: json() }; };
  window.__a = { ctl, check, start, ready: () => !!mainGrid(), progress, stop: () => { ctl.stopping = true; L(T('收到停止指令，当前这条做完后停', 'stop requested: stopping after the current record', 'parada pedida: para após o registro atual')); }, summary, report, json,
    clear: () => { for (const k in results) delete results[k]; save(); L(T('结果记录已清空', 'results cleared', 'resultados apagados')); }, results };
  L(T(`v8.0 已加载：${DATA.length} 条记录。`, `v8.0 loaded: ${DATA.length} records.`, `v8.0 carregado: ${DATA.length} registros.`));
  /*__AUTORUN__*/
})();
