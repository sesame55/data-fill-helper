/*
 * 分頁：教學活動查核（教育訓練管理系統課程資料 → 每月查核統整表）
 * 匯入課程資料（.xlsx／.csv）＋ 統整表（.xlsx）→ 以基礎範本（預設 1 月）的版面，
 * 用課程資料重新計算到資料的最後一個月，自動判斷 V／X（統整表已有的月份會整張重新產生）。
 * 下載的檔案可在下個月再匯入，搭配新的課程資料重算。
 * 所有資料只存在記憶體（state），清空、關閉分頁即消失。
 */
(() => {
  const A = window.ActivityCalc;
  const $ = (id) => document.getElementById(id);
  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const rocYm = (ym) => `${Number(ym.slice(0, 4)) - 1911}年${Number(ym.slice(5, 7))}月`;

  const emptyState = () => ({ courses: null, book: null, months: new Set(), template: '', plans: [], view: '', busy: [] });
  let state = emptyState();

  const dropzone = $('ac-dropzone');
  const input = $('ac-file');
  input.addEventListener('change', () => { handleFiles([...input.files]); input.value = ''; });
  ['dragenter', 'dragover'].forEach((ev) => dropzone.addEventListener(ev, (e) => { e.preventDefault(); dropzone.classList.add('dragover'); }));
  ['dragleave', 'drop'].forEach((ev) => dropzone.addEventListener(ev, (e) => { e.preventDefault(); dropzone.classList.remove('dragover'); }));
  dropzone.addEventListener('drop', (e) => handleFiles([...e.dataTransfer.files]));

  /** CSV：先試 UTF-8，不行再用 Big5（系統匯出常是 Big5） */
  function decodeCsv(buffer) {
    try { return new TextDecoder('utf-8', { fatal: true }).decode(buffer).replace(/^﻿/, ''); } catch (e) { /* 改用 Big5 */ }
    return new TextDecoder('big5').decode(buffer);
  }

  async function handleFiles(files) {
    for (const f of files) {
      setBusy(f.name, true);
      try {
        if (!/\.(xlsx|csv)$/i.test(f.name)) throw new Error('只接受 .xlsx 或 .csv');
        const buffer = await f.arrayBuffer();
        const wb = /\.csv$/i.test(f.name)
          ? XLSX.read(decodeCsv(buffer), { type: 'string', cellDates: true, raw: false })
          : XLSX.read(buffer, { cellDates: true });
        const sheets = A.readSummarySheets(wb, XLSX);
        if (sheets.length) {
          if (/\.csv$/i.test(f.name)) throw new Error('統整表請用 .xlsx');
          state.book = { name: f.name, buffer, sheets };
          state.months = new Set(); state.template = '';
        } else {
          const ws = wb.Sheets[wb.SheetNames[0]];
          const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
          if (!A.isCourseHeader(aoa[0])) throw new Error('看不出是課程資料（需有 主辦單位、課程類別編號、開課日期 欄）或統整表（工作表名稱如「115查9月」）');
          const records = A.parseCourses(aoa);
          state.courses = { name: f.name, records, index: A.buildIndex(records) };
          state.months = new Set();
        }
      } catch (err) {
        console.error(err);
        alert(`讀取「${f.name}」失敗：${err.message}`);
      } finally {
        setBusy(f.name, false);
      }
    }
    defaultChoices();
    recompute();
  }

  function setBusy(name, on) {
    state.busy = on ? [...state.busy, name] : state.busy.filter((n) => n !== name);
    renderStatus();
  }

  /** 預設：基礎範本＝統整表最早的一張（1 月）；月份＝範本月份起，到課程資料的最後一個月 */
  function defaultChoices() {
    if (!state.courses || !state.book) return;
    if (!state.template) state.template = state.book.sheets[0].name;
    if (!state.months.size) {
      const from = state.book.sheets.find((s) => s.name === state.template).ym;
      state.courses.index.months.filter((ym) => ym >= from).forEach((ym) => state.months.add(ym));
    }
  }

  function recompute() {
    state.plans = [];
    if (state.courses && state.book && state.template && state.months.size) {
      const tpl = state.book.sheets.find((s) => s.name === state.template);
      const notes = A.collectCondNotes(state.book.sheets);
      state.plans = [...state.months].sort().map((ym) =>
        A.planMonth({ tpl, sheets: state.book.sheets, ym, index: state.courses.index, condNotes: notes }));
      if (!state.plans.some((p) => p.ym === state.view)) state.view = state.plans[state.plans.length - 1].ym;
    }
    renderStatus();
    renderSettings();
    renderResult();
  }

  function renderStatus() {
    const item = (ok, label, detail) =>
      `<div class="status-item ${ok ? 'ok' : ''}"><span class="dot"></span><b>${label}</b><span class="muted small">${detail}</span></div>`;
    const c = state.courses; const b = state.book;
    const range = (l) => (l.length ? `${rocYm(l[0])}～${rocYm(l[l.length - 1])}` : '');
    $('ac-status').innerHTML = [
      item(!!c, '課程資料', c ? `${esc(c.name)}・${c.records.length.toLocaleString()} 筆・${range(c.index.months)}` : '尚未匯入（教育訓練管理系統匯出的 .xlsx 或 .csv）'),
      item(!!b, '統整表', b ? `${esc(b.name)}・已有 ${b.sheets.map((s) => esc(s.name)).join('、')}` : '尚未匯入（每月查核教育訓練管理系統晨會等教學活動 .xlsx）'),
      state.busy.length ? `<div class="status-item busy"><span class="dot"></span>讀取中：${esc(state.busy.join('、'))}</div>` : '',
    ].join('');
  }

  function renderSettings() {
    const ready = state.courses && state.book;
    $('ac-settings').hidden = !ready;
    if (!ready) return;
    $('ac-template').innerHTML = state.book.sheets.map((s) =>
      `<option value="${esc(s.name)}" ${s.name === state.template ? 'selected' : ''}>${esc(s.name)}</option>`).join('');
    const have = new Set(state.book.sheets.map((s) => s.ym));
    $('ac-months').innerHTML = state.courses.index.months.map((ym) => `<label class="check-inline">
      <input type="checkbox" value="${ym}" ${state.months.has(ym) ? 'checked' : ''}>${rocYm(ym)}${have.has(ym) ? '<span class="muted small">（已有，會重新產生）</span>' : ''}</label>`).join('');
  }

  function cellHtml(cell) {
    const v = esc(cell.value);
    const was = cell.changed ? `<div class="ac-was">原 ${esc(cell.prev[0])}</div>` : '';
    switch (cell.kind) {
      case 'V': return `<td class="ac-v">V${was}</td>`;
      case 'X': return `<td class="ac-x">X${was}</td>`;
      case 'xflag': case 'flag': return `<td class="ac-flag" title="${v}">${v}${was}</td>`;
      default: return `<td class="muted small">${v}${was}</td>`;
    }
  }

  function renderResult() {
    const plans = state.plans;
    $('ac-result-step').hidden = !plans.length;
    if (!plans.length) return;
    $('ac-view').innerHTML = plans.map((p) => `<option value="${p.ym}" ${p.ym === state.view ? 'selected' : ''}>${esc(p.sheetName)}</option>`).join('');
    const p = plans.find((x) => x.ym === state.view);
    const cells = p.rows.flatMap((r) => A.COLS.map((c) => r.cells[c]));
    const nx = p.rows.filter((r) => r.I === 'V').length;
    const nflag = cells.filter((c) => c.kind === 'flag' || c.kind === 'xflag').length;
    $('ac-stats').innerHTML = `
      <div class="stat"><span>查核科別</span><b>${p.rows.length}</b></div>
      <div class="stat"><span>有未完成（I 欄 V）</span><b class="${nx ? 'text-red' : ''}">${nx}</b></div>
      <div class="stat"><span>待人工確認（黃底）</span><b class="${nflag ? 'text-red' : ''}">${nflag}</b></div>
      ${p.own ? `<div class="stat"><span>與原表不同的格子</span><b>${p.changed}</b></div>` : ''}`;
    const warns = [];
    if (p.own && p.changed) warns.push(`統整表原本就有「${p.sheetName}」，下載檔會用重算結果取代，有 ${p.changed} 格與原表不同（表格內以「原 X／V」標示）。要保留原內容請取消勾選這個月。`);
    if (p.unmatched.length) warns.push(`系統找不到這些科別（已標「?待確認」）：${p.unmatched.join('、')}`);
    const regs = (st) => p.registrars.filter((r) => r.status === st).map((r) => r.label).join('、');
    if (regs('updated')) warns.push(`登錄人已依課程資料最新登錄者更新：${regs('updated')}`);
    if (regs('check')) warns.push(`登錄人與課程資料不一致、未自動更改，請確認：${regs('check')}`);
    const lastReg = state.courses.records.reduce((m, r) => (r.reg > m ? r.reg : m), '');
    if (lastReg) warns.push(`課程資料最後登錄時間 ${lastReg.slice(0, 4)}/${lastReg.slice(4, 6)}/${lastReg.slice(6, 8)}；之後才補登的不會算進來。`);
    $('ac-warnings').innerHTML = warns.map((w) => `<div class="warn">⚠ ${esc(w)}</div>`).join('');
    const onlyOpen = $('ac-only-open').checked;
    const q = $('ac-filter').value.trim();
    $('ac-result').innerHTML = p.rows
      .filter((r) => (!onlyOpen || r.I) && (!q || r.label.includes(q) || r.unit.includes(q)))
      .map((r) => `<tr><td>${esc(r.label)}${r.unit && r.unit !== r.label ? `<div class="muted small">${esc(r.unit)}</div>` : ''}</td>
        ${A.COLS.map((c) => cellHtml(r.cells[c])).join('')}
        <td class="${r.I === 'V' ? 'ac-ion' : r.I === '?' ? 'ac-flag' : ''}">${esc(r.I)}</td><td class="num">${r.nrel}</td></tr>`).join('');
  }

  $('ac-template').addEventListener('change', (e) => { state.template = e.target.value; recompute(); });
  $('ac-months').addEventListener('change', (e) => {
    if (e.target.type !== 'checkbox') return;
    if (e.target.checked) state.months.add(e.target.value); else state.months.delete(e.target.value);
    recompute();
  });
  $('ac-view').addEventListener('change', (e) => { state.view = e.target.value; renderResult(); });
  $('ac-only-open').addEventListener('change', renderResult);
  $('ac-filter').addEventListener('input', renderResult);

  $('ac-download').addEventListener('click', async () => {
    if (!state.plans.length) return;
    const btn = $('ac-download');
    btn.disabled = true;
    try {
      const res = await A.buildWorkbook(state.book.buffer, state.template, state.plans, state.book.sheets, { JSZip: window.JSZip, DOMParser, XMLSerializer });
      const url = URL.createObjectURL(new Blob([res.data], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
      const a = document.createElement('a');
      a.href = url;
      const ms = state.plans.map((p) => Number(p.ym.slice(5, 7)));
      const tag = `${Number(state.plans[0].ym.slice(0, 4)) - 1911}年${ms.length > 1 ? `${ms[0]}-${ms[ms.length - 1]}` : ms[0]}月`;
      a.download = `${state.book.name.replace(/\.xlsx$/i, '').replace(/_\d+年[\d-]+月已填入$/, '')}_${tag}已填入.xlsx`;
      a.click();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    } catch (err) {
      console.error(err);
      alert(`產生檔案失敗：${err.message}`);
    } finally {
      btn.disabled = false;
    }
  });

  App.registerTab('activity', {
    reset() { state = emptyState(); $('ac-filter').value = ''; recompute(); },
  });
  renderStatus();
})();
