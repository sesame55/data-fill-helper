/*
 * 分頁：全人會議獎勵金（出席人員明細 ＋ 統計表 ＋ 全院名單／新進醫事人員／實見習登錄 → 統計表各月工作表）
 * 所有資料只存在記憶體（state），清空、關閉分頁即消失。
 */
(() => {
  const M = window.MeetingCalc;
  const $ = (id) => document.getElementById(id);
  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const ymText = (ym) => `${ym.slice(0, 4)}年${Number(ym.slice(5, 7))}月`;
  const money = (n) => n.toLocaleString();
  const trim = (s) => String(s ?? '').replace(/[\s　]+$/, '');

  const emptyState = () => ({ raw: null, book: null, roster: null, newStaff: null, students: null, months: new Set(), template: '', overrides: new Map(), plans: [], view: '', busy: [] });
  let state = emptyState();

  const dropzone = $('mt-dropzone');
  const input = $('mt-file');
  input.addEventListener('change', () => { handleFiles([...input.files]); input.value = ''; });
  ['dragenter', 'dragover'].forEach((ev) => dropzone.addEventListener(ev, (e) => { e.preventDefault(); dropzone.classList.add('dragover'); }));
  ['dragleave', 'drop'].forEach((ev) => dropzone.addEventListener(ev, (e) => { e.preventDefault(); dropzone.classList.remove('dragover'); }));
  dropzone.addEventListener('drop', (e) => handleFiles([...e.dataTransfer.files]));

  const toAoa = (ws) => XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });

  async function handleFiles(files) {
    for (const f of files) {
      setBusy(f.name, true);
      try {
        if (!/\.xlsx?$/i.test(f.name)) throw new Error('只接受 .xlsx');
        const buffer = await f.arrayBuffer();
        const wb = XLSX.read(buffer, { cellDates: true });
        const summary = wb.SheetNames.filter((n) => M.isSummarySheet(n, toAoa(wb.Sheets[n])));
        if (summary.length) {
          if (!/\.xlsx$/i.test(f.name)) throw new Error('統計表請用 .xlsx');
          state.book = { name: f.name, buffer, sheets: summary.sort() };
          state.template = ''; state.months = new Set();
          continue;
        }
        const sheets = wb.SheetNames.map((n) => ({ name: n, aoa: toAoa(wb.Sheets[n]) }));
        if (sheets.some((s) => s.aoa.slice(0, 5).some((r) => M.isNewStaffHeader(r)))) {
          state.newStaff = { name: f.name, map: M.parseNewStaff(sheets) };
          continue;
        }
        if (sheets.some((s) => s.aoa.slice(0, 5).some((r) => M.isStudentHeader(r)))) {
          state.students = { name: f.name, map: M.parseStudents(sheets) };
          continue;
        }
        const aoa = sheets[0].aoa;
        if (aoa.slice(0, 3).some((r) => M.isRosterHeader(r))) {
          state.roster = { name: f.name, set: M.parseRoster(aoa) };
          continue;
        }
        const head = aoa.slice(0, 10).find((r) => M.isRawHeader(r));
        if (head) {
          if (head.some((c) => String(c ?? '').trim() === '身分別')) throw new Error('這是人工計算範本（有「身分別」欄），不用匯入；請匯入系統匯出的出席人員明細');
          state.raw = { name: f.name, records: M.parseRaw(aoa) };
          state.overrides = new Map(); state.months = new Set();
          continue;
        }
        throw new Error('看不出是出席人員明細（需有 會議編號、啟動卡號、出席卡號 等欄）、統計表（工作表名稱如 202602）、全院名單（第一欄「帳號」）、新進醫事人員（卡號、到現職日）或實見習登錄（卡號、實(見)習期間）');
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

  /** 候選月份：明細內所有月份（統計表已有的會重新產生） */
  const haveMonths = () => new Set(state.book.sheets.map((s) => `${s.slice(0, 4)}-${s.slice(4, 6)}`));
  function candidates() {
    if (!state.raw || !state.book) return [];
    return M.months(state.raw.records);
  }
  /** 筆數明顯偏少（不到各月中位數的 2 成）的月份可能尚未完整，預設不勾 */
  function thinMonths() {
    const all = M.months(state.raw.records).map((m) => m.n).sort((a, b) => a - b);
    const median = all[Math.floor(all.length / 2)] || 0;
    return new Set(M.months(state.raw.records).filter((m) => m.n < median * 0.2).map((m) => m.ym));
  }
  function defaultChoices() {
    if (!state.raw || !state.book) return;
    const thin = thinMonths();
    if (!state.months.size) candidates().filter((m) => !thin.has(m.ym)).forEach((m) => state.months.add(m.ym));
    if (!state.template || !state.book.sheets.includes(state.template)) state.template = state.book.sheets[state.book.sheets.length - 1];
  }

  function recompute() {
    state.plans = [];
    if (state.raw && state.book && state.months.size) {
      state.plans = [...state.months].sort().map((ym) => M.planMonth(state.raw.records, ym, state.roster && state.roster.set, state.overrides, {
        newStaff: state.newStaff && state.newStaff.map, students: state.students && state.students.map,
      }));
      if (!state.plans.some((p) => p.ym === state.view)) state.view = state.plans[0].ym;
    }
    renderStatus();
    renderSettings();
    renderResult();
  }

  function renderStatus() {
    const item = (ok, label, detail) =>
      `<div class="status-item ${ok ? 'ok' : ''}"><span class="dot"></span><b>${label}</b><span class="muted small">${detail}</span></div>`;
    const { raw: r, book: b, roster: u } = state;
    const ms = r ? M.months(r.records) : [];
    $('mt-status').innerHTML = [
      item(!!r, '出席人員明細', r ? `${esc(r.name)}・${r.records.length.toLocaleString()} 筆・${ms.length ? `${ymText(ms[0].ym)}～${ymText(ms[ms.length - 1].ym)}` : ''}` : '尚未匯入（全人會議出席人員明細 .xlsx）'),
      item(!!b, '統計表', b ? `${esc(b.name)}・已有 ${b.sheets.map(esc).join('、')}` : '尚未匯入（全人會議獎勵金統計 .xlsx）'),
      item(!!u, '全院名單', u ? `${esc(u.name)}・${u.set.size.toLocaleString()} 個帳號` : '尚未匯入（未匯入則不檢查卡號、不標紅字）'),
      item(!!state.newStaff, '新進醫事人員', state.newStaff ? `${esc(state.newStaff.name)}・2026 年到職、未期滿 ${state.newStaff.map.size} 人` : '尚未匯入（未匯入則不標示）'),
      item(!!state.students, '實見習登錄', state.students ? `${esc(state.students.name)}・${state.students.map.size} 個卡號` : '尚未匯入（未匯入則不標示）'),
      state.busy.length ? `<div class="status-item busy"><span class="dot"></span>讀取中：${esc(state.busy.join('、'))}</div>` : '',
    ].join('');
  }

  function renderSettings() {
    const ready = state.raw && state.book;
    $('mt-settings').hidden = !ready;
    if (!ready) return;
    $('mt-template').innerHTML = state.book.sheets.map((s) => `<option value="${esc(s)}" ${s === state.template ? 'selected' : ''}>${esc(s)}</option>`).join('');
    const thin = thinMonths();
    const list = candidates();
    const have = haveMonths();
    $('mt-months').innerHTML = list.map((m) => `<label class="check-inline"><input type="checkbox" value="${m.ym}" ${state.months.has(m.ym) ? 'checked' : ''}>${ymText(m.ym)}
          <span class="muted small">（${m.n} 筆${have.has(m.ym) ? '，已有，會重新產生' : ''}${thin.has(m.ym) ? '，筆數偏少，可能尚未完整' : ''}）</span></label>`).join('');
  }

  function renderResult() {
    const plans = state.plans;
    $('mt-result-step').hidden = !plans.length;
    if (!plans.length) return;
    $('mt-view').innerHTML = plans.map((p) => `<option value="${p.ym}" ${p.ym === state.view ? 'selected' : ''}>${ymText(p.ym)}</option>`).join('');
    const p = plans.find((x) => x.ym === state.view);
    const cnt = (l) => l.reduce((a, g) => a + g.count, 0);
    const reds = [...p.main, ...p.other].filter((g) => g.red);
    const why = (k) => reds.filter((g) => g.notes.some((n) => n.startsWith(k))).length;
    const excluded = Object.entries(p.counts).filter(([k]) => k !== M.KIND.MAIN && k !== M.KIND.OTHER);
    $('mt-stats').innerHTML = `
      <div class="stat"><span>主治醫師</span><b>${p.main.length} 人・${cnt(p.main)} 次</b><span class="muted small">${money(cnt(p.main) * 300)} 元</span></div>
      <div class="stat"><span>其他醫事人員</span><b>${p.other.length} 人・${cnt(p.other)} 次</b><span class="muted small">${money(cnt(p.other) * 100)} 元</span></div>
      <div class="stat"><span>合計</span><b>${money(p.total)} 元</b></div>
      <div class="stat"><span>紅字（照常計費）</span><b class="${reds.length ? 'text-red' : ''}">${reds.length} 人</b>
        <span class="muted small">新進 ${why('新進')}・實見習 ${why('實見習')}・不在全院名單 ${why('不在全院名單')}</span></div>`;
    const warns = [];
    if (excluded.length) warns.push(`不列入：${excluded.map(([k, n]) => `${k} ${n} 筆`).join('、')}（可在「出席明細」查看或改判）`);
    if (state.overrides.size) warns.push(`已人工改判 ${state.overrides.size} 筆。`);
    $('mt-warnings').innerHTML = warns.map((w) => `<div class="warn">ⓘ ${esc(w)}</div>`).join('');

    const q = $('mt-filter').value.trim().toUpperCase();
    const hit = (...xs) => !q || xs.some((x) => String(x ?? '').toUpperCase().includes(q));
    if ($('mt-show').value === 'detail') {
      const kinds = Object.values(M.KIND);
      const rows = p.rows.filter((r) => hit(r.card, r.name, r.unit, r.title, r.job, r.kind));
      $('mt-list').innerHTML = `<div class="table-wrap"><table class="file-table">
        <thead><tr><th>會議日期</th><th>會議編號</th><th>啟動卡號</th><th>出席職類（系統）</th><th>出席卡號</th><th>出席人員</th><th>職稱</th><th>單位</th><th>身分別</th><th>備註</th></tr></thead>
        <tbody>${rows.map((r) => `<tr class="${r.kind !== r.auto ? 'mt-override' : ''} ${r.notes.length ? 'row-red' : ''}">
          <td>${esc(r.date)}</td><td>${esc(r.no)}</td><td>${esc(r.startCard)}</td>
          <td>${esc(r.job)}${r.fixedJob !== r.job ? `<div class="muted small">→ ${esc(r.fixedJob)}</div>` : ''}</td>
          <td>${esc(r.card)}</td><td>${esc(r.name)}</td><td>${esc(r.title)}</td><td>${esc(trim(r.unit))}</td>
          <td><select data-row="${r.row}" class="mt-kind">${kinds.map((k) => `<option ${k === r.kind ? 'selected' : ''}>${k}</option>`).join('')}</select>
            ${r.kind !== r.auto ? `<div class="muted small">自動判斷：${esc(r.auto)}</div>` : ''}</td><td>${esc(r.notes.join('、'))}</td></tr>`).join('')}</tbody></table></div>`;
      return;
    }
    const table = (title, list, rate) => {
      const rows = list.filter((g) => hit(g.card, g.name, g.unit, g.title, g.job));
      return `<h4>${title}（${list.length} 人，${rate} 元／次）</h4>
        <div class="table-wrap"><table class="file-table">
        <thead><tr><th>出席職類</th><th>出席卡號</th><th>出席人員</th><th>職稱</th><th>單位</th><th>參與會議數</th><th>金額</th><th>備註</th></tr></thead>
        <tbody>${rows.map((g) => `<tr class="${g.red ? 'row-red' : ''}">
          <td>${esc(g.job)}</td><td>${esc(g.card)}</td><td>${esc(g.name)}</td><td>${esc(g.title)}</td><td>${esc(trim(g.unit))}</td>
          <td class="num">${g.count}</td><td class="num">${money(g.amount)}</td><td>${esc(g.notes.join('、'))}</td></tr>`).join('')}</tbody></table></div>`;
    };
    $('mt-list').innerHTML = table('◎主治醫師', p.main, 300) + table('◎其他醫事人員', p.other, 100);
  }

  $('mt-template').addEventListener('change', (e) => { state.template = e.target.value; });
  $('mt-months').addEventListener('change', (e) => {
    if (e.target.type !== 'checkbox') return;
    if (e.target.checked) state.months.add(e.target.value); else state.months.delete(e.target.value);
    recompute();
  });
  $('mt-view').addEventListener('change', (e) => { state.view = e.target.value; renderResult(); });
  $('mt-show').addEventListener('change', renderResult);
  $('mt-filter').addEventListener('input', renderResult);
  $('mt-list').addEventListener('change', (e) => {
    if (!e.target.classList.contains('mt-kind')) return;
    const row = Number(e.target.dataset.row);
    const rec = state.raw.records.find((r) => r.row === row);
    if (rec && M.classify(rec) === e.target.value) state.overrides.delete(row); else state.overrides.set(row, e.target.value);
    recompute();
  });

  $('mt-download').addEventListener('click', async () => {
    if (!state.plans.length) return;
    const btn = $('mt-download');
    btn.disabled = true;
    try {
      const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
      const save = (data, name, type = XLSX_TYPE) => {
        const url = URL.createObjectURL(new Blob([data], { type }));
        const a = document.createElement('a');
        a.href = url;
        a.download = name;
        a.click();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
      };
      const ms = state.plans.map((p) => Number(p.ym.slice(5, 7)));
      const tag = `${ms.length > 1 ? `${ms[0]}-${ms[ms.length - 1]}` : ms[0]}月`;
      // ① 統計表
      const data = await M.buildWorkbook(window.ExcelJS, state.book.buffer, state.template, state.plans);
      save(data, `${state.book.name.replace(/\.xlsx$/i, '').replace(/_[\d-]+月已填入$/, '')}_${tag}已填入.xlsx`);
      // ② 出席人員計算（對照用，同人工範本格式）：一個月一個檔，多個月打包成 zip
      const files = [];
      for (const p of state.plans) {
        files.push({ name: `出席人員計算-${p.sheetName}.xlsx`, data: await M.buildAttendanceWorkbook(window.ExcelJS, state.raw.records.header, p) });
      }
      if (files.length === 1) {
        save(files[0].data, files[0].name);
      } else {
        const zip = new JSZip();
        files.forEach((f) => zip.file(f.name, f.data));
        save(await zip.generateAsync({ type: 'blob' }), `出席人員計算-${state.plans[0].sheetName}-${state.plans[state.plans.length - 1].sheetName}.zip`, 'application/zip');
      }
    } catch (err) {
      console.error(err);
      alert(`產生檔案失敗：${err.message}`);
    } finally {
      btn.disabled = false;
    }
  });

  App.registerTab('meeting', {
    reset() { state = emptyState(); $('mt-filter').value = ''; recompute(); },
  });
  renderStatus();
})();
