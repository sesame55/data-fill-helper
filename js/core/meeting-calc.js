/*
 * 全人會議獎勵金：出席人員明細 → 每月「全人會議人員出席會議數」統計表（純計算，不碰 DOM）
 *
 * 身分別判斷（依 2026 年 1、2 月人工計算範本驗證，主治／其他醫事人員的人數與次數完全相同）：
 *   1. 沒有出席卡號（只有啟動紀錄）→ 啟動者（同範本）
 *   2. 學生不予補助：出席職類為 CL見習／Intern／PGY／R住院／實習…，或職稱含 學生、實習、見習、住院醫師、進修醫師
 *   3. 非本院：職稱含「特約」
 *   4. 出席職類「其它」：職稱空白 → 學生不予補助；職稱看得出醫事職類 → 改用該職類；其餘（助理、管理組員…）→ 行政不予補助
 *   5. 啟動者：出席卡號＝啟動卡號 → 不列入主治／其他醫事人員（啟動醫師區由人工填寫）
 *   6. 其餘：職類是醫師 → 主治醫師（300 元／次），否則 → 其他醫事人員（100 元／次）
 * 系統匯出的「出席職類」常不準（護理師登成醫師或其它、住院醫師登成醫師），所以職類為 醫師／其它／復健治療師 時，
 * 先依職稱換成實際職類（例：職稱「契約護理」→ 護理師、「聘用住院醫師」→ R住院醫師）。
 * 參與會議數：同一卡號在當月出現的筆數（同範本 COUNTIFS）。
 * 紅字（照常計費，H 欄備註原因）：
 *   - 新進醫事人員：名單內到現職日為 2026 年者；註記期滿者不算（照常、不標），離職、辭職再任者照樣標示並註明，「?」或空白當學生標示
 *   - 實見習學生：實見習登錄名單內、實（見）習期間涵蓋該月者（學生卡號每年重複使用，所以要看期間）
 *   - 不在全院名單：卡號不在全院名單（帳號欄）
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.MeetingCalc = factory();
})(typeof self !== 'undefined' ? self : this, () => {
  const str = (v) => (v == null ? '' : String(v));
  const clean = (v) => str(v).replace(/[\r\n]/g, '').trim();
  const normCard = (v) => clean(v).normalize('NFKC').toUpperCase();
  const pad2 = (n) => String(n).padStart(2, '0');

  const KIND = { MAIN: '主治醫師', OTHER: '其他醫事人員', START: '啟動者', STUDENT: '學生不予補助', ADMIN: '行政不予補助', OUTSIDE: '非本院' };
  const PAY = { [KIND.MAIN]: 300, [KIND.OTHER]: 100 };

  /* ---------- 檔案辨識 ---------- */
  const RAW_COLS = { date: '會議日期', no: '會議編號', startCard: '啟動卡號', job: '出席職類', card: '出席卡號', name: '出席人員', title: '職稱', unit: '單位' };

  function headerIndex(row, names) {
    const cells = (row || []).map((c) => clean(c).replace(/\s/g, ''));
    const idx = {};
    for (const [k, n] of Object.entries(names)) {
      const i = cells.indexOf(n);
      if (i < 0) return null;
      idx[k] = i;
    }
    return idx;
  }
  const isRawHeader = (row) => !!headerIndex(row, RAW_COLS);
  const isRosterHeader = (row) => {
    const cells = (row || []).map(clean);
    return cells[0] === '帳號' && cells.some((c) => c.startsWith('中文姓名'));
  };
  /** 統計表工作表：名稱 YYYYMM，且有「◎主治醫師」區 */
  function isSummarySheet(name, aoa) {
    return /^\d{6}$/.test(name.trim()) && aoa.some((r) => clean(r && r[0]).startsWith('◎主治醫師'));
  }

  /* ---------- 計算表 ---------- */
  function toDate(v) {
    if (v instanceof Date) return v;
    if (typeof v === 'number') return new Date(Math.round((v - 25569) * 86400000));
    const m = clean(v).match(/^(\d{3,4})[/.-](\d{1,2})[/.-](\d{1,2})/);
    if (!m) return null;
    const y = Number(m[1]) < 1000 ? Number(m[1]) + 1911 : Number(m[1]);
    return new Date(y, Number(m[2]) - 1, Number(m[3]));
  }
  /** SheetJS cellDates 讀到的日期可能差幾秒，取最接近的日期 */
  const ymOf = (d) => {
    const t = new Date(d.getTime() + 12 * 3600000);
    return `${t.getFullYear()}-${pad2(t.getMonth() + 1)}`;
  };

  function parseRaw(aoa) {
    const hi = aoa.findIndex((r) => isRawHeader(r));
    if (hi < 0) throw new Error('找不到計算表表頭（需有 會議日期、會議編號、啟動卡號、出席職類、出席卡號 等欄）');
    const idx = headerIndex(aoa[hi], RAW_COLS);
    const records = [];
    for (let i = hi + 1; i < aoa.length; i += 1) {
      const r = aoa[i];
      if (!r) continue;
      const date = toDate(r[idx.date]);
      if (!date || Number.isNaN(date.getTime())) continue;   // 頁尾「程式ID」等
      records.push({
        row: i + 1,
        ym: ymOf(date),
        date: ymOf(date).replace('-', '/') + '/' + pad2(new Date(date.getTime() + 12 * 3600000).getDate()),
        no: clean(r[idx.no]),
        startCard: normCard(r[idx.startCard]),
        job: clean(r[idx.job]),
        card: normCard(r[idx.card]),
        name: clean(r[idx.name]),
        title: clean(r[idx.title]),
        unit: str(r[idx.unit]).replace(/[\r\n]/g, ''),   // 單位保留系統原本的全形空白（同既有統計表）
        cells: aoa[hi].map((_, c) => (r[c] === undefined ? null : r[c])),   // 原始整列（產生「出席人員計算」對照表用）
        idx,
      });
    }
    records.header = aoa[hi].map((h) => (h == null ? '' : h));
    return records;
  }

  /* ---------- 全院名單 ---------- */
  function parseRoster(aoa) {
    const hi = aoa.findIndex((r) => isRosterHeader(r));
    if (hi < 0) throw new Error('找不到全院名單表頭（第一欄需為「帳號」）');
    const set = new Set();
    for (let i = hi + 1; i < aoa.length; i += 1) {
      const c = normCard(aoa[i] && aoa[i][0]);
      if (c) set.add(c);
    }
    return set;
  }

  /* ---------- 新進醫事人員、實見習學生名單 ---------- */
  const NEWSTAFF_YEAR = 2026;
  const headCells = (row) => (row || []).map((c) => clean(c).replace(/\s/g, ''));
  const isNewStaffHeader = (row) => { const h = headCells(row); return h.includes('卡號') && h.includes('到現職日'); };
  const isStudentHeader = (row) => {
    const h = headCells(row);
    return (h.includes('卡號') || h.includes('帳號')) && h.includes('實(見)習期間_起') && h.includes('實(見)習期間_迄');
  };
  /** 日期 → YYYY-MM-DD（接受 Date、20260105、115/1/5、2026-01-05） */
  function isoDay(v) {
    if (v == null || v === '') return '';
    if (v instanceof Date) {
      const t = new Date(v.getTime() + 12 * 3600000);
      return `${t.getFullYear()}-${pad2(t.getMonth() + 1)}-${pad2(t.getDate())}`;
    }
    const s = clean(v);
    let m = s.match(/^(\d{4})(\d{2})(\d{2})$/);
    if (m) return `${m[1]}-${m[2]}-${m[3]}`;
    m = s.match(/^(\d{3,4})[/.-](\d{1,2})[/.-](\d{1,2})/);
    if (m) return `${Number(m[1]) < 1000 ? Number(m[1]) + 1911 : m[1]}-${pad2(m[2])}-${pad2(m[3])}`;
    return '';
  }

  /** 新進醫事人員：sheets = [{ name, aoa }]；回傳 Map(卡號 → 備註文字) */
  function parseNewStaff(sheets) {
    const map = new Map();
    for (const { aoa } of sheets) {
      const hi = aoa.findIndex((r) => isNewStaffHeader(r));
      if (hi < 0) continue;
      const h = headCells(aoa[hi]);
      const ci = h.indexOf('卡號'); const di = h.indexOf('到現職日');
      const qi = h.findIndex((x) => x.startsWith('符合臨培')); const ti = h.indexOf('接受訓練');
      for (const r of aoa.slice(hi + 1)) {
        const card = normCard(r && r[ci]);
        if (!card) continue;
        if (!isoDay(r[di]).startsWith(String(NEWSTAFF_YEAR))) continue;
        const q = [qi, ti].filter((i) => i >= 0).map((i) => clean(r[i])).join(' ');   // 資格與訓練註記一起看
        const rehired = q.includes('辭職再任');
        if (q.includes('期滿') && !rehired) continue;   // 期滿照常計算；辭職再任即使註記期滿仍標示
        // 資格註記「?」、空白者當作學生（未期滿）標示
        map.set(card, q.includes('離職') ? '新進醫事人員（離職）' : rehired ? '新進醫事人員（辭職再任）' : '新進醫事人員');
      }
    }
    return map;
  }

  /** 實見習學生：回傳 Map(卡號 → [{ from, to }]) */
  function parseStudents(sheets) {
    const map = new Map();
    for (const { aoa } of sheets) {
      const hi = aoa.findIndex((r) => isStudentHeader(r));
      if (hi < 0) continue;
      const h = headCells(aoa[hi]);
      const ci = h.includes('卡號') ? h.indexOf('卡號') : h.indexOf('帳號');
      const fi = h.indexOf('實(見)習期間_起'); const ti = h.indexOf('實(見)習期間_迄');
      for (const r of aoa.slice(hi + 1)) {
        const card = normCard(r && r[ci]);
        if (!/^[0-9A-Z]{3,6}$/.test(card)) continue;
        const list = map.get(card) || [];
        list.push({ from: isoDay(r[fi]), to: isoDay(r[ti]) });
        map.set(card, list);
      }
    }
    return map;
  }
  /** 學生期間是否涵蓋 ym 月（沒有日期就當作涵蓋） */
  function studentInMonth(periods, ym) {
    if (!periods) return false;
    const first = `${ym}-01`; const last = `${ym}-31`;
    return periods.some((p) => (!p.from || p.from <= last) && (!p.to || p.to >= first));
  }

  /* ---------- 身分別 ---------- */
  const STUDENT_JOB = /^(CL|Intern|PGY|R住院|實習|見習)/i;
  const STUDENT_TITLE = /學生|實習|見習|住院醫師|進修醫師/;
  const GENERIC_JOB = new Set(['醫師', '其它', '其他', '復健治療師', '']);
  /** 由職稱推實際職類（只在系統職類是 醫師／其它／復健治療師 時使用） */
  function jobFromTitle(title) {
    const rules = [
      [/不分科住院醫師/, 'PGY醫師'], [/住院醫師/, 'R住院醫師'], [/實習醫學生/, '實習醫學生'],
      [/護理/, '護理師'], [/物理治療/, '物理治療師'], [/職能治療/, '職能治療師'], [/語言治療/, '語言治療師'],
      [/呼吸治療/, '呼吸治療師'], [/臨床心理|心理師/, '臨床心理師'], [/社會工作|社工/, '社工師'],
      [/藥師/, '藥師'], [/營養/, '營養師'], [/醫事放射|放射師/, '醫事放射師'], [/醫事檢驗|檢驗師/, '醫事檢驗師'],
    ];
    for (const [re, job] of rules) if (re.test(title)) return job;
    return '';
  }
  function fixJob(r) {
    if (!GENERIC_JOB.has(r.job)) return r.job;
    return jobFromTitle(r.title) || r.job;
  }

  function classify(r) {
    if (!r.card) return KIND.START;
    if (STUDENT_JOB.test(r.job) || STUDENT_TITLE.test(r.title)) return KIND.STUDENT;
    if (r.title.includes('特約')) return KIND.OUTSIDE;
    const job = fixJob(r);
    if (r.job === '其它' || r.job === '其他') {
      if (!r.title) return KIND.STUDENT;
      if (job === r.job) return KIND.ADMIN;
    }
    if (r.card === r.startCard) return KIND.START;
    return job === '醫師' ? KIND.MAIN : KIND.OTHER;
  }

  /* ---------- 每月統計 ---------- */
  function months(records) {
    const c = new Map();
    records.forEach((r) => c.set(r.ym, (c.get(r.ym) || 0) + 1));
    return [...c.entries()].sort((a, b) => (a[0] < b[0] ? -1 : 1)).map(([ym, n]) => ({ ym, n }));
  }

  /**
   * overrides: Map(row → 身分別) 人工調整
   * lists: { newStaff: Map, students: Map }（parseNewStaff／parseStudents 的結果，可省略）
   */
  function planMonth(records, ym, roster, overrides = new Map(), lists = {}) {
    const notesOf = (card) => {
      if (!card) return [];
      const n = [];
      if (lists.newStaff && lists.newStaff.has(card)) n.push(lists.newStaff.get(card));
      if (lists.students && studentInMonth(lists.students.get(card), ym)) n.push('實見習學生');
      if (roster && !roster.has(card)) n.push('不在全院名單');
      return n;
    };
    const rows = records.filter((r) => r.ym === ym).map((r) => {
      const auto = classify(r);
      const kind = overrides.get(r.row) || auto;
      return { ...r, auto, kind, fixedJob: fixJob(r), notes: notesOf(r.card) };
    });
    const group = (kind) => {
      const by = new Map();
      for (const r of rows) {
        if (r.kind !== kind) continue;
        const g = by.get(r.card) || { card: r.card, job: r.fixedJob, name: r.name, title: r.title, unit: r.unit, count: 0 };
        g.count += 1;
        by.set(r.card, g);
      }
      return [...by.values()]
        .sort((a, b) => (a.card < b.card ? -1 : a.card > b.card ? 1 : 0))
        .map((g) => {
          const notes = notesOf(g.card);
          return { ...g, notes, red: notes.length > 0, missing: notes.includes('不在全院名單'), amount: g.count * PAY[kind] };
        });
    };
    const main = group(KIND.MAIN);
    const other = group(KIND.OTHER);
    const counts = {};
    rows.forEach((r) => { counts[r.kind] = (counts[r.kind] || 0) + 1; });
    const sum = (l) => l.reduce((a, g) => a + g.amount, 0);
    return { ym, sheetName: ym.replace('-', ''), rows, main, other, counts, total: sum(main) + sum(other) };
  }

  /* ---------- 產生活頁簿（ExcelJS 由呼叫端傳入） ---------- */
  const cellText = (cell) => {
    const v = cell.value;
    if (v == null) return '';
    if (typeof v === 'object' && v.richText) return v.richText.map((t) => t.text).join('');
    if (typeof v === 'object' && 'formula' in v) return '';
    return clean(v);
  };
  const isSumFormula = (cell) => cell.value && typeof cell.value === 'object' && /^SUM\(/i.test(cell.value.formula || '');
  const clone = (o) => (o ? JSON.parse(JSON.stringify(o)) : o);

  /** 找出範本工作表各區塊的列號 */
  function locate(ws) {
    const n = ws.rowCount;
    const find = (pred, from = 1) => { for (let r = from; r <= n; r += 1) if (pred(ws.getRow(r), r)) return r; return 0; };
    const startTitle = find((row) => cellText(row.getCell(1)).startsWith('◎啟動醫師'));
    const mainTitle = find((row) => cellText(row.getCell(1)).startsWith('◎主治醫師'));
    const mainSub = find((row) => isSumFormula(row.getCell(6)), mainTitle + 2);
    const otherTitle = find((row) => cellText(row.getCell(1)).startsWith('◎其他醫事人員'), mainSub);
    const otherSub = find((row) => isSumFormula(row.getCell(6)), otherTitle + 2);
    if (!mainTitle || !mainSub || !otherTitle || !otherSub) throw new Error(`範本工作表「${ws.name}」找不到主治醫師／其他醫事人員區塊或小計列`);
    const startTotal = find((row) => isSumFormula(row.getCell(6)), startTitle + 2);
    return { startTitle, startTotal, mainTitle, mainHead: mainTitle + 1, mainSub, otherTitle, otherHead: otherTitle + 1, otherSub, last: n };
  }

  function copyRow(src, dst, maxCol, mapFormula) {
    if (src.height) dst.height = src.height;
    for (let c = 1; c <= maxCol; c += 1) {
      const s = src.getCell(c);
      const d = dst.getCell(c);
      let v = s.value;
      if (v && typeof v === 'object' && 'formula' in v) v = { formula: mapFormula(v.formula) };
      else if (v && typeof v === 'object' && v.sharedFormula) v = null;
      d.value = clone(v);
      d.style = clone(s.style) || {};
    }
  }

  /**
   * 依 plans 在統計表新增各月工作表（範本＝指定工作表，版面整張照抄、名單區依人數增減列）
   * 回傳 ExcelJS workbook 的 buffer
   */
  async function buildWorkbook(ExcelJS, buffer, templateName, plans, today = new Date()) {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buffer);
    const tpl = wb.getWorksheet(templateName);
    if (!tpl) throw new Error(`找不到範本工作表「${templateName}」`);
    // 範本本身也要重新產生時：先改名保留，最後再刪
    const tplRegenerated = plans.some((p) => p.sheetName === templateName);
    const isMonth = (ws) => /^\d{6}$/.test(ws.name);
    const origAll = [...wb.worksheets].sort((x, y) => x.orderNo - y.orderNo);
    const origBefore = new Set(origAll.slice(0, Math.max(0, origAll.findIndex(isMonth))).map((w) => w.name));   // 原本排在月份前面的其他工作表
    if (tplRegenerated) tpl.name = '__範本暫存__';
    const L = locate(tpl);
    const maxCol = Math.max(tpl.columnCount, 7);
    const dateText = `製表日期：${today.getFullYear()}/${pad2(today.getMonth() + 1)}/${pad2(today.getDate())}`;

    for (const plan of [...plans].sort((a, b) => (a.ym < b.ym ? -1 : 1))) {
      const old = wb.getWorksheet(plan.sheetName);
      if (old && old !== tpl) wb.removeWorksheet(old.id);
      const ws = wb.addWorksheet(plan.sheetName, {
        pageSetup: clone(tpl.pageSetup), views: clone(tpl.views), properties: clone(tpl.properties),
      });
      if (ws.pageSetup) delete ws.pageSetup.printArea;
      for (let c = 1; c <= tpl.columnCount; c += 1) {
        const tc = tpl.getColumn(c);
        if (tc.width) ws.getColumn(c).width = tc.width;
        if (tc.hidden) ws.getColumn(c).hidden = true;
      }
      ws.getColumn(8).width = Math.max(ws.getColumn(8).width || 0, 26);

      const nMain = Math.max(1, plan.main.length);
      const nOther = Math.max(1, plan.other.length);
      const mainFirst = L.mainHead + 1;
      const off2 = (mainFirst + nMain) - L.mainSub;                   // 主治小計之後的位移
      const otherFirst = L.otherHead + 1 + off2;
      const off3 = (otherFirst + nOther) - L.otherSub;                // 其他小計之後的位移
      const mapRow = (r) => (r <= L.mainHead ? r : r >= L.otherSub ? r + off3 : r >= L.mainSub ? r + off2 : r);
      const mapFormula = (f) => f.replace(/(\$?[A-Z]{1,3}\$?)(\d+)/g, (m, col, row) => `${col}${mapRow(Number(row))}`);

      // ① 標題～主治表頭（啟動醫師區照抄，維持空白）
      for (let r = 1; r <= L.mainHead; r += 1) copyRow(tpl.getRow(r), ws.getRow(r), maxCol, mapFormula);
      if (L.startTitle && L.startTotal) {
        for (let r = L.startTitle + 2; r < L.startTotal; r += 1) for (let c = 1; c <= 6; c += 1) ws.getRow(r).getCell(c).value = null;
      }
      // ② 主治小計～其他表頭、③ 其他小計～最後
      for (let r = L.mainSub; r <= L.otherHead; r += 1) copyRow(tpl.getRow(r), ws.getRow(r + off2), maxCol, mapFormula);
      for (let r = L.otherSub; r <= L.last; r += 1) copyRow(tpl.getRow(r), ws.getRow(r + off3), maxCol, mapFormula);

      // 名單列
      const fill = (list, first, n, styleRow, rate) => {
        const src = tpl.getRow(styleRow);
        for (let i = 0; i < n; i += 1) {
          const row = ws.getRow(first + i);
          copyRow(src, row, maxCol, (f) => f);
          const g = list[i];
          const rn = first + i;
          const vals = g ? [g.job, g.card, g.name, g.title, g.unit, g.count] : [null, null, null, null, null, null];
          vals.forEach((v, k) => { row.getCell(k + 1).value = v; });
          row.getCell(7).value = { formula: `F${rn}*${rate}`, result: g ? g.amount : 0 };
          row.getCell(8).value = g && g.notes.length ? g.notes.join('、') : null;
          if (g && g.red) {
            row.getCell(8).style = { font: { ...((clone(row.getCell(1).style) || {}).font || {}), color: { argb: 'FFFF0000' } } };
            for (let c = 1; c <= 7; c += 1) {
              const cell = row.getCell(c);
              const style = clone(cell.style) || {};
              style.font = { ...(style.font || {}), color: { argb: 'FFFF0000' } };
              cell.style = style;
            }
          }
        }
      };
      // 表頭加「備註」欄（樣式同 G 欄表頭）
      [L.mainHead, L.otherHead + off2].forEach((r) => {
        const hc = ws.getRow(r).getCell(8);
        hc.value = '備註';
        hc.style = clone(ws.getRow(r).getCell(7).style) || {};
      });
      fill(plan.main, mainFirst, nMain, L.mainHead + 1, 300);
      fill(plan.other, otherFirst, nOther, L.otherHead + 1, 100);

      // 小計公式（區間依人數重設）與計算結果
      const mainSubRow = ws.getRow(L.mainSub + off2);
      const otherSubRow = ws.getRow(L.otherSub + off3);
      const mainCount = plan.main.reduce((a, g) => a + g.count, 0);
      const otherCount = plan.other.reduce((a, g) => a + g.count, 0);
      mainSubRow.getCell(6).value = { formula: `SUM(F${mainFirst}:F${mainFirst + nMain - 1})`, result: mainCount };
      otherSubRow.getCell(6).value = { formula: `SUM(F${otherFirst}:F${otherFirst + nOther - 1})`, result: otherCount };
      const setResult = (cell, result) => { if (cell.value && typeof cell.value === 'object' && cell.value.formula) cell.value = { formula: cell.value.formula, result }; };
      setResult(mainSubRow.getCell(7), mainCount * 300);
      setResult(otherSubRow.getCell(7), otherCount * 100);

      // 標題、月份、總計、製表日期
      const [y, m] = plan.ym.split('-').map(Number);
      const last = L.last + off3;
      for (let r = 1; r <= last; r += 1) {
        const row = ws.getRow(r);
        for (let c = 1; c <= maxCol; c += 1) {
          const cell = row.getCell(c);
          const t = typeof cell.value === 'string' ? cell.value : '';
          if (!t) {
            if (cell.value && typeof cell.value === 'object' && cell.value.formula && /^G\d+\+G\d+\+G\d+$/.test(cell.value.formula)) cell.value = { formula: cell.value.formula, result: plan.total };
            continue;
          }
          if (/全人會議人員出席會議數/.test(t)) cell.value = t.replace(/\d{4}年\d{1,2}月/, `${y}年${m}月`);
          else if (/^\d{0,2}月份$/.test(t.trim())) cell.value = `${m}月份`;
          else if (t.startsWith('製表日期')) cell.value = dateText;
        }
      }

      // 合併儲存格
      for (const range of tpl.model.merges || []) {
        const mm = range.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
        if (!mm) continue;
        const r1 = Number(mm[2]); const r2 = Number(mm[4]);
        if ((r1 > L.mainHead && r1 < L.mainSub) || (r1 > L.otherHead && r1 < L.otherSub)) continue;   // 名單區不合併
        try { ws.mergeCells(`${mm[1]}${mapRow(r1)}:${mm[3]}${mapRow(r2)}`); } catch (e) { /* 重疊略過 */ }
      }
    }

    if (tplRegenerated) wb.removeWorksheet(tpl.id);

    // 工作表順序：月份工作表依名稱排在一起；原本排在第一張月份工作表前面的其他工作表留在前面，其餘（如「範例」）放後面
    const all = [...wb.worksheets].sort((a, b) => a.orderNo - b.orderNo);
    const monthsSorted = all.filter(isMonth).sort((a, b) => (a.name < b.name ? -1 : 1));
    const others = all.filter((ws) => !isMonth(ws));
    const before = others.filter((ws) => origBefore.has(ws.name));
    const after = others.filter((ws) => !before.includes(ws));
    [...before, ...monthsSorted, ...after].forEach((ws, i) => { ws.orderNo = i; });
    return wb.xlsx.writeBuffer();
  }

  /**
   * 「出席人員計算」對照表（同人工範本格式），一個月一個活頁簿：
   *   出席人員：當月計算表原始各列 ＋ P 欄「身分別」；出席職類改成判斷用的實際職類（改過的格黃底）
   *   主治醫師+其他醫事人員：A–F 為篩出的主治／其他醫事人員各列；H–L 為不重複卡號清單、M 為 COUNTIFS、N 為身分別
   * header：計算表表頭（parseRaw 回傳的 records.header）
   */
  async function buildAttendanceWorkbook(ExcelJS, header, plan) {
    const wb = new ExcelJS.Workbook();
    const font = { name: '微軟正黑體', size: 11 };
    const red = { ...font, color: { argb: 'FFFF0000' } };
    const yellow = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF59D' } };
    const fixDate = (v) => {
      if (!(v instanceof Date)) return v;
      const t = new Date(v.getTime() + 12 * 3600000);   // 讀檔可能差幾秒：取最接近的日期，以 UTC 寫入避免時區差一天
      return new Date(Date.UTC(t.getFullYear(), t.getMonth(), t.getDate()));
    };
    const styleAll = (ws) => ws.eachRow({ includeEmpty: false }, (row) => row.eachCell({ includeEmpty: false }, (c) => { if (!c.font || !c.font.color) c.font = font; }));

    // ① 出席人員
    const nCols = Math.max(header.length, 15);
    const ws1 = wb.addWorksheet('出席人員', { views: [{ state: 'frozen', ySplit: 1 }] });
    const head = header.slice(0, nCols);
    head[nCols] = '身分別';
    head[nCols + 1] = '備註';
    ws1.addRow(head);
    ws1.getRow(1).alignment = { wrapText: true, vertical: 'middle' };
    const jobCol = plan.rows.length ? plan.rows[0].idx.job + 1 : 11;
    for (const r of plan.rows) {
      const vals = r.cells.slice(0, nCols).map(fixDate);
      while (vals.length < nCols) vals.push(null);
      vals[jobCol - 1] = r.fixedJob || vals[jobCol - 1];
      const row = ws1.addRow([...vals, r.kind, r.notes.join('、') || null]);
      if (r.notes.length) for (let c = 1; c <= nCols + 2; c += 1) row.getCell(c).font = red;
      if (r.fixedJob && r.fixedJob !== r.job) row.getCell(jobCol).fill = yellow;
      [1, 5].forEach((c) => { if (row.getCell(c).value instanceof Date) row.getCell(c).numFmt = 'yyyy/mm/dd'; });
    }
    ws1.autoFilter = { from: { row: 1, column: 1 }, to: { row: Math.max(1, plan.rows.length + 1), column: nCols + 2 } };
    [14.4, 15.9, 10.3, 12, 14.4, 9.4, 9, 9.7, 9.6, 6, 15.7, 9.4, 9, 21.9, 20, 12, 24].forEach((w, i) => { ws1.getColumn(i + 1).width = w; });

    // ② 主治醫師+其他醫事人員
    const ws2 = wb.addWorksheet('主治醫師+其他醫事人員');
    const ix = plan.rows.length ? plan.rows[0].idx : null;
    const h = (k, d) => (ix ? header[ix[k]] : d);
    const sub = [h('job', '出席職類'), h('card', '出席卡號'), h('name', '出席人員'), h('title', '職稱'), h('unit', '單位')];
    const left = plan.rows.filter((r) => r.kind === KIND.MAIN || r.kind === KIND.OTHER);
    const right = [...plan.main.map((g) => ({ ...g, kind: KIND.MAIN })), ...plan.other.map((g) => ({ ...g, kind: KIND.OTHER }))];
    ws2.addRow([...sub, '身分別', null, ...sub, null, '身分別', '備註']);
    ws2.getRow(1).alignment = { wrapText: true, vertical: 'middle' };
    const n = Math.max(left.length, right.length);
    for (let i = 0; i < n; i += 1) {
      const rn = i + 2;
      const l = left[i];
      const g = right[i];
      const row = ws2.getRow(rn);
      if (l) [l.fixedJob, l.card, l.name, l.title, l.unit, l.kind].forEach((v, k) => { row.getCell(k + 1).value = v; });
      if (g) {
        [g.job, g.card, g.name, g.title, g.unit].forEach((v, k) => { row.getCell(k + 8).value = v; });
        row.getCell(13).value = { formula: `COUNTIFS(B:B,I${rn},F:F,N${rn})`, result: g.count };
        row.getCell(14).value = g.kind;
        row.getCell(15).value = g.notes.join('、') || null;
        if (g.red) for (let c = 8; c <= 15; c += 1) row.getCell(c).font = red;
      }
    }
    [10, 9.6, 10, 16, 16, 13, 3, 10, 9.6, 10, 16, 16, 8, 13, 24].forEach((w, i) => { ws2.getColumn(i + 1).width = w; });
    styleAll(ws1); styleAll(ws2);
    return wb.xlsx.writeBuffer();
  }

  return { KIND, PAY, buildAttendanceWorkbook, isNewStaffHeader, isStudentHeader, parseNewStaff, parseStudents, studentInMonth, isRawHeader, isRosterHeader, isSummarySheet, parseRaw, parseRoster, classify, fixJob, months, planMonth, locate, buildWorkbook };
});
