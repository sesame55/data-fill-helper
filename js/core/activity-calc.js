/*
 * 教學活動查核：教育訓練管理系統「課程資料」→「每月查核教育訓練管理系統晨會等教學活動」統整表
 *
 * 判斷規則（以 115 年 1～9 月人工查核結果驗證，2026-12-30 更新）：
 *  1.晨會         類別名稱含「晨會」或課名含「晨會」
 *  2.臨床研討會   類別 M002/M003/M004/M005/M006/MC01/MC02/MC04、牙科/中醫對應類別、R001，
 *                 或課名含 研討/專題/期刊/journal/grand round；課名只有「討論會」→ 待確認
 *  3.併發症及死亡 類別 M007，或課名含 併發症/死亡/M&M
 *  4.教學門診     類別名稱含「教學門診」或課名含 門診教學/教學門診；
 *                 內科部代登的「AIR/CM/CV/GI/GM/HEMA/INF/META/NEPH/NEURO教學門診」、
 *                 外科部代登的「CRS/CS/CVS/GS/GU/NS/PEDS/PS-72診教學門診」歸回各科
 *  5.住診教學     類別名稱含「住診教學」或課名含「住診」（傳醫科：會診＝住診）
 *  6.跨領域會議   類別 TC*／名稱含跨領域、跨職類，或課名含 聯合/多專科/跨領域/團隊；
 *                 課名只有「跨科/combined/MDT」→ 待確認
 *  「急診部」一律拆成「外傷醫學科」「急診醫學科」兩列（1、2 月的舊分頁原本只有一列）。
 *
 * 填表：以基礎範本工作表（預設統整表最早的一張，即 1 月）的版面複製各月「115查N月」，
 *  - 科別列、登錄人／教學主治／部主任、備註一律用統整表最新的分頁；登錄人再以課程資料最新月份的
 *    主要登錄者更新（原登錄人曾是主要登錄者、現已幾乎沒有登錄，且新登錄者佔 2/3 以上才換，否則只提醒）。
 *  - C～H 欄原本是 V／X／?… 的格子重新判斷；「－」、文字備註沿用該月分頁。
 *  - 「(該部科無此項)」＝無需登錄：照抄；其他月份標過無此項的格子，沒有登錄時也填無此項、不算未完成。
 *    曾經由無此項改填 V 的（口醫部 M&M）：有登錄 → V，沒有 → 無此項。
 *  - 「X(有…才…)」這類有條件的格子：系統有資料 → V，沒有 → 保留原文字。
 *  - 系統有 → V；沒有 → 紅字 X；只有疑似 → 黃底「?待確認」。
 *  - 該月分頁原本填 V、但課程資料查無登錄 → 黃底「?待確認」，不直接改成 X。
 *  - 該科當月相關登錄 ≤ 3 筆（疑似尚未補登）時，X 改為黃底「X（本月系統僅 N 筆…請確認）」；
 *    平常每月就很少登錄的單位（各月中位數 ≤ 3 筆）不加註。
 *  - I 欄「本月有未完成的」：有 X → 紅字 V（A 欄填單位代碼）；只有待確認 → ?；否則空白。
 *  - 範本有篩選（I 欄非空白才顯示），新工作表依新的 I 欄重設隱藏列。
 *  - 最後附一張「未完成彙總」：各月有 X 的科別，欄位同各月分頁、最前面加「月份」，可直接篩選排序；每次下載都重新整理。
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.ActivityCalc = factory();
})(typeof self !== 'undefined' ? self : this, () => {
  const COLS = ['C', 'D', 'E', 'F', 'G', 'H'];       // 1～6 項
  const ITEM_LABEL = ['晨會', '臨床研討會/專題討論會', '併發症及死亡病例討論會', '教學門診', '住診教學', '跨領域會議'];
  const LOW_COUNT = 3;

  // 統整表科別名稱 → 系統主辦單位
  const UNIT_ALIAS = {
    口醫部: '口腔醫學部', 新陳代謝科: '內分泌新陳代謝科', 耳鼻喉部: '耳鼻喉頭頸部', 兒醫部: '兒童醫學部',
    放腫部: '放射腫瘤部', 整形外科: '重建整形外科', 家醫部: '家庭醫學部', 病檢部: '病理科',
    高齡: '高齡醫學中心', 復健部: '復健醫學部', 傳醫科: '傳統醫學科', 免疫風濕科: '過敏免疫風濕科',
  };
  // 內科部代登教學門診：課名前綴 → 科
  const IM_PREFIX = {
    AIR: '過敏免疫風濕科', CM: '胸腔內科', CV: '心臟內科', GI: '胃腸科', GM: '一般內科', HEMA: '血液腫瘤科',
    INF: '感染科', META: '內分泌新陳代謝科', NEPH: '腎臟科', NEURO: '神經內科',
  };
  // 外科部代登教學門診（課名如「CRS-72診教學門診【外科部】」）
  const SURG_PREFIX = {
    CRS: '大腸直腸外科', CS: '胸腔外科', CVS: '心臟血管外科', GS: '一般外科', GU: '泌尿外科',
    NS: '神經外科', PEDS: '兒童外科', PS: '重建整形外科',
  };
  const PROXY_PREFIX = { 內科部: IM_PREFIX, 外科部: SURG_PREFIX };
  // 舊分頁的一列 → 現在的多列
  const SPLIT_ROWS = { 急診部: ['外傷醫學科', '急診醫學科'] };
  const OLD_LABEL = Object.fromEntries(Object.entries(SPLIT_ROWS).flatMap(([old, l]) => l.map((n) => [n, old])));
  const CAT2 = new Set(['M002', 'M003', 'M004', 'M005', 'M006', 'MC01', 'MC02', 'MC04',
    'D002', 'D004', 'D005', 'D006', 'TM02', 'TM05', 'TM06', 'TMC2', 'R001']);

  const str = (v) => (v === null || v === undefined ? '' : String(v).trim());
  const norm = (v) => str(v).normalize('NFKC');   // 全形 Ｖ、Ｘ 視同半形
  const pad = (n) => String(n).padStart(2, '0');
  const rocYear = (ym) => Number(ym.slice(0, 4)) - 1911;
  const monthNum = (ym) => Number(ym.slice(5, 7));

  /** 日期 → 'YYYY-MM-DD'（Date 物件、Excel 序號、'2026-01-02'、'2026/1/2' 皆可） */
  function isoDate(v) {
    if (v instanceof Date) {
      const d = new Date(v.getTime() + 12 * 3600 * 1000);   // 避免時區造成跨日
      return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
    }
    if (typeof v === 'number' && v > 20000 && v < 80000) {
      const d = new Date(Date.UTC(1899, 11, 30) + v * 86400000);
      return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
    }
    const m = str(v).match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
    return m ? `${m[1]}-${pad(m[2])}-${pad(m[3])}` : '';
  }

  /** 是否為課程資料的表頭 */
  function isCourseHeader(row) {
    const h = (row || []).map(str);
    return h.includes('主辦單位') && h.includes('課程類別編號') && h.includes('開課日期');
  }

  /** 課程資料（二維陣列，第一列為表頭）→ records */
  function parseCourses(aoa) {
    const h = aoa[0].map(str);
    const idx = (name) => h.indexOf(name);
    const c = {
      id: idx('課程代號'), unit: idx('主辦單位'), title: idx('課程名稱'), code: idx('課程類別編號'),
      catName: idx('課程類別名稱'), date: idx('開課日期'), reg: idx('開課人員登錄日期'), by: idx('開課人員姓名'),
    };
    const records = [];
    for (let i = 1; i < aoa.length; i += 1) {
      const r = aoa[i];
      if (!r) continue;
      const date = isoDate(r[c.date]);
      const unit = str(r[c.unit]);
      if (!date || !unit) continue;
      records.push({
        id: str(r[c.id]), unit, title: str(r[c.title]), code: str(r[c.code]).toUpperCase(),
        catName: str(r[c.catName]), date, ym: date.slice(0, 7), reg: str(r[c.reg]), by: str(r[c.by]),
      });
    }
    return records;
  }

  /** 一筆課程屬於哪幾項：{ 1: 'sure' | 'weak', ... } */
  function classify(r) {
    const { unit, code, catName: name, title: t } = r;
    const tl = t.toLowerCase();
    const o = {};
    const put = (k, lv) => { if (o[k] !== 'sure') o[k] = lv; };
    if (/晨會/.test(name) || /晨會/.test(t)) put(1, 'sure');
    if (CAT2.has(code) || /研討|專題|期刊|journal|grand round/.test(tl)) put(2, 'sure');
    else if (/討論會|case conference/.test(tl)) put(2, 'weak');
    if (code === 'M007' || /併發症|死亡|m ?& ?m|mortality/.test(tl)) put(3, 'sure');
    if (/教學門診/.test(name) || /門診教學|教學門診/.test(t)) put(4, 'sure');
    if (/住診教學/.test(name) || /住診/.test(t)) put(5, 'sure');
    else if (unit === '傳統醫學科' && /會診/.test(t)) put(5, 'sure');
    if (code.startsWith('TC') || /跨領域|跨職類/.test(name) || /聯合|多專科|跨領域|團隊/.test(tl)) put(6, 'sure');
    else if (/跨科|combined|mdt/.test(tl)) put(6, 'weak');
    return o;
  }

  /** 依 (單位, 年月) 建索引；另記各單位代碼（課程代號第一段） */
  function buildIndex(records) {
    const map = new Map();
    const unitCode = {};
    const byCount = {};      // 單位 → 年月 → 登錄人 → 筆數（只算六項相關、由該單位自己登錄的）
    const get = (unit, ym) => {
      const key = `${unit}|${ym}`;
      if (!map.has(key)) map.set(key, { items: {}, related: new Set() });
      return map.get(key);
    };
    for (const r of records) {
      if (!unitCode[r.unit] && r.id) unitCode[r.unit] = r.id.split('_')[0];
      const relKey = r.id ? `${r.id}|${r.date}` : r;    // 同一堂課依職類拆成多列時只算一筆
      const proxy = PROXY_PREFIX[r.unit];
      if (proxy && /教學門診/.test(r.catName)) {
        const target = proxy[(norm(r.title).toUpperCase().match(/^[A-Z]+/) || [])[0]];
        if (target) {
          const e = get(target, r.ym);
          ((e.items[4] = e.items[4] || { sure: [], weak: [] }).sure).push(r);
          e.related.add(relKey);
          continue;
        }
      }
      const cls = classify(r);
      const keys = Object.keys(cls);
      if (!keys.length) continue;
      const e = get(r.unit, r.ym);
      keys.forEach((k) => { ((e.items[k] = e.items[k] || { sure: [], weak: [] })[cls[k]]).push(r); });
      e.related.add(relKey);
      if (r.by) {
        const m = ((byCount[r.unit] = byCount[r.unit] || {})[r.ym] = byCount[r.unit][r.ym] || {});
        m[r.by] = (m[r.by] || 0) + 1;
      }
    }
    const units = new Set(records.map((r) => r.unit));
    return { map, unitCode, byCount, units, months: [...new Set(records.map((r) => r.ym))].sort() };
  }

  /** 統整表科別 → 系統單位名稱（找不到回傳 ''） */
  function resolveUnit(name, units) {
    const n = str(name).replace(/\s/g, '');
    if (!n) return '';
    if (UNIT_ALIAS[n] && units.has(UNIT_ALIAS[n])) return UNIT_ALIAS[n];
    if (units.has(n)) return n;
    const cands = [...units].filter((u) => !/_/.test(u) && (u.includes(n) || n.includes(u)));
    return cands.length === 1 ? cands[0] : '';
  }

  const entryOf = (index, unit, ym) => (unit && index.map.get(`${unit}|${ym}`)) || { items: {}, related: new Set() };

  // ---------- 統整表 ----------
  const SHEET_RE = /^(\d{3})查(\d{1,2})月$/;
  /** 工作表名稱 → 'YYYY-MM'（不是月份查核表回傳 ''） */
  function sheetYm(name) {
    const m = str(name).match(SHEET_RE);
    return m ? `${Number(m[1]) + 1911}-${pad(m[2])}` : '';
  }
  const sheetNameFor = (ym) => `${rocYear(ym)}查${monthNum(ym)}月`;

  const isJudgeable = (v) => /^[VX?]/.test(norm(v));
  const isXNote = (v) => /^X\(/.test(norm(v)) && !/^X\(本月系統/.test(norm(v));
  const isCondNote = (v) => isXNote(v) && /才/.test(str(v));      // X(有…才…)：每個月都適用
  const isNoNeed = (v) => /無此項/.test(str(v));                 // (該部科無此項)＝無需登錄
  const CONTACT_COLS = ['K', 'L', 'M', 'N'];                    // 登錄人、教學主治、部主任、備註
  const TEXT_COLS = ['B', 'J', 'K', 'L', 'M', 'N'];

  /** 科別所在列（拆列後的新科別在舊分頁找不到時，對應到拆列前的那一列） */
  function rowOf(sheet, label) {
    let old = 0;
    for (let r = 4; r <= sheet.lastRow; r += 1) {
      const l = str(sheet.grid[r]?.B);
      if (l === label) return r;
      if (l && l === OLD_LABEL[label]) old = r;
    }
    return old;
  }

  /**
   * 歷月「(該部科無此項)」：'科別|欄' → { optional }
   * optional＝曾由無此項改填 V（例如口醫部 M&M：有辦才登錄）
   */
  function collectNoNeed(sheets) {
    const out = {};
    [...sheets].sort((a, b) => a.ym.localeCompare(b.ym)).forEach((s) => {
      for (let r = 4; r <= s.lastRow; r += 1) {
        const g = s.grid[r] || {};
        const labels = SPLIT_ROWS[str(g.B)] || [str(g.B)];
        labels.filter(Boolean).forEach((l) => COLS.forEach((c) => {
          const k = `${l}|${c}`;
          if (isNoNeed(g[c])) out[k] = out[k] || { optional: false };
          else if (out[k] && /^V/.test(norm(g[c]))) out[k].optional = true;
        }));
      }
    });
    return out;
  }

  const nameOnly = (k) => str(k).replace(/[(（][\d\s#-]*[)）]$/, '').trim();       // 去掉分機「姓名(1234)」
  const isPlainName = (k) => /^[^\s:：,，.、()（）]{2,4}$/.test(nameOnly(k));
  const isRareChar = (ch) => /[?？\uE000-\uF8FF\u3400-\u4DBF]/.test(ch) || ch.length > 1;   // 罕用字：匯出檔會變成 ?
  /** 欄位文字是否含這個姓名（罕用字視為相符） */
  function hasName(text, name) {
    const t = [...text]; const n = [...name];
    for (let i = 0; n.length && i + n.length <= t.length; i += 1) {
      if (n.every((ch, j) => ch === t[i + j] || isRareChar(ch) || isRareChar(t[i + j]))) return true;
    }
    return false;
  }
  /**
   * 登錄人欄 vs 課程資料最新月份的主要登錄者
   * 換人的條件：原登錄人曾是主要登錄者、最新月份幾乎沒有登錄（≤ 10%），且新登錄者佔 2/3 以上。
   * @param known 統整表歷月出現過的登錄人（沿用以前的寫法；匯出檔的罕用字會變成 ?）
   * @returns null（不用改）或 { status: 'updated' | 'check', name }
   */
  function newerRegistrar(index, unit, current, known) {
    const per = index.byCount[unit] || {};
    const total = (m) => Object.values(per[m]).reduce((a, b) => a + b, 0);
    const share = (m) => Object.entries(per[m]).filter(([n]) => hasName(current, n)).reduce((a, [, c]) => a + c, 0) / total(m);
    const ym = Object.keys(per).sort().reverse().find((m) => total(m) > LOW_COUNT);
    if (!ym || share(ym) > 0.1) return null;
    let [name, count] = Object.entries(per[ym]).sort((a, b) => b[1] - a[1])[0];
    // 統整表以前寫過這個人 → 沿用當時的寫法（含罕用字、分機）
    const before = [...known].filter((k) => [...nameOnly(k)].length === [...name].length && hasName(k, name));
    if (before.length === 1) [name] = before;
    const handover = !current || (isPlainName(current) && Object.keys(per).some((m) => share(m) >= 0.5));
    const sure = handover && count / total(ym) >= 2 / 3 && (before.length === 1 || !/[?？]/.test(name));
    return { status: sure ? 'updated' : 'check', name };
  }

  /**
   * 基礎範本的版面 ＋ 最新分頁的科別列與聯絡人 ＋ 該月分頁的判斷格 → 該月實際要用的內容
   * @returns { grid, base, own, lastRow, layout: [{ row, src }], registrars }  base＝範本對應列的值
   */
  function effectiveSheet(tpl, sheets, ym, index) {
    const latest = [...sheets].sort((a, b) => a.ym.localeCompare(b.ym)).pop() || tpl;
    const own = sheets.find((s) => s.ym === ym);
    const known = new Set(sheets.flatMap((s) => Object.values(s.grid).map((g) => str(g.K))).filter(isPlainName));
    const grid = {}; const base = {}; const layout = []; const registrars = [];
    for (let r = 1; r <= 3; r += 1) { grid[r] = latest.grid[r] || {}; base[r] = tpl.grid[r] || {}; }
    let row = 3; let prev = 4;
    for (let r = 4; r <= latest.lastRow; r += 1) {
      const g0 = latest.grid[r] || {};
      (SPLIT_ROWS[str(g0.B)] || [str(g0.B)]).forEach((label) => {
        row += 1;
        const g = { ...g0, B: label };
        const src = (label && rowOf(tpl, label)) || prev;      // 範本沒有的科別：沿用上一列的格式
        prev = src;
        const from = own && label && own.grid[rowOf(own, label)];
        if (from) ['I', ...COLS].forEach((c) => { g[c] = from[c]; });
        COLS.forEach((c) => { if (!str(g[c]) && isJudgeable(tpl.grid[src]?.[c])) g[c] = tpl.grid[src][c]; });
        const unit = label && COLS.some((c) => isJudgeable(g[c])) ? resolveUnit(label, index.units) : '';
        const reg = unit && newerRegistrar(index, unit, str(g.K), known);
        if (reg) { registrars.push({ label, ...reg }); if (reg.status === 'updated') g.K = reg.name; }
        grid[row] = g; base[row] = tpl.grid[src] || {};
        layout.push({ row, src });
      });
    }
    return { grid, base, own: !!own, lastRow: row, layout, registrars };
  }

  /** 平常每月就很少登錄（各月中位數 ≤ LOW_COUNT）；資料不足 3 個月時無法判斷，回傳 null */
  function isRareUnit(index, unit) {
    if (index.months.length < 3) return null;
    const n = index.months.map((m) => entryOf(index, unit, m).related.size).sort((a, b) => a - b);
    return n[Math.floor((n.length - 1) / 2)] <= LOW_COUNT;
  }

  /**
   * tpl: 基礎範本工作表；sheets: 統整表所有月份工作表（readSummarySheets 的結果）
   * condNotes: { '科別|欄': 'X(有…才…)' } 歷月的條件式文字
   * @returns { sheetName, ym, writes[], hidden: {row: bool}, layout[], rows[], unmatched[], own, changed, registrars[] }
   */
  function planMonth({ tpl, sheets, ym, index, condNotes = {} }) {
    const { grid, base, own, lastRow, layout, registrars } = effectiveSheet(tpl, sheets, ym, index);   // own＝統整表已有這個月
    const noNeed = collectNoNeed(sheets);
    let changed = 0;
    const writes = [];
    const hidden = {};
    const rows = [];
    const unmatched = [];
    for (let r = 4; r <= lastRow; r += 1) {
      const g = grid[r] || {};
      const label = str(g.B);
      const b0 = base[r];
      TEXT_COLS.forEach((c) => { if (str(g[c]) !== str(b0[c])) writes.push({ row: r, col: c, value: str(g[c]), kind: 'text' }); });
      const judgeCols = COLS.filter((c) => isJudgeable(g[c]));
      const keepCell = (c) => { if (str(g[c]) !== str(b0[c])) writes.push({ row: r, col: c, value: str(g[c]), kind: 'cond' }); };
      if (!label || !judgeCols.length) { COLS.forEach(keepCell); hidden[r] = !str(g.I); continue; }
      const unit = resolveUnit(label, index.units);
      const e = entryOf(index, unit, ym);
      const nrel = e.related.size;
      const rare = isRareUnit(index, unit);
      const chronic = rare === null ? COLS.every((c) => /^X/.test(norm(g[c]))) : rare;
      if (!unit) unmatched.push(label);
      let anyX = false; let anyQ = false;
      const out = { row: r, label, unit, nrel, cells: {}, contact: CONTACT_COLS.map((c) => str(g[c])) };
      COLS.forEach((col, i) => {
        const tv = str(g[col]);
        const nn = noNeed[`${label}|${col}`];
        if (!isJudgeable(tv) && !(isNoNeed(tv) && nn?.optional && e.items[i + 1]?.sure.length)) { out.cells[col] = { value: tv, kind: 'keep' }; keepCell(col); return; }
        const it = e.items[i + 1] || { sure: [], weak: [] };
        // 「X(與GM合開)」這類單月註記只在該月有效；「X(有…才…)」每個月都適用
        const cond = isCondNote(tv) || (own && isXNote(tv)) ? tv : (condNotes[`${label}|${col}`] || '');
        let cell;
        if (it.sure.length) cell = { value: 'V', kind: 'V', n: it.sure.length };
        else if (!unit) { cell = { value: '?待確認：系統找不到此科別，請人工查核', kind: 'flag' }; anyQ = true; }
        else if (nn) cell = { value: '(該部科無此項)', kind: 'cond' };
        else if (it.weak.length) {
          const ex = [...new Set(it.weak.map((x) => x.title))].sort().join('、').slice(0, 80);
          cell = { value: `?待確認：僅課名疑似符合（${ex}）`, kind: 'flag', titles: it.weak.map((x) => x.title) };
          anyQ = true;
        } else if (own && (/^V/.test(norm(tv)) || /原表填V/.test(norm(tv)))) {
          cell = { value: '?待確認：原表填V，但課程資料查無對應登錄', kind: 'flag' };
          anyQ = true;
        } else if (cond) cell = { value: cond, kind: 'cond' };
        else if (nrel <= LOW_COUNT && !chronic) {
          cell = { value: `X（本月系統僅${nrel}筆相關登錄，可能尚未補登，請確認）`, kind: 'xflag' };
          anyX = true;
        } else { cell = { value: 'X', kind: 'X' }; anyX = true; }
        if (own) {
          cell.prev = norm(tv);
          cell.changed = cell.prev[0] !== norm(cell.value)[0];
          if (cell.changed) changed += 1;
        }
        out.cells[col] = cell;
        if (cell.kind === 'cond' && cell.value === str(b0[col])) return;    // 與範本相同，連格式一起保留
        writes.push({ row: r, col, value: cell.value, kind: cell.kind });
      });
      const code = index.unitCode[unit] || '';
      if (anyX) {
        out.I = 'V';
        writes.push({ row: r, col: 'I', value: 'V', kind: 'Ion' });
        writes.push({ row: r, col: 'A', value: /^\d+$/.test(code) ? Number(code) : code, kind: code ? 'num' : 'clear' });
      } else if (anyQ) {
        out.I = '?';
        writes.push({ row: r, col: 'I', value: '?', kind: 'Iq' });
        writes.push({ row: r, col: 'A', value: '', kind: 'clear' });
      } else {
        out.I = '';
        writes.push({ row: r, col: 'I', value: '', kind: 'Ioff' });
        writes.push({ row: r, col: 'A', value: '', kind: 'clear' });
      }
      hidden[r] = !out.I;
      rows.push(out);
    }
    for (let r = 1; r <= 3; r += 1) {        // 表頭（內／外科部窗口等）以該月分頁為準；C1 另外換月份
      new Set([...Object.keys(grid[r]), ...Object.keys(base[r])]).forEach((c) => {
        if (r === 1 && c === 'C') return;
        if (str(grid[r][c]) !== str(base[r][c])) writes.push({ row: r, col: c, value: str(grid[r][c]), kind: 'text' });
      });
    }
    const h1 = str(grid[1]?.C);
    if (h1) writes.push({ row: 1, col: 'C', value: /\d+月/.test(h1) ? h1.replace(/\d+月/, `${monthNum(ym)}月`) : h1, kind: 'header' });
    return { ym, sheetName: sheetNameFor(ym), writes, hidden, layout, rows, unmatched, own, changed, registrars };
  }

  /** SheetJS 活頁簿 → 月份查核工作表 [{ name, ym, grid, lastRow }]（依年月排序） */
  function readSummarySheets(wb, XLSX) {
    const out = [];
    wb.SheetNames.forEach((name) => {
      const ym = sheetYm(name);
      if (!ym) return;
      const ws = wb.Sheets[name];
      const grid = {};
      let lastRow = 0;
      Object.keys(ws).forEach((ref) => {
        if (ref[0] === '!') return;
        const a = XLSX.utils.decode_cell(ref);
        const v = ws[ref].v;
        if (v === undefined || v === null || v === '') return;
        const col = XLSX.utils.encode_col(a.c);
        (grid[a.r + 1] = grid[a.r + 1] || {})[col] = v;
        if (a.r + 1 > lastRow) lastRow = a.r + 1;
      });
      out.push({ name, ym, grid, lastRow });
    });
    return out.sort((a, b) => a.ym.localeCompare(b.ym));
  }

  /** 從所有月份工作表收集「X(有…才…)」條件文字（新的覆蓋舊的） */
  function collectCondNotes(sheets) {
    const notes = {};
    [...sheets].sort((a, b) => a.ym.localeCompare(b.ym)).forEach((s) => {
      for (let r = 4; r <= s.lastRow; r += 1) {
        const g = s.grid[r] || {};
        const label = str(g.B);
        if (!label) continue;
        COLS.forEach((c) => { if (isCondNote(g[c])) notes[`${label}|${c}`] = str(g[c]); });
      }
    });
    return notes;
  }

  // ---------- 未完成彙總 ----------
  const SUMMARY_SHEET = '未完成彙總';
  /**
   * 各月有 X 的科別。這次重算的月份取 plans，其餘取統整表現有內容。
   * 「X(有…才…)」等有條件的註記不算未完成，與 I 欄「本月有未完成的」一致。
   * @returns [{ ym, rows: [{ label, cells: [六個項目的值], contact: [登錄人, 教學主治, 部主任, 備註] }] }]
   */
  function summarize(plans, sheets) {
    const pick = (label, cells, contact) => (cells.some((v) => /^X/.test(norm(v)) && !isXNote(v)) ? { label, cells: cells.map(str), contact } : null);
    const months = new Map();
    sheets.forEach((s) => {
      const rows = [];
      for (let r = 4; r <= s.lastRow; r += 1) {
        const g = s.grid[r] || {};
        if (str(g.B)) rows.push(pick(str(g.B), COLS.map((c) => g[c]), CONTACT_COLS.map((c) => str(g[c]))));
      }
      months.set(s.ym, rows);
    });
    plans.forEach((p) => months.set(p.ym, p.rows.map((r) => pick(r.label, COLS.map((c) => r.cells[c].value), r.contact))));
    return [...months].sort((a, b) => a[0].localeCompare(b[0])).map(([ym, rows]) => ({ ym, rows: rows.filter(Boolean) }));
  }

  const xmlEsc = (v) => str(v).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  /**
   * 彙總分頁的 XML：一列一筆、沒有合併儲存格，第 2 列是表頭（含篩選鈕）。
   * 判斷格只留 X／?待確認 等短字（說明在各月分頁），篩選「X」才不會漏；月份存數字，才會排成 1、2…12 月。
   * head＝13 欄表頭文字；st＝樣式索引 { title, head: [13 欄], month, center, left, v, x, low, flag（以項目欄 C～H 為鍵）, unfinished }
   */
  function summaryXml(months, head, st) {
    const years = new Set(months.map((m) => rocYear(m.ym)));
    const items = [];
    months.forEach((m) => m.rows.forEach((x) => {
      const cells = x.cells.map((v, i) => {
        const n = norm(v); const c = COLS[i];
        if (/^\?/.test(n)) return ['?待確認', st.flag[c]];
        if (/^X/.test(n) && !isXNote(v)) return ['X', /本月系統/.test(n) ? st.low[c] : st.x[c]];
        return [v, st.v[c]];
      });
      items.push([[years.size > 1 ? rocYear(m.ym) * 100 + monthNum(m.ym) : monthNum(m.ym), st.month], [x.label, st.center], ...cells, ['V', st.unfinished],
        ...x.contact.map((v) => [v, st.left])]);
    }));
    // 欄寬依內容放大；所有列同高，排序後才不會有字被切掉
    const units = (t) => [...t].reduce((a, ch) => a + (ch.charCodeAt(0) < 256 ? 1 : 1.7), 1.5);
    const MIN = [8, 13, 10, 13, 14, 18, 12, 14, 11, 14, 11, 11, 20];
    const width = MIN.map((w, i) => Math.min(i === 12 ? 45 : 22, Math.max(w, ...items.map((r) => Math.max(...str(r[i][0]).split('\n').map(units))))));
    const lines = Math.max(1, ...items.map((r) => Math.max(...r.map(([v], i) => str(v).split('\n').reduce((a, t) => a + Math.ceil(units(t) / width[i]), 0)))));
    const col = (i) => String.fromCharCode(65 + i);
    const cell = (r, i, v, s) => (v === '' ? `<c r="${col(i)}${r}" s="${s}"/>`
      : typeof v === 'number' ? `<c r="${col(i)}${r}" s="${s}"><v>${v}</v></c>`
        : `<c r="${col(i)}${r}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${xmlEsc(v)}</t></is></c>`);
    const row = (r, ht, cells) => `<row r="${r}" ht="${ht}" customHeight="1">${cells.map(([v, s], i) => cell(r, i, v, s)).join('')}</row>`;
    const name = (m) => `${rocYear(m.ym)}年${monthNum(m.ym)}月`;
    const none = months.filter((m) => !m.rows.length).map(name);
    const title = `${months.length ? `${name(months[0])}～${name(months[months.length - 1])}　` : ''}有未完成（X）的科別`
      + `　※黃底 X＝該科當月相關登錄 ${LOW_COUNT} 筆以下，可能尚未補登；?待確認＝原因見該月分頁${none.length ? `　※沒有 X 的月份：${none.join('、')}` : ''}`;
    const last = items.length + 2;
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="${NS}"><sheetPr><tabColor rgb="FFFF0000"/><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:M${last}"/>`
      + '<sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane xSplit="2" ySplit="2" topLeftCell="C3" activePane="bottomRight" state="frozen"/><selection pane="topRight"/><selection pane="bottomLeft"/><selection pane="bottomRight" activeCell="C3" sqref="C3"/></sheetView></sheetViews>'
      + `<sheetFormatPr defaultRowHeight="16.5"/><cols>${width.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w.toFixed(1)}" customWidth="1"/>`).join('')}</cols>`
      + `<sheetData>${row(1, 24, [[title, st.title]])}${row(2, 60, head.map((t, i) => [t, st.head[i]]))}${items.map((x, i) => row(i + 3, Math.max(20, lines * 14 + 4), x)).join('')}</sheetData>`
      + `<autoFilter ref="A2:M${last}"/>`
      + '<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToHeight="0"/></worksheet>';
  }

  // ---------- 寫出 xlsx：複製範本工作表 XML（格式、註解、篩選、列印設定都保留） ----------
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const NS_PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
  const colNumber = (ref) => ref.replace(/\d+/g, '').split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
  const dirOf = (p) => p.slice(0, p.lastIndexOf('/') + 1);
  const resolvePath = (base, target) => {
    if (target.startsWith('/')) return target.slice(1);
    const parts = (dirOf(base) + target).split('/');
    const out = [];
    parts.forEach((p) => { if (p === '..') out.pop(); else if (p && p !== '.') out.push(p); });
    return out.join('/');
  };
  const relPath = (fromDir, to) => {   // 'xl/worksheets/' + 'xl/comments12.xml' → '../comments12.xml'
    const a = fromDir.split('/').filter(Boolean); const b = to.split('/');
    let i = 0;
    while (i < a.length && a[i] === b[i]) i += 1;
    return '../'.repeat(a.length - i) + b.slice(i).join('/');
  };

  /**
   * buffer: 原統整表 ArrayBuffer；templateName: 範本工作表名稱；plans: planMonth() 的結果（可為空，只更新彙總）
   * sheets: readSummarySheets() 的結果（彙總分頁需要沒有重算的月份）
   * deps: { JSZip, DOMParser, XMLSerializer }
   */
  async function buildWorkbook(buffer, templateName, plans, sheets, { JSZip, DOMParser, XMLSerializer }) {
    const zip = await JSZip.loadAsync(buffer);
    const parseStr = (s) => new DOMParser().parseFromString(s, 'application/xml');
    const parse = async (p) => parseStr(await zip.file(p).async('string'));
    const ser = (d) => new XMLSerializer().serializeToString(d);

    const wbDoc = await parse('xl/workbook.xml');
    const wbRels = await parse('xl/_rels/workbook.xml.rels');
    const ct = await parse('[Content_Types].xml');
    const styles = await parse('xl/styles.xml');

    const relEls = () => Array.from(wbRels.getElementsByTagNameNS(NS_PR, 'Relationship'));
    const sheetEls = () => Array.from(wbDoc.getElementsByTagNameNS(NS, 'sheet'));
    const rid = (s) => s.getAttributeNS(NS_R, 'id') || s.getAttribute('r:id');
    const sheetPathOf = (el) => {
      const rel = relEls().find((x) => x.getAttribute('Id') === rid(el));
      return rel ? resolvePath('xl/workbook.xml', rel.getAttribute('Target')) : '';
    };
    const tplEl = sheetEls().find((s) => s.getAttribute('name') === templateName);
    if (!tplEl) throw new Error(`找不到範本工作表「${templateName}」`);
    const tplPath = sheetPathOf(tplEl);
    const tplXml = await zip.file(tplPath).async('string');
    const tplRelsPath = `${dirOf(tplPath)}_rels/${tplPath.split('/').pop()}.rels`;
    const tplRelsXml = zip.file(tplRelsPath) ? await zip.file(tplRelsPath).async('string') : null;

    const overrides = () => Array.from(ct.getElementsByTagNameNS(NS_CT, 'Override'));
    const ctOf = (p) => overrides().find((o) => o.getAttribute('PartName') === `/${p}`)?.getAttribute('ContentType');
    const addOverride = (p, type) => {
      if (!type || ctOf(p)) return;
      const o = ct.createElementNS(NS_CT, 'Override');
      o.setAttribute('PartName', `/${p}`); o.setAttribute('ContentType', type);
      ct.documentElement.appendChild(o);
    };
    const removeOverride = (p) => overrides().filter((o) => o.getAttribute('PartName') === `/${p}`).forEach((o) => o.parentNode.removeChild(o));
    const uniquePath = (p) => {     // xl/comments9.xml → xl/comments10.xml …
      const m = p.match(/^(.*?)(\d*)(\.[^./]+)$/);
      let n = Number(m[2] || 1);
      let cand;
      do { n += 1; cand = `${m[1]}${n}${m[3]}`; } while (zip.file(cand));
      return cand;
    };

    // 範本的關聯檔（註解、列印設定…）先讀進記憶體：範本自己也可能被重新產生
    const tplParts = {};
    if (tplRelsXml) {
      for (const rel of Array.from(parseStr(tplRelsXml).getElementsByTagNameNS(NS_PR, 'Relationship'))) {
        if (rel.getAttribute('TargetMode') === 'External') continue;
        const src = resolvePath(tplPath, rel.getAttribute('Target'));
        if (zip.file(src)) tplParts[src] = { bytes: await zip.file(src).async('uint8array'), type: ctOf(src) };
      }
    }
    /** 移除工作表檔案與它專用的關聯檔 */
    const removeSheetFiles = async (p) => {
      const rp = `${dirOf(p)}_rels/${p.split('/').pop()}.rels`;
      if (zip.file(rp)) {
        for (const rel of Array.from((await parse(rp)).getElementsByTagNameNS(NS_PR, 'Relationship'))) {
          if (rel.getAttribute('TargetMode') === 'External') continue;
          const t = resolvePath(p, rel.getAttribute('Target'));
          if (/\/(comments|vmlDrawing|printerSettings)[^/]*$/.test(t)) { zip.remove(t); removeOverride(t); }
        }
        zip.remove(rp);
      }
      zip.remove(p); removeOverride(p);
    };

    // ---- 樣式變化（複製原樣式，改字色／底色），快取 ----
    const tag = (name) => styles.getElementsByTagNameNS(NS, name)[0];
    const styleCache = {};
    /** font／fill：色碼；null＝恢復預設（字色自動、底色用該欄原本的底色 baseFill） */
    const variant = (s, { font, fill }, baseFill) => {
      const key = `${s}|${font}|${fill}|${baseFill}`;
      if (styleCache[key] !== undefined) return styleCache[key];
      const cellXfs = tag('cellXfs'); const fonts = tag('fonts'); const fills = tag('fills');
      const xfs = Array.from(cellXfs.getElementsByTagNameNS(NS, 'xf'));
      const baseXf = xfs[Number(s || 0)] || xfs[0];
      const xf = baseXf.cloneNode(true);
      if (font !== undefined) {
        const fontList = Array.from(fonts.getElementsByTagNameNS(NS, 'font'));
        const f = (fontList[Number(baseXf.getAttribute('fontId') || 0)] || fontList[0]).cloneNode(true);
        Array.from(f.getElementsByTagNameNS(NS, 'color')).forEach((n) => f.removeChild(n));
        if (font) {
          const color = styles.createElementNS(NS, 'color'); color.setAttribute('rgb', font);
          const sz = f.getElementsByTagNameNS(NS, 'sz')[0];
          f.insertBefore(color, sz ? sz.nextSibling : f.firstChild);
        }
        fonts.appendChild(f); fonts.setAttribute('count', String(fontList.length + 1));
        xf.setAttribute('fontId', String(fontList.length)); xf.setAttribute('applyFont', '1');
      }
      if (fill !== undefined) {
        if (fill) {
          const fl = styles.createElementNS(NS, 'fill');
          const pf = styles.createElementNS(NS, 'patternFill'); pf.setAttribute('patternType', 'solid');
          const fg = styles.createElementNS(NS, 'fgColor'); fg.setAttribute('rgb', fill);
          const bg = styles.createElementNS(NS, 'bgColor'); bg.setAttribute('indexed', '64');
          pf.appendChild(fg); pf.appendChild(bg); fl.appendChild(pf); fills.appendChild(fl);
          const id = fills.getElementsByTagNameNS(NS, 'fill').length - 1;
          fills.setAttribute('count', String(id + 1));
          xf.setAttribute('fillId', String(id));
        } else xf.setAttribute('fillId', baseFill);
        xf.setAttribute('applyFill', '1');
      }
      cellXfs.appendChild(xf);
      cellXfs.setAttribute('count', String(xfs.length + 1));
      styleCache[key] = xfs.length;
      return xfs.length;
    };
    const RED = 'FFFF0000'; const YELLOW = 'FFFFFF00';
    const STYLE = {
      V: { font: null, fill: null }, X: { font: RED, fill: null }, xflag: { font: RED, fill: YELLOW },
      flag: { font: null, fill: YELLOW }, cond: { font: null, fill: null },
      Ion: { font: RED, fill: null }, Iq: { font: RED, fill: YELLOW }, Ioff: { font: RED, fill: null },
    };
    // 範本各欄原本的底色（取該欄最多的一種：跨領域欄粉紅、本月有未完成欄淺綠、其餘無底色）
    const colFill = {};
    {
      const xfs = Array.from(tag('cellXfs').getElementsByTagNameNS(NS, 'xf'));
      const count = {};
      Array.from(parseStr(tplXml).getElementsByTagNameNS(NS, 'c')).forEach((c) => {
        const m = c.getAttribute('r').match(/^([A-Z]+)(\d+)$/);
        if (Number(m[2]) < 4) return;
        const id = xfs[Number(c.getAttribute('s') || 0)]?.getAttribute('fillId') || '0';
        (count[m[1]] = count[m[1]] || {})[id] = (count[m[1]][id] || 0) + 1;
      });
      Object.entries(count).forEach(([col, m]) => { [[colFill[col]]] = Object.entries(m).sort((a, b) => b[1] - a[1]); });
    }

    // 取消其他工作表的「選取」（避免變成群組工作表）
    for (const el of sheetEls()) {
      const p = sheetPathOf(el);
      const x = p && zip.file(p) ? await zip.file(p).async('string') : '';
      if (/tabSelected="1"/.test(x)) zip.file(p, x.replace(/\s*tabSelected="1"/g, ''));
    }

    // 舊的彙總分頁先移除（最後重新產生並放在最後面）；localSheetId 是順序編號，要跟著重排
    const oldSummary = sheetEls().find((s) => s.getAttribute('name') === SUMMARY_SHEET);
    if (oldSummary) {
      const at = sheetEls().indexOf(oldSummary);
      Array.from(wbDoc.getElementsByTagNameNS(NS, 'definedName')).filter((d) => d.hasAttribute('localSheetId')).forEach((d) => {
        const n = Number(d.getAttribute('localSheetId'));
        if (n === at) d.parentNode.removeChild(d); else if (n > at) d.setAttribute('localSheetId', String(n - 1));
      });
      const p = sheetPathOf(oldSummary);
      const rel = relEls().find((x) => x.getAttribute('Id') === rid(oldSummary));
      if (p) await removeSheetFiles(p);
      if (rel) rel.parentNode.removeChild(rel);
      oldSummary.parentNode.removeChild(oldSummary);
    }

    const usedRids = new Set(relEls().map((r) => r.getAttribute('Id')));
    const newRid = () => { let n = 1; while (usedRids.has(`rId${n}`)) n += 1; usedRids.add(`rId${n}`); return `rId${n}`; };
    let maxSheetId = Math.max(0, ...sheetEls().map((s) => Number(s.getAttribute('sheetId') || 0)));
    const sheetsParent = wbDoc.getElementsByTagNameNS(NS, 'sheets')[0];
    const results = [];
    const addSheetRel = (path) => {
      const relId = newRid();
      const rel = wbRels.createElementNS(NS_PR, 'Relationship');
      rel.setAttribute('Id', relId);
      rel.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet');
      rel.setAttribute('Target', relPath('xl/', path));
      wbRels.documentElement.appendChild(rel);
      return relId;
    };
    const addSheetEl = (name, relId) => {
      const el = wbDoc.createElementNS(NS, 'sheet');
      el.setAttribute('name', name);
      maxSheetId += 1;
      el.setAttribute('sheetId', String(maxSheetId));
      el.setAttributeNS(NS_R, 'r:id', relId);
      sheetsParent.appendChild(el);
    };
    const setDefinedName = (name, sheetIndex, value, hidden) => {
      let dn = wbDoc.getElementsByTagNameNS(NS, 'definedNames')[0];
      if (!dn) {
        dn = wbDoc.createElementNS(NS, 'definedNames');
        wbDoc.documentElement.insertBefore(dn, sheetsParent.nextSibling);
      }
      let d = Array.from(dn.getElementsByTagNameNS(NS, 'definedName')).find((x) =>
        x.getAttribute('name') === name && x.getAttribute('localSheetId') === String(sheetIndex));
      if (!d) {
        d = wbDoc.createElementNS(NS, 'definedName');
        d.setAttribute('name', name); d.setAttribute('localSheetId', String(sheetIndex));
        if (hidden) d.setAttribute('hidden', '1');
        dn.appendChild(d);
      }
      while (d.firstChild) d.removeChild(d.firstChild);
      d.appendChild(wbDoc.createTextNode(value));
    };

    for (const plan of [...plans].sort((a, b) => a.ym.localeCompare(b.ym))) {
      // ① 新的工作表檔案（複製範本）與其關聯檔（註解、列印設定…）
      const path = uniquePath(tplPath);
      const doc = parseStr(tplXml.replace(/\s*tabSelected="1"/g, ''));
      if (tplRelsXml) {
        const rdoc = parseStr(tplRelsXml);
        for (const rel of Array.from(rdoc.getElementsByTagNameNS(NS_PR, 'Relationship'))) {
          if (rel.getAttribute('TargetMode') === 'External') continue;
          const src = resolvePath(tplPath, rel.getAttribute('Target'));
          if (!tplParts[src]) continue;
          const dst = uniquePath(src);
          zip.file(dst, tplParts[src].bytes);
          addOverride(dst, tplParts[src].type);
          rel.setAttribute('Target', relPath(dirOf(path), dst));
        }
        zip.file(`${dirOf(path)}_rels/${path.split('/').pop()}.rels`, ser(rdoc));
      }
      addOverride(path, ctOf(tplPath) || 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml');

      // ② 寫入儲存格
      const sheetData = doc.getElementsByTagNameNS(NS, 'sheetData')[0];
      const tplRows = Array.from(sheetData.getElementsByTagNameNS(NS, 'row'));
      const lastTpl = Math.max(...tplRows.map((r) => Number(r.getAttribute('r'))));
      const lastRow = plan.layout.length ? plan.layout[plan.layout.length - 1].row : lastTpl;
      if (lastRow !== lastTpl || plan.layout.some((l) => l.row !== l.src)) {
        // 該月科別列與範本不同（例如急診部拆成兩列）：依 layout 重排，格式取自範本對應列
        const byNum = new Map(tplRows.map((r) => [Number(r.getAttribute('r')), r]));
        const fresh = plan.layout.filter((l) => byNum.has(l.src)).map((l) => {
          const row = byNum.get(l.src).cloneNode(true);
          row.setAttribute('r', String(l.row));
          Array.from(row.getElementsByTagNameNS(NS, 'c')).forEach((c) => c.setAttribute('r', c.getAttribute('r').replace(/\d+/, String(l.row))));
          return row;
        });
        tplRows.filter((r) => Number(r.getAttribute('r')) >= 4).forEach((r) => sheetData.removeChild(r));
        fresh.forEach((r) => sheetData.appendChild(r));
        ['dimension', 'autoFilter'].forEach((n) => {
          const el = doc.getElementsByTagNameNS(NS, n)[0];
          if (el) el.setAttribute('ref', el.getAttribute('ref').replace(/\d+$/, String(lastRow)));
        });
      }
      const rowMap = new Map(Array.from(sheetData.getElementsByTagNameNS(NS, 'row')).map((r) => [Number(r.getAttribute('r')), r]));
      const cellAt = (rowNum, col) => {
        let row = rowMap.get(rowNum);
        if (!row) {
          row = doc.createElementNS(NS, 'row'); row.setAttribute('r', String(rowNum));
          const after = [...rowMap.keys()].filter((k) => k > rowNum).sort((a, b) => a - b)[0];
          sheetData.insertBefore(row, after ? rowMap.get(after) : null);
          rowMap.set(rowNum, row);
        }
        const ref = `${col}${rowNum}`;
        const cells = Array.from(row.getElementsByTagNameNS(NS, 'c'));
        let c = cells.find((x) => x.getAttribute('r') === ref);
        if (!c) {
          c = doc.createElementNS(NS, 'c'); c.setAttribute('r', ref);
          const next = cells.find((x) => colNumber(x.getAttribute('r')) > colNumber(col));
          row.insertBefore(c, next || null);
        }
        return c;
      };
      for (const w of plan.writes) {
        const c = cellAt(w.row, w.col);
        while (c.firstChild) c.removeChild(c.firstChild);
        c.removeAttribute('t');
        if (w.kind === 'num' && typeof w.value === 'number') {
          const v = doc.createElementNS(NS, 'v'); v.appendChild(doc.createTextNode(String(w.value))); c.appendChild(v);
        } else if (w.value !== '' && w.value !== null && w.value !== undefined) {
          c.setAttribute('t', 'inlineStr');
          const is = doc.createElementNS(NS, 'is'); const t = doc.createElementNS(NS, 't');
          t.setAttribute('xml:space', 'preserve');
          t.appendChild(doc.createTextNode(String(w.value))); is.appendChild(t); c.appendChild(is);
        }
        if (STYLE[w.kind]) c.setAttribute('s', String(variant(c.getAttribute('s') || '0', STYLE[w.kind], colFill[w.col] || '0')));
      }
      // ③ 篩選後的隱藏列（I 欄空白者隱藏，與範本的篩選條件一致）
      const hasFilter = doc.getElementsByTagNameNS(NS, 'autoFilter').length > 0;
      Object.entries(plan.hidden).forEach(([r, h]) => {
        const row = rowMap.get(Number(r));
        if (!row) return;
        if (hasFilter && h) row.setAttribute('hidden', '1'); else row.removeAttribute('hidden');
      });
      zip.file(path, ser(doc));

      // ④ 掛到活頁簿：同名工作表已存在 → 換成新內容；否則加在最後
      const relId = addSheetRel(path);
      const existing = sheetEls().find((s) => s.getAttribute('name') === plan.sheetName);
      let sheetIndex;
      if (existing) {
        const oldPath = sheetPathOf(existing);
        const oldRel = relEls().find((x) => x.getAttribute('Id') === rid(existing));
        if (oldRel) oldRel.parentNode.removeChild(oldRel);
        if (oldPath) await removeSheetFiles(oldPath);
        existing.setAttributeNS(NS_R, 'r:id', relId);
        sheetIndex = sheetEls().indexOf(existing);
      } else {
        addSheetEl(plan.sheetName, relId);
        sheetIndex = sheetEls().length - 1;
      }
      // 篩選範圍名稱（_FilterDatabase）
      const af = doc.getElementsByTagNameNS(NS, 'autoFilter')[0];
      if (af) {
        const ref = af.getAttribute('ref').split(':').map((x) => x.replace(/([A-Z]+)(\d+)/, '$$$1$$$2')).join(':');
        setDefinedName('_xlnm._FilterDatabase', sheetIndex, `'${plan.sheetName}'!${ref}`, true);
      }
      results.push({ name: plan.sheetName, path, sheetIndex, replaced: !!existing });
    }

    // ⑤ 未完成彙總：放在最後一張，開檔時停在這裡
    {
      const sOf = {};                                  // 範本各格的樣式索引
      Array.from(parseStr(tplXml).getElementsByTagNameNS(NS, 'c')).forEach((c) => { sOf[c.getAttribute('r')] = c.getAttribute('s') || '0'; });
      const all = (name, sub) => Array.from(tag(name).getElementsByTagNameNS(NS, sub));
      const append = (name, sub, el) => { tag(name).appendChild(el); const n = all(name, sub).length; tag(name).setAttribute('count', String(n)); return n - 1; };
      /** 以範本判斷格（C4：字型、細框線、置中換行）為底做變化；col＝沿用該欄底色 */
      const make = ({ col, font, fill, align = 'center', numFmt, title }) => {
        const id = variant(sOf.C4 || '0', { font: font ?? null, fill: fill ?? null }, colFill[col] || '0');
        const xf = all('cellXfs', 'xf')[id].cloneNode(true);
        let al = xf.getElementsByTagNameNS(NS, 'alignment')[0];
        if (!al) { al = styles.createElementNS(NS, 'alignment'); xf.insertBefore(al, xf.firstChild); }
        al.setAttribute('horizontal', align); al.setAttribute('vertical', 'center'); al.setAttribute('wrapText', title ? '0' : '1');
        xf.setAttribute('applyAlignment', '1');
        if (title) {
          const f = all('fonts', 'font')[Number(xf.getAttribute('fontId'))].cloneNode(true);
          if (!f.getElementsByTagNameNS(NS, 'b')[0]) f.insertBefore(styles.createElementNS(NS, 'b'), f.firstChild);
          xf.setAttribute('fontId', String(append('fonts', 'font', f))); xf.setAttribute('borderId', '0');
        }
        if (numFmt) { xf.setAttribute('numFmtId', numFmt); xf.setAttribute('applyNumberFormat', '1'); }
        return append('cellXfs', 'xf', xf);
      };
      const months = summarize(plans, sheets);
      const code = new Set(months.map((m) => rocYear(m.ym))).size > 1 ? '0"年"00"月"' : '0"月"';
      const fmtId = () => {
        if (!tag('numFmts')) styles.documentElement.insertBefore(styles.createElementNS(NS, 'numFmts'), styles.documentElement.firstChild);
        const list = all('numFmts', 'numFmt');
        const same = list.find((x) => x.getAttribute('formatCode') === code);
        if (same) return same.getAttribute('numFmtId');
        const id = String(Math.max(163, ...list.map((x) => Number(x.getAttribute('numFmtId')))) + 1);
        const el = styles.createElementNS(NS, 'numFmt'); el.setAttribute('numFmtId', id); el.setAttribute('formatCode', code);
        append('numFmts', 'numFmt', el);
        return id;
      };
      const byCol = (v) => Object.fromEntries(COLS.map((col) => [col, make({ ...v, col })]));
      const st = {
        title: make({ align: 'left', title: true }), month: make({ numFmt: fmtId() }), center: make({}), left: make({ align: 'left' }),
        v: byCol({}), x: byCol({ font: RED }), low: byCol({ font: RED, fill: YELLOW }), flag: byCol({ fill: YELLOW }), unfinished: make({ col: 'I', font: RED }),
      };
      // 表頭文字與樣式沿用範本第 3 列（科別在合併的 B1），月份比照科別
      const g = sheets.find((x) => x.name === templateName)?.grid || {};
      const headCols = [...COLS, 'I', ...CONTACT_COLS];
      const fallback = [...ITEM_LABEL, '本月有未完成的', '登錄人', '教學主治', '部主任', '備註'];
      const head = ['月份', '科別', ...headCols.map((c, i) => str(g[3]?.[c]) || fallback[i])];
      st.head = [sOf.B1, sOf.B1, ...headCols.map((c) => sOf[`${c}3`])].map((x) => x || st.center);
      const path = uniquePath('xl/worksheets/sheet1.xml');
      zip.file(path, summaryXml(months, head, st));
      addOverride(path, 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml');
      addSheetEl(SUMMARY_SHEET, addSheetRel(path));
      const at = sheetEls().length - 1;
      const last = months.reduce((a, m) => a + m.rows.length, 0) + 2;
      setDefinedName('_xlnm._FilterDatabase', at, `'${SUMMARY_SHEET}'!$A$2:$M$${last}`, true);
      setDefinedName('_xlnm.Print_Titles', at, `'${SUMMARY_SHEET}'!$1:$2`, false);
      const view = wbDoc.getElementsByTagNameNS(NS, 'workbookView')[0];
      if (view) view.setAttribute('activeTab', String(at));
    }

    zip.file('xl/workbook.xml', ser(wbDoc));
    zip.file('xl/_rels/workbook.xml.rels', ser(wbRels));
    zip.file('[Content_Types].xml', ser(ct));
    zip.file('xl/styles.xml', ser(styles));
    return { data: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), sheets: results };
  }

  return {
    COLS, ITEM_LABEL, UNIT_ALIAS, IM_PREFIX, SURG_PREFIX,
    isoDate, isCourseHeader, parseCourses, classify, buildIndex, resolveUnit,
    sheetYm, sheetNameFor, readSummarySheets, effectiveSheet, planMonth, collectCondNotes, summarize, buildWorkbook,
  };
});
