/* DMS+ export engine — forms come from the SMP library (library.json v2).
   SMP form (xlsx + pdf) and DMS template (xlsx). Works in browser and Node. */
(function (root) {
  const IV = { 'daily': 'Harian', 'weekly': 'Mingguan', 'monthly': 'Bulanan', 'yearly': 'Tahunan', 'annually': 'Tahunan' };
  function ivParts(label) { const [en, ...r] = String(label || '').split('/'); return { en: en.trim(), id: r.join('/').trim() }; }
  function intervalID(label) { const p = ivParts(label); if (p.id) return p.id; const l = p.en.toLowerCase(); return IV[l] || p.en; }
  const STATUS = { '1': 'Running', '2': 'Standby', '3': 'Shutdown', '4': 'Breakdown' };
  const CHK = { ok: 'OK', nok: 'NOT OK', na: 'N/A' };
  function dmy(iso) { if (!iso) return ''; const [y, m, d] = iso.split('-'); return d + '/' + m + '/' + y; }
  function num(v) { const n = parseFloat(String(v).replace(',', '.')); return isNaN(n) ? null : n; }
  function outOfRange(p, v) { const n = num(v); return n !== null && p.max > p.min && (n < p.min || n > p.max); }
  function signLabels(form) { const s = (form.signs || []).filter(Boolean); return s.length ? s : ['Operator (Day)', 'Supervisor', 'Operator (Night)', 'Supervisor']; }
  function intervalOf(form, rec) { const L = form.tasklist || []; return L.find(i => i.iid === (rec && rec.iid)) || L[0]; }
  function progress(form, rec) {
    const iv = intervalOf(form, rec); if (!iv || !iv.tasks.length) return 0;
    const done = iv.tasks.filter((t, i) => { const c = (rec.checks || [])[i]; return c && c.s; }).length;
    return Math.round(1000 * done / iv.tasks.length) / 10;
  }
  /* SHM: ambil nilai terakhir yang diinput (per jam), abaikan 0 / kosong */
  function shmIdx(lg) { const ps = lg.params || []; let k = ps.findIndex(p => /service hours?\s*meter/i.test(p.en || '')); if (k < 0) k = ps.findIndex(p => /engine hour/i.test(p.en || '')); if (k < 0) k = ps.findIndex(p => p.unit === 'h' && /hour/i.test(p.en || '')); return k; }
  function lastShm(form, rec) {
    const lg = form && form.logsheet; if (!lg) return rec.shm || '';
    const k = shmIdx(lg);
    if (k >= 0) for (let i = lg.times.length - 1; i >= 0; i--) {
      const v = (((rec.readings || {})[lg.times[i]] || {}).v || {})[k];
      const n = parseFloat(String(v == null ? '' : v).replace(',', '.'));
      if (v !== '' && v != null && isFinite(n) && n !== 0) return String(v);
    }
    return rec.shm || '';
  }
  function slotFilled(rd) { return rd && (rd.st || Object.values(rd.v || {}).some(v => v !== '' && v != null)); }
  function scheduleType(label) { return ivParts(label).en.replace(/^every\s+/i, '').toLowerCase(); }

  /* ---------------- Excel helpers ---------------- */
  const thin = { style: 'thin', color: { argb: 'FF000000' } };
  const BOX = { top: thin, left: thin, bottom: thin, right: thin };
  function put(ws, r1, c1, r2, c2, value, opt) {
    opt = opt || {};
    if (r2 > r1 || c2 > c1) ws.mergeCells(r1, c1, r2, c2);
    const cell = ws.getCell(r1, c1); cell.value = value;
    cell.font = Object.assign({ name: 'Calibri', size: 9 }, opt.font || {});
    cell.alignment = Object.assign({ vertical: 'middle', horizontal: 'left', wrapText: true }, opt.align || {});
    if (opt.fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: opt.fill } };
    if (opt.border !== false) for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) ws.getCell(r, c).border = BOX;
    return cell;
  }
  function estLines(text, chars) { return String(text || '').split('\n').reduce((a, l) => a + Math.max(1, Math.ceil(l.length / Math.max(8, chars))), 0); }
  const HD = { font: { bold: true, size: 8 }, align: { horizontal: 'center' }, fill: 'FFE8EEF4' };

  /* Layout plan shared by xlsx: decide columns from what the export contains */
  function plan(form, recLog) {
    const lg = recLog && form.logsheet;
    if (lg && lg.orient === 'col') { const P = lg.params.length; return { N: Math.max(2 + P + 1, 8), land: P > 6, kind: 'col' }; }
    if (lg && lg.orient === 'row') { const T = lg.times.length; return { N: Math.max(4 + T + 1, 8), land: T > 4, kind: 'row' }; }
    return { N: 8, land: false, kind: 'task' };
  }
  function widthsFor(form, pl) {
    const N = pl.N, w = [];
    if (pl.kind === 'col') { w.push(8, 9); for (let i = 0; i < N - 3; i++) w.push(i < form.logsheet.params.length ? 9.5 : 6); w.push(24); }
    else if (pl.kind === 'row') { w.push(5, 34, 12, 14); for (let i = 0; i < N - 5; i++) w.push(i < form.logsheet.times.length ? 10 : 6); w.push(20); }
    else w.push(5, 14, 14, 14, 12, 11, 13, 17);
    return w;
  }
  function spans(N) { const a = Math.max(2, Math.round(N * 0.18)), mid = Math.floor(N / 2); return { logo: [1, a], title: [a + 1, N - 3], label: [N - 2, N - 1], value: [N, N], info: [[1, 2], [3, mid], [mid + 1, mid + 2], [mid + 3, N]] }; }

  function headerX(wb, ws, form, logo, sp) {
    for (let r = 1; r <= 4; r++) ws.getRow(r).height = 17;
    put(ws, 1, sp.logo[0], 4, sp.logo[1], '');
    if (logo) { const id = wb.addImage({ base64: logo, extension: 'png' }); ws.addImage(id, { tl: { col: sp.logo[0] - 1 + 0.15, row: 0.6 }, ext: { width: 118, height: 42 } }); }
    put(ws, 1, sp.title[0], 4, sp.title[1], form.title, { font: { bold: true, size: 12 }, align: { horizontal: 'center' } });
    [['Document No.', form.formNo], ['Validation Date', form.valDate || ''], ['Revision No', form.rev || ''], ['Page No', '1 of 1']].forEach((x, i) => { put(ws, i + 1, sp.label[0], i + 1, sp.label[1], x[0]); put(ws, i + 1, sp.value[0], i + 1, sp.value[1], x[1]); });
  }
  function infoX(ws, row, sp, rec, form) {
    const left = [['Rig', rec.rig], ['Location', rec.location], ['Date', dmy(rec.date)], ['Equipment ID', rec.equipId]];
    const right = [['Equipment Desc', form.desc || form.subject], ['Manufacture', form.manuf], ['Model', form.model], ['Movable No', rec.movable]];
    for (let i = 0; i < 4; i++) {
      const r = row + i; ws.getRow(r).height = 15; const s = sp.info;
      put(ws, r, s[0][0], r, s[0][1], left[i][0], { font: { bold: true } }); put(ws, r, s[1][0], r, s[1][1], left[i][1] || '');
      put(ws, r, s[2][0], r, s[2][1], right[i][0], { font: { bold: true } }); put(ws, r, s[3][0], r, s[3][1], right[i][1] || '');
    }
    return row + 4;
  }
  function safetyX(ws, r, N, form) {
    if (!form.safety || !form.safety.length) return r;
    const rt = [{ text: 'Safety Notes\n', font: { bold: true, underline: true, size: 9, name: 'Calibri' } }];
    form.safety.forEach(([en, id]) => { rt.push({ text: '•  ' + en + '\n', font: { size: 9, name: 'Calibri' } }); if (id) rt.push({ text: '    ' + id + '\n', font: { italic: true, size: 8, name: 'Calibri', color: { argb: 'FF555555' } } }); });
    put(ws, r, 1, r, N, { richText: rt }, { align: { vertical: 'top' } });
    const cpl = N * 11; ws.getRow(r).height = Math.min(400, 12 * (1 + form.safety.reduce((a, [en, id]) => a + estLines(en, cpl) + (id ? estLines(id, cpl * 1.1) : 0), 0)));
    return r + 2;
  }
  function taskX(ws, r, N, form, rec) {
    const iv = intervalOf(form, rec); const text = [2, N - 4], st = N - 3, note = [N - 2, N];
    put(ws, r, 1, r, N, '☑  ' + iv.interval, { font: { bold: true, size: 11 }, fill: 'FFE8EEF4' }); ws.getRow(r).height = 20; r++;
    put(ws, r, 1, r, N, 'Job Plans Check List', { font: { bold: true, underline: true } }); r++;
    const hd = { font: { bold: true }, align: { horizontal: 'center' }, fill: 'FFF2F2F2' };
    put(ws, r, 1, r, 1, '✓', hd); put(ws, r, text[0], r, text[1], 'Task / Pekerjaan', hd); put(ws, r, st, r, st, 'Status', hd); put(ws, r, note[0], r, note[1], 'Keterangan', hd); r++;
    let cat = null; const cpl = (text[1] - text[0] + 1) * 12;
    iv.tasks.forEach((t, k) => {
      if (t.cat && t.cat !== cat) { cat = t.cat; put(ws, r, 1, r, N, cat, { font: { bold: true }, fill: 'FFF7F7F7' }); r++; }
      const ck = (rec.checks || [])[k] || {};
      put(ws, r, 1, r, 1, ck.s === 'ok' ? '☑' : ck.s === 'nok' ? '☒' : ck.s === 'na' ? '–' : '☐', { font: { size: 12 }, align: { horizontal: 'center', vertical: 'top' } });
      const rt = [{ text: (k + 1) + '. ' + t.en + (t.id ? '\n' : ''), font: { size: 9, name: 'Calibri' } }]; if (t.id) rt.push({ text: t.id, font: { italic: true, size: 8, name: 'Calibri', color: { argb: 'FF555555' } } });
      put(ws, r, text[0], r, text[1], { richText: rt }, { align: { vertical: 'top' } });
      put(ws, r, st, r, st, CHK[ck.s] || '', { font: { bold: true, color: { argb: ck.s === 'ok' ? 'FF1E7B34' : ck.s === 'nok' ? 'FFC00000' : 'FF555555' } }, align: { horizontal: 'center', vertical: 'top' } });
      put(ws, r, note[0], r, note[1], ck.n || '', { align: { vertical: 'top' } });
      ws.getRow(r).height = Math.max(16, 12 * (estLines(t.en, cpl) + (t.id ? estLines(t.id, cpl * 1.1) : 0)) + 3); r++;
    });
    put(ws, r, 1, r, N, 'Progress: ' + progress(form, rec) + ' %', { font: { bold: true } }); r++;
    const a = Math.floor(N / 3), b = Math.floor(2 * N / 3);
    put(ws, r, 1, r, a, 'Date : ' + dmy(rec.date), { align: { vertical: 'top' } }); put(ws, r, a + 1, r, b, 'Personel On Duty: ' + (rec.personnel || ''), { align: { vertical: 'top' } }); put(ws, r, b + 1, r, N, 'Sign : ' + (rec.sign || ''), { align: { vertical: 'top' } });
    ws.getRow(r).height = 34; r++;
    put(ws, r, 1, r, N, 'Notes: ' + (rec.catatan || ''), { align: { vertical: 'top' } }); ws.getRow(r).height = Math.max(28, 12 * estLines(rec.catatan, N * 11) + 6);
    return r + 2;
  }
  function colLogX(ws, r, N, form, rec) {
    const lg = form.logsheet, P = lg.params.length;
    put(ws, r, 1, r, N, 'DAILY LOGSHEET    ·    Personel On Duty: ' + (rec.personnel || '') + '    ·    SHM: ' + lastShm(form, rec), { font: { bold: true, size: 10 }, border: false }); r++;
    const h0 = r;
    put(ws, h0, 1, h0 + 2, 1, 'TIME', HD); put(ws, h0, 2, h0 + 2, 2, 'STATUS (1/2/3/4)', HD);
    let i = 0;
    while (i < P) { let j = i; while (j + 1 < P && lg.params[j + 1].cat === lg.params[i].cat) j++; put(ws, h0, 3 + i, h0, 3 + j, lg.params[i].cat || '', HD); i = j + 1; }
    lg.params.forEach((p, k) => { put(ws, h0 + 1, 3 + k, h0 + 1, 3 + k, p.en, HD); put(ws, h0 + 2, 3 + k, h0 + 2, 3 + k, p.unit || '', HD); });
    for (let k = 3 + P; k < N; k++) put(ws, h0, k, h0 + 2, k, '', HD);
    put(ws, h0, N, h0 + 2, N, 'CATATAN', HD);
    ws.getRow(h0 + 1).height = Math.min(60, 12 * Math.max(...lg.params.map(p => estLines(p.en, 9))));
    r = h0 + 3;
    lg.times.forEach(t => {
      const rd = (rec.readings || {})[t] || {}; ws.getRow(r).height = 15;
      put(ws, r, 1, r, 1, t, { align: { horizontal: 'center' } }); put(ws, r, 2, r, 2, rd.st || '', { align: { horizontal: 'center' } });
      lg.params.forEach((p, k) => { const v = (rd.v || {})[k]; const n = num(v); put(ws, r, 3 + k, r, 3 + k, v === undefined || v === '' ? '' : (n !== null && String(n) === String(v).replace(',', '.') ? n : v), { align: { horizontal: 'center' }, font: outOfRange(p, v) ? { color: { argb: 'FFC00000' }, bold: true } : {} }); });
      for (let k = 3 + P; k < N; k++) put(ws, r, k, r, k, '');
      put(ws, r, N, r, N, rd.note || ''); r++;
    });
    put(ws, r, 1, r, N, 'Equipment Status: 1 = Running; 2 = Standby; 3 = Shutdown; 4 = Breakdown', { font: { italic: true, size: 8 }, border: false });
    return r + 2;
  }
  function rowLogX(ws, r, N, form, rec) {
    const lg = form.logsheet, T = lg.times.length;
    put(ws, r, 1, r, N, 'DAILY LOG SHEET    ·    Personel On Duty: ' + (rec.personnel || ''), { font: { bold: true, size: 10 }, border: false }); r++;
    put(ws, r, 1, r, 2, 'Description', HD); put(ws, r, 3, r, 3, 'Unit', HD); put(ws, r, 4, r, 4, 'Design Value', HD);
    lg.times.forEach((t, k) => put(ws, r, 5 + k, r, 5 + k, t, HD)); for (let k = 5 + T; k < N; k++) put(ws, r, k, r, k, '', HD); put(ws, r, N, r, N, 'Notes', HD); r++;
    let cat = null;
    lg.params.forEach((p, k) => {
      if (p.cat && p.cat !== cat) { cat = p.cat; put(ws, r, 1, r, N, cat, { font: { bold: true }, fill: 'FFF7F7F7' }); r++; }
      const rt = [{ text: p.en + (p.id ? '\n' : ''), font: { size: 9, name: 'Calibri' } }]; if (p.id) rt.push({ text: p.id, font: { italic: true, size: 8, name: 'Calibri', color: { argb: 'FF555555' } } });
      put(ws, r, 1, r, 2, { richText: rt }, { align: { vertical: 'top' } });
      put(ws, r, 3, r, 3, p.opts ? p.opts.join(' / ') : (p.unit || ''), { align: { horizontal: 'center' } }); put(ws, r, 4, r, 4, p.design || '', { align: { horizontal: 'center' } });
      lg.times.forEach((t, j) => { const v = (((rec.readings || {})[t] || {}).v || {})[k]; put(ws, r, 5 + j, r, 5 + j, v == null ? '' : String(v), { align: { horizontal: 'center' } }); });
      for (let j = 5 + T; j < N; j++) put(ws, r, j, r, j, '');
      const notes = lg.times.map(t => ((rec.readings || {})[t] || {}).note).filter(Boolean);
      put(ws, r, N, r, N, k === 0 ? notes.join('; ') : '');
      ws.getRow(r).height = Math.max(15, 12 * (estLines(p.en, 40) + (p.id ? estLines(p.id, 45) : 0)) + 2); r++;
    });
    return r + 1;
  }
  function signsX(ws, r, N, form, rec) {
    const labels = signLabels(form); const per = Math.max(1, Math.floor(N / labels.length)); let s = 1;
    labels.forEach((lb, k) => {
      if (s > N) return; const e = k === labels.length - 1 ? N : Math.min(N, s + per - 1);
      put(ws, r, s, r, e, lb, { font: { bold: true, size: 10 }, align: { horizontal: 'center' } });
      put(ws, r + 1, s, r + 1, e, 'Name: ' + ((rec.signs || {})[k] || ''), { align: { vertical: 'top' } }); s = e + 1;
    });
    ws.getRow(r + 1).height = 34; return r + 3;
  }
  async function smpXlsx(ExcelJS, form, recLog, recTask, logo) {
    const pl = plan(form, recLog), N = pl.N, sp = spans(N);
    const wb = new ExcelJS.Workbook(); wb.creator = 'DMS+';
    const ws = wb.addWorksheet(form.code, { pageSetup: { paperSize: 9, orientation: pl.land ? 'landscape' : 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.3, right: 0.3, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 } } });
    widthsFor(form, pl).forEach((w, i) => ws.getColumn(i + 1).width = w);
    headerX(wb, ws, form, logo, sp);
    const base = recLog || recTask;
    let r = infoX(ws, 6, sp, base, form) + 1;
    r = safetyX(ws, r, N, form);
    if (recTask && form.tasklist) r = taskX(ws, r, N, form, recTask);
    if (recLog && form.logsheet) { r = form.logsheet.orient === 'row' ? rowLogX(ws, r, N, form, recLog) : colLogX(ws, r, N, form, recLog); r = signsX(ws, r, N, form, recLog); }
    return wb.xlsx.writeBuffer();
  }

  /* ---------------- DMS template exports ----------------
     Exact copy of the DMS_logsheet / DMS_tasklist template look: Calibri 10 everywhere, no borders,
     header bands bold white on #1F4E78, labels bold, input cells filled #FFF2CC, column A 28 wide, others 25,
     every value stored as text. */
  const D_HDR = 1, D_YEL = 2, D_LBL = 3;
  /* Minimal writer that mirrors the DMS template package part for part (workbook, one sheet, 4 styles, inline strings),
     so the default font is Calibri 10 (what the column widths are measured in) and rows keep their automatic height. */
  const esc = v => String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
  const colName = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const S_HDR = 1, S_YEL = 2, S_LBL = 3;
  const STYLES = '<?xml version="1.0" encoding="utf-8"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="3"><font><sz val="10"/><name val="Calibri"/></font><font><b/><color rgb="FFFFFFFF"/><sz val="10"/><name val="Calibri"/></font><font><b/><sz val="10"/><name val="Calibri"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyFont="0" applyFill="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyFont="0" applyFill="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFont="0" applyFill="1"/><xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyFill="0"/></cellXfs></styleSheet>';
  function dmsSheet(JSZip, name, cols) {
    const cells = new Map();
    const set = (r, c, v, st) => { cells.set(r + ':' + c, { r, c, v: v == null ? '' : String(v), s: st || 0 }); };
    const build = async () => {
      const rows = new Map(); cells.forEach(x => { if (!rows.has(x.r)) rows.set(x.r, []); rows.get(x.r).push(x); });
      let cx = ''; for (let c = 1; c <= cols; c++) cx += '<col min="' + c + '" max="' + c + '" width="' + (c === 1 ? 28 : 25) + '" customWidth="1"/>';
      let sd = ''; [...rows.keys()].sort((a, b) => a - b).forEach(r => { sd += '<row r="' + r + '">'; rows.get(r).sort((a, b) => a.c - b.c).forEach(x => { sd += '<c r="' + colName(x.c) + r + '" t="inlineStr"' + (x.s ? ' s="' + x.s + '"' : '') + '><is><t xml:space="preserve">' + esc(x.v) + '</t></is></c>'; }); sd += '</row>'; });
      const X = '<?xml version="1.0" encoding="utf-8"?>\n';
      const z = new JSZip();
      z.file('[Content_Types].xml', X + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
      z.file('_rels/.rels', X + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
      z.file('xl/workbook.xml', X + '<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets><sheet name="' + name + '" sheetId="1" r:id="rId1"/></sheets></workbook>');
      z.file('xl/_rels/workbook.xml.rels', X + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
      z.file('xl/styles.xml', STYLES);
      z.file('xl/worksheets/sheet1.xml', X + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"/></sheetViews><cols>' + cx + '</cols><sheetData>' + sd + '</sheetData></worksheet>');
      return z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    };
    return { set, build };
  }
  function pctSplit(n) { if (!n) return []; const base = Math.floor(100 / n), rem = 100 - base * n; return Array.from({ length: n }, (_, i) => base + (i < rem ? 1 : 0)); }
  async function dmsLogsheetXlsx(X, form, rec) {
    const lg = form.logsheet; const P = lg.params.length; const cols = P + 3; const T = lg.times.length;
    const { set, build } = dmsSheet(X.JSZip || X, 'Logsheet', cols);
    const filled = lg.times.filter(t => slotFilled((rec.readings || {})[t])).length;
    set(1, 1, 'Logsheet', D_HDR);
    const head = [['Form Detail ID :', lg.detailId || ''], ['Form Name :', form.title], ['Form Number :', form.formNo], ['Rig Name :', rec.rig || ''], ['Equipment Type :', '1'], ['Status :', '1'], ['Progress :', String(Math.round(100 * filled / (T || 1)))], ['Site Change :', 'False'], ['Approved By :', rec.approvedBy || ''], ['Approved Date :', ''], ['Personel On Duty :', rec.personnel || ''], ['SHM :', String(rec.shm || '0')], ['Equipment Status :', '1: Running; 2: Standby; 3: Shutdown; 4: Breakdown']];
    head.forEach(([l, v], i) => { const r = i + 2; set(r, 1, l, D_LBL); set(r, 2, v, r >= 10 && r <= 12 ? D_YEL : null); });
    set(15, 1, '', D_LBL);
    set(16, 1, 'Category :', D_HDR); set(16, 2, '', D_HDR);
    let prev = null; lg.params.forEach((p, k) => { set(16, 3 + k, p.cat === prev ? '' : (p.cat || ''), D_HDR); prev = p.cat; }); set(16, cols, '', D_HDR);
    const defs = [['Text EN :', p => p.en], ['Text ID :', p => p.id || p.en], ['Type :', p => p.opts ? 'T' : 'N'], ['Unit :', p => p.opts ? p.opts.join(' / ') : (p.unit || '')], ['Min :', p => String(p.min || 0)], ['Max :', p => String(p.max || 0)]];
    defs.forEach(([l, fn], i) => { const r = 17 + i; set(r, 1, l, D_LBL); set(r, 2, ''); lg.params.forEach((p, k) => set(r, 3 + k, fn(p))); set(r, cols, ''); });
    set(23, 1, 'Time', D_HDR); set(23, 2, 'Equipment Status (1/2/3/4)', D_HDR); lg.params.forEach((p, k) => set(23, 3 + k, p.en, D_HDR)); set(23, cols, 'Notes', D_HDR);
    const si = shmIdx(lg), shmV = lastShm(form, rec); /* template DMS: SHM = nilai terakhir yang diinput (bukan 0) */
    lg.times.forEach((t, i) => {
      const r = 24 + i; const rd = (rec.readings || {})[t] || {};
      set(r, 1, t, D_YEL); set(r, 2, rd.st || '', D_YEL);
      lg.params.forEach((p, k) => { let v = (rd.v || {})[k]; if (k === si) v = slotFilled(rd) ? shmV : ''; set(r, 3 + k, v == null ? '' : v, D_YEL); });
      set(r, cols, rd.note || '', D_YEL);
    });
    return build();
  }
  async function dmsTasklistXlsx(X, form, rec) {
    const iv = intervalOf(form, rec); const n = iv.tasks.length; const cols = n + 4;
    const { set, build } = dmsSheet(X.JSZip || X, 'Tasklist', cols);
    set(1, 1, 'Tasklist', D_HDR);
    set(2, 1, 'Form Detail ID : ' + (iv.detailId || ''), D_LBL);
    set(3, 1, 'Form Name : ' + form.title, D_LBL);
    set(4, 1, 'Form Number : ' + form.formNo, D_LBL);
    set(5, 1, 'Rig Well : ' + (rec.rig || ''), D_LBL);
    set(6, 1, 'Schedulling Type', D_LBL); set(6, 2, scheduleType(iv.interval));
    set(7, 1, 'Category', D_HDR);
    for (let c = 2; c <= cols; c++) set(7, c, c === 2 ? 'Job Plans Check List [' + n + (n === 1 ? ' Task]' : ' Tasks]') : '', D_HDR);
    const pct = pctSplit(n);
    [['Text EN', t => t.en], ['Text ID', t => t.id || t.en], ['Percent (%)', (t, k) => String(pct[k])], ['Confirm', () => '-']].forEach(([l, fn], i) => {
      const r = 8 + i; set(r, 1, l, D_LBL); iv.tasks.forEach((t, k) => set(r, 2 + k, fn(t, k))); for (let c = n + 2; c <= cols; c++) set(r, c, '');
    });
    set(12, 1, 'Date (dd/mm/YYYY)', D_HDR); iv.tasks.forEach((t, k) => set(12, 2 + k, 'Checklist ' + (k + 1), D_HDR));
    set(12, n + 2, 'Catatan', D_HDR); set(12, n + 3, 'Personel On Duty', D_HDR); set(12, n + 4, 'Sign', D_HDR);
    set(13, 1, dmy(rec.date), D_YEL);
    iv.tasks.forEach((t, k) => { const c = (rec.checks || [])[k] || {}; set(13, 2 + k, CHK[c.s] ? CHK[c.s] + (c.n ? ' - ' + c.n : '') : '', D_YEL); });
    set(13, n + 2, rec.catatan || '', D_YEL); set(13, n + 3, rec.personnel || '', D_YEL); set(13, n + 4, rec.sign || '', D_YEL);
    return build();
  }

  /* ---------------- PDF (SMP layout) ---------------- */
  function pdfHeader(doc, logo, form, W, M) {
    const pages = doc.getNumberOfPages();
    for (let p = 1; p <= pages; p++) {
      doc.setPage(p); const y = 8, h = 22, lw = 42, rw = 78; doc.setDrawColor(0); doc.setLineWidth(0.25);
      doc.rect(M, y, W - 2 * M, h); doc.line(M + lw, y, M + lw, y + h); doc.line(W - M - rw, y, W - M - rw, y + h); doc.line(W - M - rw + 30, y, W - M - rw + 30, y + h);
      if (logo) try { doc.addImage('data:image/png;base64,' + logo, 'PNG', M + 4, y + 5, 33, 11.7); } catch (e) { }
      doc.setFont('helvetica', 'bold'); doc.setFontSize(10.5);
      const tl = doc.splitTextToSize(form.title, W - 2 * M - lw - rw - 6);
      doc.text(tl, (M + lw + W - M - rw) / 2, y + h / 2 - (tl.length - 1) * 2.2 + 1.2, { align: 'center' });
      const L = [['Document No.', form.formNo], ['Validation Date', form.valDate || ''], ['Revision No', form.rev || ''], ['Page No', p + ' of ' + pages]];
      doc.setFont('helvetica', 'normal'); doc.setFontSize(7.5);
      L.forEach((x, i) => { const yy = y + i * h / 4; if (i) doc.line(W - M - rw, yy, W - M, yy); doc.text(String(x[0]), W - M - rw + 1.5, yy + 3.8); doc.text(String(x[1]).slice(0, 34), W - M - rw + 31.5, yy + 3.8); });
    }
  }
  const TB = (M) => ({ margin: { left: M, right: M, top: 34 }, theme: 'grid', styles: { fontSize: 8, cellPadding: 1.2, lineColor: 0, lineWidth: 0.2, textColor: 20, valign: 'top' }, headStyles: { fillColor: [232, 238, 244], textColor: 20, fontStyle: 'bold' } });
  function pdfInfo(doc, rec, form, M, startY) {
    doc.autoTable(Object.assign(TB(M), { startY, columnStyles: { 0: { fontStyle: 'bold', cellWidth: 30 }, 2: { fontStyle: 'bold', cellWidth: 30 } },
      body: [['Rig', rec.rig || '', 'Equipment Desc', form.desc || form.subject], ['Location', rec.location || '', 'Manufacture', form.manuf || ''], ['Date', dmy(rec.date), 'Model', form.model || ''], ['Equipment ID', rec.equipId || '', 'Movable No', rec.movable || '']] }));
    return doc.lastAutoTable.finalY;
  }
  function pdfSafety(doc, form, M, y) {
    if (!form.safety || !form.safety.length) return y;
    const body = [[{ content: 'Safety Notes', styles: { fontStyle: 'bold' } }]];
    form.safety.forEach(([en, id]) => { body.push(['•  ' + en]); if (id) body.push([{ content: '    ' + id, styles: { fontStyle: 'italic', fontSize: 7, textColor: 90 } }]); });
    doc.autoTable({ startY: y, body, margin: { left: M, right: M, top: 34 }, theme: 'plain', styles: { fontSize: 8, cellPadding: 0.6, textColor: 20 }, tableLineColor: 0, tableLineWidth: 0.2 });
    return doc.lastAutoTable.finalY + 3;
  }
  function pdfTasks(doc, form, rec, M, y) {
    const iv = intervalOf(form, rec); const body = []; const marks = {}; let cat = null;
    iv.tasks.forEach((t, k) => {
      if (t.cat && t.cat !== cat) { cat = t.cat; body.push([{ content: cat, colSpan: 4, styles: { fontStyle: 'bold', fillColor: [247, 247, 247] } }]); }
      const ck = (rec.checks || [])[k] || {};
      const txt = (k + 1) + '. ' + t.en + (t.id ? '\n' + t.id : '');
      body.push([{ content: '' }, { content: txt }, { content: CHK[ck.s] || '', styles: { fontStyle: 'bold', halign: 'center', textColor: ck.s === 'ok' ? [30, 123, 52] : ck.s === 'nok' ? [192, 0, 0] : 80 } }, { content: ck.n || '' }]);
      marks[body.length - 1] = ck.s || '';
    });
    doc.autoTable(Object.assign(TB(M), {
      startY: y, rowPageBreak: 'avoid', body,
      head: [[{ content: iv.interval + '   —   Job Plans Check List', colSpan: 4, styles: { halign: 'left', fontSize: 10 } }], ['', 'Task / Pekerjaan', 'Status', 'Keterangan']],
      columnStyles: { 0: { cellWidth: 8 }, 2: { cellWidth: 18 }, 3: { cellWidth: 42 } },
      didDrawCell: d => {
        if (d.section !== 'body' || d.column.index !== 0 || !(d.row.index in marks)) return;
        const s = marks[d.row.index]; const x = d.cell.x + 2, yy = d.cell.y + 1.6, z = 3.8; doc.setLineWidth(0.3); doc.setDrawColor(0); doc.rect(x, yy, z, z);
        if (s === 'ok') { doc.setDrawColor(30, 123, 52); doc.setLineWidth(0.6); doc.line(x + 0.7, yy + 2, x + 1.6, yy + 3); doc.line(x + 1.6, yy + 3, x + 3.3, yy + 0.7); }
        if (s === 'nok') { doc.setDrawColor(192, 0, 0); doc.setLineWidth(0.5); doc.line(x + 0.7, yy + 0.7, x + 3.1, yy + 3.1); doc.line(x + 3.1, yy + 0.7, x + 0.7, yy + 3.1); }
        if (s === 'na') { doc.setLineWidth(0.5); doc.line(x + 0.8, yy + 1.9, x + 3, yy + 1.9); }
        doc.setDrawColor(0); doc.setLineWidth(0.2);
      }
    }));
    doc.autoTable(Object.assign(TB(M), { startY: doc.lastAutoTable.finalY + 2, rowPageBreak: 'avoid',
      body: [[{ content: 'Progress: ' + progress(form, rec) + ' %', colSpan: 3, styles: { fontStyle: 'bold' } }], [{ content: 'Date : ' + dmy(rec.date), styles: { minCellHeight: 14 } }, 'Personel On Duty: ' + (rec.personnel || ''), 'Sign : ' + (rec.sign || '')], [{ content: 'Notes: ' + (rec.catatan || ''), colSpan: 3, styles: { minCellHeight: 12 } }]] }));
    return doc.lastAutoTable.finalY + 4;
  }
  function pdfColLog(doc, form, rec, M, y, W) {
    const lg = form.logsheet, P = lg.params.length; const cats = []; let i = 0;
    while (i < P) { let j = i; while (j + 1 < P && lg.params[j + 1].cat === lg.params[i].cat) j++; cats.push({ content: lg.params[i].cat || '', colSpan: j - i + 1 }); i = j + 1; }
    const red = [];
    const body = lg.times.map((t, ri) => { const rd = (rec.readings || {})[t] || {}; return [t, rd.st || '', ...lg.params.map((p, k) => { const v = (rd.v || {})[k]; if (outOfRange(p, v)) red.push(ri + ':' + (k + 2)); return v == null ? '' : String(v); }), rd.note || '']; });
    const fs = P > 24 ? 5 : P > 12 ? 6 : 7;
    const cs = { 0: { cellWidth: 12, halign: 'center' }, 1: { cellWidth: 12, halign: 'center' } };
    doc.setFontSize(9); doc.setFont('helvetica', 'bold'); doc.text('DAILY LOGSHEET', M, y + 1); doc.setFont('helvetica', 'normal'); doc.text('Personel On Duty: ' + (rec.personnel || '-') + '      SHM: ' + (lastShm(form, rec) || '-'), M + 40, y + 1);
    doc.autoTable(Object.assign(TB(M), { startY: y + 3, head: [[{ content: 'TIME', rowSpan: 3 }, { content: 'STATUS', rowSpan: 3 }, ...cats, { content: 'CATATAN', rowSpan: 3 }], lg.params.map(p => p.en), lg.params.map(p => p.unit || '')], body,
      styles: { fontSize: fs, cellPadding: 0.8, lineColor: 0, lineWidth: 0.2, textColor: 20, valign: 'middle', halign: 'center' }, headStyles: { fillColor: [232, 238, 244], textColor: 20, fontStyle: 'bold', halign: 'center', fontSize: fs - 0.5 }, columnStyles: cs,
      didParseCell: d => { if (d.section === 'body' && red.includes(d.row.index + ':' + d.column.index)) { d.cell.styles.textColor = [192, 0, 0]; d.cell.styles.fontStyle = 'bold'; } } }));
    y = doc.lastAutoTable.finalY + 3; doc.setFontSize(7); doc.setFont('helvetica', 'italic'); doc.text('Equipment Status: 1 = Running; 2 = Standby; 3 = Shutdown; 4 = Breakdown', M, y + 2);
    return y + 5;
  }
  function pdfRowLog(doc, form, rec, M, y) {
    const lg = form.logsheet; const body = []; let cat = null;
    lg.params.forEach((p, k) => {
      if (p.cat && p.cat !== cat) { cat = p.cat; body.push([{ content: cat, colSpan: 3 + lg.times.length, styles: { fontStyle: 'bold', fillColor: [247, 247, 247], halign: 'left' } }]); }
      body.push([{ content: p.en + (p.id ? '\n' + p.id : ''), styles: { halign: 'left' } }, p.opts ? p.opts.join(' / ') : (p.unit || ''), p.design || '', ...lg.times.map(t => { const v = (((rec.readings || {})[t] || {}).v || {})[k]; return v == null ? '' : String(v); })]);
    });
    doc.setFontSize(9); doc.setFont('helvetica', 'bold'); doc.text('DAILY LOG SHEET', M, y + 1); doc.setFont('helvetica', 'normal'); doc.text('Personel On Duty: ' + (rec.personnel || '-'), M + 40, y + 1);
    doc.autoTable(Object.assign(TB(M), { startY: y + 3, head: [['Description', 'Unit', 'Design Value', ...lg.times]], body, rowPageBreak: 'avoid',
      styles: { fontSize: 7, cellPadding: 1, lineColor: 0, lineWidth: 0.2, textColor: 20, valign: 'middle', halign: 'center' }, columnStyles: { 0: { cellWidth: 70 } } }));
    const notes = lg.times.map(t => ((rec.readings || {})[t] || {}).note ? t + ': ' + rec.readings[t].note : '').filter(Boolean);
    if (notes.length) { doc.autoTable(Object.assign(TB(M), { startY: doc.lastAutoTable.finalY + 2, body: [['Notes: ' + notes.join('; ')]] })); }
    return doc.lastAutoTable.finalY + 4;
  }
  function pdfSigns(doc, form, rec, M, y) {
    const labels = signLabels(form);
    doc.autoTable(Object.assign(TB(M), { startY: y, rowPageBreak: 'avoid', head: [labels], body: [labels.map((_, k) => 'Name: ' + ((rec.signs || {})[k] || ''))], headStyles: { fillColor: [255, 255, 255], textColor: 20, halign: 'center' }, bodyStyles: { minCellHeight: 14 } }));
    return doc.lastAutoTable.finalY;
  }
  function smpPdf(jsPDF, form, recLog, recTask, logo) {
    const pl = plan(form, recLog); const land = pl.land;
    const doc = new jsPDF({ orientation: land ? 'landscape' : 'portrait', unit: 'mm', format: 'a4' }); const W = land ? 297 : 210, M = land ? 10 : 12;
    const base = recLog || recTask;
    let y = pdfInfo(doc, base, form, M, 34) + 3;
    if (recTask && form.tasklist) { y = pdfSafety(doc, form, M, y); y = pdfTasks(doc, form, recTask, M, y); }
    if (recLog && form.logsheet) { y = form.logsheet.orient === 'row' ? pdfRowLog(doc, form, recLog, M, y) : pdfColLog(doc, form, recLog, M, y, W); pdfSigns(doc, form, recLog, M, y); }
    pdfHeader(doc, logo, form, W, M);
    return doc.output('arraybuffer');
  }

  root.Exporters = { intervalID, ivParts, dmy, progress, outOfRange, signLabels, intervalOf, slotFilled, STATUS, CHK, smpXlsx, smpPdf, dmsLogsheetXlsx, dmsTasklistXlsx };
})(typeof window !== 'undefined' ? window : globalThis);
