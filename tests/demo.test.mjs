import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
import vm from 'node:vm';
import test from 'node:test';

// Run the shipping inline functions and handlers with disposable DOM/storage.
// No browser, network, installed packages or real job records are used.
process.env.TZ = 'America/New_York';
const sourceDir = process.env.INSULATION_SOURCE_DIR || fileURLToPath(new URL('..', import.meta.url));
const html = readFileSync(path.join(sourceDir, 'index.html'), 'utf8');
const exporter = readFileSync(path.join(sourceDir, 'xlsx-export.js'), 'utf8');
function between(start, end) {
  const from = html.indexOf(start);
  const to = html.indexOf(end, from);
  assert.ok(from >= 0 && to > from, `Source block exists: ${start}`);
  return html.slice(from, to);
}

function harness(date = '2026-12-28T12:00:00-05:00') {
  const nodes = new Map(), storage = new Map(), blobs = [], requests = [];
  let cards = [], captured;
  class FixedDate extends Date {
    constructor(...args) { super(...(args.length ? args : [date])); }
    static now() { return new Date(date).valueOf(); }
  }
  function element(id) {
    if (!nodes.has(id)) nodes.set(id, {
      value: '', textContent: '', innerHTML: '', style: {}, listeners: {},
      addEventListener(type, handler) { this.listeners[type] = handler; },
      click() { return this.listeners.click?.(); }, remove() {}
    });
    return nodes.get(id);
  }
  const app = {
    console, Date: FixedDate, Blob, TextEncoder, Uint8Array, Uint32Array,
    setTimeout: () => 0, clearTimeout() {},
    document: { getElementById: element, body: { appendChild() {} },
      createElement: () => element('download'),
      querySelectorAll: selector => selector === '#empList .emp' ? cards : [] },
    URL: { createObjectURL(blob) { blobs.push(blob); return 'blob:demo-test'; }, revokeObjectURL() {} },
    localStorage: { getItem: k => storage.get(k) ?? null, setItem: (k, v) => storage.set(k, v) },
    historyLogs: [], settings: { companyName: 'DEMO ONLY', materials: ['PI', 'MW'], customMaterials: [] },
    LS_HISTORY: 'demo.history', segPeriod: { value: 'all', get() { return this.value; } },
    segComplete: { get: () => 'No' }, updateBranding() {}, switchTab() {}, flash() {},
    insulRows: () => [], jacketRows: () => [], fittingsRows: () => [],
    fetch(url, options) { requests.push({ url, payload: JSON.parse(options.body) }); return Promise.resolve(); }
  };
  app.window = app;
  const context = vm.createContext(app);
  element('t-tag').value = '__ALL__';
  const functions = [
    between('  var THICKNESSES =', '  var DEFAULTS ='),
    between('  function load(k, fb){', '  function cleanCustomMats('),
    between('  function rowMats(r){', '  var settings ='),
    between('  function miscToText(misc){', '  function insulRows(){'),
    between('  function insulTotalLf(rows){', '  function jacketRows('),
    between(html.includes('  function dateISO(') ? '  function dateISO(' : '  function todayISO(){', '  function empCard('),
    between('  function employees(){', '  function applyQtyRows('),
    between('  function upsertHistory(s){', '  /* Report actions */'),
    between('  function getFilteredLogs(){', "  $('t-tag').addEventListener"),
    between('  function reportJacketTotals(r){', '  /* Excel (.xlsx)'),
    between('  /* Excel (.xlsx)', '  /* Load 3 realistic generic sample shifts */'),
    between('  function loadSampleShifts(jumpToTally){', "  $('btnLoadSamples').addEventListener")
  ].join('\n');
  vm.runInContext(exporter, context, { filename: 'xlsx-export.js' });
  vm.runInContext(functions, context, { filename: 'index.html extracted functions' });
  function filter(period = 'all', from = '', to = '', tag = '__ALL__') {
    app.segPeriod.value = period; element('t-tag').value = tag;
    element('t-from').value = from; element('t-to').value = to;
    return app.getFilteredLogs();
  }
  return { app, element, blobs, requests, filter,
    load() { app.loadSampleShifts(false); return app.historyLogs; },
    setDate(value) { date = value; },
    setCrew(crew) { cards = crew.map(e => ({ querySelector(selector) {
      return { value: String(({ '.e-name': e.name ?? '', '.e-iST': e.iST ?? '', '.e-iOT': e.iOT ?? '' })[selector]) };
    } })); },
    exportRows() {
      const original = app.XlsxExport.downloadWorkbook;
      app.XlsxExport.downloadWorkbook = (filename, sheets) => { captured = { filename, sheets }; };
      captured = null; element('btnExportXlsx').click(); app.XlsxExport.downloadWorkbook = original;
      return captured && JSON.parse(JSON.stringify(captured));
    },
    async csv() { const before = blobs.length; element('btnExportCsv').click(); return blobs.length > before ? blobs.at(-1).text() : null; },
    async xlsx() { const before = blobs.length; element('btnExportXlsx').click(); return blobs.length > before ? new Uint8Array(await blobs.at(-1).arrayBuffer()) : null; }
  };
}
const plain = value => JSON.parse(JSON.stringify(value));
const unstyle = sheets => sheets.map(s => s.rows.map(r => r.map(v => v && typeof v === 'object' ? v.v : v)));
function parseCsv(text) {
  const rows = [];
  let row = [], field = '', inQuotes = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"' && text[i + 1] === '"') { field += '"'; i++; }
      else if (ch === '"') inQuotes = false;
      else field += ch;
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === ',') {
      row.push(field); field = '';
    } else if (ch === '\r' || ch === '\n') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(field); rows.push(row); row = []; field = '';
    } else {
      field += ch;
    }
  }
  if (inQuotes) throw new Error('Unclosed CSV quote');
  if (field.length > 0 || row.length > 0) { row.push(field); rows.push(row); }
  return rows;
}
function xmlUnesc(s) {
  return s.replace(/&apos;/g, "'").replace(/&quot;/g, '"').replace(/&gt;/g, '>').replace(/&lt;/g, '<').replace(/&amp;/g, '&');
}
function readInlineCell(xml, cellRef) {
  const re = new RegExp(`<c r="${cellRef}"([^>]*)><is><t[^>]*>([\\s\\S]*?)</t></is></c>`);
  const m = xml.match(re);
  return m ? { attrs: m[1], value: xmlUnesc(m[2]) } : null;
}
function record(date, extra = {}) { return { date, tag: 'DEMO', wo: 'TEST', employees: [{ name: 'Fictional', iST: 8, iOT: 0 }], ...extra }; }
function dates(h, period, inputs) {
  h.app.historyLogs = inputs.map(d => record(d));
  return plain(h.filter(period).map(r => r.date));
}

// Inspect stored ZIP entries independently of the shipping generator.
function unzipStored(bytes) {
  const buffer = Buffer.from(bytes), entries = new Map();
  for (let offset = 0; buffer.readUInt32LE(offset) === 0x04034b50;) {
    assert.equal(buffer.readUInt16LE(offset + 8), 0, 'STORE compression');
    const expectedCrc = buffer.readUInt32LE(offset + 14), size = buffer.readUInt32LE(offset + 18);
    const nameLength = buffer.readUInt16LE(offset + 26), extraLength = buffer.readUInt16LE(offset + 28);
    const name = buffer.subarray(offset + 30, offset + 30 + nameLength).toString('utf8');
    const start = offset + 30 + nameLength + extraLength, data = buffer.subarray(start, start + size);
    let crc = 0xffffffff;
    for (const byte of data) { crc ^= byte; for (let bit = 0; bit < 8; bit++) crc = (crc & 1) ? (0xedb88320 ^ (crc >>> 1)) : crc >>> 1; }
    assert.equal((crc ^ 0xffffffff) >>> 0, expectedCrc, `${name} CRC`);
    entries.set(name, data.toString('utf8')); offset = start + size;
  }
  assert.equal(buffer.readUInt32LE(buffer.length - 22), 0x06054b50);
  assert.equal(buffer.readUInt16LE(buffer.length - 12), entries.size);
  return entries;
}

test('shipping JavaScript parses', () => {
  for (const script of html.matchAll(/<script(?:\s[^>]*)?>([\s\S]*?)<\/script>/g)) new vm.Script(script[1]);
  new vm.Script(exporter);
});

test('three-shift tally preserves all baseline quantities and separate misc text', () => {
  const h = harness(); h.load(); const a = h.app.aggregateLogs(h.app.historyLogs);
  assert.deepEqual([a.reports, a.days, a.totalHrs, a.iST, a.iOT, a.insulTotal, a.jacketLf, a.bands], [3, 3, 68, 64, 4, 96, 96, 114]);
  assert.deepEqual(plain(a.matTotals), { PI: 75, MW: 21 });
  assert.equal(a.misc[0].text, '6 x 4" Double-layer MW — 9 LF');
  assert.deepEqual(plain(a.crew), {
    'Alex R.': { name: 'Alex R.', iST: 28, iOT: 2, tot: 30 },
    'Sam T.': { name: 'Sam T.', iST: 28, iOT: 2, tot: 30 },
    'Chris M.': { name: 'Chris M.', iST: 8, iOT: 0, tot: 8 }
  });
  assert.deepEqual([a.tape, a.caulkWhite, a.caulkAlum], [4, 2, 2]);
  assert.deepEqual(plain(a.fittings), { '#10': { size: '#10', ec: 6, n90: 6, n45: 0 }, '#18': { size: '#18', ec: 2, n90: 5, n45: 2 } });
  assert.equal(h.element('k-hrs').textContent, 68);
  assert.ok(h.element('tallyTables').innerHTML.includes('Double-layer MW'));
});

test('three XLSX tabs and chronological per-shift export stay unchanged', async () => {
  const h = harness(); h.load(); const exportData = h.exportRows();
  assert.deepEqual(exportData.sheets.map(s => s.name), ['Billing Summary', 'Crew Hours', 'Daily Log']);
  const rows = unstyle(exportData.sheets);
  assert.deepEqual([rows[0][1][3], rows[0][2][1], rows[0][3][1], rows[0][3][3], rows[0][4][1]], [3, 68, 96, 96, 114]);
  assert.deepEqual(rows[1].slice(1), [['Alex R.', 28, 2, 30], ['Sam T.', 28, 2, 30], ['Chris M.', 8, 0, 8], ['TOTAL', 64, 4, 68]]);
  assert.deepEqual(rows[2].slice(1).map(r => [r[0], ...r.slice(7, 11)]), [['2026-12-26', 20, 36, 36, 42], ['2026-12-27', 32, 39, 39, 46], ['2026-12-28', 16, 21, 21, 26]]);
  assert.ok(rows[0].some(r => r[3] === '6 x 4" Double-layer MW — 9 LF'));
  const entries = unzipStored(await h.xlsx());
  assert.equal(entries.size, 8);
  assert.ok(entries.get('xl/workbook.xml').includes('name="Daily Log"'));
  assert.ok(entries.get('xl/worksheets/sheet1.xml').includes('<c r="B3"><v>68</v></c>'));
  assert.ok(entries.get('xl/worksheets/sheet3.xml').includes('<c r="H3"><v>32</v></c>'));
  assert.ok(!entries.get('xl/worksheets/sheet1.xml').includes('<f>'));
});

test('CSV baseline matches all three shifts', async () => {
  const h = harness(); h.load(); const rows = parseCsv(await h.csv());
  assert.equal(rows.length, 4);
  assert.deepEqual(rows.slice(1).map(r => r.slice(6, 10).map(Number)), [[20, 36, 36, 42], [32, 39, 39, 46], [16, 21, 21, 26]]);
});

test('same-day sample loading does not duplicate reports', () => {
  const h = harness(); h.load(); h.load(); assert.equal(h.app.historyLogs.length, 3);
  assert.equal(h.app.aggregateLogs(h.app.historyLogs).totalHrs, 68);
});

test('empty selections do not export files', async () => {
  const h = harness(); assert.equal(h.exportRows(), null); assert.equal(await h.csv(), null); assert.equal(await h.xlsx(), null);
});

test('Tag and WO isolation applies to filters and exports', () => {
  const h = harness(); h.load(); h.app.historyLogs.push(record('2026-12-28'));
  assert.equal(h.filter('all', '', '', '41022 / WO 88410').length, 3);
  assert.equal(h.exportRows().sheets[0].rows[2][1], 68);
  assert.equal(h.filter('all', '', '', 'DEMO / WO TEST').length, 1);
  assert.equal(h.exportRows().sheets[0].rows[2][1], 8);
  assert.equal(h.filter('all', '', '', 'missing').length, 0);
});

test('custom endpoints remain inclusive and can be open-ended', () => {
  const h = harness(); h.load();
  assert.equal(h.filter('custom', '2026-12-27', '2026-12-27').length, 1);
  assert.equal(h.app.aggregateLogs(h.filter('custom', '2026-12-27', '2026-12-27')).totalHrs, 32);
  assert.equal(h.filter('custom', '', '2026-12-27').length, 2);
  assert.equal(h.filter('custom', '2026-12-27', '').length, 2);
  assert.equal(h.filter('custom', '2026-12-28', '2026-12-26').length, 0);
});

test('undated rows are excluded by date filters but remain visible in All Time', () => {
  const h = harness(); h.app.historyLogs = [record(''), record('2026-12-28')];
  assert.equal(h.filter('week').length, 1); assert.equal(h.filter('month').length, 1);
  assert.equal(h.filter('custom', '2026-12-01', '2026-12-31').length, 1); assert.equal(h.filter('all').length, 2);
});

test('week is bounded Monday to Sunday across a year boundary', () => {
  const h = harness();
  assert.deepEqual(dates(h, 'week', ['2026-12-27', '2026-12-28', '2026-12-31', '2027-01-01', '2027-01-03', '2027-01-04', '2027-01-05']), ['2026-12-28', '2026-12-31', '2027-01-01', '2027-01-03']);
  h.setDate('2027-01-03T12:00:00-05:00');
  assert.deepEqual(dates(h, 'week', ['2026-12-27', '2026-12-28', '2027-01-03', '2027-01-04']), ['2026-12-28', '2027-01-03']);
});

test('month excludes both previous and following months', () => {
  assert.deepEqual(dates(harness(), 'month', ['2026-11-30', '2026-12-01', '2026-12-31', '2027-01-01', '2027-01-05']), ['2026-12-01', '2026-12-31']);
  const jan = harness('2027-01-01T12:00:00-05:00');
  assert.deepEqual(dates(jan, 'month', ['2026-12-31', '2027-01-01', '2027-01-31', '2027-02-01']), ['2027-01-01', '2027-01-31']);
});

test('month boundaries honor leap years', () => {
  assert.deepEqual(dates(harness('2028-02-15T12:00:00-05:00'), 'month', ['2028-01-31', '2028-02-01', '2028-02-29', '2028-03-01']), ['2028-02-01', '2028-02-29']);
  assert.deepEqual(dates(harness('2027-02-15T12:00:00-05:00'), 'month', ['2027-02-01', '2027-02-28', '2027-02-29', '2027-03-01']), ['2027-02-01', '2027-02-28']);
});

test('week boundaries use local calendar dates through both daylight-saving changes', () => {
  assert.deepEqual(dates(harness('2027-03-14T12:00:00-04:00'), 'week', ['2027-03-07', '2027-03-08', '2027-03-14', '2027-03-15']), ['2027-03-08', '2027-03-14']);
  assert.deepEqual(dates(harness('2027-11-07T12:00:00-05:00'), 'week', ['2027-10-31', '2027-11-01', '2027-11-07', '2027-11-08']), ['2027-11-01', '2027-11-07']);
});

test('local late-evening date does not shift to next UTC month', () => {
  const h = harness('2026-12-31T23:30:00-05:00');
  assert.equal(h.app.todayISO(), '2026-12-31');
  assert.deepEqual(dates(h, 'month', ['2026-12-31', '2027-01-01']), ['2026-12-31']);
});

test('fresh runs near month/week boundaries preserve All Time demo totals', () => {
  const jan = harness('2027-01-01T12:00:00-05:00'); jan.load();
  assert.equal(jan.app.aggregateLogs(jan.filter('month')).totalHrs, 16);
  assert.equal(jan.app.aggregateLogs(jan.filter('all')).totalHrs, 68);
  const dec = harness('2026-12-31T12:00:00-05:00'); dec.load();
  assert.equal(dec.app.aggregateLogs(dec.filter('week')).totalHrs, 68);
});

test('stale saved hours cannot change tally, XLSX, CSV, history, report text or sync payload', async () => {
  const h = harness(); h.load(); h.app.historyLogs.forEach(r => { r.totalHrs = 999; });
  h.app.renderTally(); const rows = unstyle(h.exportRows().sheets);
  assert.equal(h.element('k-hrs').textContent, 68);
  assert.equal(rows[0][2][1], 68); assert.equal(rows[1].at(-1)[3], 68);
  assert.deepEqual(rows[2].slice(1).map(r => r[7]), [20, 32, 16]);
  assert.deepEqual(parseCsv(await h.csv()).slice(1).map(r => Number(r[6])), [20, 32, 16]);
  assert.ok(!h.element('historyList').innerHTML.includes('999 hrs'));
  assert.ok(h.app.summary(h.app.historyLogs[0]).includes('TOTAL JOB HOURS: 16'));
  h.app.settings.webhookUrl = 'https://example.invalid/demo-only';
  await h.element('btnSyncSheet').click();
  assert.equal(h.requests.length, 1); assert.equal(h.requests[0].payload.totalHrs, 16);
  assert.ok(h.app.historyLogs.every(r => r.totalHrs === 999), 'read paths do not rewrite stored records');
});

test('missing crew, zero hours and numeric-string imports derive correct totals', () => {
  const h = harness(); h.app.historyLogs = [record('2026-12-28', { employees: undefined, totalHrs: 999 })];
  assert.equal(h.exportRows().sheets[2].rows[1][7], 0);
  h.app.historyLogs = [record('2026-12-28', { totalHrs: 999, employees: [{ name: 'Fictional', iST: '8.25', iOT: '1.5' }, { name: 'Zero', iST: 0, iOT: 0 }] })];
  assert.equal(h.app.aggregateLogs(h.app.historyLogs).totalHrs, 9.75);
  assert.equal(h.exportRows().sheets[2].rows[1][7], 9.75);
  assert.ok(h.app.summary(h.app.historyLogs[0]).includes('= 9.75 hrs'));
});

test('live form and saved totals use named crew rather than a stale DOM total', () => {
  const h = harness(); h.setCrew([{ name: 'Demo lead', iST: 8.25, iOT: 1.5 }, { name: '', iST: 10, iOT: 0 }]);
  h.app.recalcEmp(); assert.equal(h.element('jobTotal').textContent, 9.75);
  assert.equal(h.element('stickyTotal').textContent, 9.75);
  h.element('jobTotal').textContent = 999;
  const report = h.app.collect(); assert.equal(report.totalHrs, 9.75); assert.equal(report.employees.length, 1);
});

test('filtered middle-shift exports reconcile with 32-hour tally', async () => {
  const h = harness(); h.load(); h.app.historyLogs.forEach(r => { r.totalHrs = 999; });
  h.filter('custom', '2026-12-27', '2026-12-27'); const rows = unstyle(h.exportRows().sheets);
  assert.equal(rows[0][2][1], 32); assert.equal(rows[1].at(-1)[3], 32);
  assert.equal(rows[2].length, 2); assert.equal(rows[2][1][7], 32);
  assert.equal(Number(parseCsv(await h.csv())[1][6]), 32);
});

test('legacy insulation rows and stainless jacketing normalization still work', () => {
  const h = harness(); const a = h.app.aggregateLogs([{ employees: [{ name: 'Fictional', iST: 1.25, iOT: 0.5 }], insul: [{ size: '2', pi: 1.5, mw: 2.25 }], ss: [{ size: ' 5.5" ', lf: 3, bands: 4 }] }]);
  assert.deepEqual([a.totalHrs, a.insulTotal, a.jacketLf, a.bands], [1.75, 3.75, 3, 4]);
  assert.equal(a.ss['5.5'].lf, 3);
});

test('XLSX preserves escaped text, Unicode and formula-like strings as text', async () => {
  const h = harness(); const blob = h.app.XlsxExport.createWorkbookBlob([{ name: 'Demo', rows: [['A&B <x> "quote"', '=1+1', 'Hard hat 🪖', 2.25]] }]);
  const xml = unzipStored(new Uint8Array(await blob.arrayBuffer())).get('xl/worksheets/sheet1.xml');
  assert.ok(xml.includes('A&amp;B &lt;x&gt; &quot;quote&quot;'));
  assert.ok(xml.includes('r="B1" t="inlineStr"')); assert.ok(xml.includes('=1+1'));
  assert.ok(xml.includes('Hard hat 🪖')); assert.ok(xml.includes('<c r="D1"><v>2.25</v></c>'));
});

test('Daily Log XLSX and CSV append Misc / Special Sizes without moving existing columns', async () => {
  const h = harness(); h.load();
  const rows = unstyle(h.exportRows().sheets);
  assert.deepEqual(rows[2][0], [
    'Date', 'Day', 'Tag', 'WO', 'Job #', 'Building', 'Customer',
    'Total Hrs', 'Insul LF', 'Jacket LF', 'Bands', 'Complete', 'Submitted By', 'Notes',
    'Misc / Special Sizes'
  ]);
  assert.deepEqual(rows[2].slice(1).map(r => r[14]), ['', '6 x 4" Double-layer MW — 9 LF', '']);
  const sheet3Xml = unzipStored(await h.xlsx()).get('xl/worksheets/sheet3.xml');
  assert.equal(readInlineCell(sheet3Xml, 'O1').value, 'Misc / Special Sizes');
  assert.equal(readInlineCell(sheet3Xml, 'O2'), null);
  assert.equal(readInlineCell(sheet3Xml, 'O3').value, '6 x 4" Double-layer MW — 9 LF');
  assert.equal(readInlineCell(sheet3Xml, 'O4'), null);

  const csvRows = parseCsv(await h.csv());
  assert.deepEqual(csvRows[0], [
    'Date', 'Tag', 'WO', 'Job #', 'Building', 'Customer',
    'Total Hrs', 'Insul LF', 'Jacket LF', 'Bands', 'Complete', 'Submitted By', 'Notes',
    'Misc / Special Sizes'
  ]);
  assert.deepEqual(csvRows.slice(1).map(r => r[13]), ['', '6 x 4" Double-layer MW — 9 LF', '']);
});

test('missing, whitespace-only and legacy array misc values normalize consistently in XLSX and CSV', async () => {
  const h = harness();
  h.app.historyLogs = [
    record('2026-12-28', { tag: 'T4', misc: [{ desc: '20 x 4" PI' }, '', { desc: 'Flat stock — 40 sq ft' }] }),
    record('2026-12-27', { tag: 'T3', misc: ['Line A', '', 'Line B'] }),
    record('2026-12-26', { tag: 'T2', misc: '   \n  ' }),
    record('2026-12-25', { tag: 'T1', misc: undefined })
  ];
  const xlsxMisc = unstyle(h.exportRows().sheets)[2].slice(1).map(r => r[14]);
  const csvMisc = parseCsv(await h.csv()).slice(1).map(r => r[13]);
  const expected = ['', '', 'Line A\nLine B', '20 x 4" PI\nFlat stock — 40 sq ft'];
  assert.deepEqual(xlsxMisc, expected);
  assert.deepEqual(csvMisc, expected);
});

test('misc text with comma, quotes, Unicode and newline round-trips through CSV and XLSX', async () => {
  const h = harness();
  const tricky = '6 x 4" MW, double-layer — 9 LF\nCheck "Unit B" spec ✓';
  h.app.historyLogs = [record('2026-12-28', { misc: tricky })];

  const csvRows = parseCsv(await h.csv());
  assert.equal(csvRows.length, 2);
  assert.equal(csvRows[1].length, 14);
  assert.equal(csvRows[1][13], tricky);

  const sheet3Xml = unzipStored(await h.xlsx()).get('xl/worksheets/sheet3.xml');
  const cell = readInlineCell(sheet3Xml, 'O2');
  assert.ok(cell, 'O2 cell present in Daily Log XML');
  assert.equal(cell.value, tricky);
  assert.ok(cell.attrs.includes('s="4"'), 'multi-line misc cell uses wrap-text style');
});

test('date and tag filters control which misc rows export in XLSX and CSV', async () => {
  const h = harness(); h.load();
  h.app.historyLogs.push(record('2026-12-28', { tag: '99999', wo: '11111', misc: 'Other tag — 12 LF' }));

  h.filter('custom', '2026-12-26', '2026-12-26', '41022 / WO 88410');
  assert.deepEqual(unstyle(h.exportRows().sheets)[2].slice(1).map(r => r[14]), ['']);
  assert.deepEqual(parseCsv(await h.csv()).slice(1).map(r => r[13]), ['']);

  h.filter('custom', '2026-12-27', '2026-12-27', '41022 / WO 88410');
  assert.deepEqual(unstyle(h.exportRows().sheets)[2].slice(1).map(r => r[14]), ['6 x 4" Double-layer MW — 9 LF']);
  assert.deepEqual(parseCsv(await h.csv()).slice(1).map(r => r[13]), ['6 x 4" Double-layer MW — 9 LF']);

  h.filter('all', '', '', '99999 / WO 11111');
  assert.deepEqual(unstyle(h.exportRows().sheets)[2].slice(1).map(r => r[14]), ['Other tag — 12 LF']);
  assert.deepEqual(parseCsv(await h.csv()).slice(1).map(r => r[13]), ['Other tag — 12 LF']);
});

test('stale stored totalHrs of 999 cannot override crew-derived totals while exporting misc text', async () => {
  const h = harness(); h.load();
  h.app.historyLogs.forEach(r => { r.totalHrs = 999; });
  const rows = unstyle(h.exportRows().sheets);
  assert.equal(rows[0][2][1], 68);
  assert.deepEqual(rows[2].slice(1).map(r => [r[7], r[14]]), [
    [20, ''],
    [32, '6 x 4" Double-layer MW — 9 LF'],
    [16, '']
  ]);
  const csvRows = parseCsv(await h.csv());
  assert.deepEqual(csvRows.slice(1).map(r => [Number(r[6]), r[13]]), [
    [20, ''],
    [32, '6 x 4" Double-layer MW — 9 LF'],
    [16, '']
  ]);
});

test('LF, CRLF and standalone CR misc entries all wrap identically in XLSX and round-trip verbatim in CSV', async () => {
  const line1 = '6 x 4" MW, double-layer — 9 LF';
  const line2 = 'Check "Unit B" spec ✓';
  const fixtures = [
    { date: '2026-12-26', tag: 'LE-LF',   raw: `${line1}\n${line2}` },
    { date: '2026-12-27', tag: 'LE-CRLF', raw: `${line1}\r\n${line2}` },
    { date: '2026-12-28', tag: 'LE-CR',   raw: `${line1}\r${line2}` }
  ];
  const expectedNormalized = `${line1}\n${line2}`;

  const h = harness();
  // historyLogs is newest-first; Daily Log and CSV export reverse it to chronological order.
  h.app.historyLogs = fixtures.slice().reverse().map(f => record(f.date, { tag: f.tag, misc: f.raw }));

  const csvRows = parseCsv(await h.csv());
  assert.equal(csvRows.length, 4);
  assert.deepEqual(csvRows.slice(1).map(r => r[13]), fixtures.map(f => f.raw));

  const entries = unzipStored(await h.xlsx());
  const sheet3Xml = entries.get('xl/worksheets/sheet3.xml');
  const stylesXml = entries.get('xl/styles.xml');
  assert.ok(!sheet3Xml.includes('\r'), 'raw Daily Log XML contains no unnormalized CR bytes');
  assert.ok(stylesXml.includes('<alignment wrapText="1" vertical="top"/>'));

  for (const [idx, cellRef] of ['O2', 'O3', 'O4'].entries()) {
    const cell = readInlineCell(sheet3Xml, cellRef);
    assert.ok(cell, `${cellRef} present in raw Daily Log XML`);
    assert.equal(cell.value, expectedNormalized, `${fixtures[idx].tag} normalizes to LF in XLSX`);
    assert.ok(cell.attrs.includes('s="4"'), `${fixtures[idx].tag} selects wrapped style 4`);
  }
  // Verify column O width measured per line (~30 + 4 = 34), not combined two-line length (52 -> capped 48).
  const colOMatch = sheet3Xml.match(/<col min="15" max="15" width="(\d+)" customWidth="1"\/>/);
  assert.ok(colOMatch, 'column O width element present');
  assert.equal(Number(colOMatch[1]), Math.max(line1.length, line2.length, 'Misc / Special Sizes'.length) + 4);
  // Header style 1 and numeric hours cells remain intact.
  assert.ok(sheet3Xml.includes('<c r="O1" t="inlineStr" s="1">'));
  assert.ok(sheet3Xml.includes('<c r="H2"><v>8</v></c>'));
});

test('long single-line misc entries select wrap style 4 while short single-line entries stay unwrapped', async () => {
  const longMisc = '12 x 4" Double-layer MW on north steam header — verify 0.016 SS jacketing overlap & "Unit B" spec ✓ (18 LF)';
  const shortMisc = '6 x 4" Double-layer MW — 9 LF';
  const h = harness();
  h.app.historyLogs = [
    record('2026-12-28', { tag: 'LONG', misc: longMisc }),
    record('2026-12-27', { tag: 'SHORT', misc: shortMisc })
  ];

  const csvRows = parseCsv(await h.csv());
  assert.equal(csvRows[1][13], shortMisc);
  assert.equal(csvRows[2][13], longMisc);

  const sheet3Xml = unzipStored(await h.xlsx()).get('xl/worksheets/sheet3.xml');
  const shortCell = readInlineCell(sheet3Xml, 'O2');
  const longCell = readInlineCell(sheet3Xml, 'O3');
  assert.equal(shortCell.value, shortMisc);
  assert.ok(!shortCell.attrs.includes('s="4"'), 'short single-line entry stays unwrapped');
  assert.equal(longCell.value, longMisc);
  assert.ok(longCell.attrs.includes('s="4"'), 'long single-line entry (>44 chars) uses wrap style 4');
});
