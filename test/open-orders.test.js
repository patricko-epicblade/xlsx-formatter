const { test, before, after } = require('node:test');
const assert = require('node:assert/strict');
const ExcelJS = require('exceljs');
const app = require('../index');

let server;
let base;
before(async () => { await new Promise((r) => { server = app.listen(0, '127.0.0.1', r); }); base = `http://127.0.0.1:${server.address().port}`; });
after(() => new Promise((r) => server.close(r)));
const post = (path, body, raw) => fetch(`${base}${path}`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: raw !== undefined ? raw : JSON.stringify(body) });
const load = async (res) => { const wb = new ExcelJS.Workbook(); await wb.xlsx.load(Buffer.from(await res.arrayBuffer())); return wb.worksheets[0]; };

const sample = () => ({
  title: 'Open Orders - All Customers', asOfLabel: 'November 23, 2026', outputFileName: 'oo.xlsx',
  columns: [{ header: 'PO #', type: 'text' }, { header: 'Ship date', type: 'date' }, { header: 'Amount', type: 'money' }],
  rows: [
    { customer: 'Zeta Co', status: 'Pending', cells: ['P2', '2026-12-01', 50] },
    { customer: 'Acme', status: 'Accepted', cells: ['P1', '2026-11-30', 100] },
    { customer: 'Acme', status: 'Accepted', cells: ['P3', null, 25.5] },
    { customer: 'Unknown', status: 'No estimate found', warn: true, cells: ['P4', null, 5] },
  ],
});

test('open-orders: flat table sorted by customer A-Z, totals on their own tab', async () => {
  const res = await post('/format/open-orders', sample());
  assert.equal(res.status, 200);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(Buffer.from(await res.arrayBuffer()));
  const ws = wb.worksheets[0];
  assert.deepEqual(wb.worksheets.map((w) => w.name), ['Open Orders', 'Totals by customer']);
  assert.deepEqual(ws.getRow(3).values.slice(1), ['Customer', 'Estimate status', 'PO #', 'Ship date', 'Amount']);
  const col1 = [];
  ws.eachRow((r, n) => { if (n > 3) col1.push(String(r.getCell(1).value)); });
  assert.deepEqual(col1, ['Acme', 'Acme', 'Unknown', 'Zeta Co']);
  assert.equal(ws.getRow(4).getCell(2).value, 'Accepted');
  assert.ok(ws.getRow(4).getCell(4).value instanceof Date);
  assert.equal(ws.getRow(6).getCell(1).fill.fgColor.argb, 'FFFFE699');
  assert.equal(ws.views[0].ySplit, 3);
  assert.ok(ws.autoFilter);
  const tot = wb.worksheets[1];
  assert.deepEqual(tot.getRow(1).values.slice(1), ['Customer', 'Lines', 'Amount']);
  assert.deepEqual(tot.getRow(2).values.slice(1), ['Acme', 2, 125.5]);
  assert.deepEqual(tot.getRow(tot.rowCount).values.slice(1), ['GRAND TOTAL', 4, 180.5]);
});

test('open-orders: empty rows still produce a file; bad bodies give 400', async () => {
  const b = sample();
  b.rows = [];
  assert.equal((await post('/format/open-orders', b)).status, 200);
  const bad = sample();
  bad.rows[0].cells = ['only one'];
  assert.equal((await post('/format/open-orders', bad)).status, 400);
  assert.equal((await post('/format/open-orders', null, '{nope')).status, 400);
});

test('customer-list: title, sorted unique names, blank mark column with Dena/Erin dropdown', async () => {
  const res = await post('/format/customer-list', { title: 'Customers for Dena to sort (Dena / Erin)', outputFileName: 'l.xlsx', markHeader: 'Dena or Erin?', choices: ['Dena', 'Erin'], names: ['Zed', 'Alpha', 'alpha ', 'Beta'] });
  assert.equal(res.status, 200);
  const ws = await load(res);
  assert.equal(ws.getCell('A1').value, 'Customers for Dena to sort (Dena / Erin)');
  assert.deepEqual([ws.getCell('B4').value, ws.getCell('B5').value, ws.getCell('B6').value], ['Alpha', 'Beta', 'Zed']);
  assert.equal(ws.getCell('C4').value, null);
  assert.equal(ws.getCell('C4').dataValidation.formulae[0], '"Dena,Erin"');
  assert.equal(ws.rowCount, 6);
  assert.equal((await post('/format/customer-list', { names: [''] })).status, 400);
});

test('open-orders: merges only on the two title rows; noTotal column left out of totals; notes go to the About tab', async () => {
  const b = sample();
  b.columns.push({ header: 'Estimate total', type: 'money', noTotal: true });
  b.rows.forEach((r) => r.cells.push(1000));
  b.notes = ['A note for this run'];
  b.about = { sections: [{ heading: 'Purpose', lines: ['x'] }] };
  const res = await post('/format/open-orders', b);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(Buffer.from(await res.arrayBuffer()));
  for (const w of wb.worksheets.slice(1)) assert.equal(Object.keys(w._merges).length, 0);
  assert.deepEqual(Object.keys(wb.worksheets[0]._merges).map((k) => wb.worksheets[0]._merges[k].top), [1, 2]);
  assert.deepEqual(wb.worksheets[1].getRow(1).values.slice(1), ['Customer', 'Lines', 'Amount']);
  const aboutText = [];
  wb.worksheets[2].eachRow((r) => aboutText.push(String(r.getCell(1).value)));
  assert.ok(aboutText.includes('A note for this run'));
});

test('open-orders: optional last tab "About this report"', async () => {
  const b = sample();
  b.about = { sections: [{ heading: 'Purpose', lines: ['A weekly view.'] }] };
  const res = await post('/format/open-orders', b);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(Buffer.from(await res.arrayBuffer()));
  assert.deepEqual(wb.worksheets.map((w) => w.name), ['Open Orders', 'Totals by customer', 'About this report']);
  assert.equal(wb.worksheets[2].getCell('A3').value, 'Purpose');
  b.about = { sections: [{ heading: 1 }] };
  assert.equal((await post('/format/open-orders', b)).status, 400);
});

test('customer-list: About tab and merges only above the header', async () => {
  const res = await post('/format/customer-list', { names: ['A'], about: { sections: [{ heading: 'Purpose', lines: ['x'] }] } });
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(Buffer.from(await res.arrayBuffer()));
  assert.deepEqual(wb.worksheets.map((w) => w.name), ['Customers', 'About this report']);
  assert.deepEqual(Object.keys(wb.worksheets[0]._merges).map((k) => wb.worksheets[0]._merges[k].top), [1, 2]);
});
