const test = require('node:test');
const assert = require('node:assert/strict');
const express = require('express');
const ExcelJS = require('exceljs');
const router = require('../routes/closedFaCustomer');

// Own tiny app so the test does not depend on how index.js mounts the route.
async function post(body) {
  const app = express();
  app.use('/format/closed-fa-customer', router);
  const server = await new Promise((r) => { const s = app.listen(0, '127.0.0.1', () => r(s)); });
  try {
    return await fetch(`http://127.0.0.1:${server.address().port}/format/closed-fa-customer`, {
      method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body),
    }).then(async (res) => ({ status: res.status, headers: res.headers, buf: Buffer.from(await res.arrayBuffer()) }));
  } finally { server.close(); }
}
const rows = [
  { lot: '81882FA', po: 'PO-7', description: 'Widget trial\nline 2', ordered: '2026-03-01', shipped: '03/20/2026', shippedDates: ['2026-03-20'], amount: 999, outcome: 'secret', note: 'internal', status: 'Converted', daysSinceInvoice: 200 },
  { lot: '81883FA', po: '', description: 'Other', ordered: '2026-04-01', shipped: '04/02/2026, 04/09/2026', shippedDates: ['2026-04-02', '2026-04-09'] },
];

test('customer file shows only Lot #, Customer PO #, Description, Ordered, Shipped; no merges, no About tab, no internal data', async () => {
  const res = await post({ customer: 'Acme Corp', asOfLabel: 'December 14, 2026', outputFileName: 'Acme - First Article Report.xlsx', rows });
  assert.equal(res.status, 200);
  assert.match(res.headers.get('content-disposition'), /Acme - First Article Report\.xlsx/);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(res.buf);
  assert.equal(wb.worksheets.length, 1);
  const ws = wb.worksheets[0];
  assert.equal(ws.getCell('A1').value, 'First Article Report - Acme Corp');
  assert.equal(ws.getCell('A2').value, 'As of December 14, 2026');
  assert.deepEqual([1, 2, 3, 4, 5].map((c) => ws.getCell(3, c).value), ['Lot #', 'Customer PO #', 'Description', 'Ordered', 'Shipped']);
  assert.equal(ws.getCell(3, 6).value, null);
  assert.equal(ws.rowCount, 5);
  assert.equal(ws.getCell('A4').value, '81882FA');
  assert.equal(ws.getCell('B4').value, 'PO-7');
  assert.equal(ws.getCell('C4').value, 'Widget trial\nline 2');
  assert.ok(ws.getCell('D4').value instanceof Date);
  assert.ok(ws.getCell('E4').value instanceof Date);
  assert.equal(ws.getCell('E5').value, '04/02/2026, 04/09/2026');
  assert.deepEqual(ws.model.merges || [], []);
  assert.equal(String(ws.autoFilter), 'A3:E3');
  const all = ws.getSheetValues().flat().map(String).join('|');
  for (const hidden of ['999', 'secret', 'internal', 'Converted', '200']) assert.ok(!all.includes(hidden), hidden);
});

test('customer file: bad bodies are rejected, an empty list gets a placeholder', async () => {
  assert.equal((await post({ rows })).status, 400);
  assert.equal((await post({ customer: 'A', rows: 'x' })).status, 400);
  assert.equal((await post({ customer: 'A', rows: [{ lot: 5 }] })).status, 400);
  const res = await post({ customer: 'A', rows: [] });
  assert.equal(res.status, 200);
});
