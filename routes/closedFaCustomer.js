const ExcelJS = require('exceljs');
const {
  DATE_FMT, isoToDate, styleHeaderRow, safeFileName, makeRouter,
} = require('./common');

// Customer-facing Closed FA file: one customer's first-article trials that need a follow-up, with only what the customer may see.
// Patrick's rules (2026-12-12): Lot #, Customer PO #, Description, Ordered, Shipped. No Amount, Status, Outcome, Note, Days since
// invoicing, summary line or About tab. Picking the customers and trials (invoiced 90+ days ago, no Outcome) is done by the caller (n8n).
// No merged cells anywhere, so the table sorts and filters.
const HEADERS = ['Lot #', 'Customer PO #', 'Description', 'Ordered', 'Shipped'];
const WIDTHS = [18, 18, 60, 13, 28];
const STRING_FIELDS = ['lot', 'po', 'description', 'ordered', 'shipped'];

function validate(body) {
  if (!body || typeof body !== 'object' || Array.isArray(body)) return 'Body must be a JSON object';
  if (typeof body.customer !== 'string' || !body.customer.trim()) return 'customer must be a non-empty string';
  if (!Array.isArray(body.rows)) return 'rows must be an array';
  for (let i = 0; i < body.rows.length; i++) {
    const r = body.rows[i];
    if (!r || typeof r !== 'object' || Array.isArray(r)) return `rows[${i}] must be an object`;
    for (const k of STRING_FIELDS) {
      if (r[k] != null && typeof r[k] !== 'string') return `rows[${i}].${k} must be a string`;
    }
    if (r.shippedDates != null && (!Array.isArray(r.shippedDates) || r.shippedDates.some((d) => typeof d !== 'string'))) {
      return `rows[${i}].shippedDates must be an array of strings`;
    }
  }
  return null;
}

async function build(body) {
  const str = (v) => (v == null ? '' : String(v));
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('First Articles', {
    pageSetup: {
      orientation: 'landscape', paperSize: 1, fitToPage: true, fitToWidth: 1, fitToHeight: 0,
      margins: { left: 0.5, right: 0.5, top: 0.5, bottom: 0.5, header: 0.3, footer: 0.3 },
      printTitlesRow: '1:3',
    },
  });
  sheet.addRow([`First Article Report - ${body.customer.trim()}`]);
  sheet.addRow([body.asOfLabel ? `As of ${body.asOfLabel}` : '']);
  sheet.getRow(1).height = 24;
  sheet.getRow(2).height = 20;
  sheet.getCell(1, 1).font = { bold: true, size: 16 };
  sheet.getCell(2, 1).font = { italic: true, size: 12 };
  const headerRow = sheet.addRow(HEADERS);
  styleHeaderRow(headerRow);
  headerRow.height = 24;
  for (let n = 1; n <= HEADERS.length; n++) headerRow.getCell(n).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  WIDTHS.forEach((w, i) => { sheet.getColumn(i + 1).width = w; });

  if (body.rows.length === 0) sheet.addRow(['No first articles to follow up']).font = { italic: true };
  for (const l of body.rows) {
    // Exactly one ship date -> a real Excel date; several dates (or none) stay text.
    let dates = Array.isArray(l.shippedDates) ? l.shippedDates : null;
    if (!dates) dates = /^\d{2}\/\d{2}\/\d{4}$/.test(str(l.shipped)) ? [l.shipped.slice(6) + '-' + l.shipped.slice(0, 2) + '-' + l.shipped.slice(3, 5)] : [];
    const shipped = dates.length === 1 && isoToDate(dates[0]) ? isoToDate(dates[0]) : str(l.shipped);
    const r = sheet.addRow([str(l.lot), str(l.po), str(l.description), isoToDate(l.ordered), shipped]);
    for (let n = 1; n <= HEADERS.length; n++) r.getCell(n).alignment = { horizontal: 'left', vertical: 'top', wrapText: n === 3 };
    r.getCell(4).numFmt = DATE_FMT;
    r.getCell(4).alignment = { horizontal: 'center', vertical: 'top' };
    if (shipped instanceof Date) { r.getCell(5).numFmt = DATE_FMT; r.getCell(5).alignment = { horizontal: 'center', vertical: 'top' }; }
  }

  sheet.views = [{ state: 'frozen', ySplit: 3 }];
  sheet.autoFilter = { from: { row: 3, column: 1 }, to: { row: 3, column: HEADERS.length } };
  const buffer = await workbook.xlsx.writeBuffer();
  return { buffer, fileName: safeFileName(body.outputFileName, 'First_Article_Report.xlsx') };
}

module.exports = makeRouter({ validate, build });
module.exports.HEADERS = HEADERS;
