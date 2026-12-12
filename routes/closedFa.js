const ExcelJS = require('exceljs');
const {
  DATE_FMT, isoToDate, styleHeaderRow, safeFileName, makeRouter,
} = require('./common');

// Suggested Outcome values: the dropdown, the header hint, the off-list highlight and the summary line all read this one list.
// Other text is still allowed (see the data validation below).
const OUTCOME_VALUES = ['CEB', 'Cancelled', 'Passed', 'Failed', 'Pending'];
// Column numbers (1-based). Everything below reads these, so adding a column means changing HEADERS, WIDTHS and this block.
const COL = { po: 4, desc: 5, amount: 6, ordered: 7, shipped: 8, days: 9, outcome: 11, note: 12 };
const OUTCOME_COL = COL.outcome;
// An order invoiced this many days ago or more with no Outcome typed gets its "Days since invoicing" cell highlighted.
const FOLLOW_UP_DAYS = 90;
const HEADERS = [
  'Customer', 'FA #', 'Lot #', 'Customer PO #', 'Description', 'Amount', 'Ordered', 'Shipped', 'Days since invoicing', 'Status',
  `Outcome (e.g. ${OUTCOME_VALUES.join(', ')})`, 'Note',
];
const WIDTHS = [30, 12, 16, 18, 60, 14, 13, 28, 12, 12, 26, 28];
const FOLLOW_UP_FILL = { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFF8CBAD' }, fgColor: { argb: 'FFF8CBAD' } };
const RED_FONT = { color: { argb: 'FFC00000' } };
const OFF_LIST_FILL = { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFF2CC' }, fgColor: { argb: 'FFFFF2CC' } };
const SUBTOTAL_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE7E6E6' } };
const AMOUNT_FMT = '$#,##0.00';
const REMAKE_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2F2' } };
const OPTIONAL_STRINGS = ['po', 'estimateNum', 'lot', 'description', 'ordered', 'shipped', 'status', 'outcome', 'note', 'section'];

function validate(body) {
  if (!body || typeof body !== 'object' || Array.isArray(body)) return 'Body must be a JSON object';
  if (!Array.isArray(body.rows)) return 'rows must be an array';
  for (let i = 0; i < body.rows.length; i++) {
    const r = body.rows[i];
    if (!r || typeof r !== 'object' || Array.isArray(r)) return `rows[${i}] must be an object`;
    if (typeof r.customer !== 'string' || !r.customer.trim()) return `rows[${i}].customer must be a non-empty string`;
    if (typeof r.faNumber !== 'string' || !r.faNumber.trim()) return `rows[${i}].faNumber must be a non-empty string`;
    if (typeof r.amount !== 'number' || !isFinite(r.amount)) return `rows[${i}].amount must be a number`;
    if (typeof r.remake !== 'boolean') return `rows[${i}].remake must be a boolean`;
    for (const k of OPTIONAL_STRINGS) {
      if (r[k] != null && typeof r[k] !== 'string') return `rows[${i}].${k} must be a string`;
    }
    if (r.shippedFromOriginal != null && typeof r.shippedFromOriginal !== 'boolean') return `rows[${i}].shippedFromOriginal must be a boolean`;
    if (r.daysSinceInvoice != null && (typeof r.daysSinceInvoice !== 'number' || !isFinite(r.daysSinceInvoice))) return `rows[${i}].daysSinceInvoice must be a number`;
    if (r.shippedDates != null && (!Array.isArray(r.shippedDates) || r.shippedDates.some((d) => typeof d !== 'string'))) {
      return `rows[${i}].shippedDates must be an array of strings`;
    }
  }
  if (body.notCarried != null) {
    if (!Array.isArray(body.notCarried)) return 'notCarried must be an array';
    for (let i = 0; i < body.notCarried.length; i++) {
      const n = body.notCarried[i];
      if (!n || typeof n !== 'object' || Array.isArray(n)) return `notCarried[${i}] must be an object`;
      for (const k of ['faNumber', 'customer', 'outcome', 'note']) {
        if (n[k] != null && typeof n[k] !== 'string') return `notCarried[${i}].${k} must be a string`;
      }
    }
  }
  return null;
}

/** One-line summary for row 2, e.g. "126 trials | 111 shipped | 15 not shipped | 5 outcomes entered (4 CEB, 1 Cancelled) | 121 open | 40 to follow up (90+ days since invoicing, no outcome)". */
function summaryLine(rows, notCarried) {
  const shipped = rows.filter((r) => r.shipped || (Array.isArray(r.shippedDates) && r.shippedDates.length)).length;
  const parts = [`${rows.length} ${rows.length === 1 ? 'trial' : 'trials'}`, `${shipped} shipped`, `${rows.length - shipped} not shipped`];
  // An Outcome counts as entered when it is not blank and not the generated "Remake" marker.
  const entered = rows.filter((r) => { const o = String(r.outcome || '').trim(); return o && o !== 'Remake'; });
  const detail = [];
  for (const v of OUTCOME_VALUES) {
    const n = entered.filter((r) => String(r.outcome).trim().toLowerCase() === v.toLowerCase()).length;
    if (n) detail.push(`${n} ${v}`);
  }
  const other = entered.length - detail.reduce((t, d) => t + parseInt(d, 10), 0);
  if (other) detail.push(`${other} other`);
  parts.push(`${entered.length} ${entered.length === 1 ? 'outcome' : 'outcomes'} entered${detail.length ? ` (${detail.join(', ')})` : ''}`);
  parts.push(`${rows.length - entered.length} open`);
  // Same test as the highlight in the sheet: invoiced FOLLOW_UP_DAYS+ days ago and no outcome entered.
  const followUp = rows.filter((r) => typeof r.daysSinceInvoice === 'number' && r.daysSinceInvoice >= FOLLOW_UP_DAYS && !entered.includes(r)).length;
  parts.push(`${followUp} to follow up (${FOLLOW_UP_DAYS}+ days since invoicing, no outcome)`);
  if (notCarried && notCarried.length) parts.push(`${notCarried.length} typed ${notCarried.length === 1 ? 'edit' : 'edits'} not carried over (see sheet)`);
  return parts.join(' | ');
}

const ABOUT = [
  ['Purpose', [
    'For sales to follow up on closed first articles (FA trials) to see if there is more business in that opportunity.',
    'Each row is one FA trial: who ordered it, what it was, when it was ordered and invoiced, and how it turned out.',
  ]],
  ['Where the data comes from', [
    'QuickBooks report "SA - Closed FA": Transaction List by Date, all dates, Transaction type = Estimate and Invoice, emailed automatically every 3 months (the 1st of January, April, July and October).',
    'Columns used: Date, Transaction type, Num, Name, Memo, Lot Number, Estimate status, Amount and P. O. # (the customer PO number).',
    'Estimates for deleted customers are skipped.',
  ]],
  ['How it is read', [
    'An FA trial is an estimate whose Num, or whose Lot Number, is 5 digits followed by FA (or MFA). A trailing R (FAR) marks a remake.',
    'Invoices are matched to a trial by the full lot number (for example 81882FA). The Shipped column lists the invoice dates, oldest first. A trial with no matching invoice is noted "Not shipped".',
    'Remakes are tied to the original trial with the same 5-digit lot number, even for a different customer. They sit under the original in its customer group. If a remake has no ship date of its own it shows the original\'s date in red and says so in the Note.',
    'Days since invoicing = the date this report was run minus the first invoice date. It is blank when nothing has been invoiced.',
    'Customer PO # comes from the estimate, or from the matching invoice when the estimate has none.',
  ]],
  ['Outcome and Note carry over', [
    `Outcome and Note are filled in by hand (suggested Outcomes: ${OUTCOME_VALUES.join(', ')}; any other text is allowed and turns yellow).`,
    'Each quarter the newest earlier report is read and what was typed is copied into the new report, matched by FA #. New trials are noted "New since last report". Typed entries whose FA # is no longer in the report are listed on the "Not carried over" tab.',
  ]],
  [`The ${FOLLOW_UP_DAYS}-day highlight`, [
    `The Days since invoicing cell turns orange when it is ${FOLLOW_UP_DAYS} days or more and no Outcome has been entered: an order invoiced three months ago with no outcome is due a follow-up call. It clears by itself when an Outcome is typed. The summary line at the top counts these.`,
  ]],
  ['Using the table', [
    'Rows are grouped by customer (A to Z), newest trial first. The table starts at the header row and has no merged cells, so you can filter and sort by any column.',
  ]],
];

function addAboutSheet(workbook) {
  const ws = workbook.addWorksheet('About this report');
  ws.getColumn(1).width = 30;
  ws.getColumn(2).width = 120;
  ws.addRow(['About this report']).font = { bold: true, size: 16 };
  ws.addRow([]);
  for (const [heading, lines] of ABOUT) {
    const first = ws.addRow([heading, lines[0]]);
    first.getCell(1).font = { bold: true };
    first.getCell(1).alignment = { vertical: 'top' };
    first.getCell(2).alignment = { vertical: 'top', wrapText: true };
    for (const line of lines.slice(1)) {
      const r = ws.addRow(['', line]);
      r.getCell(2).alignment = { vertical: 'top', wrapText: true };
    }
    ws.addRow([]);
  }
}

async function build(body) {
  const companyName = body.companyName || 'Customer';
  const asOfLabel = body.asOfLabel || '';
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Closed FA', {
    pageSetup: {
      orientation: 'landscape',
      paperSize: 1,
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      margins: { left: 0.5, right: 0.5, top: 0.5, bottom: 0.5, header: 0.3, footer: 0.3 },
      printTitlesRow: '1:3',
    },
  });

  sheet.addRow([`Closed FA (First Article) Report - ${companyName}`]);
  sheet.addRow([`As of ${asOfLabel}`]);
  sheet.mergeCells(1, 1, 1, HEADERS.length);
  sheet.mergeCells(2, 1, 2, 2);
  sheet.mergeCells(2, 3, 2, HEADERS.length);
  sheet.getRow(1).height = 24;
  sheet.getRow(2).height = 20;
  sheet.getCell(1, 1).font = { bold: true, size: 16 };
  sheet.getCell(1, 1).alignment = { horizontal: 'left', vertical: 'middle' };
  sheet.getCell(2, 1).font = { italic: true, size: 12 };
  sheet.getCell(2, 1).alignment = { horizontal: 'left', vertical: 'middle' };
  sheet.getCell(2, 3).value = summaryLine(body.rows, body.notCarried);
  sheet.getCell(2, 3).font = { size: 11 };
  sheet.getCell(2, 3).alignment = { horizontal: 'left', vertical: 'middle' };

  const headerRow = sheet.addRow(HEADERS);
  styleHeaderRow(headerRow);
  headerRow.height = 32;
  for (let n = 1; n <= HEADERS.length; n++) headerRow.getCell(n).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  headerRow.getCell(COL.shipped).note = 'Red = the remake has no ship date of its own; this is the ship date of the original order.';
  headerRow.getCell(COL.days).note = `Run date minus the first invoice date. Highlighted when it is ${FOLLOW_UP_DAYS} days or more and no Outcome is entered: time to follow up.`;
  WIDTHS.forEach((w, i) => { sheet.getColumn(i + 1).width = w; });

  if (body.rows.length === 0) {
    const r = sheet.addRow(['No FA trials found']);
    r.font = { italic: true };
  }

  const str = (v) => (v == null ? '' : String(v));
  // Customer sections: the customer's divider row (name, trial count, total amount) comes first, then its trials.
  // A remake keeps its own customer name but sits in its original's section (row.section).
  const sectionOf = (l) => l.section || l.customer;
  const totals = new Map();
  for (const l of body.rows) {
    const t = totals.get(sectionOf(l)) || { n: 0, sum: 0 };
    t.n += 1;
    t.sum += l.amount;
    totals.set(sectionOf(l), t);
  }
  let prevSection = null;
  const dataRowNums = [];
  for (const l of body.rows) {
    if (sectionOf(l) !== prevSection) {
      prevSection = sectionOf(l);
      const t = totals.get(prevSection);
      const d = sheet.addRow([prevSection, `${t.n} ${t.n === 1 ? 'trial' : 'trials'}`, '', '', '', Math.round(t.sum * 100) / 100]);
      for (let n = 1; n <= HEADERS.length; n++) {
        const c = d.getCell(n);
        c.font = { bold: true };
        c.fill = SUBTOTAL_FILL;
        c.border = { top: { style: 'thin' } };
        c.alignment = { horizontal: 'left', vertical: 'middle' };
      }
      d.getCell(COL.amount).numFmt = AMOUNT_FMT;
      d.getCell(COL.amount).alignment = { horizontal: 'right', vertical: 'middle' };
    }
    // Exactly one ship date -> a real Excel date; several dates (or none) stay text.
    let dates = Array.isArray(l.shippedDates) ? l.shippedDates : null;
    if (!dates) dates = /^\d{2}\/\d{2}\/\d{4}$/.test(str(l.shipped)) ? [l.shipped.slice(6) + '-' + l.shipped.slice(0, 2) + '-' + l.shipped.slice(3, 5)] : [];
    const shippedCell = dates.length === 1 && isoToDate(dates[0]) ? isoToDate(dates[0]) : str(l.shipped);
    const r = sheet.addRow([
      l.customer, l.faNumber, str(l.lot), str(l.po), str(l.description), l.amount,
      isoToDate(l.ordered), shippedCell, l.daysSinceInvoice == null ? null : l.daysSinceInvoice, str(l.status), str(l.outcome), str(l.note),
    ]);
    dataRowNums.push(r.number);
    for (let n = 1; n <= HEADERS.length; n++) {
      const c = r.getCell(n);
      c.alignment = { horizontal: 'left', vertical: 'middle' };
      if (l.remake) c.fill = REMAKE_FILL;
    }
    r.getCell(COL.desc).alignment = { horizontal: 'left', vertical: 'top', wrapText: true };
    r.getCell(COL.shipped).alignment = shippedCell instanceof Date
      ? { horizontal: 'center', vertical: 'middle' }
      : { horizontal: 'left', vertical: 'top', wrapText: true };
    if (shippedCell instanceof Date) r.getCell(COL.shipped).numFmt = DATE_FMT;
    if (l.shippedFromOriginal && shippedCell !== '') r.getCell(COL.shipped).font = RED_FONT;
    r.getCell(COL.days).alignment = { horizontal: 'center', vertical: 'middle' };
    r.getCell(COL.note).alignment = { horizontal: 'left', vertical: 'top', wrapText: true };
    r.getCell(COL.amount).numFmt = AMOUNT_FMT;
    r.getCell(COL.amount).alignment = { horizontal: 'right', vertical: 'middle' };
    r.getCell(COL.ordered).numFmt = DATE_FMT;
    r.getCell(COL.ordered).alignment = { horizontal: 'center', vertical: 'middle' };
  }

  // Outcome: dropdown of suggestions, but any other text is allowed (no error alert); off-list text gets a light yellow fill.
  // Generated "Remake..." outcomes are not highlighted.
  // Data rows only (not customer divider rows). Contiguous runs of data rows (between dividers) each get one validation range
  // and one conditional format, so no two ranges ever overlap.
  const colL = String.fromCharCode(64 + OUTCOME_COL);
  const blocks = [];
  for (const rn of dataRowNums) {
    const last = blocks[blocks.length - 1];
    if (last && last[1] === rn - 1) last[1] = rn; else blocks.push([rn, rn]);
  }
  const validation = {
    type: 'list', allowBlank: true, formulae: [`"${OUTCOME_VALUES.join(',')}"`],
    showInputMessage: true, promptTitle: 'Outcome', prompt: `Pick one (${OUTCOME_VALUES.join(', ')}) or type your own.`,
  };
  // showErrorMessage is deliberately never set: typing any other text must work without an alert.
  // One validation per block, added as a range. Never set cell.dataValidation on column J: exceljs merges per-cell rules into overlapping ranges.
  for (const [from, to] of blocks) sheet.dataValidations.add(`${colL}${from}:${colL}${to}`, { ...validation });
  blocks.forEach(([from, to], i) => {
    sheet.addConditionalFormatting({
      ref: `${colL}${from}:${colL}${to}`,
      rules: [{
        type: 'expression', priority: i + 1, style: { fill: OFF_LIST_FILL },
        formulae: [`AND(TRIM(${colL}${from})<>"",LEFT(${colL}${from},6)<>"Remake",NOT(OR(${OUTCOME_VALUES.map((v) => `${colL}${from}="${v}"`).join(',')})))`],
      }],
    });
  });

  // Follow-up highlight on "Days since invoicing": 90+ days and Outcome blank (or only the generated "Remake" marker).
  // Conditional formatting, so it clears as soon as someone types an Outcome.
  const dayL = String.fromCharCode(64 + COL.days);
  blocks.forEach(([from, to], i) => {
    sheet.addConditionalFormatting({
      ref: `${dayL}${from}:${dayL}${to}`,
      rules: [{
        type: 'expression', priority: blocks.length + i + 1, style: { fill: FOLLOW_UP_FILL },
        formulae: [`AND(ISNUMBER(${dayL}${from}),${dayL}${from}>=${FOLLOW_UP_DAYS},OR(TRIM(${colL}${from})="",TRIM(${colL}${from})="Remake"))`],
      }],
    });
  });

  sheet.views = [{ state: 'frozen', ySplit: 3 }];
  sheet.autoFilter = {
    from: { row: 3, column: 1 },
    to: { row: 3, column: HEADERS.length },
  };

  // Typed Outcome / Note from the previous report whose FA # is not in this report: listed so nothing typed is lost silently.
  if (Array.isArray(body.notCarried) && body.notCarried.length) {
    const nc = workbook.addWorksheet('Not carried over');
    nc.addRow(['Typed in the previous report, but the FA # is not in this report. Copy anything you still need.']).font = { italic: true };
    styleHeaderRow(nc.addRow(['FA #', 'Customer', 'Outcome', 'Note']));
    [14, 30, 22, 50].forEach((w, i) => { nc.getColumn(i + 1).width = w; });
    for (const n of body.notCarried) nc.addRow([str(n.faNumber), str(n.customer), str(n.outcome), str(n.note)]);
  }

  addAboutSheet(workbook);

  const buffer = await workbook.xlsx.writeBuffer();
  return { buffer, fileName: safeFileName(body.outputFileName, 'Closed_FA_Report.xlsx') };
}

module.exports = makeRouter({ validate, build });
module.exports.OUTCOME_VALUES = OUTCOME_VALUES;
module.exports.summaryLine = summaryLine;
module.exports.FOLLOW_UP_DAYS = FOLLOW_UP_DAYS;
