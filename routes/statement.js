const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const {
  MONEY_FMT, DATE_FMT, isoToDate, styleHeaderRow, safeFileName, validateLines, makeRouter,
} = require('./common');

const LOGO_PATH = path.join(__dirname, '..', 'assets', 'logo.png');
const HEADERS = [
  'Epic Invoice #', 'Invoice Date', 'Due Date', 'Days Past Due', 'Open Balance', 'Customer PO #', 'Terms', 'Epic Lot #',
];
const WIDTHS = [16, 14, 14, 15, 16, 16, 14, 13];
// Shown under the totals on every statement (Patrick, 2026-12-12). It replaces the older remit-to
// "please reach out" wording from AR, so only this one contact line appears.
const DISCLAIMER = 'Payment processing time is 2 to 3 days, and if you have any questions, contact accounting@epicbladeindustrial.com.';
const GREY_ITALIC = { italic: true, color: { argb: 'FF808080' } };

// Write a text line across columns 1..lastCol WITHOUT merging cells (merged cells break sorting and
// filtering). Long text is word-wrapped into as many rows as it needs. Column width units are
// roughly one character. Returns the next free row.
function wrappedLine(sheet, row, lastCol, text, font, fill = 0.95) {
  const width = WIDTHS.slice(0, lastCol).reduce((a, b) => a + b, 0);
  const max = Math.floor(width * fill);
  const parts = [];
  let cur = '';
  for (const word of String(text).split(/\s+/).filter(Boolean)) {
    if (cur && (cur + ' ' + word).length > max) { parts.push(cur); cur = word; } else cur = cur ? `${cur} ${word}` : word;
  }
  if (cur || !parts.length) parts.push(cur);
  for (const part of parts) {
    const cell = sheet.getCell(row, 1);
    cell.value = part;
    if (font) cell.font = font;
    cell.alignment = { horizontal: 'left', vertical: 'top' };
    row++;
  }
  return row;
}

// "About this report" tab: plain-text explanation, one cell per line (no merged cells).
const CUSTOMER_ABOUT_LINES = [
  ['title', 'About this statement'],
  ['text', 'This statement lists every open invoice on your account with Epic Blade & Industrial Solutions, LLC, as of the date at the top of the Statement tab.'],
  ['text', ''],
  ['head', 'How to read it'],
  ['bullet', 'Days Past Due shows how many days late an invoice is. "Current" means it is open but not due yet.'],
  ['bullet', 'Credits (credit memos and payments not yet applied) are shown as negative amounts and are subtracted from your balance.'],
  ['bullet', 'Total balance due is everything open, including invoices not yet due. Past due is the part of it that is late.'],
  ['bullet', 'Epic Invoice # and Epic Lot # are our numbers. Customer PO # is the purchase order number you gave us.'],
  ['text', ''],
  ['head', 'Questions'],
  ['text', 'Payment processing time is 2 to 3 days, and if you have any questions, contact accounting@epicbladeindustrial.com.'],
];

function addAboutSheet(workbook, lines) {
  const sheet = workbook.addWorksheet('About this report');
  sheet.getColumn(1).width = 110;
  lines.forEach(([kind, text]) => {
    const r = sheet.addRow([text]);
    const c = r.getCell(1);
    c.alignment = { vertical: 'top', wrapText: true };
    if (kind === 'title') { c.font = { bold: true, size: 16 }; r.height = 24; }
    else if (kind === 'head') c.font = { bold: true };
    if (kind === 'text' || kind === 'bullet') r.height = Math.max(1, Math.ceil(text.length / 105)) * 15;
  });
}

// Off by default (Patrick has not decided whether customers should see it): send includeAbout: true to add it.
const SHOW_ABOUT_DEFAULT = false;

function validate(body) {
  if (!body || typeof body !== 'object' || Array.isArray(body)) return 'Body must be a JSON object';
  const h = body.header;
  if (!h || typeof h !== 'object') return 'header must be an object';
  for (const k of ['addressLines', 'remitToLines']) {
    if (h[k] != null && !Array.isArray(h[k])) return `header.${k} must be an array`;
  }
  const c = body.customer;
  if (!c || typeof c !== 'object') return 'customer must be an object';
  if (typeof c.customer !== 'string' || !c.customer) return 'customer.customer must be a non-empty string';
  const num = (v) => typeof v === 'number' && isFinite(v);
  if (c.totalDue !== undefined) {
    // Full statement: all open invoices, with a total balance and the past-due part of it.
    if (!num(c.totalDue)) return 'customer.totalDue must be a number';
    if (!num(c.pastDue)) return 'customer.pastDue must be a number when totalDue is given';
  } else if (!num(c.netPastDue)) {
    return 'customer.netPastDue must be a number';
  }
  return validateLines(c.lines, 'customer');
}

async function build(body) {
  const header = body.header;
  const cust = body.customer;
  const nonBlank = (arr) => (arr || []).filter((s) => s != null && String(s).trim() !== '');
  const addressLines = nonBlank(header.addressLines);
  const remitToLines = nonBlank(header.remitToLines);
  const ncol = HEADERS.length;

  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Statement', {
    pageSetup: {
      orientation: 'portrait',
      paperSize: 1,
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      margins: { left: 0.5, right: 0.5, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 },
    },
  });
  WIDTHS.forEach((w, i) => { sheet.getColumn(i + 1).width = w; });

  // Top-left: logo if the file exists, else company name
  const hasLogo = fs.existsSync(LOGO_PATH);
  if (hasLogo) {
    const imageId = workbook.addImage({ filename: LOGO_PATH, extension: 'png' });
    // Epic Blade logo is ~2.3:1 (assets/logo.png, 640x278); keep that ratio so it isn't squashed.
    sheet.addImage(imageId, { tl: { col: 0.1, row: 0.1 }, ext: { width: 172, height: 75 } });
    sheet.getRow(1).height = 60;
  } else {
    const c = sheet.getCell(1, 1);
    c.value = header.companyName || '';
    c.font = { bold: true, size: 18 };
    c.alignment = { horizontal: 'left', vertical: 'middle' };
    sheet.getRow(1).height = 30;
  }
  // Top-right: STATEMENT + date
  // Right-aligned in the last column so the text spills left over the empty cells (no merge).
  const t = sheet.getCell(1, ncol);
  t.value = 'STATEMENT';
  t.font = { bold: true, size: 20 };
  t.alignment = { horizontal: 'right', vertical: 'middle' };
  const d = sheet.getCell(2, ncol);
  d.value = `Date: ${body.asOfLabel || ''}`;
  d.alignment = { horizontal: 'right', vertical: 'middle' };

  // Address lines below the logo / name
  let row = 2;
  if (addressLines.length === 0) {
    const a = sheet.getCell(row, 1);
    a.value = '[address to come]';
    a.font = GREY_ITALIC;
    row++;
  } else {
    for (const line of addressLines) {
      // Row 2 shares the line with the "Date:" cell in E:H, so it can only span A:D.
      row = wrappedLine(sheet, row, row === 2 ? 4 : ncol, line);
    }
  }

  row++; // blank
  sheet.getCell(row, 1).value = 'Bill to:';
  row++;
  sheet.getCell(row, 1).value = cust.customer;
  sheet.getCell(row, 1).font = { bold: true };
  row += 2; // blank row between

  const headerRow = sheet.getRow(row);
  HEADERS.forEach((h, i) => { headerRow.getCell(i + 1).value = h; });
  styleHeaderRow(headerRow);
  row++;

  // Subheading rows ("Not yet due", "Credits") between groups of lines (Patrick, 2026-11-22).
  // Only shown when the statement also has past-due lines above them, so a group never sits alone
  // under a heading.
  const isCredit = (l) => typeof l.openBalance === 'number' && l.openBalance < 0;
  const hasOverdue = cust.lines.some((l) => typeof l.daysPastDue === 'number');
  const subheading = (text) => {
    const c = sheet.getCell(row, 1);
    c.value = text;
    c.font = { bold: true, italic: true, color: { argb: 'FF595959' } };
    row++;
  };
  let group = null;
  for (const l of cust.lines) {
    const hasDays = typeof l.daysPastDue === 'number';
    const lineGroup = isCredit(l) ? 'credit' : hasDays ? 'overdue' : 'current';
    if (lineGroup !== group) {
      if (lineGroup === 'current' && hasOverdue) subheading('Not yet due');
      if (lineGroup === 'credit' && group !== null) subheading('Credits');
      group = lineGroup;
    }
    const r = sheet.getRow(row++);
    // Credit rows say what they are ("Credit Memo CM-9001", "Payment"), not a blank Epic Invoice # cell.
    const numText = l.num == null ? '' : String(l.num).trim();
    const creditLabel = [String(l.type || '').trim() || 'Credit', numText].filter(Boolean).join(' ');
    const vals = [
      isCredit(l) ? creditLabel : numText,
      isoToDate(l.date),
      isoToDate(l.dueDate),
      hasDays ? l.daysPastDue : l.current ? 'Current' : null, // current = open but not due yet

      l.openBalance,
      l.poNumber || '',
      l.terms || '',
      l.lotNumber == null ? '' : String(l.lotNumber),
    ];
    vals.forEach((v, i) => { r.getCell(i + 1).value = v; });
    r.getCell(2).numFmt = DATE_FMT;
    r.getCell(3).numFmt = DATE_FMT;
    r.getCell(5).numFmt = MONEY_FMT;
    [1, 2, 3, 4, 6, 7, 8].forEach((n) => {
      r.getCell(n).alignment = { horizontal: 'center', vertical: 'middle' };
    });
    r.getCell(5).alignment = { horizontal: 'right', vertical: 'middle' };
  }

  // Totals: a full statement shows the whole balance and how much of it is past due;
  // an overdue-only statement (no totalDue) keeps the single "Total past due" line.
  // The as-of date sits beside the total so a forwarded or printed statement still says which day
  // it is for. "Past due after credits" is added when credits are on the account and change it.
  const asOf = body.asOfLabel ? ` as of ${body.asOfLabel}` : '';
  const cents = (v) => Math.round(v * 100);
  const totals = [];
  if (typeof cust.totalDue === 'number') {
    totals.push([`Total balance due${asOf}`, cust.totalDue, true], ['Past due', cust.pastDue, false]);
    const creditCents = cust.lines.filter(isCredit).reduce((s, l) => s + cents(l.openBalance), 0);
    const afterCents = Math.max(0, cents(cust.pastDue) + creditCents);
    if (creditCents !== 0 && afterCents !== cents(cust.pastDue)) {
      totals.push(['Past due after credits', afterCents / 100, false]);
    }
  } else {
    totals.push([`Total past due${asOf}`, cust.netPastDue, true]);
  }
  totals.forEach(([label, value, first]) => {
    const tot = sheet.getRow(row++);
    tot.getCell(1).value = label;
    tot.getCell(5).value = value;
    tot.getCell(5).numFmt = MONEY_FMT;
    tot.getCell(5).alignment = { horizontal: 'right', vertical: 'middle' };
    for (let n = 1; n <= ncol; n++) {
      tot.getCell(n).font = { bold: true };
      if (first) tot.getCell(n).border = { top: { style: 'thin' } };
    }
  });

  // Disclaimer right under the totals, where the customer reads the amount owed.
  row++; // blank
  row = wrappedLine(sheet, row, ncol, DISCLAIMER, { bold: true }, 1.0);

  // No remit-to text yet: leave the section off rather than print a placeholder (Patrick,
  // 2026-11-22). validate.js stops statements going past Patrick until the text is set.
  if (remitToLines.length > 0) {
    row++; // blank
    sheet.getCell(row, 1).value = 'Remit to / how to pay:';
    sheet.getCell(row, 1).font = { bold: true };
    row++;
    for (const line of remitToLines) {
      row = wrappedLine(sheet, row, ncol, line);
    }
  }

  const showAbout = body.includeAbout === undefined ? SHOW_ABOUT_DEFAULT : body.includeAbout === true;
  if (showAbout) addAboutSheet(workbook, CUSTOMER_ABOUT_LINES);

  const buffer = await workbook.xlsx.writeBuffer();
  return { buffer, fileName: safeFileName(body.outputFileName, 'Statement.xlsx') };
}

module.exports = makeRouter({ validate, build });
module.exports.DISCLAIMER = DISCLAIMER;
