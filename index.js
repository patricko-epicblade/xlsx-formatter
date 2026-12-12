const express = require('express');
const multer = require('multer');
const ExcelJS = require('exceljs');

const app = express();
const upload = multer();

// Customer Usage layout (Erin's changes, 2026-12-01)
// Columns size to their content; descriptions wrap and rows grow to show all of it.
const DESC_MIN_WIDTH = 20;
const DESC_MAX_WIDTH = 60; // ~420 px: longer descriptions wrap onto more lines
const PART_MIN_WIDTH = 12;
const BOLD_FACTOR = 1.1; // part numbers are bold, so a little wider per character
const ROW_HEIGHT_FACTOR = 2;
const BASE_ROW_HEIGHT = 15; // Excel's default row height in points (11 pt font)
const MAX_COL_WIDTH = 255; // Excel's largest column width

// "About this report" last tab (Patrick, 2026-12-12). Files may go to customers,
// so the text is customer-friendly. Patrick (2026-12-12): About tabs go on internal
// reports only, never customer-facing files, so the flag is OFF by default. Opt in
// with aboutTab=true in the form or env CUSTOMER_USAGE_ABOUT_TAB=on.
const ABOUT_TAB_DEFAULT = String(process.env.CUSTOMER_USAGE_ABOUT_TAB || 'off').toLowerCase() === 'on';
const ABOUT_ROWS = [
  ['About this report', 'title'],
  ['Purpose', 'head'],
  ['This report shows how many of each part were used each month, so you can see what is ordered, how it changes over time, and spot parts that slow down or stop.', ''],
  ['Where the data comes from', 'head'],
  ['The data comes from Epic Blade\'s accounting system (QuickBooks). Each month QuickBooks produces a Customer Usage Report. It is read automatically and turned into this file. Columns used: the part number, the part description, the customer, the month, and the quantity used.', ''],
  ['How to read it', 'head'],
  ['One file per customer: this file covers one customer only, named at the top of the Usage Chart tab with the period it covers.', ''],
  ['Part: the part number.', ''],
  ['Description: the part\'s description as entered in QuickBooks (taken from the memo or description field on the transactions; if that is empty, the item\'s own description is used).', ''],
  ['Month columns (YYYY-MM): quantity used in that month. A blank means none that month.', ''],
  ['Total columns: the sum of the months for each year, and the overall total.', ''],
  ['Use the filter arrows on the header row to sort or filter any column. Month columns are grouped, so you can collapse them with the small buttons above the column letters.', ''],
];

// How many lines a wrapped cell needs at a column width (rough: one width
// unit is about one character; words that don't fit move to the next line).
function wrappedLines(value, width) {
  const text = value == null ? '' : String(value);
  if (!text) return 1;
  // A width unit is one digit; letters run a bit wider, so count 85% of it
  // (a row slightly too tall beats a description cut off).
  const perLine = Math.max(1, Math.floor((width || 10) * 0.85) - 1);
  let lines = 0;
  for (const para of text.split(/\r?\n/)) {
    let used = 0;
    let count = 1;
    for (const word of para.split(/\s+/).filter(Boolean)) {
      const len = word.length;
      if (used === 0) {
        used = len;
      } else if (used + 1 + len <= perLine) {
        used += 1 + len;
      } else {
        count++;
        used = len;
      }
      while (used > perLine) {
        count++;
        used -= perLine;
      }
    }
    lines += count;
  }
  return Math.max(1, lines);
}

// Health check route
app.get('/', (req, res) => {
  res.status(200).send('XLSX formatter is running');
});

// Optional GET route for testing
app.get('/format', (req, res) => {
  res.status(200).send('Formatter endpoint is live. Use POST to send a file.');
});

app.post('/format', upload.single('file'), async (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).send('No file uploaded');
    }

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(req.file.buffer);

    const sheet = workbook.worksheets[0];

    const companyName = req.body.companyName || 'Customer';
    const reportStart = req.body.reportStart || '';
    const reportEnd = req.body.reportEnd || '';
    const outputFileName = req.body.outputFileName || 'report.xlsx';

    // Remove the Company column (Patrick, 2026-12-01): each report is one
    // customer and the name is in the title, so the column only left a blank gap.
    for (let col = sheet.columnCount; col >= 1; col--) {
      const h = sheet.getCell(1, col).value;
      if (h != null && /^company$/i.test(String(h).trim())) sheet.spliceColumns(col, 1);
    }

    // Insert top rows
    sheet.spliceRows(
      1,
      0,
      [`Customer Usage Report - ${companyName}`],
      [`Period: ${reportStart} through ${reportEnd}`]
    );

    const headerRowIndex = 3;
    const dataStartRow = headerRowIndex + 1;
    const lastCol = Math.max(sheet.columnCount, 1);
    const lastRow = sheet.rowCount;

    // Merge title rows
    sheet.mergeCells(1, 1, 1, lastCol);
    sheet.mergeCells(2, 1, 2, lastCol);

    // Row 1 / 2: keep visible, left aligned
    sheet.getRow(1).height = 24;
    sheet.getRow(2).height = 20;

    sheet.getCell(1, 1).font = { bold: true, size: 16 };
    sheet.getCell(1, 1).alignment = { horizontal: 'left', vertical: 'middle' };

    sheet.getCell(2, 1).font = { italic: true, size: 12 };
    sheet.getCell(2, 1).alignment = { horizontal: 'left', vertical: 'middle' };

    // Header styling
    const headerRow = sheet.getRow(headerRowIndex);
    headerRow.font = { bold: true };
    headerRow.eachCell((cell) => {
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFBFBFBF' },
      };
      cell.border = {
        top: { style: 'thin' },
        bottom: { style: 'thin' },
      };
      cell.alignment = {
        horizontal: 'center',
        vertical: 'middle',
      };
    });

    // Freeze top rows
    sheet.views = [{ state: 'frozen', ySplit: headerRowIndex }];

    // Identify column types from headers
    const columnInfo = [];
    for (let col = 1; col <= lastCol; col++) {
      const rawHeader = sheet.getCell(headerRowIndex, col).value;
      const headerText = rawHeader == null ? '' : String(rawHeader).trim();
      const isPartColumn = col === 1;
      const isTotalColumn = /TOTAL/i.test(headerText);
      const isDateColumn = /^\d{4}-\d{2}$/.test(headerText);
      const isCompanyColumn = /^company$/i.test(headerText);
      const isDescriptionColumn = /^description$/i.test(headerText);
      const yearMatch = headerText.match(/^(\d{4})/);
      const year = yearMatch ? yearMatch[1] : null;

      columnInfo[col] = {
        headerText,
        isPartColumn,
        isTotalColumn,
        isDateColumn,
        isCompanyColumn,
        isDescriptionColumn,
        year,
      };
    }

    // Group date columns by year only (exclude TOTAL columns)
    for (let col = 1; col <= lastCol; col++) {
      const info = columnInfo[col];
      if (info && info.isDateColumn) {
        sheet.getColumn(col).outlineLevel = 1;
      }
    }
    sheet.properties.outlineLevelCol = 1;

    // Make Company header invisible: white text on white background
    for (let col = 1; col <= lastCol; col++) {
      const info = columnInfo[col];
      if (info.isCompanyColumn) {
        const headerCell = sheet.getCell(headerRowIndex, col);
        headerCell.font = {
          ...(headerCell.font || {}),
          bold: true,
          color: { argb: 'FFFFFFFF' },
        };
        headerCell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFFFFFFF' },
        };
        headerCell.border = {};
      }
    }

    // Table/body formatting
    for (let rowNumber = dataStartRow; rowNumber <= lastRow; rowNumber++) {
      for (let col = 1; col <= lastCol; col++) {
        const cell = sheet.getCell(rowNumber, col);
        const info = columnInfo[col];
        const value = cell.value;

        // Replace numeric 0 with blank
        if (value === 0) {
          cell.value = '';
        }

        // Default alignment
        if (info.isDescriptionColumn) {
          cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
        } else if (info.isPartColumn || info.isCompanyColumn) {
          cell.alignment = { horizontal: 'left', vertical: 'middle' };
        } else if (typeof cell.value === 'number') {
          cell.alignment = { horizontal: 'right', vertical: 'middle' };
        } else {
          cell.alignment = { horizontal: 'center', vertical: 'middle' };
        }

        // Column A bold
        if (info.isPartColumn) {
          cell.font = { ...(cell.font || {}), bold: true };
        }

        // Company column body cells invisible: white text on white background
        if (info.isCompanyColumn) {
          cell.font = { ...(cell.font || {}), color: { argb: 'FFFFFFFF' } };
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: 'FFFFFFFF' },
          };
          continue;
        }

        // TOTAL columns below header: light blue fill + bold text
        if (info.isTotalColumn) {
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: 'FFDDEBF7' },
          };
          cell.font = { ...(cell.font || {}), bold: true };
        }

        // Non-TOTAL numeric data cells (excluding column A): light green fill
        if (
          !info.isPartColumn &&
          !info.isTotalColumn &&
          typeof cell.value === 'number' &&
          cell.value !== 0
        ) {
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: 'FFE2F0D9' },
          };
        }
      }
    }

    // Column widths
    for (let col = 1; col <= lastCol; col++) {
      const info = columnInfo[col];
      const column = sheet.getColumn(col);

      // Part column (Patrick, 2026-12-01): fits the longest part number, bold
      // text included. Title rows are skipped (they're merged across the sheet).
      if (info.isPartColumn) {
        let maxLength = 0;
        column.eachCell({ includeEmpty: true }, (cell, rowNumber) => {
          if (rowNumber < headerRowIndex) return;
          const text = cell.value == null ? '' : String(cell.value);
          maxLength = Math.max(maxLength, text.length);
        });
        column.width = Math.min(Math.max(PART_MIN_WIDTH, Math.ceil(maxLength * BOLD_FACTOR) + 3), MAX_COL_WIDTH);
        continue;
      }

      // Description column (Erin + Patrick, 2026-12-01): every description is
      // always fully visible. The column fits the longest description up to
      // DESC_MAX_WIDTH; longer ones wrap and their row grows (row heights below).
      if (info.isDescriptionColumn) {
        let maxLength = 0;
        column.eachCell({ includeEmpty: true }, (cell, rowNumber) => {
          if (rowNumber < headerRowIndex) return; // skip merged title rows
          const text = cell.value == null ? '' : String(cell.value);
          maxLength = Math.max(maxLength, text.length);
        });
        column.width = Math.max(DESC_MIN_WIDTH, Math.min(maxLength + 3, DESC_MAX_WIDTH));
        continue;
      }

      // Company column: keep it available but visually hidden
      if (info.isCompanyColumn) {
        let maxLength = 0;
        column.eachCell({ includeEmpty: true }, (cell) => {
          const text = cell.value == null ? '' : String(cell.value);
          maxLength = Math.max(maxLength, text.length);
        });
        column.width = Math.max(18, Math.min(maxLength + 2, 30));
        continue;
      }

      // TOTAL columns: fixed width to show full text
      if (info.isTotalColumn) {
        column.width = 17;
        continue;
      }

      // All other columns: autosize
      let maxLength = 10;
      column.eachCell({ includeEmpty: true }, (cell) => {
        const text = cell.value == null ? '' : String(cell.value);
        maxLength = Math.max(maxLength, text.length);
      });
      column.width = Math.min(Math.max(maxLength + 2, 10), 16);
    }

    // Row heights (Erin, 2026-12-01): every row double height, and a row grows
    // when its wrapped description needs more lines. Excel won't auto-fit a row
    // that has a set height, so the line count is estimated here.
    sheet.getRow(1).height = 24 * ROW_HEIGHT_FACTOR;
    sheet.getRow(2).height = 20 * ROW_HEIGHT_FACTOR;
    const descCols = [];
    for (let col = 1; col <= lastCol; col++) {
      if (columnInfo[col].isDescriptionColumn) descCols.push(col);
    }
    for (let rowNumber = headerRowIndex; rowNumber <= lastRow; rowNumber++) {
      let lines = 1;
      if (rowNumber > headerRowIndex) {
        for (const col of descCols) {
          lines = Math.max(lines, wrappedLines(sheet.getCell(rowNumber, col).value, sheet.getColumn(col).width));
        }
      }
      sheet.getRow(rowNumber).height = Math.max(BASE_ROW_HEIGHT * ROW_HEIGHT_FACTOR, lines * BASE_ROW_HEIGHT + 4);
    }

    // Auto filter on header row
    sheet.autoFilter = {
      from: { row: headerRowIndex, column: 1 },
      to: { row: headerRowIndex, column: lastCol },
    };

    // Clean sheet name
    sheet.name = 'Usage Chart';

    // Last tab: About this report (single column, no merged cells)
    const aboutFlag = req.body.aboutTab;
    const includeAbout = aboutFlag == null || aboutFlag === ''
      ? ABOUT_TAB_DEFAULT
      : /^(true|on|yes|1)$/i.test(String(aboutFlag).trim());
    if (includeAbout) {
      const about = workbook.addWorksheet('About this report');
      about.getColumn(1).width = 100;
      for (const [text, kind] of ABOUT_ROWS) {
        const row = about.addRow([text]);
        const cell = row.getCell(1);
        cell.alignment = { vertical: 'top', wrapText: true };
        if (kind === 'title') cell.font = { bold: true, size: 16 };
        else if (kind === 'head') cell.font = { bold: true, size: 12 };
        if (!kind) row.height = Math.max(1, wrappedLines(text, 100)) * BASE_ROW_HEIGHT + 4;
      }
    }

    const buffer = await workbook.xlsx.writeBuffer();

    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    res.setHeader(
      'Content-Disposition',
      `attachment; filename="${outputFileName}"`
    );
    res.setHeader('Content-Length', buffer.length);

    res.end(buffer);
  } catch (error) {
    console.error('Formatting error:', error);
    res.status(500).send(`Formatting error: ${error.message}`);
  }
});

// New JSON endpoints (own routers; JSON parsing is scoped inside them)
app.use('/format/ar-overdue', require('./routes/arOverdue'));
app.use('/format/statement', require('./routes/statement'));
app.use('/format/closed-fa', require('./routes/closedFa'));
app.use('/read/closed-fa', require('./routes/closedFaPrevious'));
app.use('/format/closed-fa-customer', require('./routes/closedFaCustomer'));
app.use('/format/master-order', require('./routes/masterOrder'));
app.use('/format/quote-follow-up', require('./routes/quoteFollowUp'));
app.use('/format/open-orders', require('./routes/openOrders'));
app.use('/format/customer-list', require('./routes/customerList'));

module.exports = app;

if (require.main === module) {
  const PORT = process.env.PORT || 3000;
  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Formatter running on port ${PORT}`);
  });
}