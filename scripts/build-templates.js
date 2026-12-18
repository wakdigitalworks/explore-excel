/**
 * Generates the downloadable .xlsx templates into public/downloads/.
 *
 * Built from code rather than hand-edited in Excel so a formatting decision is
 * made once and every workbook inherits it.
 *
 * Run with:  npm run build:templates
 * Verify with: npm run verify:templates   (opens each one in real Excel)
 *
 * House rules, enforced by the helpers below:
 *   - the palette matches the original templates exactly (see PALETTE)
 *   - gridlines are off on every sheet
 *   - no merged cells anywhere; centerAcross does the same job without the
 *     damage (see content/blog/merged-cells.mdx)
 *   - every column has an explicit width wide enough for its contents, so
 *     nothing ever renders as ####
 *   - data validation is applied ONCE per contiguous range. Applying it cell by
 *     cell produced overlapping sqref regions, which is invalid in xlsx and is
 *     what made Excel offer to repair these files.
 *   - conditional formatting fills use bgColor, which is what a differential
 *     format (dxf) expects; fgColor there is silently wrong.
 */

const ExcelJS = require('exceljs');
const path = require('node:path');
const fs = require('node:fs');

const OUT = path.join(__dirname, '..', 'public', 'downloads');

// ---------------------------------------------------------------
// Palette — lifted from the original templates so the new ones match
// ---------------------------------------------------------------

const GREEN = 'FF0F6E56'; // primary, header fills
const GREEN_DK = 'FF0A4A3A'; // headings on light backgrounds
const MINT = 'FFE1F5EE'; // banding, secondary fills
const MINT_PALE = 'FFC6E4D9'; // rules inside green areas
const CREAM = 'FFFFFDF0'; // cells the reader is meant to type in
const PAPER = 'FFFAFAF8'; // page background tint
const WHITE = 'FFFFFFFF';
const INK = 'FF141414'; // body text
const MUTED = 'FF4A4A48'; // secondary text
const RED = 'FF7A2020'; // over budget, absent, overdue
const AMBER = 'FF7A5410'; // approaching a limit
const LINE = 'FFE4E4E0'; // borders

/**
 * The financial-modeling convention the original templates already follow and
 * the website documents: blue for cells you type into, black for calculated
 * cells, green shading for totals. Keep it — finance and audit readers rely on
 * it without being told.
 */
const INPUT = 'FF0000FF';

/**
 * Two visual themes.
 *
 * `house` reproduces the eight original hand-built workbooks exactly: Arial 10
 * throughout, accounting number formats with negatives in parentheses and a
 * dash for zero, and a solid green banner with white type.
 *
 * `modern` is the lighter treatment — Calibri body text, explicit dollar signs,
 * a white title block with the heading in dark green. Kept so the two can be
 * compared side by side before settling on one for the whole library.
 *
 * Templates call setTheme() as their first statement. Everything downstream
 * reads these bindings at call time, so switching themes needs no other change.
 */
const THEMES = {
  house: {
    headFont: 'Arial',
    bodyFont: 'Arial',
    money: '#,##0;(#,##0);-',
    money2: '#,##0.00;(#,##0.00);"-"',
    date: 'dd-mmm-yy',
    pct: '0.0%;(0.0%);-',
    greenBanner: true,
  },
  modern: {
    headFont: 'Arial',
    bodyFont: 'Calibri',
    money: '"$"#,##0.00',
    money2: '"$"#,##0.00',
    date: 'mmm d, yyyy',
    pct: '0.0%',
    greenBanner: false,
  },
};

let THEME = THEMES.house;
let HEAD_FONT = THEME.headFont;
let BODY_FONT = THEME.bodyFont;
let USD = THEME.money;
let USD2 = THEME.money2;
let DATE = THEME.date;
let PCT = THEME.pct;

function setTheme(name) {
  THEME = THEMES[name];
  if (!THEME) throw new Error(`Unknown theme: ${name}`);
  HEAD_FONT = THEME.headFont;
  BODY_FONT = THEME.bodyFont;
  USD = THEME.money;
  USD2 = THEME.money2;
  DATE = THEME.date;
  PCT = THEME.pct;
}

const thin = { style: 'thin', color: { argb: LINE } };
const box = { top: thin, left: thin, bottom: thin, right: thin };

const fill = (argb) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
/** Conditional-format fills live in a dxf, where solid fills use bgColor. */
const cfFill = (argb) => ({ type: 'pattern', pattern: 'solid', bgColor: { argb } });

const body = (opts = {}) => ({ name: BODY_FONT, size: 10, color: { argb: INK }, ...opts });
const head = (opts = {}) => ({ name: HEAD_FONT, size: 10, bold: true, color: { argb: WHITE }, ...opts });

/**
 * Sets column widths, freezes panes, turns gridlines off and configures print.
 * Must be called before any cell is written -- assigning ws.columns afterwards
 * rebuilds the column collection.
 */
function setup(ws, { widths, freeze = [0, 0], landscape = false, titleRow = 0 }) {
  ws.columns = widths.map((w) => ({ width: w }));
  ws.views = [
    {
      state: freeze[0] || freeze[1] ? 'frozen' : 'normal',
      xSplit: freeze[0] || undefined,
      ySplit: freeze[1] || undefined,
      showGridLines: false,
      zoomScale: 100,
    },
  ];
  ws.pageSetup = {
    orientation: landscape ? 'landscape' : 'portrait',
    paperSize: 1, // US Letter
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    horizontalCentered: true,
    margins: { left: 0.4, right: 0.4, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 },
  };
  // Long tables repeat their header row on every printed page.
  if (titleRow) ws.pageSetup.printTitlesRow = `${titleRow}:${titleRow}`;
  ws.headerFooter = { oddFooter: '&L&9Explore Excel&R&9Page &P of &N' };
}

/**
 * The green banner every original sheet opens with: white 16pt title on row 1,
 * a pale-green byline on row 2, both running the full width of the sheet.
 *
 * The originals merge those rows. This fills each cell and lets the text
 * overflow instead, which looks identical and keeps the no-merged-cells rule
 * intact — merging a header is harmless, but the rule is easier to hold to
 * without exceptions.
 */
function titleBlock(ws, row, text, subtitle, lastCol) {
  if (!THEME.greenBanner) {
    // modern: dark green heading on white, centered across the sheet.
    const t = ws.getCell(row, 1);
    t.value = text;
    t.font = { name: HEAD_FONT, size: 15, bold: true, color: { argb: GREEN_DK } };
    for (let c = 1; c <= lastCol; c++) {
      ws.getCell(row, c).alignment = { horizontal: 'centerContinuous', vertical: 'middle' };
    }
    ws.getRow(row).height = 26;

    if (subtitle) {
      const s = ws.getCell(row + 1, 1);
      s.value = subtitle;
      s.font = { name: BODY_FONT, size: 10, italic: true, color: { argb: MUTED } };
      for (let c = 1; c <= lastCol; c++) {
        ws.getCell(row + 1, c).alignment = { horizontal: 'centerContinuous' };
      }
      ws.getRow(row + 1).height = 16;
    }
    return;
  }

  for (let c = 1; c <= lastCol; c++) {
    const cell = ws.getCell(row, c);
    cell.fill = fill(GREEN);
    cell.font = { name: HEAD_FONT, size: 16, bold: true, color: { argb: WHITE } };
    cell.alignment = { vertical: 'middle' };
  }
  ws.getCell(row, 1).value = text;
  ws.getRow(row).height = 25.5;

  const byline = subtitle
    ? `Explore Excel  ·  exploreexcel.com  ·  ${subtitle}`
    : 'Explore Excel  ·  exploreexcel.com';
  for (let c = 1; c <= lastCol; c++) {
    const cell = ws.getCell(row + 1, c);
    cell.fill = fill(GREEN);
    cell.font = { name: BODY_FONT, size: 9, color: { argb: MINT_PALE } };
  }
  ws.getCell(row + 1, 1).value = byline;
  ws.getRow(row + 1).height = 15;
}

/** A bold dark-green run-in heading, as used on the Read me and summaries. */
function sectionHeading(ws, row, col, text) {
  const c = ws.getCell(row, col);
  c.value = text;
  c.font = { name: HEAD_FONT, size: 11, bold: true, color: { argb: GREEN_DK } };
  ws.getRow(row).height = 15;
  return c;
}

function headerRow(ws, row, labels, startCol = 1) {
  labels.forEach((label, i) => {
    const cell = ws.getCell(row, startCol + i);
    cell.value = label;
    cell.font = head();
    cell.fill = fill(GREEN);
    cell.border = box;
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
  });
  ws.getRow(row).height = 24;
}

function bodyBlock(ws, firstRow, lastRow, firstCol, lastCol, formats = {}) {
  for (let r = firstRow; r <= lastRow; r++) {
    for (let c = firstCol; c <= lastCol; c++) {
      const cell = ws.getCell(r, c);
      cell.border = box;
      if (!cell.font) cell.font = body();
      if ((r - firstRow) % 2 === 1) cell.fill = fill(PAPER);
      if (formats[c]) cell.numFmt = formats[c];
    }
  }
}

function totalRow(ws, row, firstCol, lastCol, formats = {}) {
  for (let c = firstCol; c <= lastCol; c++) {
    const cell = ws.getCell(row, c);
    cell.font = head({ size: 10 });
    cell.fill = fill(GREEN);
    cell.border = box;
    if (formats[c]) cell.numFmt = formats[c];
  }
  ws.getRow(row).height = 20;
}

/** A cell the reader is meant to change: blue text on a cream fill. */
function inputCell(ws, row, col, value, numFmt) {
  const c = ws.getCell(row, col);
  c.value = value;
  c.fill = fill(CREAM);
  c.border = box;
  c.font = { name: BODY_FONT, size: 11, bold: true, color: { argb: INPUT } };
  if (numFmt) c.numFmt = numFmt;
  return c;
}

/** Marks an already-written cell as an input without changing its value. */
function markInput(ws, row, col) {
  const c = ws.getCell(row, col);
  c.fill = fill(CREAM);
  c.font = { name: BODY_FONT, size: 10, color: { argb: INPUT } };
  return c;
}

/**
 * Writes wrapped prose into a cell and makes the row tall enough to show all of
 * it.
 *
 * Excel does not auto-fit a row whose height has been set, and it will not
 * auto-fit wrapped text reliably even when it has not. Left alone, a 250
 * character paragraph in a 40-wide column silently loses everything past the
 * second line. The originals avoid this by merging three columns to widen the
 * wrap area; this widens the column instead, which reads the same and keeps the
 * no-merged-cells rule.
 *
 * The estimate is deliberately generous. A row an eighth too tall looks fine; a
 * row an eighth too short hides a sentence.
 */
function prose(ws, row, col, text, width, font) {
  const cell = ws.getCell(row, col);
  cell.value = text;
  cell.font = font ?? body();
  cell.alignment = { wrapText: true, vertical: 'top' };

  const perLine = Math.max(20, Math.floor(width * 0.92));
  const lines = text.split('\n').reduce((n, para) => n + Math.max(1, Math.ceil(para.length / perLine)), 0);
  ws.getRow(row).height = Math.max(15, lines * 12.75 + 4);
  return cell;
}

function caption(ws, row, col, text) {
  const c = ws.getCell(row, col);
  c.value = text;
  c.font = { name: BODY_FONT, size: 9, bold: true, color: { argb: MUTED } };
  return c;
}

/**
 * The Read me sheet, laid out the way the originals do it: three columns at
 * 40/30/30, the banner on rows 1 and 2, then heading and body alternating with
 * a blank row between each pair. Headings are prefixed with # by the caller.
 */
const README_WIDTH = 104;

function readMe(wb, title, lines) {
  const ws = wb.addWorksheet('Read me', { properties: { tabColor: { argb: MUTED } } });
  // One wide column rather than the originals' three merged ones. Same reading
  // width, no merged cells, and prose() can size each row to its own text.
  setup(ws, { widths: [README_WIDTH] });
  titleBlock(ws, 1, 'How this workbook works', null, 1);

  let r = 4;
  sectionHeading(ws, r, 1, 'What this is');
  r++;
  prose(ws, r, 1, title, README_WIDTH);
  r += 2;

  for (const line of lines) {
    if (!line) continue;
    if (line.startsWith('#')) {
      sectionHeading(ws, r, 1, line.slice(1).trim());
      r++;
    } else {
      prose(ws, r, 1, line, README_WIDTH);
      r += 2;
    }
  }

  sectionHeading(ws, r, 1, 'Reading the colors');
  r++;
  prose(ws, r, 1,
    'Blue figures are yours to type over. Black figures are calculated — typing over one replaces the formula. Green shading is a heading or a total. This is the standard financial-modeling convention, so anyone in a finance or audit role will read it without being told.',
    README_WIDTH);
  return ws;
}

async function save(wb, filename) {
  wb.creator = 'Explore Excel';
  wb.company = 'Explore Excel';
  wb.created = new Date();
  const file = path.join(OUT, filename);
  await wb.xlsx.writeFile(file);
  console.log(`  ${filename.padEnd(34)} ${(fs.statSync(file).size / 1024).toFixed(1)} KB`);
}

// ---------------------------------------------------------------
// 1. Monthly budget planner
// ---------------------------------------------------------------

async function budgetPlanner() {
  setTheme('house');
  const wb = new ExcelJS.Workbook();

  readMe(wb, 'Monthly budget planner', [
    '#What this does',
    'Tracks what you planned to spend against what you actually spent, by category, for one month.',
    '',
    '#Using it',
    '1. On the Categories sheet, change the category names to ones that match your life.',
    '2. On the Budget sheet, type what you plan to spend into the Budgeted column.',
    '3. Log every payment on the Transactions sheet. Pick the category from the dropdown.',
    '4. Actual, Variance and Used fill in on their own. Nothing else needs touching.',
    '',
    '#Reading the result',
    'Variance is Budgeted minus Actual, so a positive number means you underspent and had money left over.',
    'Used turns amber at ninety percent of a category and red once you pass it — ninety being the point where it is still possible to do something about it.',
    '',
    '#If you add categories',
    'Add the name on the Categories sheet, then copy the last row of the Budget table down. The SUMIFS formula adjusts itself.',
  ]);

  const cats = ['Rent or mortgage', 'Utilities', 'Groceries', 'Transport', 'Insurance',
                'Phone and internet', 'Subscriptions', 'Eating out', 'Health', 'Clothing',
                'Savings', 'Other'];

  // --- Categories -------------------------------------------------
  const cs = wb.addWorksheet('Categories', { properties: { tabColor: { argb: MUTED } } });
  setup(cs, { widths: [32, 46], freeze: [0, 4] });
  titleBlock(cs, 1, 'Categories', 'Rename these to match how you actually spend', 2);
  headerRow(cs, 4, ['Category', 'Notes']);
  cats.forEach((c, i) => {
    cs.getCell(5 + i, 1).value = c;
    markInput(cs, 5 + i, 1);
  });
  bodyBlock(cs, 5, 4 + cats.length, 1, 2);
  const CAT_FIRST = 5;
  const CAT_LAST = 4 + cats.length;

  // --- Transactions -----------------------------------------------
  const ts = wb.addWorksheet('Transactions', { properties: { tabColor: { argb: GREEN } } });
  setup(ts, { widths: [15, 36, 24, 14, 20], freeze: [0, 4], titleRow: 4 });
  titleBlock(ts, 1, 'Transactions', 'Log every payment here. The Budget sheet reads from it.', 5);
  headerRow(ts, 4, ['Date', 'Description', 'Category', 'Amount', 'Paid by']);

  const sample = [
    [46023, 'Monthly rent', 'Rent or mortgage', 875, 'Bank transfer'],
    [46024, 'Weekly shop', 'Groceries', 62.4, 'Debit card'],
    [46025, 'Train season ticket', 'Transport', 118, 'Debit card'],
    [46026, 'Electricity', 'Utilities', 74.2, 'Direct debit'],
    [46028, 'Mobile phone', 'Phone and internet', 21, 'Direct debit'],
    [46030, 'Weekly shop', 'Groceries', 58.15, 'Debit card'],
    [46031, 'Dinner out', 'Eating out', 44.5, 'Credit card'],
    [46033, 'Streaming service', 'Subscriptions', 10.99, 'Credit card'],
  ];
  sample.forEach((row, i) => row.forEach((v, c) => (ts.getCell(5 + i, c + 1).value = v)));

  const TX_FIRST = 5;
  const TX_LAST = 204;
  bodyBlock(ts, TX_FIRST, TX_LAST, 1, 5, { 1: DATE, 4: USD });

  // One validation, one range. Cell-by-cell produced overlapping regions.
  ts.dataValidations.add(`C${TX_FIRST}:C${TX_LAST}`, {
    type: 'list',
    allowBlank: true,
    formulae: [`=Categories!$A$${CAT_FIRST}:$A$${CAT_LAST}`],
    showErrorMessage: true,
    errorStyle: 'stop',
    errorTitle: 'Unknown category',
    error: 'Pick a category from the list, or add it on the Categories sheet first.',
  });
  ts.autoFilter = { from: { row: 4, column: 1 }, to: { row: 4, column: 5 } };

  // --- Budget -----------------------------------------------------
  const bs = wb.addWorksheet('Budget', { properties: { tabColor: { argb: GREEN_DK } } });
  setup(bs, { widths: [32, 16, 16, 16, 12], freeze: [0, 7] });
  titleBlock(bs, 1, 'Monthly budget', 'Type into Budgeted. Everything else calculates.', 5);

  // Headline figures, so the sheet answers its own question at a glance.
  const B_FIRST = 8;
  const B_LAST = B_FIRST + cats.length - 1;
  const kpis = [
    ['Budgeted', { formula: `SUM(B${B_FIRST}:B${B_LAST})` }],
    ['Spent', { formula: `SUM(C${B_FIRST}:C${B_LAST})` }],
    ['Left', { formula: `SUM(D${B_FIRST}:D${B_LAST})` }],
  ];
  kpis.forEach(([label, f], i) => {
    const col = 1 + i * 2;
    caption(bs, 4, col, label.toUpperCase());
    const c = bs.getCell(5, col);
    c.value = f;
    c.numFmt = USD;
    c.font = { name: HEAD_FONT, size: 14, bold: true, color: { argb: GREEN_DK } };
    c.fill = fill(MINT);
    c.border = box;
    bs.getCell(4, col).fill = fill(MINT);
  });
  bs.getRow(5).height = 24;

  headerRow(bs, 7, ['Category', 'Budgeted', 'Actual', 'Variance', 'Used']);
  const planned = [875, 130, 260, 140, 62, 45, 25, 90, 30, 40, 200, 50];
  cats.forEach((c, i) => {
    const r = B_FIRST + i;
    bs.getCell(r, 1).value = { formula: `Categories!A${CAT_FIRST + i}` };
    const bcell = bs.getCell(r, 2);
    bcell.value = planned[i];
    bcell.fill = fill(CREAM);
    bs.getCell(r, 3).value = {
      formula: `SUMIFS(Transactions!$D$${TX_FIRST}:$D$${TX_LAST},Transactions!$C$${TX_FIRST}:$C$${TX_LAST},$A${r})`,
    };
    bs.getCell(r, 4).value = { formula: `B${r}-C${r}` };
    bs.getCell(r, 5).value = { formula: `IFERROR(C${r}/B${r},0)` };
  });
  bodyBlock(bs, B_FIRST, B_LAST, 1, 5, { 2: USD, 3: USD, 4: USD, 5: PCT });
  // Re-apply the cream on the input column, which banding overwrote.
  for (let r = B_FIRST; r <= B_LAST; r++) markInput(bs, r, 2);

  const tRow = B_LAST + 1;
  bs.getCell(tRow, 1).value = 'Total';
  bs.getCell(tRow, 2).value = { formula: `SUM(B${B_FIRST}:B${B_LAST})` };
  bs.getCell(tRow, 3).value = { formula: `SUM(C${B_FIRST}:C${B_LAST})` };
  bs.getCell(tRow, 4).value = { formula: `SUM(D${B_FIRST}:D${B_LAST})` };
  bs.getCell(tRow, 5).value = { formula: `IFERROR(C${tRow}/B${tRow},0)` };
  totalRow(bs, tRow, 1, 5, { 2: USD, 3: USD, 4: USD, 5: PCT });

  bs.addConditionalFormatting({
    ref: `D${B_FIRST}:D${B_LAST}`,
    rules: [{
      type: 'cellIs', operator: 'lessThan', formulae: ['0'], priority: 1,
      style: { font: { color: { argb: RED }, bold: true } },
    }],
  });
  bs.addConditionalFormatting({
    ref: `E${B_FIRST}:E${B_LAST}`,
    rules: [
      { type: 'cellIs', operator: 'greaterThan', formulae: ['1'], priority: 1,
        style: { fill: cfFill('FFF6DEDE'), font: { color: { argb: RED }, bold: true } } },
      { type: 'cellIs', operator: 'greaterThan', formulae: ['0.9'], priority: 2,
        style: { fill: cfFill(CREAM), font: { color: { argb: AMBER }, bold: true } } },
    ],
  });

  await save(wb, 'monthly-budget-planner.xlsx');
}

// ---------------------------------------------------------------
// 2. Invoice
// ---------------------------------------------------------------

async function invoice() {
  setTheme('house');
  const wb = new ExcelJS.Workbook();

  readMe(wb, 'Invoice template', [
    '#What this does',
    'Produces one printable invoice that totals itself and calculates sales tax, plus a log of what you have sent.',
    '',
    '#Using it',
    '1. Fill in your own details once on the Settings sheet. They flow onto every invoice.',
    '2. On the Invoice sheet, fill the cream cells: client block, invoice number and date.',
    '3. Enter the line items. Amount, subtotal, sales tax and total all calculate.',
    '4. Print to PDF. The page is already set to fit one sheet of US Letter portrait.',
    '',
    '#Sales tax',
    'The rate comes from the Settings sheet. The 8.25% shown is a placeholder only — sales tax varies by state and often by city, so set the rate that applies where you are. Set it to 0 if you do not collect sales tax; the line then shows zero rather than disappearing, which is the correct thing to show a client.',
    '',
    '#Keeping a record',
    'Add a row to the Invoice log as you send each one. The outstanding figure at the top totals everything still marked Unpaid.',
  ]);

  // --- Settings ---------------------------------------------------
  const st = wb.addWorksheet('Settings', { properties: { tabColor: { argb: MUTED } } });
  setup(st, { widths: [26, 44], freeze: [0, 4] });
  titleBlock(st, 1, 'Your details', 'Entered once, used on every invoice', 2);
  headerRow(st, 4, ['Field', 'Value']);
  const settings = [
    ['Business name', 'Your Business LLC'],
    ['Address line 1', '1200 Market Street'],
    ['Address line 2', 'Suite 400'],
    ['City, State ZIP', 'Austin, TX 78701'],
    ['Email', 'hello@yourbusiness.com'],
    ['Phone', '(512) 555-0100'],
    ['EIN or Tax ID', '00-0000000'],
    ['Sales tax rate', 0.0825],
    ['Bank account name', 'Your Business LLC'],
    ['Routing number', '000000000'],
    ['Account number', '00000000'],
    ['Payment terms (days)', 30],
  ];
  const S_FIRST = 5;
  settings.forEach(([k, v], i) => {
    const r = S_FIRST + i;
    st.getCell(r, 1).value = k;
    st.getCell(r, 1).font = { name: BODY_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
    st.getCell(r, 2).value = v;
    st.getCell(r, 2).fill = fill(CREAM);
  });
  bodyBlock(st, S_FIRST, S_FIRST + settings.length - 1, 1, 2);
  for (let i = 0; i < settings.length; i++) markInput(st, S_FIRST + i, 2);
  const TAX_CELL = `Settings!$B$${S_FIRST + 7}`;
  const TERMS_CELL = `Settings!$B$${S_FIRST + 11}`;
  st.getCell(S_FIRST + 7, 2).numFmt = '0.000%'; // US rates carry decimals, e.g. 8.25%

  // --- Invoice ----------------------------------------------------
  const inv = wb.addWorksheet('Invoice', { properties: { tabColor: { argb: GREEN } } });
  setup(inv, { widths: [44, 12, 15, 17] });

  const name = inv.getCell(1, 1);
  name.value = { formula: `Settings!B${S_FIRST}` };
  name.font = { name: HEAD_FONT, size: 17, bold: true, color: { argb: GREEN_DK } };
  inv.getRow(1).height = 24;
  [1, 2, 3, 4].forEach((n, i) => {
    const c = inv.getCell(2 + i, 1);
    c.value = { formula: `Settings!B${S_FIRST + n}` };
    c.font = { name: BODY_FONT, size: 10, color: { argb: MUTED } };
  });

  const word = inv.getCell(1, 4);
  word.value = 'INVOICE';
  word.font = { name: HEAD_FONT, size: 17, bold: true, color: { argb: GREEN } };
  word.alignment = { horizontal: 'right' };

  const meta = [
    ['Invoice number', 'INV-0001', null],
    ['Invoice date', 46030, DATE],
    ['Due date', { formula: `D3+${TERMS_CELL}` }, DATE],
  ];
  meta.forEach(([k, v, fmt], i) => {
    const r = 2 + i;
    const kc = inv.getCell(r, 3);
    kc.value = k;
    kc.font = { name: BODY_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
    kc.alignment = { horizontal: 'right' };
    const vc = inv.getCell(r, 4);
    vc.value = v;
    vc.alignment = { horizontal: 'right' };
    vc.font = body();
    vc.border = box;
    if (fmt) vc.numFmt = fmt;
    if (i < 2) vc.fill = fill(CREAM);
  });

  const billTo = inv.getCell(7, 1);
  billTo.value = 'Bill to';
  billTo.font = head();
  billTo.fill = fill(GREEN);
  billTo.border = box;
  ['Client name', 'Client address', 'City, State ZIP', 'Country'].forEach((v, i) => {
    const c = inv.getCell(8 + i, 1);
    c.value = v;
    c.font = body();
    c.fill = fill(CREAM);
    c.border = box;
  });

  const L_HEAD = 13;
  const L_FIRST = 14;
  const L_LAST = 26;
  headerRow(inv, L_HEAD, ['Description', 'Quantity', 'Unit price', 'Amount']);
  const lines = [
    ['Consultancy, October', 12, 65],
    ['Spreadsheet build and handover', 1, 900],
    ['Training session, half day', 2, 350],
  ];
  for (let i = 0; i <= L_LAST - L_FIRST; i++) {
    const r = L_FIRST + i;
    if (lines[i]) {
      inv.getCell(r, 1).value = lines[i][0];
      inv.getCell(r, 2).value = lines[i][1];
      inv.getCell(r, 3).value = lines[i][2];
    }
    inv.getCell(r, 4).value = { formula: `IF(B${r}="","",B${r}*C${r})` };
  }
  bodyBlock(inv, L_FIRST, L_LAST, 1, 4, { 3: USD, 4: USD });
  for (let r = L_FIRST; r <= L_LAST; r++) {
    [1, 2, 3].forEach((c) => markInput(inv, r, c));
  }

  const SUB = L_LAST + 1;
  [
    ['Subtotal', { formula: `SUM(D${L_FIRST}:D${L_LAST})` }],
    ['Sales tax', { formula: `ROUND(D${SUB}*${TAX_CELL},2)` }],
    ['Total due', { formula: `D${SUB}+D${SUB + 1}` }],
  ].forEach(([label, v], i) => {
    const r = SUB + i;
    const lc = inv.getCell(r, 3);
    lc.value = label;
    lc.alignment = { horizontal: 'right' };
    lc.font = i === 2 ? head({ color: { argb: WHITE } }) : { name: BODY_FONT, size: 10, color: { argb: INK } };
    lc.border = box;
    if (i === 2) lc.fill = fill(GREEN);
    const vc = inv.getCell(r, 4);
    vc.value = v;
    vc.numFmt = USD;
    vc.border = box;
    vc.font = i === 2 ? head({ size: 12 }) : body();
    if (i === 2) vc.fill = fill(GREEN);
  });

  const PAY = SUB + 4;
  const payHead = inv.getCell(PAY, 1);
  payHead.value = 'Payment details';
  payHead.font = { name: HEAD_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
  [['Account name', 8], ['Routing number', 9], ['Account number', 10]].forEach(([k, n], i) => {
    inv.getCell(PAY + 1 + i, 1).value = k;
    inv.getCell(PAY + 1 + i, 1).font = { name: BODY_FONT, size: 9, color: { argb: MUTED } };
    inv.getCell(PAY + 1 + i, 2).value = { formula: `Settings!B${S_FIRST + n}` };
    inv.getCell(PAY + 1 + i, 2).font = { name: BODY_FONT, size: 9, color: { argb: INK } };
  });
  const terms = inv.getCell(PAY + 5, 1);
  terms.value = { formula: `"Payment due within "&${TERMS_CELL}&" days of the invoice date."` };
  terms.font = { name: BODY_FONT, size: 9, italic: true, color: { argb: MUTED } };

  // --- Invoice log ------------------------------------------------
  const log = wb.addWorksheet('Invoice log', { properties: { tabColor: { argb: GREEN_DK } } });
  setup(log, { widths: [18, 32, 15, 15, 15, 14], freeze: [0, 7], titleRow: 7 });
  titleBlock(log, 1, 'Invoice log', 'One row per invoice sent', 6);

  const LOG_FIRST = 8;
  const LOG_LAST = 107;
  caption(log, 4, 1, 'OUTSTANDING');
  const outstanding = log.getCell(5, 1);
  outstanding.value = { formula: `SUMIFS(E${LOG_FIRST}:E${LOG_LAST},F${LOG_FIRST}:F${LOG_LAST},"Unpaid")` };
  outstanding.numFmt = USD;
  outstanding.font = { name: HEAD_FONT, size: 14, bold: true, color: { argb: RED } };
  outstanding.fill = fill(MINT);
  outstanding.border = box;
  log.getCell(4, 1).fill = fill(MINT);
  log.getRow(5).height = 24;

  headerRow(log, 7, ['Invoice number', 'Client', 'Issued', 'Due', 'Amount', 'Status']);
  [
    ['INV-0001', 'Northaero Inc', 46030, 46060, 2020, 'Unpaid'],
    ['INV-0002', 'Southend Components', 46033, 46063, 780, 'Paid'],
  ].forEach((row, i) => row.forEach((v, c) => (log.getCell(LOG_FIRST + i, c + 1).value = v)));

  bodyBlock(log, LOG_FIRST, LOG_LAST, 1, 6, { 3: DATE, 4: DATE, 5: USD });
  log.dataValidations.add(`F${LOG_FIRST}:F${LOG_LAST}`, {
    type: 'list', allowBlank: true,
    formulae: ['"Unpaid,Paid,Overdue,Written off"'],
    showErrorMessage: true, errorStyle: 'stop',
    errorTitle: 'Unknown status',
    error: 'Choose Unpaid, Paid, Overdue or Written off.',
  });
  log.addConditionalFormatting({
    ref: `F${LOG_FIRST}:F${LOG_LAST}`,
    rules: [
      { type: 'cellIs', operator: 'equal', formulae: ['"Paid"'], priority: 1,
        style: { fill: cfFill(MINT), font: { color: { argb: GREEN_DK }, bold: true } } },
      { type: 'cellIs', operator: 'equal', formulae: ['"Overdue"'], priority: 2,
        style: { fill: cfFill('FFF6DEDE'), font: { color: { argb: RED }, bold: true } } },
    ],
  });
  log.autoFilter = { from: { row: 7, column: 1 }, to: { row: 7, column: 6 } };

  await save(wb, 'invoice-template.xlsx');
}

// ---------------------------------------------------------------
// 3. Project tracker with Gantt
// ---------------------------------------------------------------

async function projectTracker() {
  setTheme('house');
  const wb = new ExcelJS.Workbook();

  readMe(wb, 'Project tracker with Gantt', [
    '#What this does',
    'Tracks tasks, owners, dates and progress, and draws a Gantt chart from those dates without a single manual bar.',
    '',
    '#Using it',
    '1. Set the chart start date in the cream cell B3 on the Tasks sheet. The timeline runs from there.',
    '2. Enter each task with an owner, a start date and a duration in days.',
    '3. End date, Status and the chart bars all calculate themselves.',
    '4. Update the Progress column as work proceeds.',
    '',
    '#How the chart works',
    'There are no shapes and nothing is drawn. Each timeline cell carries a conditional formatting rule that fills it when its date falls between the task start and end. Change a date and the chart redraws instantly.',
    'Completed tasks fill dark green, work in progress fills light green, and weekends are shaded so the working week stays readable.',
    '',
    '#Extending the timeline',
    'The timeline covers 42 days. Move the window by changing the start date, or widen it by copying the last timeline column to the right.',
  ]);

  const ws = wb.addWorksheet('Tasks', { properties: { tabColor: { argb: GREEN } } });
  const DAYS = 42;
  const TL = 9; // timeline starts at column I
  setup(ws, {
    widths: [8, 36, 16, 14, 8, 14, 10, 13].concat(Array(DAYS).fill(3)),
    freeze: [8, 6],
    landscape: true,
  });

  titleBlock(ws, 1, 'Project tracker', 'Dates drive the chart. Nothing is drawn by hand.', 8 + DAYS);

  // The control cell sits in a wide column so the date is never truncated.
  caption(ws, 3, 1, 'Start');
  const startCell = inputCell(ws, 3, 2, 46027, DATE);
  startCell.alignment = { horizontal: 'left' };

  const H = 6;
  const FIRST = 7;
  headerRow(ws, H, ['#', 'Task', 'Owner', 'Start', 'Days', 'End', 'Progress', 'Status']);

  for (let d = 0; d < DAYS; d++) {
    const c = ws.getCell(H, TL + d);
    c.value = { formula: `$B$3+${d}` };
    c.numFmt = 'd';
    c.font = head({ size: 8 });
    c.fill = fill(GREEN);
    c.border = box;
    c.alignment = { horizontal: 'center' };
  }

  const tasks = [
    ['Scope and requirements', 'Adams', 46027, 4, 1],
    ['Data audit', 'Brennan', 46031, 3, 1],
    ['Build data model', 'Adams', 46034, 6, 0.6],
    ['Reporting layer', 'Raman', 46040, 5, 0.2],
    ['User testing', 'Okafor', 46045, 4, 0],
    ['Fixes and polish', 'Adams', 46049, 3, 0],
    ['Training and handover', 'Raman', 46052, 2, 0],
  ];
  const LAST = FIRST + tasks.length - 1;

  tasks.forEach((t, i) => {
    const r = FIRST + i;
    ws.getCell(r, 1).value = i + 1;
    ws.getCell(r, 2).value = t[0];
    ws.getCell(r, 3).value = t[1];
    ws.getCell(r, 4).value = t[2];
    ws.getCell(r, 5).value = t[3];
    ws.getCell(r, 6).value = { formula: `IF(OR(D${r}="",E${r}=""),"",D${r}+E${r}-1)` };
    ws.getCell(r, 7).value = t[4];
    ws.getCell(r, 8).value = {
      formula: `IF(D${r}="","",IF(G${r}>=1,"Done",IF(G${r}>0,"In progress",IF(D${r}<TODAY(),"Late","Not started"))))`,
    };
  });

  bodyBlock(ws, FIRST, LAST, 1, 8, { 4: DATE, 6: DATE, 7: PCT });
  for (let r = FIRST; r <= LAST; r++) {
    [1, 5, 7, 8].forEach((c) => (ws.getCell(r, c).alignment = { horizontal: 'center' }));
    [2, 3, 4, 5, 7].forEach((c) => markInput(ws, r, c));
    for (let d = 0; d < DAYS; d++) {
      ws.getCell(r, TL + d).border = { top: thin, left: thin, bottom: thin, right: thin };
    }
  }

  const first = ws.getColumn(TL).letter;
  const last = ws.getColumn(TL + DAYS - 1).letter;

  ws.addConditionalFormatting({
    ref: `${first}${FIRST}:${last}${LAST}`,
    rules: [
      { type: 'expression', priority: 1,
        formulae: [`AND($D${FIRST}<>"",${first}$${H}>=$D${FIRST},${first}$${H}<=$F${FIRST},$G${FIRST}>=1)`],
        style: { fill: cfFill(GREEN) } },
      { type: 'expression', priority: 2,
        formulae: [`AND($D${FIRST}<>"",${first}$${H}>=$D${FIRST},${first}$${H}<=$F${FIRST})`],
        style: { fill: cfFill(MINT_PALE) } },
      { type: 'expression', priority: 3,
        formulae: [`WEEKDAY(${first}$${H},2)>5`],
        style: { fill: cfFill(PAPER) } },
    ],
  });

  ws.addConditionalFormatting({
    ref: `H${FIRST}:H${LAST}`,
    rules: [
      { type: 'cellIs', operator: 'equal', formulae: ['"Done"'], priority: 1,
        style: { fill: cfFill(MINT), font: { color: { argb: GREEN_DK }, bold: true } } },
      { type: 'cellIs', operator: 'equal', formulae: ['"Late"'], priority: 2,
        style: { fill: cfFill('FFF6DEDE'), font: { color: { argb: RED }, bold: true } } },
    ],
  });

  ws.dataValidations.add(`G${FIRST}:G${LAST}`, {
    type: 'decimal', operator: 'between', allowBlank: true,
    formulae: [0, 1], showErrorMessage: true, errorStyle: 'stop',
    errorTitle: 'Progress is a percentage',
    error: 'Enter a value between 0% and 100%.',
  });

  // --- Summary ----------------------------------------------------
  const sm = wb.addWorksheet('Summary', { properties: { tabColor: { argb: GREEN_DK } } });
  setup(sm, { widths: [30, 16, 44], freeze: [0, 4] });
  titleBlock(sm, 1, 'Project summary', 'Everything here reads from the Tasks sheet', 3);
  headerRow(sm, 4, ['Measure', 'Value', 'Notes']);
  const measures = [
    ['Tasks total', { formula: `COUNTA(Tasks!B${FIRST}:B${LAST})` }, 'Rows with a task name', null],
    ['Done', { formula: `COUNTIF(Tasks!H${FIRST}:H${LAST},"Done")` }, 'Progress at 100%', null],
    ['In progress', { formula: `COUNTIF(Tasks!H${FIRST}:H${LAST},"In progress")` }, '', null],
    ['Not started', { formula: `COUNTIF(Tasks!H${FIRST}:H${LAST},"Not started")` }, '', null],
    ['Late', { formula: `COUNTIF(Tasks!H${FIRST}:H${LAST},"Late")` }, 'Started before today with no progress', null],
    ['Overall progress', { formula: `IFERROR(AVERAGE(Tasks!G${FIRST}:G${LAST}),0)` }, 'Average of the progress column', PCT],
    ['Earliest start', { formula: `MIN(Tasks!D${FIRST}:D${LAST})` }, '', DATE],
    ['Latest finish', { formula: `MAX(Tasks!F${FIRST}:F${LAST})` }, '', DATE],
    ['Calendar days', { formula: `MAX(Tasks!F${FIRST}:F${LAST})-MIN(Tasks!D${FIRST}:D${LAST})+1` }, '', null],
    ['Working days', { formula: `NETWORKDAYS(MIN(Tasks!D${FIRST}:D${LAST}),MAX(Tasks!F${FIRST}:F${LAST}))` }, 'Excludes weekends', null],
  ];
  measures.forEach(([k, v, n, fmt], i) => {
    const r = 5 + i;
    sm.getCell(r, 1).value = k;
    sm.getCell(r, 2).value = v;
    sm.getCell(r, 3).value = n;
    if (fmt) sm.getCell(r, 2).numFmt = fmt;
  });
  bodyBlock(sm, 5, 4 + measures.length, 1, 3);
  measures.forEach(([, , , fmt], i) => { if (fmt) sm.getCell(5 + i, 2).numFmt = fmt; });

  await save(wb, 'project-tracker-gantt.xlsx');
}

// ---------------------------------------------------------------
// 4. Attendance and leave tracker
// ---------------------------------------------------------------

async function attendance() {
  setTheme('house');
  const wb = new ExcelJS.Workbook();

  readMe(wb, 'Attendance and leave tracker', [
    '#What this does',
    'Records daily attendance for a team across one month and totals every code automatically.',
    '',
    '#Using it',
    '1. Set the month in the cream cell B3 on the Attendance sheet. Every column heading follows from it.',
    '2. Replace the names in column B with your team.',
    '3. Each day, pick a code from the dropdown. The totals on the right count themselves.',
    '4. The Summary sheet totals the whole team.',
    '',
    '#The codes',
    'P present, V vacation, S sick, L late, R remote, U unpaid leave, X company holiday. Each one colors its own cell so a month reads at a glance.',
    '',
    '#Why the dropdown matters',
    'A tracker breaks the moment someone types "p" one day and "Present" the next, because COUNTIF treats them as different values. The dropdown makes that impossible, which is why the whole grid carries one.',
  ]);

  const codes = [
    ['P', 'Present', GREEN, 'Working days'],
    ['V', 'Vacation', 'FF2E6E8E', 'Paid time off entitlement'],
    ['S', 'Sick', RED, 'Sickness absence'],
    ['L', 'Late', AMBER, 'Working days, flagged'],
    ['R', 'Remote', GREEN_DK, 'Working days'],
    ['U', 'Unpaid leave', MUTED, 'Unpaid absence'],
    ['X', 'Company holiday', 'FF6E6E6C', 'Not counted as absence'],
  ];

  const cs = wb.addWorksheet('Codes', { properties: { tabColor: { argb: MUTED } } });
  setup(cs, { widths: [10, 28, 44], freeze: [0, 4] });
  titleBlock(cs, 1, 'Codes', 'The only values the grid accepts', 3);
  headerRow(cs, 4, ['Code', 'Meaning', 'Counts towards']);
  codes.forEach(([c, m, colour, counts], i) => {
    const r = 5 + i;
    const cc = cs.getCell(r, 1);
    cc.value = c;
    cc.alignment = { horizontal: 'center' };
    cc.font = head();
    cc.fill = fill(colour);
    cs.getCell(r, 2).value = m;
    cs.getCell(r, 3).value = counts;
  });
  bodyBlock(cs, 5, 4 + codes.length, 2, 3);
  for (let i = 0; i < codes.length; i++) cs.getCell(5 + i, 1).border = box;

  // --- Grid --------------------------------------------------------
  const ws = wb.addWorksheet('Attendance', { properties: { tabColor: { argb: GREEN } } });
  const DAYS = 31;
  const D1 = 3; // day columns start at C
  const names = ['Adams, R', 'Brennan, T', 'Fischer, L', 'Okafor, J', 'Pritchard, O',
                 'Raman, P', 'Whitfield, S', 'Zhang, M'];
  const H = 6;
  const FIRST = 7;
  const LAST = FIRST + names.length - 1;
  const T1 = D1 + DAYS;

  setup(ws, {
    widths: [5, 22].concat(Array(DAYS).fill(3.1)).concat(Array(codes.length).fill(5)),
    freeze: [2, 6],
    landscape: true,
  });

  titleBlock(ws, 1, 'Attendance and leave', 'Set the month, then fill the grid from the dropdowns', 2 + DAYS + codes.length);

  // Control cell in column B, which is wide enough for "January 2026".
  caption(ws, 3, 1, 'Month');
  const monthCell = inputCell(ws, 3, 2, 46023, 'mmmm yyyy');
  monthCell.alignment = { horizontal: 'left' };

  ws.getCell(H, 1).value = '#';
  ws.getCell(H, 2).value = 'Name';
  [1, 2].forEach((c) => {
    const cell = ws.getCell(H, c);
    cell.font = head();
    cell.fill = fill(GREEN);
    cell.border = box;
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
  });
  ws.getRow(H).height = 26;

  for (let d = 0; d < DAYS; d++) {
    const c = ws.getCell(H, D1 + d);
    c.value = { formula: `IF(MONTH($B$3+${d})=MONTH($B$3),$B$3+${d},"")` };
    c.numFmt = 'd';
    c.font = head({ size: 8 });
    c.fill = fill(GREEN);
    c.border = box;
    c.alignment = { horizontal: 'center' };
  }

  codes.forEach(([code, , colour], i) => {
    const c = ws.getCell(H, T1 + i);
    c.value = code;
    c.font = head();
    c.fill = fill(colour);
    c.border = box;
    c.alignment = { horizontal: 'center' };
  });

  const firstDay = ws.getColumn(D1).letter;
  const lastDay = ws.getColumn(D1 + DAYS - 1).letter;

  names.forEach((n, i) => {
    const r = FIRST + i;
    ws.getCell(r, 1).value = i + 1;
    ws.getCell(r, 1).alignment = { horizontal: 'center' };
    ws.getCell(r, 1).border = box;
    ws.getCell(r, 1).font = body();
    const nc = ws.getCell(r, 2);
    nc.value = n;
    nc.border = box;
    nc.font = body();
    nc.font = { name: BODY_FONT, size: 10, color: { argb: INPUT } };
    nc.fill = fill(CREAM);

    for (let d = 0; d < DAYS; d++) {
      const cell = ws.getCell(r, D1 + d);
      cell.alignment = { horizontal: 'center' };
      cell.font = { name: BODY_FONT, size: 9, bold: true, color: { argb: INK } };
      cell.border = box;
    }
    codes.forEach(([code], ci) => {
      const cell = ws.getCell(r, T1 + ci);
      cell.value = { formula: `COUNTIF($${firstDay}${r}:$${lastDay}${r},"${code}")` };
      cell.alignment = { horizontal: 'center' };
      cell.font = { name: BODY_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
      cell.border = box;
      cell.fill = fill(MINT);
    });
  });

  // One validation covering the whole grid, not one per cell.
  ws.dataValidations.add(`${firstDay}${FIRST}:${lastDay}${LAST}`, {
    type: 'list', allowBlank: true,
    formulae: [`"${codes.map((c) => c[0]).join(',')}"`],
    showErrorMessage: true, errorStyle: 'stop',
    errorTitle: 'Unknown code',
    error: 'Use one of the codes listed on the Codes sheet.',
  });

  ws.addConditionalFormatting({
    ref: `${firstDay}${FIRST}:${lastDay}${LAST}`,
    rules: codes
      .map(([code, , colour], i) => ({
        type: 'cellIs', operator: 'equal', formulae: [`"${code}"`], priority: i + 1,
        style: { fill: cfFill(colour), font: { color: { argb: WHITE }, bold: true } },
      }))
      .concat([{
        type: 'expression', priority: codes.length + 1,
        formulae: [`AND(${firstDay}$${H}<>"",WEEKDAY(${firstDay}$${H},2)>5)`],
        style: { fill: cfFill(PAPER) },
      }]),
  });

  // --- Summary ----------------------------------------------------
  const sm = wb.addWorksheet('Summary', { properties: { tabColor: { argb: GREEN_DK } } });
  setup(sm, { widths: [12, 26, 14, 40], freeze: [0, 4] });
  titleBlock(sm, 1, 'Month summary', 'Totals across the whole team', 4);
  headerRow(sm, 4, ['Code', 'Meaning', 'Days', 'Counts towards']);
  codes.forEach(([code, meaning, colour, counts], i) => {
    const r = 5 + i;
    const col = ws.getColumn(T1 + i).letter;
    const cc = sm.getCell(r, 1);
    cc.value = code;
    cc.alignment = { horizontal: 'center' };
    cc.font = head();
    cc.fill = fill(colour);
    cc.border = box;
    sm.getCell(r, 2).value = meaning;
    sm.getCell(r, 3).value = { formula: `SUM(Attendance!${col}${FIRST}:${col}${LAST})` };
    sm.getCell(r, 3).alignment = { horizontal: 'center' };
    sm.getCell(r, 4).value = counts;
  });
  bodyBlock(sm, 5, 4 + codes.length, 2, 4);
  for (let i = 0; i < codes.length; i++) sm.getCell(5 + i, 1).border = box;

  const tr = 5 + codes.length;
  sm.getCell(tr, 1).value = '';
  sm.getCell(tr, 2).value = 'Total entries';
  sm.getCell(tr, 3).value = { formula: `SUM(C5:C${tr - 1})` };
  sm.getCell(tr, 3).alignment = { horizontal: 'center' };
  sm.getCell(tr, 4).value = 'Every code entered this month';
  totalRow(sm, tr, 1, 4);

  await save(wb, 'attendance-tracker.xlsx');
}

// ---------------------------------------------------------------
// 5. Personal budget planner
// ---------------------------------------------------------------

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
                'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

/** Twelve monthly figures from a base, with named months overridden. */
const year = (base, overrides = {}) =>
  MONTHS.map((m) => (m in overrides ? overrides[m] : base));

const INCOME_LINES = [
  ['Take-home pay', year(4200)],
  ['Second income', year(1150)],
  ['Other income', year(0, { Jun: 300, Dec: 250 })],
];

const EXPENSE_LINES = [
  // Utilities swing with the seasons, which is the point of a 12-month view.
  ['Rent or mortgage', 'Housing', year(1450)],
  ['Utilities', 'Housing', year(180, { Jan: 265, Feb: 250, Jul: 230, Aug: 235, Dec: 240 })],
  ['Home insurance', 'Housing', year(95)],
  ['Repairs and maintenance', 'Housing', year(60, { Apr: 400, Sep: 220 })],
  ['Groceries', 'Food', year(620, { Nov: 700, Dec: 760 })],
  ['Eating out', 'Food', year(180, { Dec: 260 })],
  ['Car payment', 'Transport', year(340)],
  ['Fuel', 'Transport', year(145, { Jul: 190, Aug: 185 })],
  ['Auto insurance', 'Transport', year(120)],
  ['Credit card payment', 'Debt', year(250)],
  ['Student loan', 'Debt', year(310)],
  ['Emergency fund', 'Savings', year(300)],
  ['Retirement', 'Savings', year(450)],
  ['Subscriptions', 'Discretionary', year(55)],
  ['Entertainment', 'Discretionary', year(140, { Jul: 320 })],
  ['Clothing', 'Discretionary', year(90, { Sep: 240 })],
  ['Gifts and giving', 'Discretionary', year(75, { Dec: 480 })],
];

const CATEGORIES = ['Housing', 'Food', 'Transport', 'Debt', 'Savings', 'Discretionary'];

// Row map for the Planner sheet. Kept here so the Summary formulas and the
// verification script both reference one definition rather than magic numbers.
const P = {
  head: 4,
  incomeBand: 5,
  incomeFirst: 6,
  incomeLast: 5 + INCOME_LINES.length,
  get incomeTotal() { return this.incomeLast + 1; },
  get expenseBand() { return this.incomeTotal + 2; },
  get expenseFirst() { return this.expenseBand + 1; },
  get expenseLast() { return this.expenseFirst + EXPENSE_LINES.length - 1; },
  get expenseTotal() { return this.expenseLast + 1; },
  get surplus() { return this.expenseTotal + 2; },
  get running() { return this.surplus + 1; },
  firstMonthCol: 3, // C
  get lastMonthCol() { return this.firstMonthCol + 11; }, // N
  get yearCol() { return this.lastMonthCol + 1; }, // O
};

function bandRow(ws, row, label, lastCol) {
  for (let c = 1; c <= lastCol; c++) {
    const cell = ws.getCell(row, c);
    cell.fill = fill(MINT);
    cell.font = { name: HEAD_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
    cell.border = box;
  }
  ws.getCell(row, 1).value = label;
  ws.getRow(row).height = 18;
}

async function personalBudgetPlanner() {
  setTheme('house');
  USD = USD2; // a household budget is counted to the cent
  const wb = new ExcelJS.Workbook();
  const LAST = P.yearCol;
  const colLetter = (n) => {
    let s = '';
    while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; }
    return s;
  };
  const C = colLetter(P.firstMonthCol);
  const N = colLetter(P.lastMonthCol);
  const O = colLetter(P.yearCol);

  readMe(wb,
    'A twelve-month personal budget. Income and spending by category for every month of the year, with the surplus or deficit each month and the running balance that follows from it.',
    [
      '#Filling it in',
      'Type over the blue figures on the Planner sheet. Every line runs across twelve months, so a cost that changes with the season — utilities, gifts in December — can be entered month by month rather than averaged into something that is wrong all year.',
      '#The two rows that matter',
      'Surplus or deficit is that month on its own: income less everything you spent. Running balance carries it forward, so it answers the question the monthly figure cannot — whether a good January is still covering you by June.',
      '#The Summary sheet',
      'Pick any month in the blue cell and the whole sheet re-reads for that month. It finds the column with MATCH and pulls the figures with INDEX, which is why it works in every version of Excel rather than only the recent ones.',
      '#Savings is an expense here',
      'Money moved to an emergency fund or a retirement account sits in the expense block deliberately. Treating it as something left over at the end is how it stops happening; treating it as a bill you pay yourself is how it does not.',
      '#The check at the foot of the Summary',
      'It adds the six category totals and compares them against the planner. It should always say Agrees. If it does not, a line has been given a category that is not one of the six.',
    ]);

  // ---------------- Planner ----------------
  const ws = wb.addWorksheet('Planner', { properties: { tabColor: { argb: GREEN } } });
  setup(ws, {
    widths: [30, 15].concat(Array(12).fill(10)).concat([12]),
    freeze: [2, P.head],
    landscape: true,
  });

  titleBlock(ws, 1, 'Personal Budget Planner', 'Twelve months, income against spending', LAST);
  headerRow(ws, P.head, ['Line', 'Category', ...MONTHS, 'Year']);

  bandRow(ws, P.incomeBand, 'INCOME', LAST);
  INCOME_LINES.forEach(([label, values], i) => {
    const r = P.incomeFirst + i;
    ws.getCell(r, 1).value = label;
    ws.getCell(r, 2).value = 'Income';
    values.forEach((v, m) => { ws.getCell(r, P.firstMonthCol + m).value = v; });
    ws.getCell(r, P.yearCol).value = { formula: `SUM(${C}${r}:${N}${r})` };
  });

  bandRow(ws, P.expenseBand, 'EXPENSES', LAST);
  EXPENSE_LINES.forEach(([label, cat, values], i) => {
    const r = P.expenseFirst + i;
    ws.getCell(r, 1).value = label;
    ws.getCell(r, 2).value = cat;
    values.forEach((v, m) => { ws.getCell(r, P.firstMonthCol + m).value = v; });
    ws.getCell(r, P.yearCol).value = { formula: `SUM(${C}${r}:${N}${r})` };
  });

  // Body styling, then the input columns marked blue over the top.
  bodyBlock(ws, P.incomeFirst, P.incomeLast, 1, LAST,
    Object.fromEntries(Array.from({ length: 13 }, (_, i) => [P.firstMonthCol + i, USD])));
  bodyBlock(ws, P.expenseFirst, P.expenseLast, 1, LAST,
    Object.fromEntries(Array.from({ length: 13 }, (_, i) => [P.firstMonthCol + i, USD])));
  for (const [first, last] of [[P.incomeFirst, P.incomeLast], [P.expenseFirst, P.expenseLast]]) {
    for (let r = first; r <= last; r++) {
      for (let c = P.firstMonthCol; c <= P.lastMonthCol; c++) {
        const cell = ws.getCell(r, c);
        cell.font = { name: BODY_FONT, size: 10, color: { argb: INPUT } };
        cell.numFmt = USD;
      }
      ws.getCell(r, P.yearCol).font = { name: BODY_FONT, size: 10, bold: true, color: { argb: INK } };
    }
  }

  // Totals.
  const totalLine = (row, label, perMonth) => {
    ws.getCell(row, 1).value = label;
    for (let c = P.firstMonthCol; c <= P.lastMonthCol; c++) {
      ws.getCell(row, c).value = { formula: perMonth(colLetter(c)) };
    }
    ws.getCell(row, P.yearCol).value = { formula: `SUM(${C}${row}:${N}${row})` };
    totalRow(ws, row, 1, LAST,
      Object.fromEntries(Array.from({ length: 13 }, (_, i) => [P.firstMonthCol + i, USD])));
  };

  totalLine(P.incomeTotal, 'Total income',
    (L) => `SUM(${L}${P.incomeFirst}:${L}${P.incomeLast})`);
  totalLine(P.expenseTotal, 'Total spending',
    (L) => `SUM(${L}${P.expenseFirst}:${L}${P.expenseLast})`);
  totalLine(P.surplus, 'Surplus / (deficit)',
    (L) => `${L}${P.incomeTotal}-${L}${P.expenseTotal}`);

  // Running balance: this month's surplus added to last month's position. The
  // year column shows where December leaves you, not a sum of the row.
  ws.getCell(P.running, 1).value = 'Running balance';
  for (let c = P.firstMonthCol; c <= P.lastMonthCol; c++) {
    const L = colLetter(c);
    ws.getCell(P.running, c).value = {
      formula: c === P.firstMonthCol
        ? `${L}${P.surplus}`
        : `${colLetter(c - 1)}${P.running}+${L}${P.surplus}`,
    };
  }
  ws.getCell(P.running, P.yearCol).value = { formula: `${N}${P.running}` };
  for (let c = 1; c <= LAST; c++) {
    const cell = ws.getCell(P.running, c);
    cell.font = { name: HEAD_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
    cell.fill = fill(MINT);
    cell.border = box;
    if (c >= P.firstMonthCol) cell.numFmt = USD;
  }
  ws.getRow(P.running).height = 18;

  // A month in deficit reads red wherever it appears.
  for (const row of [P.surplus, P.running]) {
    ws.addConditionalFormatting({
      ref: `${C}${row}:${O}${row}`,
      rules: [{
        type: 'cellIs', operator: 'lessThan', formulae: ['0'], priority: 1,
        style: { font: { color: { argb: RED }, bold: true } },
      }],
    });
  }

  // ---------------- Summary ----------------
  const sm = wb.addWorksheet('Summary', { properties: { tabColor: { argb: GREEN_DK } } });
  setup(sm, { widths: [30, 16, 16, 16] });
  titleBlock(sm, 1, 'Summary', 'One month in focus, and the year behind it', 4);

  sm.getCell(4, 1).value = 'Month in focus';
  sm.getCell(4, 1).font = { name: BODY_FONT, size: 10, bold: true, color: { argb: INK } };
  const pick = inputCell(sm, 4, 2, 'Mar');
  pick.alignment = { horizontal: 'center' };
  sm.dataValidations.add('B4:B4', {
    type: 'list', allowBlank: false,
    formulae: [`"${MONTHS.join(',')}"`],
    showErrorMessage: true, errorStyle: 'stop',
    errorTitle: 'Pick a month',
    error: 'Choose one of the twelve month abbreviations, for example Mar.',
  });

  // MATCH finds the column for the chosen month; INDEX pulls from it. Passing 0
  // as the row argument returns the whole column, which is what lets SUMPRODUCT
  // total one category within a single month. No XLOOKUP, so this opens
  // anywhere.
  const monthCol = `MATCH($B$4,Planner!$${C}$${P.head}:$${N}$${P.head},0)`;

  headerRow(sm, 6, ['Category', 'This month', 'Year total', 'Share of income']);
  CATEGORIES.forEach((cat, i) => {
    const r = 7 + i;
    sm.getCell(r, 1).value = cat;
    sm.getCell(r, 2).value = {
      formula: `SUMPRODUCT((Planner!$B$${P.expenseFirst}:$B$${P.expenseLast}=$A${r})*INDEX(Planner!$${C}$${P.expenseFirst}:$${N}$${P.expenseLast},0,${monthCol}))`,
    };
    sm.getCell(r, 3).value = {
      formula: `SUMIF(Planner!$B$${P.expenseFirst}:$B$${P.expenseLast},$A${r},Planner!$${O}$${P.expenseFirst}:$${O}$${P.expenseLast})`,
    };
    sm.getCell(r, 4).value = { formula: `IFERROR(C${r}/Planner!$${O}$${P.incomeTotal},0)` };
  });
  const catLast = 6 + CATEGORIES.length;
  bodyBlock(sm, 7, catLast, 1, 4, { 2: USD, 3: USD, 4: PCT });

  const totRow = catLast + 1;
  sm.getCell(totRow, 1).value = 'Total spending';
  sm.getCell(totRow, 2).value = { formula: `SUM(B7:B${catLast})` };
  sm.getCell(totRow, 3).value = { formula: `SUM(C7:C${catLast})` };
  sm.getCell(totRow, 4).value = { formula: `SUM(D7:D${catLast})` };
  totalRow(sm, totRow, 1, 4, { 2: USD, 3: USD, 4: PCT });

  const posRow = totRow + 2;
  sectionHeading(sm, posRow, 1, 'Where the month lands');
  const lines = [
    ['Income', `INDEX(Planner!$${C}$${P.incomeTotal}:$${N}$${P.incomeTotal},${monthCol})`,
      `Planner!$${O}$${P.incomeTotal}`, USD],
    ['Spending', `INDEX(Planner!$${C}$${P.expenseTotal}:$${N}$${P.expenseTotal},${monthCol})`,
      `Planner!$${O}$${P.expenseTotal}`, USD],
  ];
  lines.forEach(([label, m, y, fmt], i) => {
    const r = posRow + 1 + i;
    sm.getCell(r, 1).value = label;
    sm.getCell(r, 2).value = { formula: m };
    sm.getCell(r, 3).value = { formula: y };
    sm.getCell(r, 2).numFmt = fmt;
    sm.getCell(r, 3).numFmt = fmt;
  });
  const surRow = posRow + 3;
  sm.getCell(surRow, 1).value = 'Surplus / (deficit)';
  sm.getCell(surRow, 2).value = { formula: `B${posRow + 1}-B${posRow + 2}` };
  sm.getCell(surRow, 3).value = { formula: `C${posRow + 1}-C${posRow + 2}` };
  const rateRow = surRow + 1;
  sm.getCell(rateRow, 1).value = 'Savings rate';
  sm.getCell(rateRow, 2).value = { formula: `IFERROR(B${7 + CATEGORIES.indexOf('Savings')}/B${posRow + 1},0)` };
  sm.getCell(rateRow, 3).value = { formula: `IFERROR(C${7 + CATEGORIES.indexOf('Savings')}/C${posRow + 1},0)` };
  bodyBlock(sm, posRow + 1, rateRow, 1, 3, { 2: USD, 3: USD });
  sm.getCell(rateRow, 2).numFmt = PCT;
  sm.getCell(rateRow, 3).numFmt = PCT;
  for (const c of [1, 2, 3]) {
    sm.getCell(surRow, c).font = { name: HEAD_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
  }
  sm.addConditionalFormatting({
    ref: `B${surRow}:C${surRow}`,
    rules: [{
      type: 'cellIs', operator: 'lessThan', formulae: ['0'], priority: 1,
      style: { font: { color: { argb: RED }, bold: true } },
    }],
  });

  const chkRow = rateRow + 2;
  sectionHeading(sm, chkRow, 1, 'Check');
  sm.getCell(chkRow + 1, 1).value = 'Categories against the planner';
  sm.getCell(chkRow + 1, 1).font = body();
  sm.getCell(chkRow + 1, 2).value = {
    formula: `IF(ROUND(C${totRow}-Planner!$${O}$${P.expenseTotal},2)=0,"Agrees","Out by "&TEXT(C${totRow}-Planner!$${O}$${P.expenseTotal},"#,##0"))`,
  };
  sm.getCell(chkRow + 1, 2).font = { name: HEAD_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
  sm.getCell(chkRow + 1, 2).alignment = { horizontal: 'center' };
  sm.getCell(chkRow + 1, 2).fill = fill(MINT);
  sm.getCell(chkRow + 1, 2).border = box;

  await save(wb, 'personal-budget-planner.xlsx');
}

// ---------------------------------------------------------------
// 6. Debt payoff calculator — snowball against avalanche
// ---------------------------------------------------------------

/**
 * Five debts, deliberately chosen so the two methods disagree. Snowball takes
 * the smallest balance first, avalanche the highest rate, and with this data
 * those are different orders — which is the whole point of the comparison.
 */
const DEBTS = [
  ['Store card', 900, 0.0699, 25],
  ['Credit card A', 6400, 0.2499, 160],
  ['Credit card B', 2100, 0.1899, 55],
  ['Auto loan', 11200, 0.0549, 310],
  ['Medical bill', 3500, 0.0, 100],
];
const EXTRA_PAYMENT = 250;
const START_SERIAL = 46388; // 1 January 2027
const HORIZON = 120; // ten years of rows; unused months simply show zero

// Debts sheet geometry, shared with the verification script.
const D = {
  head: 4,
  first: 5,
  get last() { return this.first + DEBTS.length - 1; },
  get totals() { return this.last + 1; },
  get planHead() { return this.totals + 2; },
  get extra() { return this.planHead + 1; },
  get startDate() { return this.planHead + 2; },
  get commitment() { return this.planHead + 3; },
  get checkHead() { return this.planHead + 5; },
  get check() { return this.checkHead + 1; },
};

// Method sheet geometry.
const S = {
  nameRow: 4, aprRow: 5, minRow: 6, orderRow: 7,
  head: 9, opening: 10,
  get first() { return this.opening + 1; },
  get last() { return this.first + HORIZON - 1; },
  intCol: 3, // C..G
  payCol: 8, // H..L
  balCol: 13, // M..Q
  totalPay: 18, // R
  totalInt: 19, // S
  remaining: 20, // T
  pool: 21, // U
  flagCol: 22, // V..Z
};

const L = (n) => {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; }
  return s;
};

function methodSheet(wb, name, orderColumn, tint) {
  const ws = wb.addWorksheet(name, { properties: { tabColor: { argb: tint } } });
  const nd = DEBTS.length;
  const iC = L(S.intCol), iG = L(S.intCol + nd - 1);
  const pH = L(S.payCol), pL = L(S.payCol + nd - 1);
  const bM = L(S.balCol), bQ = L(S.balCol + nd - 1);
  const oC = L(S.intCol), oG = L(S.intCol + nd - 1); // order row shares C..G

  setup(ws, {
    widths: [8, 14].concat(Array(nd).fill(11)).concat(Array(nd).fill(11))
      .concat(Array(nd).fill(12)).concat([13, 12, 13, 11]).concat(Array(nd).fill(7)),
    freeze: [2, S.head],
    landscape: true,
    titleRow: S.head,
  });

  titleBlock(ws, 1, `${name} method`, 'Every month, every debt, to the dollar', S.flagCol + nd - 1);

  // Fixed facts about each debt, pulled across so the schedule below can read
  // them from one row rather than reaching into the Debts sheet every time.
  const labels = [[S.nameRow, 'Debt', 'A'], [S.aprRow, 'Rate', 'C'],
                  [S.minRow, 'Minimum', 'D'], [S.orderRow, 'Order paid', orderColumn]];
  labels.forEach(([row, label, srcCol]) => {
    ws.getCell(row, 1).value = label;
    ws.getCell(row, 1).font = { name: BODY_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
    for (let d = 0; d < nd; d++) {
      const cell = ws.getCell(row, S.intCol + d);
      cell.value = { formula: `Debts!$${srcCol}$${D.first + d}` };
      cell.font = { name: BODY_FONT, size: 10, color: { argb: INK } };
      cell.alignment = { horizontal: 'center' };
      if (row === S.aprRow) cell.numFmt = '0.00%';
      if (row === S.minRow) cell.numFmt = USD;
      cell.fill = fill(MINT);
      cell.border = box;
    }
  });

  // Schedule header. Three blocks of one column per debt, then the totals.
  const head = ['Month', 'Date'];
  for (let d = 0; d < nd; d++) head.push(`Interest ${d + 1}`);
  for (let d = 0; d < nd; d++) head.push(`Payment ${d + 1}`);
  for (let d = 0; d < nd; d++) head.push(`Balance ${d + 1}`);
  head.push('Total paid', 'Interest', 'Owed after', 'Snowball');
  for (let d = 0; d < nd; d++) head.push(`m${d + 1}`);
  headerRow(ws, S.head, head);

  // Month zero: opening balances, nothing paid yet.
  ws.getCell(S.opening, 1).value = 0;
  // Month zero is the month before the first payment: the balances as they stand.
  ws.getCell(S.opening, 2).value = { formula: `EDATE(Debts!$B$${D.startDate},-1)` };
  ws.getCell(S.opening, 2).numFmt = DATE;
  for (let d = 0; d < nd; d++) {
    ws.getCell(S.opening, S.balCol + d).value = { formula: `Debts!$B$${D.first + d}` };
  }
  ws.getCell(S.opening, S.remaining).value = { formula: `SUM(${bM}${S.opening}:${bQ}${S.opening})` };

  for (let r = S.first; r <= S.last; r++) {
    const prev = r - 1;
    ws.getCell(r, 1).value = { formula: `A${prev}+1` };
    // EDATE from the fixed start rather than from the previous row, so a long
    // schedule cannot drift and month ends behave (Jan 31 -> Feb 28). Month 1
    // is the first payment date itself.
    ws.getCell(r, 2).value = { formula: `EDATE(Debts!$B$${D.startDate},A${r}-1)` };
    ws.getCell(r, 2).numFmt = DATE;

    const mV = L(S.flagCol), mZ = L(S.flagCol + nd - 1);
    // Spare money this month: the extra payment, plus every minimum that is not
    // needed in full because its debt has cleared or is about to.
    ws.getCell(r, S.pool).value = {
      formula: `Debts!$B$${D.extra}+SUM($${oC}$${S.minRow}:$${oG}$${S.minRow})-SUM(${mV}${r}:${mZ}${r})`,
    };

    for (let d = 0; d < nd; d++) {
      const bal = `${L(S.balCol + d)}${prev}`;
      const apr = `$${L(S.intCol + d)}$${S.aprRow}`;
      const min = `$${L(S.intCol + d)}$${S.minRow}`;
      const ord = `$${L(S.intCol + d)}$${S.orderRow}`;
      const int = `${L(S.intCol + d)}${r}`;
      const flag = `${L(S.flagCol + d)}${r}`;

      ws.getCell(r, S.intCol + d).value = {
        formula: `IF(${bal}<=0,0,ROUND(${bal}*${apr}/12,2))`,
      };
      // The minimum this debt takes, capped at what it owes.
      ws.getCell(r, S.flagCol + d).value = {
        formula: `IF(${bal}<=0,0,MIN(${bal}+${int},${min}))`,
      };
      // Spare money goes to debts in payoff order. This debt gets what is left
      // after every higher-priority debt has been cleared, so money freed in the
      // month a debt clears moves straight on to the next one.
      ws.getCell(r, S.payCol + d).value = {
        formula: `IF(${bal}<=0,0,MIN(${bal}+${int},${flag}+MAX(0,$${L(S.pool)}${r}-SUMPRODUCT(($${oC}$${S.orderRow}:$${oG}$${S.orderRow}<${ord})*($${bM}${prev}:$${bQ}${prev}+$${iC}${r}:$${iG}${r}-$${mV}${r}:$${mZ}${r})))))`,
      };
      ws.getCell(r, S.balCol + d).value = {
        formula: `ROUND(${bal}+${int}-${L(S.payCol + d)}${r},2)`,
      };
    }

    ws.getCell(r, S.totalPay).value = { formula: `SUM(${pH}${r}:${pL}${r})` };
    ws.getCell(r, S.totalInt).value = { formula: `SUM(${iC}${r}:${iG}${r})` };
    ws.getCell(r, S.remaining).value = { formula: `SUM(${bM}${r}:${bQ}${r})` };
  }

  const money = {};
  for (let c = S.intCol; c <= S.remaining; c++) money[c] = USD;
  bodyBlock(ws, S.opening, S.last, 1, S.flagCol + nd - 1, money);
  for (let r = S.opening; r <= S.last; r++) {
    ws.getCell(r, 1).alignment = { horizontal: 'center' };
    ws.getCell(r, 2).numFmt = DATE;
    ws.getCell(r, S.pool).numFmt = USD;
    for (let d = 0; d < nd; d++) {
      const f = ws.getCell(r, S.flagCol + d);
      f.font = { name: BODY_FONT, size: 8, color: { argb: MUTED } };
      f.alignment = { horizontal: 'center' };
    }
    ws.getCell(r, S.pool).font = { name: BODY_FONT, size: 9, color: { argb: MUTED } };
  }

  // The month a debt clears reads green; months after payoff fade out.
  ws.addConditionalFormatting({
    ref: `${bM}${S.first}:${bQ}${S.last}`,
    rules: [{
      type: 'cellIs', operator: 'equal', formulae: ['0'], priority: 1,
      style: { font: { color: { argb: MINT_PALE } } },
    }],
  });
  ws.addConditionalFormatting({
    ref: `${L(S.remaining)}${S.first}:${L(S.remaining)}${S.last}`,
    rules: [{
      type: 'cellIs', operator: 'equal', formulae: ['0'], priority: 1,
      style: { font: { color: { argb: GREEN_DK }, bold: true } },
    }],
  });

  return ws;
}

async function debtPayoff() {
  // House style, like every other template. The two-decimal accounting format
  // keeps cents visible, which matters when the whole point is interest.
  setTheme('house');
  USD = USD2;
  const wb = new ExcelJS.Workbook();
  const nd = DEBTS.length;

  readMe(wb,
    'Two ways to clear the same debts. Snowball pays the smallest balance first, avalanche the highest interest rate first, and the comparison sheet shows what each one costs you in interest and how long it takes.',
    [
      '#Filling it in',
      'Put your debts on the Debts sheet — balance, rate and the minimum payment your lender requires. Then set the extra amount you can afford each month and the date of your first payment. Everything else is calculated.',
      '#What the two methods do',
      'Both pay every minimum every month, then throw all spare money at one debt until it clears. Snowball picks the smallest balance, so debts disappear quickly and it feels like progress. Avalanche picks the highest rate, which always costs less in total interest. The comparison sheet puts numbers on that trade.',
      '#Rolling payments',
      'When a debt clears, its minimum is not spare cash — it joins the extra payment and attacks the next debt. That is what makes either method finish years earlier than paying minimums alone, and it is why the pool column grows as you go down.',
      '#One simplification, and how a cleared debt rolls on',
      'Minimum payments are treated as fixed, where a real credit card recalculates its minimum as the balance falls, so the schedule is slightly cautious. In the month a debt clears, whatever is left of that month\u2019s money moves straight on to the next debt, as it would if you paid them on the same day.',
      '#The check on the Debts sheet',
      'If a minimum payment is smaller than that month’s interest, the balance grows no matter what you pay and the debt never clears. The check names that before you build a plan on it.',
      '#The working columns',
      'The snowball column and the small m1 to m5 columns on the right of each schedule are the calculation showing itself: the snowball is the spare money available that month, and m1 to m5 are the minimum each debt takes. Leave them alone, but look at them if you want to see how the roll works.',
    ]);

  // ---------------- Debts ----------------
  const ws = wb.addWorksheet('Debts', { properties: { tabColor: { argb: GREEN } } });
  setup(ws, { widths: [26, 15, 11, 16, 15, 15], freeze: [0, D.head] });
  titleBlock(ws, 1, 'Debt Payoff Calculator', 'Your debts, and what you can put against them', 6);

  headerRow(ws, D.head, ['Debt', 'Balance', 'Rate', 'Minimum payment',
                         'Snowball order', 'Avalanche order']);
  ws.getRow(D.head).height = 30; // room for the two-line header
  DEBTS.forEach(([name, bal, apr, min], i) => {
    const r = D.first + i;
    ws.getCell(r, 1).value = name;
    ws.getCell(r, 2).value = bal;
    ws.getCell(r, 3).value = apr;
    ws.getCell(r, 4).value = min;
    // Rank without ties: count the ones ahead, then the equal ones already seen.
    ws.getCell(r, 5).value = {
      formula: `COUNTIF($B$${D.first}:$B$${D.last},"<"&B${r})+COUNTIF($B$${D.first}:B${r},B${r})`,
    };
    ws.getCell(r, 6).value = {
      formula: `COUNTIF($C$${D.first}:$C$${D.last},">"&C${r})+COUNTIF($C$${D.first}:C${r},C${r})`,
    };
  });
  bodyBlock(ws, D.first, D.last, 1, 6, { 2: USD, 3: '0.00%', 4: USD });
  for (let i = 0; i < nd; i++) {
    [1, 2, 3, 4].forEach((c) => markInput(ws, D.first + i, c));
    ws.getCell(D.first + i, 3).numFmt = '0.00%';
    ws.getCell(D.first + i, 2).numFmt = USD;
    ws.getCell(D.first + i, 4).numFmt = USD;
    [5, 6].forEach((c) => {
      ws.getCell(D.first + i, c).alignment = { horizontal: 'center' };
      ws.getCell(D.first + i, c).font = { name: BODY_FONT, size: 10, color: { argb: INK } };
    });
  }

  ws.getCell(D.totals, 1).value = 'Total';
  ws.getCell(D.totals, 2).value = { formula: `SUM(B${D.first}:B${D.last})` };
  ws.getCell(D.totals, 4).value = { formula: `SUM(D${D.first}:D${D.last})` };
  totalRow(ws, D.totals, 1, 6, { 2: USD, 4: USD });

  sectionHeading(ws, D.planHead, 1, 'What you can pay');
  const plan = [
    ['Extra each month, on top of the minimums', EXTRA_PAYMENT, USD, true],
    ['First payment date', START_SERIAL, DATE, true],
    ['Total going out each month', { formula: `D${D.totals}+B${D.extra}` }, USD, false],
  ];
  plan.forEach(([label, value, fmt, isInput], i) => {
    const r = D.planHead + 1 + i;
    ws.getCell(r, 1).value = label;
    ws.getCell(r, 1).font = { name: BODY_FONT, size: 10, color: { argb: INK } };
    const cell = ws.getCell(r, 2);
    cell.value = value;
    cell.numFmt = fmt;
    cell.border = box;
    if (isInput) {
      cell.fill = fill(CREAM);
      cell.font = { name: BODY_FONT, size: 10, bold: true, color: { argb: INPUT } };
    } else {
      cell.fill = fill(MINT);
      cell.font = { name: HEAD_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
    }
  });

  sectionHeading(ws, D.checkHead, 1, 'Check');
  ws.getCell(D.check, 1).value = 'Does every minimum cover its interest?';
  ws.getCell(D.check, 1).font = { name: BODY_FONT, size: 10, color: { argb: INK } };
  const chk = ws.getCell(D.check, 2);
  chk.value = {
    formula: `IF(SUMPRODUCT(($D$${D.first}:$D$${D.last}<=$B$${D.first}:$B$${D.last}*$C$${D.first}:$C$${D.last}/12)*($B$${D.first}:$B$${D.last}>0))=0,"Yes — every debt will clear","No — one minimum is below its monthly interest")`,
  };
  chk.font = { name: HEAD_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
  chk.fill = fill(MINT);
  chk.border = box;
  chk.alignment = { horizontal: 'left', indent: 1 };
  ws.mergeCells(D.check, 2, D.check, 6);

  // ---------------- Schedules ----------------
  methodSheet(wb, 'Snowball', 'E', GREEN);
  methodSheet(wb, 'Avalanche', 'F', GREEN_DK);

  // ---------------- Comparison ----------------
  const cmp = wb.addWorksheet('Comparison', { properties: { tabColor: { argb: MINT_PALE } } });
  setup(cmp, { widths: [30, 18, 18, 18, 18] });
  titleBlock(cmp, 1, 'Snowball or Avalanche', 'The same debts, two orders, two totals', 5);

  headerRow(cmp, 4, ['Method', 'Months to clear', 'Debt free', 'Interest paid', 'Total paid']);
  const rowFor = (label, sheet, r) => {
    cmp.getCell(r, 1).value = label;
    const months = `COUNTIF(${sheet}!$${L(S.totalPay)}$${S.first}:$${L(S.totalPay)}$${S.last},">0")`;
    cmp.getCell(r, 2).value = { formula: months };
    cmp.getCell(r, 3).value = {
      formula: `INDEX(${sheet}!$B$${S.first}:$B$${S.last},${months})`,
    };
    cmp.getCell(r, 4).value = {
      formula: `SUM(${sheet}!$${L(S.totalInt)}$${S.first}:$${L(S.totalInt)}$${S.last})`,
    };
    cmp.getCell(r, 5).value = {
      formula: `SUM(${sheet}!$${L(S.totalPay)}$${S.first}:$${L(S.totalPay)}$${S.last})`,
    };
  };
  rowFor('Snowball — smallest balance first', 'Snowball', 5);
  rowFor('Avalanche — highest rate first', 'Avalanche', 6);
  bodyBlock(cmp, 5, 6, 1, 5, { 3: DATE, 4: USD, 5: USD });
  for (const r of [5, 6]) {
    cmp.getCell(r, 2).alignment = { horizontal: 'center' };
    cmp.getCell(r, 3).numFmt = DATE;
  }

  cmp.getCell(7, 1).value = 'Avalanche saves';
  cmp.getCell(7, 2).value = { formula: 'B5-B6' };
  cmp.getCell(7, 4).value = { formula: 'D5-D6' };
  cmp.getCell(7, 5).value = { formula: 'E5-E6' };
  totalRow(cmp, 7, 1, 5, { 4: USD, 5: USD });
  cmp.getCell(7, 2).alignment = { horizontal: 'center' };
  cmp.getCell(7, 3).value = 'months / dollars';
  cmp.getCell(7, 3).font = { name: BODY_FONT, size: 9, italic: true, color: { argb: WHITE } };
  cmp.getCell(7, 3).alignment = { horizontal: 'center' };

  sectionHeading(cmp, 9, 1, 'Which to choose');
  prose(cmp, 10, 1,
    'Avalanche always wins on arithmetic — it is the definition of paying the most expensive money back first. Snowball wins on the thing arithmetic does not measure, which is whether you keep going. If the gap in interest is small, take the one you will actually finish.',
    30);

  await save(wb, 'debt-payoff-calculator.xlsx');
  setTheme('house');
}

// ---------------------------------------------------------------
// 7. Purchase order — the payables side of the invoice register
// ---------------------------------------------------------------

const PO_SETTINGS = [
  ['Business name', 'Your Business LLC'],
  ['Address line 1', '12 Example Street'],
  ['Address line 2', 'Columbus'],
  ['State and ZIP', 'OH 43004'],
  ['Email', 'purchasing@yourbusiness.com'],
  ['Phone', '(614) 555 0100'],
  ['Sales tax rate', 0.0875],
  ['Standard lead time (days)', 21],
  ['Payment terms (days)', 30],
];

const PO_LINES = [
  ['Aluminum bracket, 3 mm', 250, 4.85],
  ['Hex bolt M8 x 40, zinc', 1000, 0.42],
  ['Thread lock compound, 50 ml', 24, 11.75],
  ['Freight and handling', 1, 85],
];

/** Raised and expected dates are static inputs; aging measures against TODAY. */
const PO_LOG = [
  ['PO-1041', 'Northaero Supplies', 46210, 46231, 2174.46, 2174.46],
  ['PO-1042', 'Southend Components', 46215, 46236, 3480.0, 0],
  ['PO-1043', 'Westmoor Fabrication', 46224, 46252, 1290.75, 0],
  ['PO-1044', 'Northaero Supplies', 46180, 46201, 940.0, 400.0],
  ['PO-1045', 'Delta Castings', 46232, 46266, 5600.0, 0],
];

const PO_BUCKETS = ['On schedule', '1-30 days', '31-60 days', '61-90 days', '90+ days'];

const PO = {
  setFirst: 5,
  get setLast() { return this.setFirst + PO_SETTINGS.length - 1; },
  get taxRow() { return this.setFirst + 6; },
  get leadRow() { return this.setFirst + 7; },
  get termsRow() { return this.setFirst + 8; },
  lineHead: 13, lineFirst: 14, lineLast: 26,
  get subtotal() { return this.lineLast + 1; },
  logToday: 4, logHead: 6, logFirst: 7, logLast: 206,
};

async function purchaseOrder() {
  setTheme('house');
  USD = USD2; // purchasing is reconciled to the cent against a vendor invoice
  const wb = new ExcelJS.Workbook();

  readMe(wb,
    'A purchase order you can send to a vendor, and a running log of every order raised. The log ages each order against the delivery date you promised yourself, the same way the invoice register ages what customers owe you — one is money coming in, this is what you have committed to spend.',
    [
      '#Setting it up once',
      'Fill in the Settings sheet: your details, your sales tax rate, and how long a vendor normally takes. Those flow onto every order, and the expected delivery date calculates itself from the lead time so you are not guessing.',
      '#Raising an order',
      'On the Purchase Order sheet fill the blue cells — PO number, date, the vendor block, and the line items. Quantity times unit price gives the line total, tax comes from Settings, and the page is already set to print on one sheet.',
      '#The log is the point',
      'A purchase order on its own is paperwork. The log is what stops an order being forgotten: add a row as you send each one, put the value received against it as goods arrive, and the Days late and Delivery status columns take care of themselves.',
      '#How aging works here',
      'Aging runs from the expected delivery date against today, so it changes every time you open the file. An order is On schedule until that date passes, then moves through the 30, 60 and 90 day buckets. Once the received value matches the order value it drops out entirely and reads Received.',
      '#Partial deliveries',
      'Put what has actually arrived in the Received column, not the whole order value. Outstanding is the difference, and a partly delivered order stays in the aging until the balance turns up — which is exactly when you want to be chasing it.',
      '#The sample dates will age',
      'The five example orders use fixed dates from when this file was built, so before long they will all read as badly overdue. Delete them and enter your own; nothing else depends on them.',
    ]);

  // ---------------- Settings ----------------
  const st = wb.addWorksheet('Settings', { properties: { tabColor: { argb: MUTED } } });
  setup(st, { widths: [30, 30], freeze: [0, PO.setFirst - 1] });
  titleBlock(st, 1, 'Settings', 'Entered once, used on every order', 2);
  headerRow(st, PO.setFirst - 1, ['Field', 'Value']);
  PO_SETTINGS.forEach(([k, v], i) => {
    const r = PO.setFirst + i;
    st.getCell(r, 1).value = k;
    st.getCell(r, 1).font = { name: BODY_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
    st.getCell(r, 2).value = v;
  });
  bodyBlock(st, PO.setFirst, PO.setLast, 1, 2);
  for (let i = 0; i < PO_SETTINGS.length; i++) markInput(st, PO.setFirst + i, 2);
  st.getCell(PO.taxRow, 2).numFmt = '0.00%';

  const TAX = `Settings!$B$${PO.taxRow}`;
  const LEAD = `Settings!$B$${PO.leadRow}`;
  const TERMS = `Settings!$B$${PO.termsRow}`;

  // ---------------- Purchase Order ----------------
  const po = wb.addWorksheet('Purchase Order', { properties: { tabColor: { argb: GREEN } } });
  setup(po, { widths: [44, 12, 15, 17] });
  titleBlock(po, 1, 'Purchase Order', 'One order, ready to send', 4);

  po.getCell(4, 1).value = { formula: `Settings!B${PO.setFirst}` };
  po.getCell(4, 1).font = { name: HEAD_FONT, size: 13, bold: true, color: { argb: GREEN_DK } };
  [1, 2, 3, 4, 5].forEach((n, i) => {
    const c = po.getCell(5 + i, 1);
    c.value = { formula: `Settings!B${PO.setFirst + n}` };
    c.font = { name: BODY_FONT, size: 10, color: { argb: MUTED } };
  });

  const meta = [
    ['PO number', 'PO-1046', null, true],
    ['Date raised', 46238, DATE, true],
    ['Expected delivery', { formula: `IF(D5="","",D5+${LEAD})` }, DATE, false],
    ['Payment terms', { formula: `${TERMS}&" days from invoice"` }, null, false],
  ];
  meta.forEach(([label, v, fmt, isInput], i) => {
    const r = 4 + i;
    const lc = po.getCell(r, 3);
    lc.value = label;
    lc.font = { name: BODY_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
    lc.alignment = { horizontal: 'right' };
    const vc = po.getCell(r, 4);
    vc.value = v;
    vc.alignment = { horizontal: 'right' };
    vc.border = box;
    if (fmt) vc.numFmt = fmt;
    if (isInput) {
      vc.fill = fill(CREAM);
      vc.font = { name: BODY_FONT, size: 10, bold: true, color: { argb: INPUT } };
    } else {
      vc.font = { name: BODY_FONT, size: 10, color: { argb: INK } };
    }
  });

  const blockHead = (row, col, label) => {
    const c = po.getCell(row, col);
    c.value = label;
    c.font = head();
    c.fill = fill(GREEN);
    c.border = box;
  };
  blockHead(10, 1, 'Vendor');
  blockHead(10, 3, 'Deliver to');
  ['Vendor name', 'Address', 'City and state', 'Contact and phone'].forEach((v, i) => {
    const c = po.getCell(11 + i, 1);
    c.value = v;
    c.border = box;
    markInput(po, 11 + i, 1);
  });
  ['Site or warehouse', 'Address', 'City and state', 'Receiving contact'].forEach((v, i) => {
    const c = po.getCell(11 + i, 3);
    c.value = v;
    c.border = box;
    markInput(po, 11 + i, 3);
    po.getCell(11 + i, 4).border = box;
  });

  headerRow(po, PO.lineHead, ['Description', 'Quantity', 'Unit price', 'Line total']);
  for (let i = 0; i <= PO.lineLast - PO.lineFirst; i++) {
    const r = PO.lineFirst + i;
    if (PO_LINES[i]) {
      po.getCell(r, 1).value = PO_LINES[i][0];
      po.getCell(r, 2).value = PO_LINES[i][1];
      po.getCell(r, 3).value = PO_LINES[i][2];
    }
    po.getCell(r, 4).value = { formula: `IF(B${r}="","",ROUND(B${r}*C${r},2))` };
  }
  bodyBlock(po, PO.lineFirst, PO.lineLast, 1, 4, { 2: '#,##0;(#,##0);-', 3: USD2, 4: USD2 });
  for (let r = PO.lineFirst; r <= PO.lineLast; r++) {
    [1, 2, 3].forEach((c) => markInput(po, r, c));
    po.getCell(r, 2).numFmt = '#,##0;(#,##0);-';
    po.getCell(r, 3).numFmt = USD2;
    po.getCell(r, 4).font = { name: BODY_FONT, size: 10, color: { argb: INK } };
  }

  const SUB = PO.subtotal;
  [
    ['Subtotal', { formula: `SUM(D${PO.lineFirst}:D${PO.lineLast})` }],
    ['Sales tax', { formula: `ROUND(D${SUB}*${TAX},2)` }],
    ['Order total', { formula: `D${SUB}+D${SUB + 1}` }],
  ].forEach(([label, v], i) => {
    const r = SUB + i;
    const lc = po.getCell(r, 3);
    lc.value = label;
    lc.alignment = { horizontal: 'right' };
    lc.border = box;
    const vc = po.getCell(r, 4);
    vc.value = v;
    vc.numFmt = USD2;
    vc.border = box;
    if (i === 2) {
      lc.font = head();
      lc.fill = fill(GREEN);
      vc.font = head({ size: 11 });
      vc.fill = fill(GREEN);
    } else {
      lc.font = { name: BODY_FONT, size: 10, color: { argb: INK } };
      vc.font = { name: BODY_FONT, size: 10, color: { argb: INK } };
    }
  });

  sectionHeading(po, SUB + 4, 1, 'Terms');
  prose(po, SUB + 5, 1,
    'Deliver to the address above on or before the expected delivery date. Quote the PO number on the packing slip and the invoice; an invoice without it may be returned. Partial deliveries are accepted and should be noted on the packing slip.',
    44);
  po.getCell(SUB + 7, 1).value = 'Authorized by';
  po.getCell(SUB + 7, 1).font = { name: BODY_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
  po.getCell(SUB + 7, 2).border = { bottom: thin };
  po.getCell(SUB + 7, 3).value = 'Date';
  po.getCell(SUB + 7, 3).font = { name: BODY_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
  po.getCell(SUB + 7, 3).alignment = { horizontal: 'right' };
  po.getCell(SUB + 7, 4).border = { bottom: thin };

  // ---------------- PO Log ----------------
  const lg = wb.addWorksheet('PO Log', { properties: { tabColor: { argb: GREEN_DK } } });
  setup(lg, { widths: [12, 22, 11, 11, 13, 12, 13, 11, 15, 2, 14], freeze: [2, PO.logHead], titleRow: PO.logHead });
  titleBlock(lg, 1, 'Purchase Order Log', 'Aging runs from the expected delivery date', 11);

  lg.getCell(PO.logToday, 1).value = "Today's date";
  lg.getCell(PO.logToday, 1).font = { name: BODY_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
  const today = lg.getCell(PO.logToday, 3);
  today.value = { formula: 'TODAY()' };
  today.numFmt = DATE;
  today.font = { name: BODY_FONT, size: 10, bold: true, color: { argb: INK } };
  today.fill = fill(MINT);
  today.border = box;
  lg.getCell(PO.logToday, 4).value = 'Aging is measured against this. It updates every time you open the file.';
  lg.getCell(PO.logToday, 4).font = { name: BODY_FONT, size: 9, italic: true, color: { argb: MUTED } };

  headerRow(lg, PO.logHead, ['PO no.', 'Vendor', 'Raised', 'Expected', 'Order value',
                             'Received', 'Outstanding', 'Days late', 'Delivery status', '', 'Action']);
  const T = `$C$${PO.logToday}`;
  for (let r = PO.logFirst; r <= PO.logLast; r++) {
    const i = r - PO.logFirst;
    if (PO_LOG[i]) PO_LOG[i].forEach((v, c) => { lg.getCell(r, c + 1).value = v; });
    lg.getCell(r, 7).value = { formula: `IF(E${r}="","",E${r}-N(F${r}))` };
    lg.getCell(r, 8).value = { formula: `IF(OR(D${r}="",G${r}=""),"",IF(G${r}<=0,0,MAX(0,${T}-D${r})))` };
    lg.getCell(r, 9).value = {
      formula: `IF(H${r}="","",IF(G${r}<=0,"Received",IF(H${r}=0,"On schedule",IF(H${r}<=30,"1-30 days",IF(H${r}<=60,"31-60 days",IF(H${r}<=90,"61-90 days","90+ days"))))))`,
    };
    lg.getCell(r, 11).value = {
      formula: `IF(A${r}="","",IF(G${r}<=0,"Complete",IF(H${r}>0,"Chase vendor",IF(D${r}-${T}<=7,"Due soon","Open"))))`,
    };
  }
  bodyBlock(lg, PO.logFirst, PO.logLast, 1, 11,
    { 3: DATE, 4: DATE, 5: USD2, 6: USD2, 7: USD2, 8: '#,##0;(#,##0);-' });
  for (let r = PO.logFirst; r <= PO.logLast; r++) {
    [1, 2, 3, 4, 5, 6].forEach((c) => markInput(lg, r, c));
    lg.getCell(r, 3).numFmt = DATE;
    lg.getCell(r, 4).numFmt = DATE;
    [5, 6].forEach((c) => { lg.getCell(r, c).numFmt = USD2; });
    [8, 9, 11].forEach((c) => { lg.getCell(r, c).alignment = { horizontal: 'center' }; });
    lg.getCell(r, 10).border = undefined;
  }
  lg.autoFilter = { from: { row: PO.logHead, column: 1 }, to: { row: PO.logHead, column: 9 } };

  lg.addConditionalFormatting({
    ref: `K${PO.logFirst}:K${PO.logLast}`,
    rules: [
      { type: 'cellIs', operator: 'equal', formulae: ['"Chase vendor"'], priority: 1,
        style: { fill: cfFill('FFF6DEDE'), font: { color: { argb: RED }, bold: true } } },
      { type: 'cellIs', operator: 'equal', formulae: ['"Complete"'], priority: 2,
        style: { font: { color: { argb: GREEN_DK }, bold: true } } },
    ],
  });

  // ---------------- Summary ----------------
  const sm = wb.addWorksheet('Summary', { properties: { tabColor: { argb: MINT_PALE } } });
  setup(sm, { widths: [26, 14, 16, 14, 44] });
  titleBlock(sm, 1, 'Commitments Summary', 'All figures pull from the PO Log', 5);

  sectionHeading(sm, 4, 1, 'Aging profile');
  headerRow(sm, 5, ['Bucket', 'Orders', 'Outstanding', '% of total']);
  PO_BUCKETS.forEach((b, i) => {
    const r = 6 + i;
    sm.getCell(r, 1).value = b;
    sm.getCell(r, 2).value = { formula: `COUNTIFS('PO Log'!$I$${PO.logFirst}:$I$${PO.logLast},A${r})` };
    sm.getCell(r, 3).value = {
      formula: `SUMIFS('PO Log'!$G$${PO.logFirst}:$G$${PO.logLast},'PO Log'!$I$${PO.logFirst}:$I$${PO.logLast},A${r})`,
    };
    sm.getCell(r, 4).value = { formula: `IFERROR(C${r}/$C$11,0)` };
  });
  bodyBlock(sm, 6, 10, 1, 4, { 3: USD2, 4: PCT });
  sm.getCell(11, 1).value = 'Total outstanding';
  sm.getCell(11, 2).value = { formula: 'SUM(B6:B10)' };
  sm.getCell(11, 3).value = { formula: 'SUM(C6:C10)' };
  sm.getCell(11, 4).value = { formula: 'IFERROR(C11/$C$11,0)' };
  totalRow(sm, 11, 1, 4, { 3: USD2, 4: PCT });

  sectionHeading(sm, 13, 1, 'Key figures');
  const figures = [
    ['Orders raised', `COUNTA('PO Log'!$A$${PO.logFirst}:$A$${PO.logLast})`, '#,##0;(#,##0);-',
      'Every row with a PO number.'],
    ['Fully received', `COUNTIFS('PO Log'!$K$${PO.logFirst}:$K$${PO.logLast},"Complete")`, '#,##0;(#,##0);-',
      'Received value matches the order value.'],
    ['Needing a chase today', `COUNTIFS('PO Log'!$K$${PO.logFirst}:$K$${PO.logLast},"Chase vendor")`, '#,##0;(#,##0);-',
      'Past the expected date and not fully received.'],
    ['Total committed', `SUM('PO Log'!$E$${PO.logFirst}:$E$${PO.logLast})`, USD2,
      'Value of every order raised.'],
    ['Value still to arrive', `SUM('PO Log'!$G$${PO.logFirst}:$G$${PO.logLast})`, USD2,
      'Ordered but not yet received.'],
    ['Overdue value', `SUMIFS('PO Log'!$G$${PO.logFirst}:$G$${PO.logLast},'PO Log'!$H$${PO.logFirst}:$H$${PO.logLast},">0")`, USD2,
      'The part of that which is already late.'],
  ];
  figures.forEach(([label, f, fmt, note], i) => {
    const r = 14 + i;
    sm.getCell(r, 1).value = label;
    sm.getCell(r, 3).value = { formula: f };
    sm.getCell(r, 3).numFmt = fmt;
    sm.getCell(r, 5).value = note;
    sm.getCell(r, 5).font = { name: BODY_FONT, size: 9, italic: true, color: { argb: MUTED } };
  });
  bodyBlock(sm, 14, 13 + figures.length, 1, 3);
  figures.forEach(([, , fmt], i) => { sm.getCell(14 + i, 3).numFmt = fmt; });

  const chk = 14 + figures.length + 1;
  sectionHeading(sm, chk, 1, 'Check');
  sm.getCell(chk + 1, 1).value = 'Buckets against the log';
  sm.getCell(chk + 1, 1).font = body();
  sm.getCell(chk + 1, 3).value = {
    formula: `IF(ROUND(C11-C${14 + 4},2)=0,"Agrees","Out by "&TEXT(C11-C${14 + 4},"#,##0.00"))`,
  };
  sm.getCell(chk + 1, 3).font = { name: HEAD_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
  sm.getCell(chk + 1, 3).fill = fill(MINT);
  sm.getCell(chk + 1, 3).border = box;
  sm.getCell(chk + 1, 3).alignment = { horizontal: 'center' };

  await save(wb, 'purchase-order.xlsx');
  setTheme('house');
}

// ---------------------------------------------------------------
// Second-batch templates (accounting): AP register, prepaid schedule,
// accruals schedule, audit sample selector. Same house theme and helpers.
// ---------------------------------------------------------------

const col = (n) => {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
};

const label = (ws, r, c, text) => {
  const cell = ws.getCell(r, c);
  cell.value = text;
  cell.font = { name: BODY_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
  return cell;
};

const note = (ws, r, c, text) => {
  const cell = ws.getCell(r, c);
  cell.value = text;
  cell.font = { name: BODY_FONT, size: 9, italic: true, color: { argb: MUTED } };
  return cell;
};

/** A calculated cell shown as a figure in a summary block. */
const calc = (ws, r, c, formula, numFmt, opts = {}) => {
  const cell = ws.getCell(r, c);
  cell.value = { formula };
  cell.numFmt = numFmt;
  cell.border = box;
  cell.font = body(opts.bold ? { bold: true } : {});
  if (opts.fillArgb) cell.fill = fill(opts.fillArgb);
  if (opts.align) cell.alignment = { horizontal: opts.align };
  return cell;
};

/** The agree/out-by check cell used at the foot of every summary. */
const check = (ws, r, c, diffFormula) => {
  const cell = ws.getCell(r, c);
  cell.value = { formula: `IF(ROUND(${diffFormula},2)=0,"Agrees","Out by "&TEXT(${diffFormula},"#,##0.00"))` };
  cell.font = { name: HEAD_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
  cell.fill = fill(MINT);
  cell.border = box;
  cell.alignment = { horizontal: 'center' };
  return cell;
};

const MONEY = '#,##0.00;(#,##0.00);"-"';
const COUNT = '#,##0;(#,##0);-';

// ---------------------------------------------------------------
// 8. Accounts payable register: due dates, aging, duplicate check,
//    and a vendor statement reconciliation
// ---------------------------------------------------------------

const AP_TERMS = [
  ['Due on receipt', 0], ['Net 10', 10], ['Net 15', 15], ['Net 30', 30],
  ['Net 45', 45], ['Net 60', 60], ['Net 90', 90],
];

/** Vendor, invoice no., invoice date, terms, amount, paid. Dates are fixed. */
const AP_BILLS = [
  ['Northaero Supplies', 'INV-2231', 46331, 'Net 30', 4860.0, 0],
  ['Brightline Logistics', 'BL-88310', 46338, 'Net 15', 1275.5, 1275.5],
  ['Cedar Office Supply', '10442', 46346, 'Net 30', 412.8, 0],
  ['Keystone Facilities', 'RENT-DEC', 46357, 'Due on receipt', 2500.0, 2500.0],
  ['Cedar Office Supply', '10467', 46356, 'Net 30', 412.8, 0],
  ['Metro Power & Light', '7730-1126', 46359, 'Net 15', 938.42, 0],
  ['Northaero Supplies', 'inv 2231', 46364, 'Net 30', 4860.0, 0],
  ['Brightline Logistics', 'BL-88452', 46366, 'Net 15', 2140.0, 0],
  ['Delta Castings', 'DC/5521', 46370, 'Net 45', 9600.0, 4000.0],
  ['Keystone Facilities', 'RENT-JAN', 46388, 'Due on receipt', 2500.0, 0],
  ['Delta Castings Inc.', 'DC-5521', 46371, 'Net 45', 9600.0, 0],
];

const AP_VENDORS = ['Northaero Supplies', 'Brightline Logistics', 'Cedar Office Supply',
  'Keystone Facilities', 'Metro Power & Light', 'Delta Castings', 'Delta Castings Inc.'];

/** Lines as Brightline's own statement shows them. */
const AP_STATEMENT = [
  ['BL-88310', 46338, 1275.5],
  ['BL-88452', 46366, 2140.0],
  ['BL-88519', 46372, 655.0],
];

const AP_BUCKETS = ['Current', '1-30', '31-60', '61-90', '90+'];

const AP = {
  asOf: 5, window: 6, termsHead: 9, termsFirst: 10, termsLast: 19,
  head: 6, first: 7, last: 306,
  stVendor: 4, stDate: 5, stBal: 6, stHead: 9, stFirst: 10, stLast: 69,
};

async function apRegister() {
  setTheme('house');
  USD = USD2;
  const wb = new ExcelJS.Workbook();

  readMe(wb,
    'A register of the bills you owe. It calculates each due date from the payment terms, ages what is unpaid into 30, 60 and 90 day buckets, flags bills that look like they have been entered twice, and reconciles one vendor at a time against that vendor\'s own statement.',
    [
      '#Setting it up once',
      'On the Settings sheet, check the as-of date and the payment terms table. Terms are looked up by name, so a bill marked Net 45 is due 45 days after its invoice date. Add your own terms to the blank rows if a vendor uses something unusual.',
      '#Entering bills',
      'On the Bills sheet fill the blue columns: vendor, the vendor\'s invoice number, invoice date, terms, amount and what you have paid so far. Due date, outstanding, days overdue, the aging bucket and the status all calculate. Type the vendor name the same way every time, because the aging and the statement check group by it.',
      '#The duplicate check',
      'Column M compares every bill with every other one. Same invoice no. means the vendor and the cleaned invoice number match another row: the classic double entry, caught even when one copy was typed as INV-2231 and the other as inv 2231. Same no., other vendor means the number matches a bill from a different vendor, usually a vendor entered under two names. Same amount within 30 days catches the same bill entered under two numbers. That last one also catches genuine repeat charges, so treat it as a question, not a verdict.',
      '#Aging',
      'Aging runs from the due date against the as-of date. A bill not yet due is Current. The Aging sheet totals by vendor and bucket, and its check row tells you if any vendor on the Bills sheet is missing from the vendor list.',
      '#Reconciling a vendor statement',
      'On the Statement check sheet, pick the vendor, enter the statement date and closing balance, and paste the open items from their statement. Each line is matched to your register on invoice number. The reconciliation beside the lines explains every difference between their balance and yours, and the check cell should read Agrees.',
      '#Reading the results',
      'Matched means the same invoice shows the same open amount on both sides. Missing from your books means they billed it and you have not entered it. You show it paid is usually a payment still in transit. Amount differs points to a part payment, a credit note or a keying error on one side. On the Bills sheet, Not on statement marks a bill you think you owe that they do not show, which is often a bill entered twice.',
      '#As-of date',
      'The as-of date starts as TODAY(), which suits a working list. For a month-end report, type the period-end date over it before you save, or the report will change every time the file is opened. The sample bills use fixed dates, so they will age as time passes: delete them and enter your own.',
    ]);

  // ---------------- Settings ----------------
  const st = wb.addWorksheet('Settings', { properties: { tabColor: { argb: MUTED } } });
  setup(st, { widths: [30, 16, 66] });
  titleBlock(st, 1, 'Settings', 'Entered once, used on every bill', 3);
  headerRow(st, 4, ['Setting', 'Value', 'What it does']);
  label(st, AP.asOf, 1, 'As-of date');
  st.getCell(AP.asOf, 2).value = { formula: 'TODAY()' };
  st.getCell(AP.asOf, 2).numFmt = DATE;
  st.getCell(AP.asOf, 3).value = 'Aging and status measure against this. Type a date over it for a month-end report.';
  label(st, AP.window, 1, 'Due soon window (days)');
  st.getCell(AP.window, 2).value = 7;
  st.getCell(AP.window, 3).value = 'A bill due within this many days shows as Due soon.';
  bodyBlock(st, AP.asOf, AP.window, 1, 3);
  markInput(st, AP.asOf, 2);
  markInput(st, AP.window, 2);
  st.getCell(AP.asOf, 2).numFmt = DATE;
  [AP.asOf, AP.window].forEach((r) => {
    st.getCell(r, 3).font = { name: BODY_FONT, size: 9, italic: true, color: { argb: MUTED } };
    st.getCell(r, 2).alignment = { horizontal: 'right' };
  });

  sectionHeading(st, AP.termsHead - 1, 1, 'Payment terms');
  headerRow(st, AP.termsHead, ['Terms', 'Days', 'Notes']);
  AP_TERMS.forEach(([t, d], i) => {
    st.getCell(AP.termsFirst + i, 1).value = t;
    st.getCell(AP.termsFirst + i, 2).value = d;
  });
  bodyBlock(st, AP.termsFirst, AP.termsLast, 1, 3, { 2: COUNT });
  for (let r = AP.termsFirst; r <= AP.termsLast; r++) { markInput(st, r, 1); markInput(st, r, 2); st.getCell(r, 2).numFmt = '0'; }
  note(st, AP.termsFirst, 3, 'Days are counted from the invoice date.');
  note(st, AP.termsFirst + AP_TERMS.length, 3, 'Blank rows are for your own terms.');

  const ASOF = `Settings!$B$${AP.asOf}`;
  const WIN = `Settings!$B$${AP.window}`;
  const TERMS = `Settings!$A$${AP.termsFirst}:$B$${AP.termsLast}`;

  // ---------------- Bills ----------------
  const b = wb.addWorksheet('Bills', { properties: { tabColor: { argb: GREEN } } });
  setup(b, {
    widths: [22, 14, 12, 15, 13, 13, 11, 13, 9, 10, 11, 14, 29, 17],
    freeze: [2, AP.head], landscape: true, titleRow: AP.head,
  });
  titleBlock(b, 1, 'Accounts Payable Register', 'Due dates, aging and a duplicate check on every bill', 14);
  label(b, 4, 1, 'As-of date');
  const asof = b.getCell(4, 2);
  asof.value = { formula: ASOF };
  asof.numFmt = DATE;
  asof.font = body({ bold: true });
  asof.fill = fill(MINT);
  asof.border = box;
  note(b, 4, 3, 'Set on the Settings sheet. Aging and status measure against it.');

  headerRow(b, AP.head, ['Vendor', 'Invoice no.', 'Invoice date', 'Terms', 'Amount', 'Paid',
    'Due date', 'Outstanding', 'Days overdue', 'Bucket', 'Status', 'Clean invoice no.',
    'Duplicate check', 'Statement']);
  const R = (c) => `$${c}$${AP.first}:$${c}$${AP.last}`;
  for (let r = AP.first; r <= AP.last; r++) {
    const i = r - AP.first;
    if (AP_BILLS[i]) AP_BILLS[i].forEach((v, c) => { b.getCell(r, c + 1).value = v; });
    b.getCell(r, 7).value = { formula: `IF(OR(C${r}="",D${r}=""),"",C${r}+VLOOKUP(D${r},${TERMS},2,FALSE))` };
    b.getCell(r, 8).value = { formula: `IF(E${r}="","",E${r}-N(F${r}))` };
    b.getCell(r, 9).value = { formula: `IF(OR(G${r}="",H${r}=""),"",IF(H${r}<=0,0,MAX(0,${ASOF}-G${r})))` };
    b.getCell(r, 10).value = {
      formula: `IF(I${r}="","",IF(H${r}<=0,"Paid",IF(I${r}=0,"Current",IF(I${r}<=30,"1-30",IF(I${r}<=60,"31-60",IF(I${r}<=90,"61-90","90+"))))))`,
    };
    b.getCell(r, 11).value = {
      formula: `IF(OR(A${r}="",G${r}=""),"",IF(H${r}<=0,"Paid",IF(I${r}>0,"Overdue",IF(G${r}-${ASOF}<=${WIN},"Due soon","Not due"))))`,
    };
    b.getCell(r, 12).value = {
      formula: `IF(B${r}="","",SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(UPPER(TRIM(B${r}))," ",""),"-",""),"/",""),"INV",""))`,
    };
    b.getCell(r, 13).value = {
      formula: `IF(OR(A${r}="",L${r}=""),"",IF(COUNTIFS(${R('A')},A${r},${R('L')},L${r})>1,"Same invoice no.",IF(COUNTIFS(${R('L')},L${r})>1,"Same no., other vendor",IF(COUNTIFS(${R('A')},A${r},${R('E')},E${r},${R('C')},">="&C${r}-30,${R('C')},"<="&C${r}+30)>1,"Same amount within 30 days",""))))`,
    };
    b.getCell(r, 14).value = {
      formula: `IF(OR(A${r}<>'Statement check'!$B$${AP.stVendor},H${r}<=0),"",IF(COUNTIFS('Statement check'!$D$${AP.stFirst}:$D$${AP.stLast},L${r})>0,"On statement","Not on statement"))`,
    };
  }
  bodyBlock(b, AP.first, AP.last, 1, 14, { 3: DATE, 5: USD2, 6: USD2, 7: DATE, 8: USD2, 9: COUNT });
  for (let r = AP.first; r <= AP.last; r++) {
    [1, 2, 3, 4, 5, 6].forEach((c) => markInput(b, r, c));
    b.getCell(r, 3).numFmt = DATE;
    [5, 6].forEach((c) => { b.getCell(r, c).numFmt = USD2; });
    [9, 10, 11].forEach((c) => { b.getCell(r, c).alignment = { horizontal: 'center' }; });
  }
  b.dataValidations.add(`D${AP.first}:D${AP.last}`, {
    type: 'list', allowBlank: true,
    formulae: [`=Settings!$A$${AP.termsFirst}:$A$${AP.termsLast}`],
    showErrorMessage: true, errorStyle: 'stop', errorTitle: 'Unknown terms',
    error: 'Pick terms from the list, or add them on the Settings sheet first.',
  });
  b.autoFilter = { from: { row: AP.head, column: 1 }, to: { row: AP.head, column: 14 } };
  b.addConditionalFormatting({
    ref: `M${AP.first}:M${AP.last}`,
    rules: [
      { type: 'expression', formulae: [`LEFT(M${AP.first},4)="Same"`], priority: 1,
        style: { fill: cfFill('FFF6DEDE'), font: { color: { argb: RED }, bold: true } } },
    ],
  });
  b.addConditionalFormatting({
    ref: `K${AP.first}:K${AP.last}`,
    rules: [
      { type: 'cellIs', operator: 'equal', formulae: ['"Overdue"'], priority: 2,
        style: { font: { color: { argb: RED }, bold: true } } },
      { type: 'cellIs', operator: 'equal', formulae: ['"Due soon"'], priority: 3,
        style: { font: { color: { argb: AMBER }, bold: true } } },
    ],
  });

  // ---------------- Aging ----------------
  const ag = wb.addWorksheet('Aging', { properties: { tabColor: { argb: GREEN_DK } } });
  setup(ag, { widths: [26, 13, 13, 13, 13, 13, 14, 2, 30], landscape: true });
  titleBlock(ag, 1, 'Accounts Payable Aging', 'Outstanding by vendor and days past due', 9);
  label(ag, 4, 1, 'As of');
  calc(ag, 4, 2, ASOF, DATE, { fillArgb: MINT, bold: true });

  const gHead = 6;
  const gFirst = 7;
  const gLast = 26;
  headerRow(ag, gHead, ['Vendor', ...AP_BUCKETS, 'Total']);
  for (let r = gFirst; r <= gLast; r++) {
    const v = AP_VENDORS[r - gFirst];
    if (v) ag.getCell(r, 1).value = v;
    AP_BUCKETS.forEach((bk, j) => {
      ag.getCell(r, 2 + j).value = {
        formula: `IF($A${r}="","",SUMIFS(Bills!${R('H')},Bills!${R('A')},$A${r},Bills!${R('J')},${col(2 + j)}$${gHead}))`,
      };
    });
    ag.getCell(r, 7).value = { formula: `IF($A${r}="","",SUM(B${r}:F${r}))` };
  }
  bodyBlock(ag, gFirst, gLast, 1, 7, { 2: USD2, 3: USD2, 4: USD2, 5: USD2, 6: USD2, 7: USD2 });
  for (let r = gFirst; r <= gLast; r++) markInput(ag, r, 1);
  const gTot = gLast + 1;
  ag.getCell(gTot, 1).value = 'Total';
  for (let c = 2; c <= 7; c++) ag.getCell(gTot, c).value = { formula: `SUM(${col(c)}${gFirst}:${col(c)}${gLast})` };
  totalRow(ag, gTot, 1, 7, { 2: USD2, 3: USD2, 4: USD2, 5: USD2, 6: USD2, 7: USD2 });
  ag.getCell(gTot + 1, 1).value = '% of total';
  for (let c = 2; c <= 7; c++) {
    calc(ag, gTot + 1, c, `IF($G$${gTot}=0,0,${col(c)}${gTot}/$G$${gTot})`, PCT);
  }
  ag.getCell(gTot + 1, 1).font = body();
  ag.getCell(gTot + 1, 1).border = box;
  note(ag, gFirst, 9, 'Vendor names must match the Bills sheet exactly.');
  note(ag, gFirst + 1, 9, 'Add a vendor in any blank row.');

  sectionHeading(ag, gTot + 3, 1, 'Check');
  label(ag, gTot + 4, 1, 'Outstanding on Bills sheet');
  calc(ag, gTot + 4, 7, `SUM(Bills!${R('H')})`, USD2);
  label(ag, gTot + 5, 1, 'Grid total against the bills');
  check(ag, gTot + 5, 7, `G${gTot}-G${gTot + 4}`);
  note(ag, gTot + 5, 9, 'Out by means a vendor is missing from the list.');

  // ---------------- Statement check ----------------
  const sc = wb.addWorksheet('Statement check', { properties: { tabColor: { argb: MINT_PALE } } });
  setup(sc, { widths: [16, 12, 14, 18, 14, 12, 13, 25, 2, 38, 15], landscape: true, titleRow: AP.stHead });
  titleBlock(sc, 1, 'Vendor Statement Check', 'Their statement against your register, one vendor at a time', 11);
  label(sc, AP.stVendor, 1, 'Vendor');
  label(sc, AP.stDate, 1, 'Statement date');
  label(sc, AP.stBal, 1, 'Closing balance');
  inputCell(sc, AP.stVendor, 2, 'Brightline Logistics');
  inputCell(sc, AP.stDate, 2, 46372, DATE);
  inputCell(sc, AP.stBal, 2, 4070.5, USD2);
  [AP.stVendor, AP.stDate, AP.stBal].forEach((r) => {
    const c = sc.getCell(r, 2);
    c.font = { name: BODY_FONT, size: 10, bold: true, color: { argb: INPUT } };
  });
  sc.dataValidations.add(`B${AP.stVendor}:B${AP.stVendor}`, {
    type: 'list', allowBlank: true, formulae: [`=Aging!$A$${gFirst}:$A$${gLast}`],
    showErrorMessage: false,
  });
  note(sc, AP.stVendor, 4, 'Pick from the vendor list on the Aging sheet.');
  note(sc, AP.stBal, 4, 'The balance printed on their statement.');

  headerRow(sc, AP.stHead, ['Invoice no.', 'Date', 'Amount', 'Clean invoice no.',
    'Your register', 'In your books', 'Difference', 'Result']);
  const SV = `$B$${AP.stVendor}`;
  for (let r = AP.stFirst; r <= AP.stLast; r++) {
    const i = r - AP.stFirst;
    if (AP_STATEMENT[i]) AP_STATEMENT[i].forEach((v, c) => { sc.getCell(r, c + 1).value = v; });
    sc.getCell(r, 4).value = {
      formula: `IF(A${r}="","",SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(UPPER(TRIM(A${r}))," ",""),"-",""),"/",""),"INV",""))`,
    };
    sc.getCell(r, 6).value = { formula: `IF(D${r}="","",IF(COUNTIFS(Bills!${R('A')},${SV},Bills!${R('L')},D${r})>0,"Yes","No"))` };
    sc.getCell(r, 5).value = { formula: `IF(F${r}<>"Yes","",SUMIFS(Bills!${R('H')},Bills!${R('A')},${SV},Bills!${R('L')},D${r}))` };
    sc.getCell(r, 7).value = { formula: `IF(F${r}<>"Yes","",C${r}-E${r})` };
    sc.getCell(r, 8).value = {
      formula: `IF(F${r}="","",IF(F${r}="No","Missing from your books",IF(ROUND(G${r},2)=0,"Matched",IF(ROUND(E${r},2)=0,"You show it paid","Amount differs"))))`,
    };
  }
  bodyBlock(sc, AP.stFirst, AP.stLast, 1, 8, { 2: DATE, 3: USD2, 5: USD2, 7: USD2 });
  for (let r = AP.stFirst; r <= AP.stLast; r++) {
    [1, 2, 3].forEach((c) => markInput(sc, r, c));
    sc.getCell(r, 2).numFmt = DATE;
    sc.getCell(r, 3).numFmt = USD2;
    [6, 8].forEach((c) => { sc.getCell(r, c).alignment = { horizontal: 'center' }; });
  }
  sc.addConditionalFormatting({
    ref: `H${AP.stFirst}:H${AP.stLast}`,
    rules: [
      { type: 'cellIs', operator: 'equal', formulae: ['"Matched"'], priority: 1,
        style: { font: { color: { argb: GREEN_DK }, bold: true } } },
      { type: 'cellIs', operator: 'notEqual', formulae: ['""'], priority: 2,
        style: { font: { color: { argb: RED }, bold: true } } },
    ],
  });

  // Reconciliation block to the right of the lines.
  const L = 10;
  const V = 11;
  const lines = `$C$${AP.stFirst}:$C$${AP.stLast}`;
  const res = `$H$${AP.stFirst}:$H$${AP.stLast}`;
  sectionHeading(sc, AP.stHead - 1, L, 'Reconciliation');
  headerRow(sc, AP.stHead, ['Item', 'Amount'], L);
  const recon = [
    ['Balance in your register', `SUMIFS(Bills!${R('H')},Bills!${R('A')},${SV})`],
    ['Add: on statement, missing from your books', `SUMIFS(${lines},${res},"Missing from your books")`],
    ['Add: differences on matched invoices', `SUM($G$${AP.stFirst}:$G$${AP.stLast})`],
    ['Less: open in your books, not on statement', `-SUMIFS(Bills!${R('H')},Bills!${R('N')},"Not on statement")`],
  ];
  recon.forEach(([t, f], i) => {
    const r = AP.stFirst + i;
    sc.getCell(r, L).value = t;
    sc.getCell(r, V).value = { formula: f };
  });
  bodyBlock(sc, AP.stFirst, AP.stFirst + recon.length - 1, L, V, { [V]: USD2 });
  const eR = AP.stFirst + recon.length;
  sc.getCell(eR, L).value = 'Balance per statement lines';
  sc.getCell(eR, V).value = { formula: `SUM(${col(V)}${AP.stFirst}:${col(V)}${eR - 1})` };
  totalRow(sc, eR, L, V, { [V]: USD2 });
  sc.getCell(eR + 1, L).value = 'Closing balance on the statement';
  calc(sc, eR + 1, V, `$B$${AP.stBal}`, USD2);
  sc.getCell(eR + 1, L).font = body();
  sc.getCell(eR + 1, L).border = box;
  label(sc, eR + 2, L, 'Lines against closing balance');
  check(sc, eR + 2, V, `${col(V)}${eR}-${col(V)}${eR + 1}`);
  await save(wb, 'accounts-payable-register.xlsx');
  setTheme('house');
}

// ---------------------------------------------------------------
// 9. Prepaid expense amortization schedule
// ---------------------------------------------------------------

/** Vendor, description, invoice, paid, amount, service start, months. */
const PP_ITEMS = [
  ['Harbor Mutual', 'General liability insurance', 'HM-40021', 46376, 14400.0, 46388, 12],
  ['Ledgerly', 'Accounting software, annual plan', 'LG-99812', 46320, 5988.0, 46327, 12],
  ['Keystone Facilities', 'Office rent, first quarter', 'RENT-Q1', 46384, 7500.0, 46388, 3],
  ['Brightline Service', 'Equipment maintenance contract', 'BS-3307', 46428, 1000.0, 46447, 7],
  ['Expo Center', 'Trade show booth, April', 'EX-1180', 46402, 3200.0, 46478, 1],
  ['Hostwell', 'Website hosting, two years', 'HW-5521', 46201, 360.0, 46204, 24],
];

const PP = { start: 5, head: 7, first: 8, last: 107, months: 12 };

async function prepaidSchedule() {
  setTheme('house');
  USD = USD2;
  const wb = new ExcelJS.Workbook();

  readMe(wb,
    'A schedule for costs you pay in advance: insurance, annual software, rent paid ahead, maintenance contracts. Each payment sits on the balance sheet as a prepaid asset and is expensed month by month over the period it covers. The schedule works out the monthly charge, spreads it across a 12-month window, and gives you the prepaid balance to agree to your ledger at every month end.',
    [
      '#Setting it up',
      'On the Settings sheet, enter the first month you want the schedule to show. Any date in that month works. The twelve month columns on the Schedule sheet start there.',
      '#Adding a prepayment',
      'On the Schedule sheet fill the blue columns: vendor, description, invoice, the date you paid, the amount, the first day of the service period and how many months it covers. The monthly charge, end date and every monthly figure calculate.',
      '#Rounding',
      'The monthly charge is rounded to the cent. Whatever rounding is left over goes into the last month, so each item expenses exactly its invoice amount and the balance reaches zero. A $1,000 contract over 7 months expenses $142.86 for six months and $142.84 in the last.',
      '#Items that started before the window',
      'If a service period began before the first month shown, the Before column holds what was expensed in those earlier months. The item still shows its correct monthly charge inside the window and its correct balance at the end.',
      '#Agreeing to the ledger',
      'The Summary sheet shows, for each month, the expense to post and the prepaid balance at month end. Type your general ledger balance beside each month: the difference column should be zero. A difference usually means a prepayment was coded straight to expense, or an amortization entry was missed.',
      '#Paid after the service starts',
      'The balance counts an item from the date you paid it. If you pay in arrears, after the service has begun, the months before payment are really an accrual rather than a prepayment, and the balance for those months goes negative. Use the Accrued expenses template for those.',
    ]);

  // ---------------- Settings ----------------
  const st = wb.addWorksheet('Settings', { properties: { tabColor: { argb: MUTED } } });
  setup(st, { widths: [30, 16, 50] });
  titleBlock(st, 1, 'Settings', 'Entered once, used across the schedule', 3);
  headerRow(st, 4, ['Setting', 'Value', 'What it does']);
  label(st, PP.start, 1, 'First month of the schedule');
  st.getCell(PP.start, 2).value = 46388;
  st.getCell(PP.start, 3).value = 'Any date in that month. The twelve month columns start here.';
  bodyBlock(st, PP.start, PP.start, 1, 3);
  markInput(st, PP.start, 2);
  st.getCell(PP.start, 2).numFmt = 'mmm-yy';
  st.getCell(PP.start, 2).alignment = { horizontal: 'right' };
  st.getCell(PP.start, 3).font = { name: BODY_FONT, size: 9, italic: true, color: { argb: MUTED } };

  // ---------------- Schedule ----------------
  const ws = wb.addWorksheet('Schedule', { properties: { tabColor: { argb: GREEN } } });
  const mFirst = 11; // column K
  const mLast = mFirst + PP.months - 1; // column V
  const cIn = mLast + 1; // W: expensed in window
  const cBal = mLast + 2; // X: balance at end of window
  setup(ws, {
    widths: [20, 30, 11, 11, 12, 11, 8, 11, 11, 12, ...Array(PP.months).fill(12), 12, 12],
    freeze: [2, PP.head], landscape: true, titleRow: PP.head,
  });
  titleBlock(ws, 1, 'Prepaid Expense Schedule', 'Monthly amortization over a 12-month window', cBal);
  label(ws, 4, 1, 'Window');
  const w1 = ws.getCell(4, 2);
  w1.value = { formula: `EOMONTH(Settings!$B$${PP.start},0)` };
  w1.numFmt = 'mmm-yy';
  w1.font = body({ bold: true });
  w1.fill = fill(MINT);
  w1.border = box;
  w1.alignment = { horizontal: 'center' };
  note(ws, 4, 3, 'Months run from the first month set on the Settings sheet. Month columns show month-end dates.');

  headerRow(ws, PP.head, ['Vendor', 'Description', 'Invoice', 'Paid date', 'Amount', 'Service start',
    'Months', 'Monthly charge', 'Service end', 'Before window']);
  for (let m = 0; m < PP.months; m++) {
    const c = ws.getCell(PP.head, mFirst + m);
    c.value = { formula: m === 0 ? `EOMONTH(Settings!$B$${PP.start},0)` : `EOMONTH(${col(mFirst + m - 1)}${PP.head},1)` };
    c.numFmt = 'mmm-yy';
    c.font = head();
    c.fill = fill(GREEN);
    c.border = box;
    c.alignment = { horizontal: 'center', vertical: 'middle' };
  }
  [['In window', cIn], ['Balance at end', cBal]].forEach(([t, c]) => {
    const cell = ws.getCell(PP.head, c);
    cell.value = t;
    cell.font = head();
    cell.fill = fill(GREEN);
    cell.border = box;
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  });

  const W1 = `$${col(mFirst)}$${PP.head}`;
  for (let r = PP.first; r <= PP.last; r++) {
    const i = r - PP.first;
    if (PP_ITEMS[i]) PP_ITEMS[i].forEach((v, c) => { ws.getCell(r, c + 1).value = v; });
    ws.getCell(r, 8).value = { formula: `IF(OR(E${r}="",G${r}=""),"",ROUND(E${r}/G${r},2))` };
    ws.getCell(r, 9).value = { formula: `IF(OR(F${r}="",G${r}=""),"",EOMONTH(F${r},G${r}-1))` };
    const nb = `MAX(0,MIN(G${r},(YEAR(${W1})-YEAR(F${r}))*12+MONTH(${W1})-MONTH(F${r})))`;
    ws.getCell(r, 10).value = { formula: `IF(H${r}="","",IF(${nb}=G${r},E${r},H${r}*${nb}))` };
    for (let m = 0; m < PP.months; m++) {
      const hc = `${col(mFirst + m)}$${PP.head}`;
      ws.getCell(r, mFirst + m).value = {
        formula: `IF($H${r}="","",IF(OR(${hc}<EOMONTH($F${r},0),${hc}>$I${r}),0,IF(${hc}=$I${r},$E${r}-$H${r}*($G${r}-1),$H${r})))`,
      };
    }
    ws.getCell(r, cIn).value = { formula: `IF(H${r}="","",SUM(${col(mFirst)}${r}:${col(mLast)}${r}))` };
    ws.getCell(r, cBal).value = { formula: `IF(H${r}="","",E${r}-J${r}-${col(cIn)}${r})` };
  }
  const fmts = { 4: DATE, 5: USD2, 6: DATE, 7: '0', 8: USD2, 9: DATE, 10: USD2 };
  for (let c = mFirst; c <= cBal; c++) fmts[c] = USD2;
  bodyBlock(ws, PP.first, PP.last, 1, cBal, fmts);
  for (let r = PP.first; r <= PP.last; r++) {
    [1, 2, 3, 4, 5, 6, 7].forEach((c) => markInput(ws, r, c));
    ws.getCell(r, 4).numFmt = DATE;
    ws.getCell(r, 5).numFmt = USD2;
    ws.getCell(r, 6).numFmt = DATE;
    ws.getCell(r, 7).numFmt = '0';
    ws.getCell(r, 7).alignment = { horizontal: 'center' };
  }
  ws.dataValidations.add(`G${PP.first}:G${PP.last}`, {
    type: 'whole', operator: 'between', allowBlank: true, formulae: [1, 120],
    showErrorMessage: true, errorStyle: 'stop', errorTitle: 'Months',
    error: 'Enter the number of months the payment covers, from 1 to 120.',
  });
  const tot = PP.last + 1;
  ws.getCell(tot, 1).value = 'Total';
  [5, 10, ...Array.from({ length: PP.months + 2 }, (_, k) => mFirst + k)].forEach((c) => {
    ws.getCell(tot, c).value = { formula: `SUM(${col(c)}${PP.first}:${col(c)}${PP.last})` };
  });
  const tf = { 5: USD2, 10: USD2 };
  for (let c = mFirst; c <= cBal; c++) tf[c] = USD2;
  totalRow(ws, tot, 1, cBal, tf);

  // ---------------- Summary ----------------
  const sm = wb.addWorksheet('Summary', { properties: { tabColor: { argb: MINT_PALE } } });
  setup(sm, { widths: [12, 17, 16, 16, 14, 2, 44] });
  titleBlock(sm, 1, 'Prepaid Summary', 'Expense to post and balance to agree each month', 7);
  sectionHeading(sm, 4, 1, 'By month');
  headerRow(sm, 5, ['Month', 'Expense to post', 'Prepaid balance', 'Ledger balance', 'Difference']);
  const S = (c) => `Schedule!$${c}$${PP.first}:$${c}$${PP.last}`;
  for (let m = 0; m < PP.months; m++) {
    const r = 6 + m;
    const mc = col(mFirst + m);
    sm.getCell(r, 1).value = { formula: `Schedule!${mc}$${PP.head}` };
    sm.getCell(r, 2).value = { formula: `SUM(Schedule!${mc}$${PP.first}:${mc}$${PP.last})` };
    sm.getCell(r, 3).value = {
      formula: `SUMIFS(${S('E')},${S('D')},"<="&A${r})-SUM(${S('J')})-SUM(Schedule!$${col(mFirst)}$${PP.first}:${mc}$${PP.last})`,
    };
    sm.getCell(r, 5).value = { formula: `IF(D${r}="","",C${r}-D${r})` };
  }
  bodyBlock(sm, 6, 6 + PP.months - 1, 1, 5, { 1: 'mmm-yy', 2: USD2, 3: USD2, 4: USD2, 5: USD2 });
  for (let m = 0; m < PP.months; m++) {
    markInput(sm, 6 + m, 4);
    sm.getCell(6 + m, 4).numFmt = USD2;
    sm.getCell(6 + m, 1).alignment = { horizontal: 'center' };
  }
  const sTot = 6 + PP.months;
  sm.getCell(sTot, 1).value = 'Total';
  sm.getCell(sTot, 2).value = { formula: `SUM(B6:B${sTot - 1})` };
  totalRow(sm, sTot, 1, 5, { 2: USD2 });
  note(sm, 6, 7, 'Type your general ledger prepaid balance in column D.');
  note(sm, 7, 7, 'Difference should be zero every month.');

  sectionHeading(sm, sTot + 2, 1, 'Check');
  label(sm, sTot + 3, 1, 'Expense on Schedule');
  calc(sm, sTot + 3, 3, `Schedule!${col(cIn)}${tot}`, USD2);
  label(sm, sTot + 4, 1, 'Summary against Schedule');
  check(sm, sTot + 4, 3, `B${sTot}-C${sTot + 3}`);

  await save(wb, 'prepaid-expense-schedule.xlsx');
  setTheme('house');
}

// ---------------------------------------------------------------
// 10. Accrued expenses schedule
// ---------------------------------------------------------------

const AC_ACCOUNTS = [
  ['6100', 'Utilities'], ['6200', 'Professional fees'], ['6300', 'Freight and delivery'],
  ['6400', 'Repairs and maintenance'], ['6500', 'Contract labor'], ['6600', 'Rent'],
  ['6700', 'Telephone and internet'], ['6800', 'Travel'],
];

const AC_BASIS = ['Estimate', 'Prior invoice', 'Contract', 'Timesheet', 'Goods received, not invoiced'];

/** Period end, vendor, description, account, basis, accrued, invoice amount, invoice no. */
const AC_LOG = [
  [46418, 'Metro Power & Light', 'Electricity, January', '6100', 'Estimate', 1850.0, 1912.4, '7730-0127'],
  [46418, 'Carter & Wells CPA', 'Bookkeeping support, January', '6200', 'Contract', 2400.0, 2400.0, 'CW-1104'],
  [46418, 'Brightline Logistics', 'Freight on January shipments', '6300', 'Goods received, not invoiced', 3150.0, 3980.0, 'BL-88602'],
  [46418, 'Cedar Facilities', 'HVAC repair, January 24', '6400', 'Estimate', 600.0, 545.0, 'CF-2290'],
  [46418, 'Quickstaff', 'Temp labor, week ending January 29', '6500', 'Timesheet', 1680.0, 1680.0, 'QS-7781'],
  [46446, 'Metro Power & Light', 'Electricity, February', '6100', 'Prior invoice', 1900.0, null, null],
  [46446, 'Carter & Wells CPA', 'Bookkeeping support, February', '6200', 'Contract', 2400.0, null, null],
  [46446, 'Brightline Logistics', 'Freight on February shipments', '6300', 'Goods received, not invoiced', 3600.0, null, null],
  [46446, 'Quickstaff', 'Temp labor, week ending February 26', '6500', 'Timesheet', 1260.0, null, null],
  [46446, 'Telnet', 'Internet and phones, February', '6700', 'Prior invoice', 289.0, 289.0, 'TN-55120'],
];

const AC = {
  month: 5, tolPct: 6, tolAmt: 7, liab: 8, liabName: 9,
  accHead: 12, accFirst: 13, accLast: 32,
  head: 6, first: 7, last: 306,
};

async function accrualsSchedule() {
  setTheme('house');
  USD = USD2;
  const wb = new ExcelJS.Workbook();

  readMe(wb,
    'A schedule for expenses you have incurred but not yet been billed for at month end: the electricity you have used, the freight on goods already received, the contractor hours already worked. It builds the month-end accrual journal, the reversal for the first day of the next month, and a record of how close each estimate came to the invoice that followed.',
    [
      '#Setting it up once',
      'On the Settings sheet, enter the accrual month, your accrued expenses liability account and your expense accounts. The variance tolerance decides which estimates are flagged for review once the real invoice arrives.',
      '#Each month end',
      'On the Accruals sheet, add one row per cost: the period end, vendor, description, expense account, the basis for the amount, and the amount you are accruing. Basis matters. An auditor will ask how each figure was arrived at, and Timesheet or Goods received, not invoiced is a far better answer than Estimate.',
      '#The journal',
      'The Journal sheet totals the accruals for the month set on Settings by expense account and credits the liability. Underneath is the reversal, dated the first day of the next month, so that when the invoice is posted in the normal way the expense is not counted twice. Debits must equal credits, and the check cell says so.',
      '#When the invoice arrives',
      'Go back to the row and enter the invoice amount and number. The variance against your accrual calculates, and the status changes from Awaiting invoice to Settled, or to Review estimate if the difference is outside both tolerances. A pattern of reviews against one vendor means the basis for that accrual needs changing.',
      '#Accuracy over time',
      'The Summary sheet shows each of the last twelve months: what was accrued, what has been invoiced against it, how many accruals are still waiting for an invoice, and the net variance. Accruals still open several months later deserve a look. The invoice may have been posted without reference to the accrual, or the cost may never come.',
    ]);

  // ---------------- Settings ----------------
  const st = wb.addWorksheet('Settings', { properties: { tabColor: { argb: MUTED } } });
  setup(st, { widths: [30, 26, 64] });
  titleBlock(st, 1, 'Settings', 'Entered once, used on every accrual', 3);
  headerRow(st, 4, ['Setting', 'Value', 'What it does']);
  const rows = [
    [AC.month, 'Accrual month', 46446, 'mmm-yy', 'Any date in the month. The Journal sheet builds the entry for this month.'],
    [AC.tolPct, 'Variance tolerance (%)', 0.1, '0%', 'Flag a settled accrual only if it is out by more than this percentage'],
    [AC.tolAmt, 'Variance tolerance (amount)', 250, USD2, 'and also by more than this amount, so small items stay quiet.'],
    [AC.liab, 'Accrued liability account', '2100', '@', 'The balance sheet account credited by the accrual.'],
    [AC.liabName, 'Liability account name', 'Accrued expenses', '@', 'Shown on the journal.'],
  ];
  rows.forEach(([r, l, v, f, n]) => {
    label(st, r, 1, l);
    st.getCell(r, 2).value = v;
    st.getCell(r, 3).value = n;
  });
  bodyBlock(st, AC.month, AC.liabName, 1, 3);
  rows.forEach(([r, , , f]) => {
    markInput(st, r, 2);
    st.getCell(r, 2).numFmt = f;
    st.getCell(r, 2).alignment = { horizontal: 'right' };
    st.getCell(r, 3).font = { name: BODY_FONT, size: 9, italic: true, color: { argb: MUTED } };
  });

  sectionHeading(st, AC.accHead - 1, 1, 'Expense accounts');
  headerRow(st, AC.accHead, ['Account', 'Name', 'Notes']);
  AC_ACCOUNTS.forEach(([a, n], i) => {
    st.getCell(AC.accFirst + i, 1).value = a;
    st.getCell(AC.accFirst + i, 2).value = n;
  });
  bodyBlock(st, AC.accFirst, AC.accLast, 1, 3);
  for (let r = AC.accFirst; r <= AC.accLast; r++) {
    markInput(st, r, 1); markInput(st, r, 2);
    st.getCell(r, 1).numFmt = '@';
    st.getCell(r, 1).alignment = { horizontal: 'left' };
  }
  note(st, AC.accFirst, 3, 'Use the account codes from your own chart of accounts.');
  note(st, AC.accFirst + 1, 3, 'Blank rows are for more accounts.');
  sectionHeading(st, AC.accLast + 2, 1, 'Basis options');
  AC_BASIS.forEach((bs, i) => { st.getCell(AC.accLast + 3 + i, 1).value = bs; });
  bodyBlock(st, AC.accLast + 3, AC.accLast + 2 + AC_BASIS.length, 1, 1);
  for (let i = 0; i < AC_BASIS.length; i++) markInput(st, AC.accLast + 3 + i, 1);

  const MON = `Settings!$B$${AC.month}`;
  const TP = `Settings!$B$${AC.tolPct}`;
  const TA = `Settings!$B$${AC.tolAmt}`;

  // ---------------- Accruals ----------------
  const ws = wb.addWorksheet('Accruals', { properties: { tabColor: { argb: GREEN } } });
  setup(ws, {
    widths: [12, 22, 32, 10, 26, 13, 13, 13, 13, 11, 17],
    freeze: [2, AC.head], landscape: true, titleRow: AC.head,
  });
  titleBlock(ws, 1, 'Accrued Expenses', 'One row per cost incurred but not yet invoiced at month end', 11);
  note(ws, 4, 1, 'Fill the blue columns at month end. Add the invoice amount and number when the bill arrives.');
  headerRow(ws, AC.head, ['Period end', 'Vendor', 'Description', 'Account', 'Basis', 'Accrued',
    'Invoice amount', 'Invoice no.', 'Variance', 'Variance %', 'Status']);
  for (let r = AC.first; r <= AC.last; r++) {
    const i = r - AC.first;
    if (AC_LOG[i]) AC_LOG[i].forEach((v, c) => { if (v !== null) ws.getCell(r, c + 1).value = v; });
    ws.getCell(r, 9).value = { formula: `IF(OR(F${r}="",G${r}=""),"",G${r}-F${r})` };
    ws.getCell(r, 10).value = { formula: `IF(OR(I${r}="",N(F${r})=0),"",I${r}/F${r})` };
    ws.getCell(r, 11).value = {
      formula: `IF(B${r}="","",IF(G${r}="","Awaiting invoice",IF(AND(ABS(I${r})>${TA},ABS(J${r})>${TP}),"Review estimate","Settled")))`,
    };
  }
  bodyBlock(ws, AC.first, AC.last, 1, 11, { 1: DATE, 6: USD2, 7: USD2, 9: USD2, 10: PCT });
  for (let r = AC.first; r <= AC.last; r++) {
    [1, 2, 3, 4, 5, 6, 7, 8].forEach((c) => markInput(ws, r, c));
    ws.getCell(r, 1).numFmt = DATE;
    ws.getCell(r, 4).numFmt = '@';
    ws.getCell(r, 4).alignment = { horizontal: 'center' };
    [6, 7].forEach((c) => { ws.getCell(r, c).numFmt = USD2; });
    [10, 11].forEach((c) => { ws.getCell(r, c).alignment = { horizontal: 'center' }; });
  }
  ws.dataValidations.add(`D${AC.first}:D${AC.last}`, {
    type: 'list', allowBlank: true, formulae: [`=Settings!$A$${AC.accFirst}:$A$${AC.accLast}`],
    showErrorMessage: true, errorStyle: 'stop', errorTitle: 'Unknown account',
    error: 'Pick an account from the list, or add it on the Settings sheet first.',
  });
  ws.dataValidations.add(`E${AC.first}:E${AC.last}`, {
    type: 'list', allowBlank: true,
    formulae: [`=Settings!$A$${AC.accLast + 3}:$A$${AC.accLast + 2 + AC_BASIS.length}`],
    showErrorMessage: false,
  });
  ws.autoFilter = { from: { row: AC.head, column: 1 }, to: { row: AC.head, column: 11 } };
  ws.addConditionalFormatting({
    ref: `K${AC.first}:K${AC.last}`,
    rules: [
      { type: 'cellIs', operator: 'equal', formulae: ['"Review estimate"'], priority: 1,
        style: { fill: cfFill('FFF6DEDE'), font: { color: { argb: RED }, bold: true } } },
      { type: 'cellIs', operator: 'equal', formulae: ['"Awaiting invoice"'], priority: 2,
        style: { font: { color: { argb: AMBER }, bold: true } } },
      { type: 'cellIs', operator: 'equal', formulae: ['"Settled"'], priority: 3,
        style: { font: { color: { argb: GREEN_DK }, bold: true } } },
    ],
  });

  // ---------------- Journal ----------------
  const A = (c) => `Accruals!$${c}$${AC.first}:$${c}$${AC.last}`;
  const inMonth = (m) => `${A('A')},">="&EOMONTH(${m},-1)+1,${A('A')},"<="&EOMONTH(${m},0)`;
  const jn = wb.addWorksheet('Journal', { properties: { tabColor: { argb: GREEN_DK } } });
  setup(jn, { widths: [12, 11, 28, 14, 14, 2, 40] });
  titleBlock(jn, 1, 'Accrual Journal', 'Month-end entry and its reversal', 7);
  label(jn, 4, 1, 'Month');
  calc(jn, 4, 2, `EOMONTH(${MON},0)`, 'mmm-yy', { fillArgb: MINT, bold: true, align: 'center' });
  note(jn, 4, 3, 'Change the month on the Settings sheet.');

  const block = (top, title, dateF, reverse) => {
    sectionHeading(jn, top, 1, title);
    headerRow(jn, top + 1, ['Date', 'Account', 'Name', 'Debit', 'Credit']);
    const first = top + 2;
    const n = AC.accLast - AC.accFirst + 1;
    for (let i = 0; i < n; i++) {
      const r = first + i;
      const sr = AC.accFirst + i;
      const amt = `IF(Settings!$A$${sr}="",0,SUMIFS(${A('F')},${inMonth('$B$4')},${A('D')},Settings!$A$${sr}))`;
      jn.getCell(r, 1).value = { formula: `IF(${amt}=0,"",${dateF})` };
      jn.getCell(r, 2).value = { formula: `IF(${amt}=0,"",Settings!$A$${sr})` };
      jn.getCell(r, 3).value = { formula: `IF(${amt}=0,"",Settings!$B$${sr})` };
      jn.getCell(r, reverse ? 5 : 4).value = { formula: `IF(${amt}=0,"",${amt})` };
    }
    const lr = first + n;
    jn.getCell(lr, 1).value = { formula: dateF };
    jn.getCell(lr, 2).value = { formula: `Settings!$B$${AC.liab}` };
    jn.getCell(lr, 3).value = { formula: `Settings!$B$${AC.liabName}` };
    jn.getCell(lr, reverse ? 4 : 5).value = { formula: `SUM(${reverse ? 'E' : 'D'}${first}:${reverse ? 'E' : 'D'}${lr - 1})` };
    bodyBlock(jn, first, lr, 1, 5, { 1: DATE, 4: USD2, 5: USD2 });
    for (let r = first; r <= lr; r++) jn.getCell(r, 2).alignment = { horizontal: 'center' };
    const tr = lr + 1;
    jn.getCell(tr, 3).value = 'Total';
    jn.getCell(tr, 4).value = { formula: `SUM(D${first}:D${lr})` };
    jn.getCell(tr, 5).value = { formula: `SUM(E${first}:E${lr})` };
    totalRow(jn, tr, 1, 5, { 4: USD2, 5: USD2 });
    label(jn, tr + 1, 3, 'Debits against credits');
    jn.getCell(tr + 1, 3).alignment = { horizontal: 'right' };
    check(jn, tr + 1, 4, `D${tr}-E${tr}`);
    return tr + 1;
  };
  const end1 = block(6, 'Accrual at month end', '$B$4', false);
  note(jn, 8, 7, 'Debit each expense account, credit the liability.');
  const end2 = block(end1 + 2, 'Reversal on the first day of next month', '$B$4+1', true);
  note(jn, end1 + 4, 7, 'Reverses the accrual so the invoice is not counted twice.');

  // ---------------- Summary ----------------
  const sm = wb.addWorksheet('Summary', { properties: { tabColor: { argb: MINT_PALE } } });
  setup(sm, { widths: [12, 14, 14, 12, 14, 14, 2, 40] });
  titleBlock(sm, 1, 'Accruals Summary', 'Twelve months to the accrual month', 8);
  headerRow(sm, 5, ['Month', 'Accrued', 'Invoiced', 'Awaiting invoice', 'Net variance', 'Accuracy']);
  for (let m = 0; m < 12; m++) {
    const r = 6 + m;
    sm.getCell(r, 1).value = { formula: `EOMONTH(${MON},${m - 11})` };
    sm.getCell(r, 2).value = { formula: `SUMIFS(${A('F')},${inMonth(`A${r}`)})` };
    sm.getCell(r, 3).value = { formula: `SUMIFS(${A('G')},${inMonth(`A${r}`)})` };
    sm.getCell(r, 4).value = { formula: `COUNTIFS(${inMonth(`A${r}`)},${A('K')},"Awaiting invoice")` };
    sm.getCell(r, 5).value = { formula: `SUMIFS(${A('I')},${inMonth(`A${r}`)})` };
    sm.getCell(r, 6).value = {
      formula: `IFERROR(1-ABS(E${r})/SUMIFS(${A('F')},${inMonth(`A${r}`)},${A('G')},"<>"),"")`,
    };
  }
  bodyBlock(sm, 6, 17, 1, 6, { 1: 'mmm-yy', 2: USD2, 3: USD2, 4: COUNT, 5: USD2, 6: PCT });
  for (let r = 6; r <= 17; r++) [1, 4, 6].forEach((c) => { sm.getCell(r, c).alignment = { horizontal: 'center' }; });
  sm.getCell(18, 1).value = 'Total';
  [2, 3, 4, 5].forEach((c) => { sm.getCell(18, c).value = { formula: `SUM(${col(c)}6:${col(c)}17)` }; });
  totalRow(sm, 18, 1, 6, { 2: USD2, 3: USD2, 4: COUNT, 5: USD2 });
  note(sm, 6, 8, 'Accuracy compares settled accruals with their invoices.');
  note(sm, 7, 8, '100% means the estimates matched the invoices exactly.');

  sectionHeading(sm, 20, 1, 'Check');
  label(sm, 21, 1, 'Accrued this month on the Journal');
  calc(sm, 21, 5, `Journal!D${end1 - 1}`, USD2);
  label(sm, 22, 1, 'Summary against the Journal');
  check(sm, 22, 5, `B17-E21`);

  await save(wb, 'accrued-expenses-schedule.xlsx');
  setTheme('house');
}

// ---------------------------------------------------------------
// 11. Audit sample selector: key items plus a repeatable random sample
// ---------------------------------------------------------------

const AS = {
  size: 5, threshold: 6, seed: 7, name: 8,
  head: 6, first: 7, last: 2006,
  keyMax: 50, randMax: 100,
};

/** A deterministic population so the sample in the file matches the article. */
function samplePopulation() {
  const vendors = ['Northaero Supplies', 'Brightline Logistics', 'Cedar Office Supply', 'Metro Power & Light',
    'Delta Castings', 'Keystone Facilities', 'Quickstaff', 'Harbor Mutual', 'Telnet', 'Westmoor Fabrication'];
  const rows = [];
  let x = 12345;
  const rnd = () => { x = (x * 1103515245 + 12345) % 2147483648; return x / 2147483648; };
  for (let i = 0; i < 240; i++) {
    const v = vendors[Math.floor(rnd() * vendors.length)];
    const big = rnd() < 0.04;
    const amt = Math.round((big ? 10000 + rnd() * 25000 : 40 + rnd() * 6000) * 100) / 100;
    rows.push([`PV-${String(30001 + i)}`, 46023 + Math.floor(i * 0.75), `Payment to ${v}`, amt]);
  }
  return rows;
}

async function auditSample() {
  setTheme('house');
  USD = USD2;
  const wb = new ExcelJS.Workbook();
  const POP = samplePopulation();

  readMe(wb,
    'Selects an audit sample from any list of transactions: payments, invoices, journal entries, expense claims. Every item at or above a threshold you set is selected as a key item and tested in full. From everything below it, the workbook draws a random sample of the size you choose. The selection is random but repeatable: the same seed always gives the same sample, so a reviewer can reproduce it.',
    [
      '#Setting it up',
      'On the Settings sheet enter the sample size, the key item threshold and a seed. The seed is any whole number. Write it in your working papers, because it is what makes the sample reproducible.',
      '#Loading the population',
      'Paste the population into the blue columns of the Population sheet: reference, date, description and amount, one transaction per row, up to 2,000 rows. Check the population total against the ledger before you select anything. A sample drawn from an incomplete list tells you nothing about the items that were left out.',
      '#How the selection works',
      'Each item below the threshold gets a random number calculated from its position and the seed. Items are ranked by that number, and the lowest ranks up to the sample size are selected. Excel\'s RAND function would recalculate every time the file changed, and the sample would move after you had started testing. This formula does not change unless the seed, the threshold or the list changes.',
      '#Testing',
      'The Key items and Random sample sheets list the selected transactions. Record the attribute tested, the result and whether it is an exception. The Summary sheet shows population coverage and counts the exceptions.',
      '#Sample size',
      'This workbook selects a sample. It does not decide how large the sample should be. Size depends on your risk assessment and your firm\'s methodology, so set it from those.',
    ]);

  // ---------------- Settings ----------------
  const st = wb.addWorksheet('Settings', { properties: { tabColor: { argb: MUTED } } });
  setup(st, { widths: [30, 32, 52] });
  titleBlock(st, 1, 'Settings', 'Record these in your working papers', 3);
  headerRow(st, 4, ['Setting', 'Value', 'What it does']);
  const rows = [
    [AS.size, 'Random sample size', 25, '0', `Items drawn from below the threshold, 1 to ${AS.randMax}.`],
    [AS.threshold, 'Key item threshold', 10000, USD2, 'Items at or above this amount are all selected.'],
    [AS.seed, 'Seed', 2027, '0', 'Any whole number. The same seed always gives the same sample.'],
    [AS.name, 'Population', 'Vendor payments, Jan to Jun 2026', '@', 'A description for the working papers.'],
  ];
  rows.forEach(([r, l, v, f, n]) => { label(st, r, 1, l); st.getCell(r, 2).value = v; st.getCell(r, 3).value = n; });
  bodyBlock(st, AS.size, AS.name, 1, 3);
  rows.forEach(([r, , , f]) => {
    markInput(st, r, 2);
    st.getCell(r, 2).numFmt = f;
    st.getCell(r, 2).alignment = { horizontal: r === AS.name ? 'left' : 'right' };
    st.getCell(r, 3).font = { name: BODY_FONT, size: 9, italic: true, color: { argb: MUTED } };
  });
  st.dataValidations.add(`B${AS.size}:B${AS.size}`, {
    type: 'whole', operator: 'between', allowBlank: false, formulae: [1, AS.randMax],
    showErrorMessage: true, errorStyle: 'stop', errorTitle: 'Sample size',
    error: `Enter a whole number from 1 to ${AS.randMax}.`,
  });
  st.dataValidations.add(`B${AS.seed}:B${AS.seed}`, {
    type: 'whole', operator: 'between', allowBlank: false, formulae: [1, 999999],
    showErrorMessage: true, errorStyle: 'stop', errorTitle: 'Seed',
    error: 'Enter a whole number from 1 to 999,999.',
  });
  const SIZE = `Settings!$B$${AS.size}`;
  const THR = `Settings!$B$${AS.threshold}`;
  const SEED = `Settings!$B$${AS.seed}`;

  // ---------------- Population ----------------
  const pw = wb.addWorksheet('Population', { properties: { tabColor: { argb: GREEN } } });
  setup(pw, { widths: [13, 11, 32, 14, 9, 10, 10, 12, 10, 13], freeze: [1, AS.head], titleRow: AS.head });
  titleBlock(pw, 1, 'Population', 'Paste one transaction per row in the blue columns', 10);
  label(pw, 4, 1, 'Items');
  calc(pw, 4, 2, `COUNTA($A$${AS.first}:$A$${AS.last})`, COUNT, { fillArgb: MINT, bold: true });
  label(pw, 4, 3, 'Total amount');
  pw.getCell(4, 3).alignment = { horizontal: 'right' };
  calc(pw, 4, 4, `SUM($D$${AS.first}:$D$${AS.last})`, USD2, { fillArgb: MINT, bold: true });
  note(pw, 4, 5, 'Agree this total to the ledger first.');
  headerRow(pw, AS.head, ['Reference', 'Date', 'Description', 'Amount', 'Item no.', 'Key item',
    'Key no.', 'Random no.', 'Rank', 'Selected']);
  const P = (c) => `$${c}$${AS.first}:$${c}$${AS.last}`;
  for (let r = AS.first; r <= AS.last; r++) {
    const i = r - AS.first;
    if (POP[i]) POP[i].forEach((v, c) => { pw.getCell(r, c + 1).value = v; });
    pw.getCell(r, 5).value = { formula: `IF(A${r}="","",COUNTA($A$${AS.first}:A${r}))` };
    pw.getCell(r, 6).value = { formula: `IF(A${r}="","",IF(ABS(D${r})>=${THR},"Yes","No"))` };
    pw.getCell(r, 7).value = { formula: `IF(F${r}<>"Yes","",COUNTIF($F$${AS.first}:F${r},"Yes"))` };
    pw.getCell(r, 8).value = { formula: `IF(F${r}<>"No","",MOD(SIN(E${r}*12.9898+${SEED}*78.233)*43758.5453,1))` };
    pw.getCell(r, 9).value = { formula: `IF(H${r}="","",COUNTIF(${P('H')},"<"&H${r})+1)` };
    pw.getCell(r, 10).value = { formula: `IF(A${r}="","",IF(F${r}="Yes","Key item",IF(I${r}<=${SIZE},"Random","")))` };
  }
  bodyBlock(pw, AS.first, AS.last, 1, 10, { 2: DATE, 4: USD2, 5: COUNT, 7: COUNT, 8: '0.0000', 9: COUNT });
  for (let r = AS.first; r <= AS.last; r++) {
    [1, 2, 3, 4].forEach((c) => markInput(pw, r, c));
    pw.getCell(r, 2).numFmt = DATE;
    pw.getCell(r, 4).numFmt = USD2;
    [5, 6, 7, 8, 9, 10].forEach((c) => { pw.getCell(r, c).alignment = { horizontal: 'center' }; });
  }
  pw.autoFilter = { from: { row: AS.head, column: 1 }, to: { row: AS.head, column: 10 } };
  pw.addConditionalFormatting({
    ref: `J${AS.first}:J${AS.last}`,
    rules: [
      { type: 'cellIs', operator: 'equal', formulae: ['"Key item"'], priority: 1,
        style: { fill: cfFill(MINT), font: { color: { argb: GREEN_DK }, bold: true } } },
      { type: 'cellIs', operator: 'equal', formulae: ['"Random"'], priority: 2,
        style: { font: { color: { argb: GREEN_DK }, bold: true } } },
    ],
  });

  // ---------------- Selection sheets ----------------
  const pick = (title, sheet, subtitle, n, matchCol, guard, tab) => {
    const ws = wb.addWorksheet(sheet, { properties: { tabColor: { argb: tab } } });
    setup(ws, { widths: [6, 13, 11, 30, 14, 24, 12, 11], freeze: [0, 4], landscape: true, titleRow: 4 });
    titleBlock(ws, 1, title, subtitle, 8);
    headerRow(ws, 4, ['No.', 'Reference', 'Date', 'Description', 'Amount', 'Attribute tested', 'Result', 'Exception']);
    for (let k = 1; k <= n; k++) {
      const r = 4 + k;
      const pos = `MATCH(${k},Population!${P(matchCol)},0)`;
      const g = guard(k);
      ws.getCell(r, 1).value = { formula: `IF(${g},${k},"")` };
      [['A', 2], ['B', 3], ['C', 4], ['D', 5]].forEach(([pc, c]) => {
        ws.getCell(r, c).value = { formula: `IF(${g},IFERROR(INDEX(Population!${P(pc)},${pos}),""),"")` };
      });
    }
    bodyBlock(ws, 5, 4 + n, 1, 8, { 3: DATE, 5: USD2 });
    for (let r = 5; r <= 4 + n; r++) {
      [6, 7, 8].forEach((c) => markInput(ws, r, c));
      ws.getCell(r, 1).alignment = { horizontal: 'center' };
      ws.getCell(r, 8).alignment = { horizontal: 'center' };
    }
    ws.dataValidations.add(`H5:H${4 + n}`, {
      type: 'list', allowBlank: true, formulae: ['"Yes,No"'],
      showErrorMessage: true, errorStyle: 'stop', errorTitle: 'Exception', error: 'Enter Yes or No.',
    });
    ws.addConditionalFormatting({
      ref: `H5:H${4 + n}`,
      rules: [{ type: 'cellIs', operator: 'equal', formulae: ['"Yes"'], priority: 1,
        style: { fill: cfFill('FFF6DEDE'), font: { color: { argb: RED }, bold: true } } }],
    });
    return ws;
  };
  pick('Key Items', 'Key items', 'Every item at or above the threshold, tested in full', AS.keyMax, 'G',
    (k) => `${k}<=COUNTIF(Population!${P('F')},"Yes")`, GREEN_DK);
  pick('Random Sample', 'Random sample', 'Drawn from items below the threshold', AS.randMax, 'I',
    (k) => `${k}<=MIN(${SIZE},COUNTIF(Population!${P('F')},"No"))`, GREEN_DK);

  // ---------------- Summary ----------------
  const sm = wb.addWorksheet('Summary', { properties: { tabColor: { argb: MINT_PALE } } });
  setup(sm, { widths: [30, 12, 16, 12, 2, 40] });
  titleBlock(sm, 1, 'Sample Summary', 'Coverage and exceptions for the working papers', 6);
  label(sm, 4, 1, 'Population');
  sm.getCell(4, 2).value = { formula: `Settings!$B$${AS.name}` };
  sm.getCell(4, 2).font = body();
  headerRow(sm, 6, ['', 'Items', 'Amount', '% of value']);
  const lines = [
    ['Population', `COUNTA(Population!${P('A')})`, `SUM(Population!${P('D')})`],
    ['Key items, tested in full', `COUNTIF(Population!${P('J')},"Key item")`, `SUMIFS(Population!${P('D')},Population!${P('J')},"Key item")`],
    ['Random sample', `COUNTIF(Population!${P('J')},"Random")`, `SUMIFS(Population!${P('D')},Population!${P('J')},"Random")`],
    ['Not selected', `B7-B8-B9`, `C7-C8-C9`],
  ];
  lines.forEach(([t, f1, f2], i) => {
    const r = 7 + i;
    sm.getCell(r, 1).value = t;
    sm.getCell(r, 2).value = { formula: f1 };
    sm.getCell(r, 3).value = { formula: f2 };
    sm.getCell(r, 4).value = { formula: `IF($C$7=0,0,C${r}/$C$7)` };
  });
  bodyBlock(sm, 7, 10, 1, 4, { 2: COUNT, 3: USD2, 4: PCT });
  sm.getCell(11, 1).value = 'Value tested';
  sm.getCell(11, 2).value = { formula: 'B8+B9' };
  sm.getCell(11, 3).value = { formula: 'C8+C9' };
  sm.getCell(11, 4).value = { formula: 'IF($C$7=0,0,C11/$C$7)' };
  totalRow(sm, 11, 1, 4, { 2: COUNT, 3: USD2, 4: PCT });

  sectionHeading(sm, 13, 1, 'Exceptions found');
  headerRow(sm, 14, ['', 'Tested', 'Exceptions', 'Rate']);
  [['Key items', "'Key items'"], ['Random sample', "'Random sample'"]].forEach(([t, s], i) => {
    const r = 15 + i;
    sm.getCell(r, 1).value = t;
    sm.getCell(r, 2).value = { formula: `COUNTIFS(${s}!$H$5:$H$${4 + AS.randMax},"Yes")+COUNTIFS(${s}!$H$5:$H$${4 + AS.randMax},"No")` };
    sm.getCell(r, 3).value = { formula: `COUNTIFS(${s}!$H$5:$H$${4 + AS.randMax},"Yes")` };
    sm.getCell(r, 4).value = { formula: `IF(B${r}=0,"",C${r}/B${r})` };
  });
  bodyBlock(sm, 15, 16, 1, 4, { 2: COUNT, 3: COUNT, 4: PCT });
  note(sm, 15, 6, 'Tested counts rows marked Yes or No in the Exception column.');

  sectionHeading(sm, 18, 1, 'Selection record');
  [['Seed', `${SEED}`, '0'], ['Key item threshold', `${THR}`, USD2], ['Random sample size', `${SIZE}`, '0']].forEach(([t, f, fmt], i) => {
    sm.getCell(19 + i, 1).value = t;
    sm.getCell(19 + i, 3).value = { formula: f };
    sm.getCell(19 + i, 3).numFmt = fmt;
  });
  bodyBlock(sm, 19, 21, 1, 3);
  [['0', 19], [USD2, 20], ['0', 21]].forEach(([f, r]) => { sm.getCell(r, 3).numFmt = f; });
  label(sm, 22, 1, 'Sheets against the selection');
  check(sm, 22, 3, `(COUNT('Key items'!$A$5:$A$${4 + AS.keyMax})+COUNT('Random sample'!$A$5:$A$${4 + AS.randMax}))-B11`);

  await save(wb, 'audit-sample-selector.xlsx');
  setTheme('house');
}

// ---------------------------------------------------------------
// 12. Profit and loss statement
// Third-batch templates (finance): the P&L and the annual business budget.
// They share one line structure, so last year's P&L and next year's budget
// read side by side.
// ---------------------------------------------------------------

const PL_START = 46023; // 1 January 2026
const PL_FOCUS = 46296; // 1 October 2026, the month the Summary opens on

/** Sales seasonality used to generate the sample year. */
const PL_SEASON = [0.74, 0.8, 0.95, 1.0, 1.04, 1.08, 1.02, 0.98, 1.04, 1.08, 1.16, 1.11];
const r10 = (v) => Math.round(v / 10) * 10;

function plSample() {
  const product = PL_SEASON.map((s) => r10(62000 * s));
  const service = PL_SEASON.map((s, m) => r10(18500 * (0.94 + 0.06 * s) + (m >= 6 ? 600 : 0)));
  const other = PL_SEASON.map((_, m) => [1150, 1080, 1220, 1190, 1260, 1240, 1180, 1210, 1300, 1270, 1350, 1420][m]);
  const revenue = product.map((v, m) => v + service[m] + other[m]);

  const lines = {
    'Product sales': product,
    'Service revenue': service,
    'Other revenue': other,
    'Materials and products': product.map((v) => r10(v * 0.38)),
    'Direct labor': service.map((v) => r10(v * 0.22)),
    'Freight and shipping': product.map((v) => r10(v * 0.03)),
    'Merchant and platform fees': revenue.map((v) => r10(v * 0.025)),
    'Salaries and wages': PL_SEASON.map((_, m) => (m >= 6 ? 22400 : 21500)),
    'Payroll taxes and benefits': PL_SEASON.map((_, m) => r10((m >= 6 ? 22400 : 21500) * 0.18)),
    'Rent': Array(12).fill(4800),
    'Utilities': [890, 860, 760, 680, 640, 720, 810, 830, 700, 660, 760, 880],
    'Marketing and advertising': [2200, 2200, 2500, 2500, 2500, 2600, 2500, 2400, 2800, 3200, 4800, 3600],
    'Software and subscriptions': PL_SEASON.map((_, m) => (m >= 3 ? 1180 : 1150)),
    'Professional fees': [900, 900, 4200, 900, 900, 900, 900, 900, 900, 900, 900, 1600],
    'Insurance': Array(12).fill(1050),
    'Travel': [600, 750, 980, 820, 1100, 860, 640, 700, 1050, 1180, 940, 720],
    'Office and supplies': [380, 340, 410, 360, 390, 350, 370, 420, 380, 360, 400, 450],
    'Repairs and maintenance': [300, 300, 300, 300, 300, 300, 300, 1900, 300, 300, 300, 300],
    'Other expenses': [420, 400, 440, 410, 430, 420, 450, 410, 430, 440, 460, 480],
    'Depreciation and amortization': Array(12).fill(1600),
    'Interest expense': PL_SEASON.map((_, m) => 520 - m * 5),
  };

  // Income tax: an estimated 21% of each month's profit before tax, the way a
  // monthly tax provision is usually booked. Loss months book a credit.
  const sum = (names, m) => names.reduce((t, n) => t + lines[n][m], 0);
  lines['Income tax'] = PL_SEASON.map((_, m) => {
    const pbt = sum(PL_LAYOUT.revenue, m) - sum(PL_LAYOUT.cogs, m) - sum(PL_LAYOUT.opex, m)
      - lines['Depreciation and amortization'][m] - lines['Interest expense'][m];
    return r10(pbt * 0.21);
  });
  return lines;
}

const PL_LAYOUT = {
  revenue: ['Product sales', 'Service revenue', 'Other revenue'],
  cogs: ['Materials and products', 'Direct labor', 'Freight and shipping', 'Merchant and platform fees'],
  opex: ['Salaries and wages', 'Payroll taxes and benefits', 'Rent', 'Utilities',
    'Marketing and advertising', 'Software and subscriptions', 'Professional fees', 'Insurance',
    'Travel', 'Office and supplies', 'Repairs and maintenance', 'Other expenses'],
};

/** The operating expense lines both workbooks use, below payroll. */
const OPEX_LINES = PL_LAYOUT.opex.slice(2);

/**
 * Writes a twelve-month statement grid: bands, input or linked lines, totals,
 * profit lines and margin rows. Shared by the P&L and the budget so the two
 * look and read the same.
 *
 * spec rows:
 *   { band: 'REVENUE' }
 *   { key, label, values }          an input line (blue)
 *   { key, label, month: (L, k) => formula }   a linked line (black)
 *   { key, label, total: true, month }          a green total
 *   { key, label, profit: true, month }         a mint profit line
 *   { key, label, margin: [numKey, denKey] }    a percentage row
 */
function statementGrid(ws, spec, { head, first, firstMonthCol, revenueKey }) {
  const mCols = Array.from({ length: 12 }, (_, k) => firstMonthCol + k);
  const yearCol = firstMonthCol + 12;
  const pctCol = yearCol + 1;
  const C = col(firstMonthCol);
  const N = col(firstMonthCol + 11);
  const Y = col(yearCol);
  const rowOf = {};
  let r = first;
  for (const s of spec) {
    s.row = r;
    if (s.key) rowOf[s.key] = r;
    r++;
  }
  const lastRow = r - 1;
  const revRow = () => rowOf[revenueKey];

  // Plain line rows get alternating paper banding within each run of lines.
  let runStart = null;
  const flush = (end) => {
    if (runStart !== null) {
      const fm = {};
      for (let c = firstMonthCol; c <= yearCol; c++) fm[c] = USD;
      fm[pctCol] = PCT;
      bodyBlock(ws, runStart, end, 1, pctCol, fm);
    }
    runStart = null;
  };
  for (const s of spec) {
    const isLine = s.values || (s.month && !s.total && !s.profit);
    if (isLine && runStart === null) runStart = s.row;
    if (!isLine) flush(s.row - 1);
  }
  flush(lastRow);

  for (const s of spec) {
    const row = s.row;
    if (s.band) {
      bandRow(ws, row, s.band, pctCol);
      continue;
    }
    ws.getCell(row, 1).value = s.label;
    if (s.margin) {
      const [a, b] = s.margin;
      for (const c of [...mCols, yearCol]) {
        const L = col(c);
        ws.getCell(row, c).value = { formula: `IFERROR(${L}${rowOf[a]}/${L}${rowOf[b]},0)` };
      }
      for (let c = 1; c <= pctCol; c++) {
        const cell = ws.getCell(row, c);
        cell.font = { name: BODY_FONT, size: 9, italic: true, color: { argb: MUTED } };
        cell.border = box;
        if (c >= firstMonthCol && c <= yearCol) cell.numFmt = PCT;
      }
      ws.addConditionalFormatting({
        ref: `${C}${row}:${Y}${row}`,
        rules: [{ type: 'cellIs', operator: 'lessThan', formulae: ['0'], priority: 1,
          style: { font: { color: { argb: RED }, bold: true } } }],
      });
      continue;
    }
    mCols.forEach((c, k) => {
      const cell = ws.getCell(row, c);
      if (s.values) {
        cell.value = s.values[k];
        cell.font = { name: BODY_FONT, size: 10, color: { argb: INPUT } };
      } else {
        cell.value = { formula: s.month(col(c), k, rowOf) };
      }
      cell.numFmt = USD;
    });
    ws.getCell(row, yearCol).value = { formula: s.year ? s.year(rowOf) : `SUM(${C}${row}:${N}${row})` };
    ws.getCell(row, pctCol).value = { formula: `IFERROR(${Y}${row}/${Y}$${revRow()},0)` };
    ws.getCell(row, pctCol).numFmt = PCT;
    if (s.total) {
      const fm = {};
      for (let c = firstMonthCol; c <= yearCol; c++) fm[c] = USD;
      fm[pctCol] = PCT;
      totalRow(ws, row, 1, pctCol, fm);
    } else if (s.profit) {
      for (let c = 1; c <= pctCol; c++) {
        const cell = ws.getCell(row, c);
        cell.font = { name: HEAD_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
        cell.fill = fill(MINT);
        cell.border = box;
        if (c >= firstMonthCol && c <= yearCol) cell.numFmt = USD;
      }
      ws.getRow(row).height = 18;
    } else {
      ws.getCell(row, yearCol).font = { name: BODY_FONT, size: 10, bold: true, color: { argb: INK } };
    }
    if (s.total || s.profit) {
      ws.addConditionalFormatting({
        ref: `${C}${row}:${Y}${row}`,
        rules: [{ type: 'cellIs', operator: 'lessThan', formulae: ['0'], priority: 1,
          style: { font: { color: { argb: s.total ? 'FFFFC9C9' : RED }, bold: true } } }],
      });
    }
  }

  return { rowOf, lastRow, yearCol, pctCol, C, N, Y };
}

/** Header row whose month cells are dates driven from a start-month cell. */
function monthHeader(ws, row, firstLabels, firstMonthCol, startRef, trailing) {
  headerRow(ws, row, firstLabels);
  for (let k = 0; k < 12; k++) {
    const c = ws.getCell(row, firstMonthCol + k);
    c.value = {
      formula: k === 0
        ? `DATE(YEAR(${startRef}),MONTH(${startRef}),1)`
        : `EDATE(${col(firstMonthCol + k - 1)}${row},1)`,
    };
    c.numFmt = 'mmm-yy';
    c.font = head();
    c.fill = fill(GREEN);
    c.border = box;
    c.alignment = { horizontal: 'center', vertical: 'middle' };
  }
  trailing.forEach((t, i) => {
    const c = ws.getCell(row, firstMonthCol + 12 + i);
    c.value = t;
    c.font = head();
    c.fill = fill(GREEN);
    c.border = box;
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  });
  ws.getRow(row).height = 24;
}

/** A Settings-style block: Setting, Value, What it does. */
function settingsRows(ws, firstRow, rows) {
  headerRow(ws, firstRow - 1, ['Setting', 'Value', 'What it does']);
  rows.forEach(([text, value, fmt, help], i) => {
    const r = firstRow + i;
    label(ws, r, 1, text);
    ws.getCell(r, 2).value = value;
    ws.getCell(r, 3).value = help;
  });
  bodyBlock(ws, firstRow, firstRow + rows.length - 1, 1, 3);
  rows.forEach(([, , fmt], i) => {
    const r = firstRow + i;
    ws.getCell(r, 1).font = body();
    markInput(ws, r, 2);
    if (fmt) ws.getCell(r, 2).numFmt = fmt;
    ws.getCell(r, 2).alignment = { horizontal: fmt ? 'right' : 'left' };
    ws.getCell(r, 3).font = { name: BODY_FONT, size: 9, italic: true, color: { argb: MUTED } };
    ws.getCell(r, 3).alignment = { wrapText: true, vertical: 'middle' };
  });
}

const PL = { company: 5, start: 6, head: 7, first: 8 };

async function profitAndLoss() {
  setTheme('house');
  const wb = new ExcelJS.Workbook();
  const SAMPLE = plSample();

  readMe(wb,
    'A monthly profit and loss statement for one financial year. Revenue, cost of sales and operating expenses go in month by month; gross profit, EBITDA, operating profit, profit before tax and net profit calculate, each with its margin. A Summary sheet reads any month you pick and gives that month, the year to date and the full year side by side, with a quarterly view underneath.',
    [
      '#Setting it up',
      'On the Settings sheet enter your company name and the first month of your financial year. Any date in that month works. The twelve month columns on the P&L sheet start there, so a year that runs July to June is set by entering a July date.',
      '#Filling it in',
      'Type your figures over the blue ones on the P&L sheet, one column per month. The numbers usually come straight from your accounting software\'s monthly profit and loss report. Enter costs as positive numbers: the statement subtracts them. Rename any line to match your own chart of accounts. Every total refers to rows, not names, so renaming breaks nothing.',
      '#The profit lines',
      'Gross profit is revenue less cost of sales. EBITDA is gross profit less operating expenses, before depreciation, interest and tax, which is the figure lenders and buyers most often ask for. Operating profit (EBIT) takes off depreciation and amortization, profit before tax takes off interest, and net profit takes off income tax. Any month that makes a loss shows in red.',
      '#Income tax',
      'Enter the tax you book each month. In the sample it is an estimated 21% of each month\'s profit before tax, the way a monthly provision is usually booked, so a loss month shows a small credit. If you only book tax at year end, put the whole charge in the last month.',
      '#The Summary sheet',
      'Pick a month in the blue cell. MATCH finds its column on the P&L, INDEX returns that month\'s figure, and SUM from the first month to INDEX gives the year to date. It works in every version of Excel, with no XLOOKUP. The % of revenue columns show each line as a share of revenue for the same period.',
      '#Planning next year',
      'The Annual business budget template on exploreexcel.com uses the same lines, so this year\'s P&L can sit beside next year\'s budget and be compared line by line.',
    ]);

  // ---------------- Settings ----------------
  const st = wb.addWorksheet('Settings', { properties: { tabColor: { argb: MUTED } } });
  setup(st, { widths: [34, 20, 56] });
  titleBlock(st, 1, 'Settings', 'Entered once, used across the statement', 3);
  settingsRows(st, PL.company, [
    ['Company name', 'Your Business LLC', null, 'Shown at the top of the P&L and the Summary.'],
    ['First month of the financial year', PL_START, 'mmm-yy', 'Any date in that month. The twelve month columns start here.'],
  ]);

  // ---------------- P&L ----------------
  const ws = wb.addWorksheet('P&L', { properties: { tabColor: { argb: GREEN } } });
  const MC = 2; // months in B..M, year in N, % of revenue in O
  setup(ws, {
    widths: [34, ...Array(12).fill(11), 13, 11],
    freeze: [1, PL.head], landscape: true, titleRow: PL.head,
  });
  titleBlock(ws, 1, 'Profit and Loss Statement', 'Monthly, with margins and the full year', MC + 13);
  label(ws, 4, 1, 'Company');
  calc(ws, 4, 2, 'Settings!$B$5', 'General');
  label(ws, 5, 1, 'Financial year from');
  calc(ws, 5, 2, `DATE(YEAR(Settings!$B$${PL.start}),MONTH(Settings!$B$${PL.start}),1)`, 'mmm-yy', { align: 'right' });
  ws.getCell(4, 2).border = {};
  ws.getCell(5, 2).border = {};
  ws.getCell(4, 2).font = body({ bold: true });
  ws.getCell(5, 2).font = body({ bold: true });
  note(ws, 5, 4, 'Blue figures are yours to replace. Enter costs as positive numbers.');
  monthHeader(ws, PL.head, ['Line'], MC, `Settings!$B$${PL.start}`, ['Year', '% of revenue']);

  const input = (name) => ({ key: name, label: name, values: SAMPLE[name] });
  const sumOf = (keys) => (L, k, rowOf) => `SUM(${L}${rowOf[keys[0]]}:${L}${rowOf[keys[keys.length - 1]]})`;
  const spec = [
    { band: 'REVENUE' },
    ...PL_LAYOUT.revenue.map(input),
    { key: 'rev', label: 'Total revenue', total: true, month: sumOf(PL_LAYOUT.revenue) },
    { band: 'COST OF SALES' },
    ...PL_LAYOUT.cogs.map(input),
    { key: 'cogs', label: 'Total cost of sales', total: true, month: sumOf(PL_LAYOUT.cogs) },
    { key: 'gp', label: 'Gross profit', profit: true, month: (L, k, o) => `${L}${o.rev}-${L}${o.cogs}` },
    { key: 'gm', label: 'Gross margin', margin: ['gp', 'rev'] },
    { band: 'OPERATING EXPENSES' },
    ...PL_LAYOUT.opex.map(input),
    { key: 'opex', label: 'Total operating expenses', total: true, month: sumOf(PL_LAYOUT.opex) },
    { key: 'ebitda', label: 'EBITDA', profit: true, month: (L, k, o) => `${L}${o.gp}-${L}${o.opex}` },
    input('Depreciation and amortization'),
    { key: 'ebit', label: 'Operating profit (EBIT)', profit: true,
      month: (L, k, o) => `${L}${o.ebitda}-${L}${o['Depreciation and amortization']}` },
    input('Interest expense'),
    { key: 'pbt', label: 'Profit before tax', profit: true,
      month: (L, k, o) => `${L}${o.ebit}-${L}${o['Interest expense']}` },
    input('Income tax'),
    { key: 'np', label: 'Net profit', total: true, month: (L, k, o) => `${L}${o.pbt}-${L}${o['Income tax']}` },
    { key: 'nm', label: 'Net margin', margin: ['np', 'rev'] },
  ];
  const g = statementGrid(ws, spec, { head: PL.head, first: PL.first, firstMonthCol: MC, revenueKey: 'rev' });
  const o = g.rowOf;

  // ---------------- Summary ----------------
  const sm = wb.addWorksheet('Summary', { properties: { tabColor: { argb: GREEN_DK } } });
  setup(sm, { widths: [31, 14, 12, 14, 12, 14, 12] });
  titleBlock(sm, 1, 'P&L Summary', 'One month in focus, the year to date and the full year', 7);
  label(sm, 4, 1, 'Company');
  calc(sm, 4, 2, 'Settings!$B$5', 'General');
  sm.getCell(4, 2).border = {};
  sm.getCell(4, 2).font = body({ bold: true });
  label(sm, 5, 1, 'Month in focus');
  const pick = inputCell(sm, 5, 2, PL_FOCUS, 'mmm-yy');
  pick.alignment = { horizontal: 'center' };
  const hdr = `'P&L'!$${g.C}$${PL.head}:$${g.N}$${PL.head}`;
  sm.dataValidations.add('B5:B5', {
    type: 'list', allowBlank: false, formulae: [hdr],
    showErrorMessage: true, errorStyle: 'stop', errorTitle: 'Pick a month',
    error: 'Choose one of the twelve months of the financial year from the list.',
  });
  note(sm, 5, 3, 'Pick from the list. Year to date runs from the first month to this one.');

  const m = `MATCH($B$5,${hdr},0)`;
  headerRow(sm, 7, ['Line', 'This month', '% of revenue', 'Year to date', '% of revenue', 'Full year', '% of revenue']);
  const SUMMARY_LINES = [
    ['Total revenue', 'rev'], ['Total cost of sales', 'cogs'], ['Gross profit', 'gp', 'p'],
    ['Total operating expenses', 'opex'], ['EBITDA', 'ebitda', 'p'],
    ['Depreciation and amortization', 'Depreciation and amortization'],
    ['Operating profit (EBIT)', 'ebit', 'p'], ['Interest expense', 'Interest expense'],
    ['Profit before tax', 'pbt', 'p'], ['Income tax', 'Income tax'], ['Net profit', 'np', 't'],
  ];
  const sFirst = 8;
  SUMMARY_LINES.forEach(([text, key], i) => {
    const r = sFirst + i;
    const pr = o[key];
    const rowRange = `'P&L'!$${g.C}$${pr}:$${g.N}$${pr}`;
    sm.getCell(r, 1).value = text;
    sm.getCell(r, 2).value = { formula: `IFERROR(INDEX(${rowRange},${m}),0)` };
    sm.getCell(r, 4).value = { formula: `IFERROR(SUM('P&L'!$${g.C}$${pr}:INDEX(${rowRange},${m})),0)` };
    sm.getCell(r, 6).value = { formula: `'P&L'!$${g.Y}$${pr}` };
    [3, 5, 7].forEach((c) => {
      sm.getCell(r, c).value = { formula: `IFERROR(${col(c - 1)}${r}/${col(c - 1)}$${sFirst},0)` };
    });
  });
  const sLast = sFirst + SUMMARY_LINES.length - 1;
  bodyBlock(sm, sFirst, sLast - 1, 1, 7, { 2: USD, 3: PCT, 4: USD, 5: PCT, 6: USD, 7: PCT });
  SUMMARY_LINES.forEach(([, , kind], i) => {
    const r = sFirst + i;
    if (kind === 'p') {
      for (let c = 1; c <= 7; c++) {
        const cell = sm.getCell(r, c);
        cell.font = { name: HEAD_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
        cell.fill = fill(MINT);
      }
    }
  });
  totalRow(sm, sLast, 1, 7, { 2: USD, 3: PCT, 4: USD, 5: PCT, 6: USD, 7: PCT });
  sm.addConditionalFormatting({
    ref: `B${sFirst}:G${sLast - 1}`,
    rules: [{ type: 'cellIs', operator: 'lessThan', formulae: ['0'], priority: 1,
      style: { font: { color: { argb: RED }, bold: true } } }],
  });
  sm.addConditionalFormatting({
    ref: `B${sLast}:G${sLast}`,
    rules: [{ type: 'cellIs', operator: 'lessThan', formulae: ['0'], priority: 2,
      style: { font: { color: { argb: 'FFFFC9C9' }, bold: true } } }],
  });

  // By quarter, following the financial year.
  const qHead = sLast + 3;
  sectionHeading(sm, qHead - 1, 1, 'By quarter');
  headerRow(sm, qHead, ['Line', 'Q1', 'Q2', 'Q3', 'Q4', 'Full year']);
  const Q_LINES = [['Revenue', 'rev'], ['Gross profit', 'gp'], ['Operating expenses', 'opex'],
    ['EBITDA', 'ebitda'], ['Net profit', 'np']];
  Q_LINES.forEach(([text, key], i) => {
    const r = qHead + 1 + i;
    sm.getCell(r, 1).value = text;
    for (let q = 0; q < 4; q++) {
      const a = col(MC + q * 3);
      const b = col(MC + q * 3 + 2);
      sm.getCell(r, 2 + q).value = { formula: `SUM('P&L'!${a}${o[key]}:${b}${o[key]})` };
    }
    sm.getCell(r, 6).value = { formula: `SUM(B${r}:E${r})` };
  });
  const qLast = qHead + Q_LINES.length;
  const nmRow = qLast + 1;
  bodyBlock(sm, qHead + 1, qLast, 1, 6, { 2: USD, 3: USD, 4: USD, 5: USD, 6: USD });
  sm.getCell(nmRow, 1).value = 'Net margin';
  for (let c = 2; c <= 6; c++) {
    const L = col(c);
    sm.getCell(nmRow, c).value = { formula: `IFERROR(${L}${qLast}/${L}${qHead + 1},0)` };
  }
  for (let c = 1; c <= 6; c++) {
    const cell = sm.getCell(nmRow, c);
    cell.font = { name: BODY_FONT, size: 9, italic: true, color: { argb: MUTED } };
    cell.border = box;
    if (c > 1) cell.numFmt = PCT;
  }
  for (let c = 1; c <= 6; c++) sm.getCell(qLast, c).font = body({ bold: true });
  sm.addConditionalFormatting({
    ref: `B${qHead + 1}:F${nmRow}`,
    rules: [{ type: 'cellIs', operator: 'lessThan', formulae: ['0'], priority: 3,
      style: { font: { color: { argb: RED }, bold: true } } }],
  });
  note(sm, nmRow + 1, 1, 'Quarters follow the financial year set on the Settings sheet.');

  const cHead = nmRow + 3;
  sectionHeading(sm, cHead, 1, 'Check');
  label(sm, cHead + 1, 1, 'Month in focus is in the year');
  const mc = sm.getCell(cHead + 1, 2);
  mc.value = { formula: `IF(ISNUMBER(${m}),"Agrees","Pick a month")` };
  mc.font = { name: HEAD_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
  mc.fill = fill(MINT);
  mc.border = box;
  mc.alignment = { horizontal: 'center' };
  label(sm, cHead + 2, 1, 'Quarters against the full year');
  check(sm, cHead + 2, 2, `F${qLast}-'P&L'!${g.Y}${o.np}`);
  label(sm, cHead + 3, 1, 'Net profit against its parts');
  check(sm, cHead + 3, 2,
    `'P&L'!${g.Y}${o.np}-('P&L'!${g.Y}${o.rev}-'P&L'!${g.Y}${o.cogs}-'P&L'!${g.Y}${o.opex}` +
    `-'P&L'!${g.Y}${o['Depreciation and amortization']}-'P&L'!${g.Y}${o['Interest expense']}-'P&L'!${g.Y}${o['Income tax']})`);
  for (let i = 1; i <= 3; i++) sm.getCell(cHead + i, 1).font = body();

  await save(wb, 'profit-and-loss-statement.xlsx');
  setTheme('house');
}

// ---------------------------------------------------------------
// 13. Annual business budget (driver-based)
// ---------------------------------------------------------------

const AB_START = 46388; // 1 January 2027
const AB_SEASON = [0.06, 0.065, 0.08, 0.085, 0.09, 0.095, 0.09, 0.085, 0.09, 0.09, 0.085, 0.085];
const AB_DEPTS = ['Sales', 'Marketing', 'Operations', 'Finance', 'HR', 'IT'];
const AB_PL_LINES = [...OPEX_LINES, 'Depreciation and amortization', 'Interest expense'];
const AB_METHODS = ['Monthly', 'Annual', '% of revenue', 'One-off'];

/** Line, pattern, annual units, average price, cost of sales %. */
const AB_REVENUE = [
  ['Standard range', 'Seasonal', 20000, 45, 0.42],
  ['Premium range', 'Seasonal', 5000, 120, 0.38],
  ['Installation services', 'Even', 720, 350, 0.55],
  ['Maintenance contracts', 'Even', 260, 1200, 0.3],
];

/** Role, department, heads, salary per head, start month (blank = whole year). */
const AB_PEOPLE = [
  ['Sales manager', 'Sales', 1, 85000, null],
  ['Account executive', 'Sales', 2, 58000, null],
  ['Marketing coordinator', 'Marketing', 1, 52000, null],
  ['Operations manager', 'Operations', 1, 78000, null],
  ['Installer', 'Operations', 3, 46000, null],
  ['Warehouse associate', 'Operations', 2, 38000, null],
  ['Finance manager', 'Finance', 1, 82000, null],
  ['Bookkeeper', 'Finance', 1, 48000, null],
  ['HR generalist', 'HR', 1, 56000, 46478], // April
  ['IT support specialist', 'IT', 1, 60000, 46569], // July
];

/** Expense, department, P&L line, method, amount, rate, one-off month. */
const AB_EXPENSES = [
  ['Office and warehouse rent', 'Operations', 'Rent', 'Monthly', 6500, null, null],
  ['Electricity and water', 'Operations', 'Utilities', 'Monthly', 900, null, null],
  ['Online advertising', 'Marketing', 'Marketing and advertising', '% of revenue', null, 0.025, null],
  ['Trade show', 'Marketing', 'Marketing and advertising', 'One-off', 12000, null, 46631], // Sep
  ['Accounting software and CRM', 'IT', 'Software and subscriptions', 'Monthly', 1400, null, null],
  ['Year-end accounts and tax return', 'Finance', 'Professional fees', 'One-off', 9500, null, 46447], // Mar
  ['Legal retainer', 'Finance', 'Professional fees', 'Annual', 6000, null, null],
  ['Business insurance', 'Finance', 'Insurance', 'Annual', 14400, null, null],
  ['Sales travel', 'Sales', 'Travel', 'Monthly', 1800, null, null],
  ['Office supplies', 'Operations', 'Office and supplies', 'Monthly', 450, null, null],
  ['Vehicle and equipment repairs', 'Operations', 'Repairs and maintenance', 'Annual', 8400, null, null],
  ['Recruitment fees', 'HR', 'Other expenses', 'One-off', 7500, null, 46447], // Mar
  ['Bank and card fees', 'Finance', 'Other expenses', '% of revenue', null, 0.004, null],
  ['Depreciation of equipment', 'Operations', 'Depreciation and amortization', 'Monthly', 2000, null, null],
  ['Interest on equipment loan', 'Finance', 'Interest expense', 'Monthly', 800, null, null],
];

const AB = {
  company: 5, start: 6, oncost: 7, tax: 8,
  seasHead: 11, seasFirst: 12, seasTotal: 24,
  deptHead: 27, deptFirst: 28, plHead: 36, plFirst: 37,
  rev: { head: 5, first: 6, last: 13, total: 14, band: 16, cFirst: 17, cLast: 24, cTotal: 25, gp: 26, gm: 27, mc: 7 },
  hc: { head: 5, first: 6, last: 25, mc: 6 },
  ex: { head: 5, first: 6, last: 45, mc: 8 },
  bud: { head: 7, first: 8, mc: 2 },
};
AB.deptLast = AB.deptFirst + AB_DEPTS.length - 1;
AB.plLast = AB.plFirst + AB_PL_LINES.length - 1;

async function annualBudget() {
  setTheme('house');
  const wb = new ExcelJS.Workbook();

  readMe(wb,
    'Builds next year\'s budget from the decisions behind it, rather than from twelve typed-in numbers per line. Revenue comes from units, price and a seasonal pattern; payroll from roles, headcount, salaries and start dates; every other cost from a method you choose for it. The result is a monthly budgeted profit and loss, a quarterly summary and a split by department.',
    [
      '#Where to start',
      '1. On Assumptions, set the first month of the budget year, payroll taxes and benefits as a share of salary, the income tax rate, and how sales spread across the year.\n2. On Revenue, enter each product or service line with its annual units, average price and cost of sales percentage.\n3. On Headcount, list the roles with their department, number of people, salary and start month.\n4. On Expenses, add every other cost with its P&L line, department and method.\n5. Read the result on Budget and Summary.',
      '#Seasonal or even',
      'A revenue line set to Seasonal follows the monthly shares on Assumptions, which must add to 100%. A line set to Even spreads its annual revenue in twelve equal parts. Each month is rounded to the dollar and the rounding goes into the last month, so the year always equals units times price.',
      '#The four expense methods',
      'Monthly repeats the amount every month. Annual spreads an annual amount evenly, with rounding absorbed in the last month. % of revenue multiplies the rate by that month\'s budgeted revenue, which suits card fees and commissions. One-off puts the whole amount in the month you enter. The P&L line decides where each cost lands on the Budget sheet, and SUMIFS does the collecting.',
      '#Starters and income tax',
      'A role with a start month costs nothing before that month. Leave the start month blank for people employed all year. Income tax is the rate on Assumptions applied to each month\'s profit before tax. If the year as a whole makes a loss, no tax is budgeted in any month.',
      '#The checks',
      'The foot of the Summary confirms that the seasonal shares add to 100%, that every expense has a P&L line, that every cost has a department, and that monthly revenue agrees with the annual figures. Each should say Agrees.',
      '#After the budget is approved',
      'This workbook plans the year. To track it, copy the monthly figures into the Budget vs actual template on exploreexcel.com and enter actuals as each month closes. The Budget sheet uses the same lines as the Profit and loss statement template, so the budget and the year\'s actual P&L compare line by line.',
    ]);

  // ---------------- Assumptions ----------------
  const as = wb.addWorksheet('Assumptions', { properties: { tabColor: { argb: MUTED } } });
  setup(as, { widths: [36, 19, 58] });
  titleBlock(as, 1, 'Assumptions', 'The decisions the whole budget is built from', 3);
  settingsRows(as, AB.company, [
    ['Company name', 'Your Business LLC', null, 'Shown at the top of the Budget and the Summary.'],
    ['First month of the budget year', AB_START, 'mmm-yy', 'Any date in that month. Every month column starts here.'],
    ['Payroll taxes and benefits', 0.18, PCT, 'Employer taxes, health cover and pension as a share of salary.'],
    ['Income tax rate', 0.21, PCT, 'Applied to profit before tax. Use your own effective rate.'],
  ]);

  sectionHeading(as, AB.seasHead - 1, 1, 'How sales spread across the year');
  headerRow(as, AB.seasHead, ['Month', 'Share of annual sales', 'Notes']);
  for (let k = 0; k < 12; k++) {
    const r = AB.seasFirst + k;
    as.getCell(r, 1).value = {
      formula: k === 0 ? `DATE(YEAR($B$${AB.start}),MONTH($B$${AB.start}),1)` : `EDATE(A${r - 1},1)`,
    };
    as.getCell(r, 2).value = AB_SEASON[k];
  }
  bodyBlock(as, AB.seasFirst, AB.seasFirst + 11, 1, 3, { 1: 'mmm-yy', 2: PCT });
  for (let k = 0; k < 12; k++) {
    const r = AB.seasFirst + k;
    markInput(as, r, 2);
    as.getCell(r, 2).numFmt = PCT;
    as.getCell(r, 1).alignment = { horizontal: 'left' };
  }
  note(as, AB.seasFirst, 3, 'Used by revenue lines set to Seasonal. Must add to 100%.');
  note(as, AB.seasFirst + 1, 3, 'Last year\'s monthly sales as a share of the year is a good start.');
  as.getCell(AB.seasTotal, 1).value = 'Total';
  as.getCell(AB.seasTotal, 2).value = { formula: `SUM(B${AB.seasFirst}:B${AB.seasFirst + 11})` };
  totalRow(as, AB.seasTotal, 1, 3, { 2: PCT });

  sectionHeading(as, AB.deptHead - 1, 1, 'Lists used in the dropdowns');
  headerRow(as, AB.deptHead, ['Department']);
  AB_DEPTS.forEach((d, i) => { as.getCell(AB.deptFirst + i, 1).value = d; });
  bodyBlock(as, AB.deptFirst, AB.deptLast, 1, 1);
  for (let r = AB.deptFirst; r <= AB.deptLast; r++) markInput(as, r, 1);
  note(as, AB.deptFirst, 3, 'Rename departments here and the dropdowns follow.');
  headerRow(as, AB.plHead, ['P&L line']);
  AB_PL_LINES.forEach((d, i) => { as.getCell(AB.plFirst + i, 1).value = d; });
  bodyBlock(as, AB.plFirst, AB.plLast, 1, 1);
  note(as, AB.plFirst, 3, 'These match the lines on the Budget sheet. Change both together.');
  // Salaries come from Headcount, so the P&L line list covers everything else.

  const deptList = `Assumptions!$A$${AB.deptFirst}:$A$${AB.deptLast}`;
  const plList = `Assumptions!$A$${AB.plFirst}:$A$${AB.plLast}`;
  const monthRef = (k) => `Assumptions!$A$${AB.seasFirst + k}`;

  // ---------------- Revenue ----------------
  const R = AB.rev;
  const rv = wb.addWorksheet('Revenue', { properties: { tabColor: { argb: GREEN } } });
  setup(rv, {
    widths: [28, 11, 11, 11, 14, 10, ...Array(12).fill(11), 13],
    freeze: [1, R.head], landscape: true, titleRow: R.head,
  });
  titleBlock(rv, 1, 'Revenue Budget', 'Units, price and cost of sales by line', R.mc + 12);
  note(rv, 3, 1, 'Fill the blue columns. Pattern is Seasonal (follows Assumptions) or Even (twelve equal months).');
  monthHeader(rv, R.head, ['Revenue line', 'Pattern', 'Annual units', 'Average price', 'Annual revenue', 'Cost of sales %'],
    R.mc, `Assumptions!$B$${AB.start}`, ['Year']);
  const RC = col(R.mc);
  const RN = col(R.mc + 11);
  const RY = col(R.mc + 12);
  for (let r = R.first; r <= R.last; r++) {
    const d = AB_REVENUE[r - R.first];
    if (d) {
      rv.getCell(r, 1).value = d[0];
      rv.getCell(r, 2).value = d[1];
      rv.getCell(r, 3).value = d[2];
      rv.getCell(r, 4).value = d[3];
      rv.getCell(r, 6).value = d[4];
    }
    rv.getCell(r, 5).value = { formula: `N(C${r})*N(D${r})` };
    for (let k = 0; k < 12; k++) {
      rv.getCell(r, R.mc + k).value = {
        formula: k < 11
          ? `ROUND($E${r}*IF($B${r}="Even",1/12,Assumptions!$B$${AB.seasFirst + k}),0)`
          : `$E${r}-SUM(${RC}${r}:${col(R.mc + 10)}${r})`,
      };
    }
    rv.getCell(r, R.mc + 12).value = { formula: `SUM(${RC}${r}:${RN}${r})` };
  }
  const rvFmt = { 3: COUNT, 4: USD, 5: USD, 6: PCT };
  for (let c = R.mc; c <= R.mc + 12; c++) rvFmt[c] = USD;
  bodyBlock(rv, R.first, R.last, 1, R.mc + 12, rvFmt);
  for (let r = R.first; r <= R.last; r++) {
    [1, 2, 3, 4, 6].forEach((c) => markInput(rv, r, c));
    rv.getCell(r, 3).numFmt = COUNT;
    rv.getCell(r, 4).numFmt = USD;
    rv.getCell(r, 6).numFmt = PCT;
    rv.getCell(r, 2).alignment = { horizontal: 'center' };
    rv.getCell(r, 5).font = body({ bold: true });
    rv.getCell(r, R.mc + 12).font = body({ bold: true });
  }
  rv.dataValidations.add(`B${R.first}:B${R.last}`, {
    type: 'list', allowBlank: true, formulae: ['"Seasonal,Even"'],
    showErrorMessage: true, errorStyle: 'stop', errorTitle: 'Pattern',
    error: 'Choose Seasonal or Even.',
  });
  rv.dataValidations.add(`F${R.first}:F${R.last}`, {
    type: 'decimal', operator: 'between', allowBlank: true, formulae: [0, 1],
    showErrorMessage: true, errorStyle: 'stop', errorTitle: 'Cost of sales %',
    error: 'Enter a percentage between 0% and 100%.',
  });
  rv.getCell(R.total, 1).value = 'Total revenue';
  const totCols = [5, ...Array.from({ length: 13 }, (_, k) => R.mc + k)];
  totCols.forEach((c) => {
    rv.getCell(R.total, c).value = { formula: `SUM(${col(c)}${R.first}:${col(c)}${R.last})` };
  });
  const rtf = { 5: USD };
  for (let c = R.mc; c <= R.mc + 12; c++) rtf[c] = USD;
  totalRow(rv, R.total, 1, R.mc + 12, rtf);

  bandRow(rv, R.band, 'COST OF SALES', R.mc + 12);
  for (let i = 0; i <= R.last - R.first; i++) {
    const r = R.cFirst + i;
    const src = R.first + i;
    rv.getCell(r, 1).value = { formula: `IF(A${src}="","",A${src})` };
    rv.getCell(r, 6).value = { formula: `F${src}` };
    for (let k = 0; k < 12; k++) {
      const L = col(R.mc + k);
      rv.getCell(r, R.mc + k).value = { formula: `${L}${src}*N($F${src})` };
    }
    rv.getCell(r, R.mc + 12).value = { formula: `SUM(${RC}${r}:${RN}${r})` };
  }
  const cFmt = { 6: PCT };
  for (let c = R.mc; c <= R.mc + 12; c++) cFmt[c] = USD;
  bodyBlock(rv, R.cFirst, R.cLast, 1, R.mc + 12, cFmt);
  for (let r = R.cFirst; r <= R.cLast; r++) rv.getCell(r, R.mc + 12).font = body({ bold: true });
  rv.getCell(R.cTotal, 1).value = 'Total cost of sales';
  for (let c = R.mc; c <= R.mc + 12; c++) {
    rv.getCell(R.cTotal, c).value = { formula: `SUM(${col(c)}${R.cFirst}:${col(c)}${R.cLast})` };
  }
  totalRow(rv, R.cTotal, 1, R.mc + 12, rtf);
  rv.getCell(R.gp, 1).value = 'Gross profit';
  rv.getCell(R.gm, 1).value = 'Gross margin';
  for (let c = R.mc; c <= R.mc + 12; c++) {
    const L = col(c);
    rv.getCell(R.gp, c).value = { formula: `${L}${R.total}-${L}${R.cTotal}` };
    rv.getCell(R.gp, c).numFmt = USD;
    rv.getCell(R.gm, c).value = { formula: `IFERROR(${L}${R.gp}/${L}${R.total},0)` };
    rv.getCell(R.gm, c).numFmt = PCT;
  }
  for (let c = 1; c <= R.mc + 12; c++) {
    const a = rv.getCell(R.gp, c);
    a.font = { name: HEAD_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
    a.fill = fill(MINT);
    a.border = box;
    const b = rv.getCell(R.gm, c);
    b.font = { name: BODY_FONT, size: 9, italic: true, color: { argb: MUTED } };
    b.border = box;
  }
  rv.getRow(R.gp).height = 18;

  // ---------------- Headcount ----------------
  const H = AB.hc;
  const hc = wb.addWorksheet('Headcount', { properties: { tabColor: { argb: GREEN } } });
  setup(hc, {
    widths: [30, 13, 9, 13, 11, ...Array(12).fill(11), 13],
    freeze: [1, H.head], landscape: true, titleRow: H.head,
  });
  titleBlock(hc, 1, 'Headcount and Payroll', 'Roles, salaries and start months', H.mc + 12);
  note(hc, 3, 1, 'Leave Start month blank for people employed all year. Salary is the annual salary for one person.');
  monthHeader(hc, H.head, ['Role', 'Department', 'Heads', 'Salary per head', 'Start month'],
    H.mc, `Assumptions!$B$${AB.start}`, ['Year']);
  const HC = col(H.mc);
  const HN = col(H.mc + 11);
  const HY = col(H.mc + 12);
  for (let r = H.first; r <= H.last; r++) {
    const d = AB_PEOPLE[r - H.first];
    if (d) d.forEach((v, c) => { if (v !== null) hc.getCell(r, c + 1).value = v; });
    for (let k = 0; k < 12; k++) {
      const L = col(H.mc + k);
      hc.getCell(r, H.mc + k).value = {
        formula: `IF(DATE(YEAR($E${r}),MONTH($E${r}),1)<=${L}$${H.head},N($C${r})*N($D${r})/12,0)`,
      };
    }
    hc.getCell(r, H.mc + 12).value = { formula: `SUM(${HC}${r}:${HN}${r})` };
  }
  const hFmt = { 3: '0', 4: USD, 5: 'mmm-yy' };
  for (let c = H.mc; c <= H.mc + 12; c++) hFmt[c] = USD;
  bodyBlock(hc, H.first, H.last, 1, H.mc + 12, hFmt);
  for (let r = H.first; r <= H.last; r++) {
    [1, 2, 3, 4, 5].forEach((c) => markInput(hc, r, c));
    hc.getCell(r, 3).numFmt = '0';
    hc.getCell(r, 3).alignment = { horizontal: 'center' };
    hc.getCell(r, 4).numFmt = USD;
    hc.getCell(r, 5).numFmt = 'mmm-yy';
    hc.getCell(r, 5).alignment = { horizontal: 'right' };
    hc.getCell(r, H.mc + 12).font = body({ bold: true });
  }
  hc.dataValidations.add(`B${H.first}:B${H.last}`, {
    type: 'list', allowBlank: true, formulae: [deptList],
    showErrorMessage: true, errorStyle: 'stop', errorTitle: 'Department',
    error: 'Choose a department from the list on the Assumptions sheet.',
  });
  hc.dataValidations.add(`C${H.first}:C${H.last}`, {
    type: 'whole', operator: 'between', allowBlank: true, formulae: [0, 500],
    showErrorMessage: true, errorStyle: 'stop', errorTitle: 'Heads',
    error: 'Enter the number of people in this role as a whole number.',
  });
  hc.dataValidations.add(`E${H.first}:E${H.last}`, {
    type: 'date', operator: 'greaterThan', allowBlank: true, formulae: [new Date(Date.UTC(1999, 11, 31))],
    showErrorMessage: true, errorStyle: 'stop', errorTitle: 'Start month',
    error: 'Enter any date in the month the role starts, or leave it blank.',
  });
  const sal = H.last + 1;
  const onc = H.last + 2;
  const pay = H.last + 3;
  const heads = H.last + 5;
  hc.getCell(sal, 1).value = 'Salaries and wages';
  hc.getCell(onc, 1).value = 'Payroll taxes and benefits';
  hc.getCell(pay, 1).value = 'Total payroll cost';
  for (let c = H.mc; c <= H.mc + 12; c++) {
    const L = col(c);
    hc.getCell(sal, c).value = { formula: `SUM(${L}${H.first}:${L}${H.last})` };
    hc.getCell(onc, c).value = c < H.mc + 12
      ? { formula: `${L}${sal}*Assumptions!$B$${AB.oncost}` }
      : { formula: `SUM(${HC}${onc}:${HN}${onc})` };
    hc.getCell(pay, c).value = { formula: `${L}${sal}+${L}${onc}` };
  }
  for (const r of [sal, onc]) {
    for (let c = 1; c <= H.mc + 12; c++) {
      const cell = hc.getCell(r, c);
      cell.font = { name: HEAD_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
      cell.fill = fill(MINT);
      cell.border = box;
      if (c >= H.mc) cell.numFmt = USD;
    }
    hc.getRow(r).height = 18;
  }
  const pf = {};
  for (let c = H.mc; c <= H.mc + 12; c++) pf[c] = USD;
  totalRow(hc, pay, 1, H.mc + 12, pf);
  hc.getCell(heads, 1).value = 'Headcount';
  for (let k = 0; k < 12; k++) {
    const L = col(H.mc + k);
    hc.getCell(heads, H.mc + k).value = {
      formula: `SUMPRODUCT($C$${H.first}:$C$${H.last},--(DATE(YEAR($E$${H.first}:$E$${H.last}),MONTH($E$${H.first}:$E$${H.last}),1)<=${L}$${H.head}))`,
    };
  }
  hc.getCell(heads, H.mc + 12).value = { formula: `${HN}${heads}` };
  bodyBlock(hc, heads, heads, 1, H.mc + 12);
  for (let c = H.mc; c <= H.mc + 12; c++) hc.getCell(heads, c).numFmt = '0';
  hc.getCell(heads, 1).font = body({ bold: true });
  note(hc, heads + 1, 1, 'People in post each month. The Year column shows the headcount at year end.');

  // ---------------- Expenses ----------------
  const E = AB.ex;
  const ex = wb.addWorksheet('Expenses', { properties: { tabColor: { argb: GREEN } } });
  setup(ex, {
    widths: [33, 13, 31, 14, 12, 11, 11, ...Array(12).fill(11), 13],
    freeze: [1, E.head], landscape: true, titleRow: E.head,
  });
  titleBlock(ex, 1, 'Operating Expenses', 'Every cost except payroll, with how it is spread', E.mc + 12);
  note(ex, 3, 1, 'Method: Monthly (Amount every month), Annual (Amount spread evenly), % of revenue (Rate), One-off (Amount in the month given).');
  monthHeader(ex, E.head, ['Expense', 'Department', 'P&L line', 'Method', 'Amount', 'Rate', 'One-off month'],
    E.mc, `Assumptions!$B$${AB.start}`, ['Year']);
  const EC = col(E.mc);
  const EN = col(E.mc + 11);
  for (let r = E.first; r <= E.last; r++) {
    const d = AB_EXPENSES[r - E.first];
    if (d) d.forEach((v, c) => { if (v !== null) ex.getCell(r, c + 1).value = v; });
    for (let k = 0; k < 12; k++) {
      const L = col(E.mc + k);
      const rev = `Revenue!${col(R.mc + k)}$${R.total}`;
      const annual = k < 11 ? `ROUND(N($E${r})/12,0)` : `N($E${r})-11*ROUND(N($E${r})/12,0)`;
      ex.getCell(r, E.mc + k).value = {
        formula: `IF($D${r}="Monthly",N($E${r}),IF($D${r}="Annual",${annual},` +
          `IF($D${r}="% of revenue",N($F${r})*${rev},` +
          `IF(AND($D${r}="One-off",ISNUMBER($G${r})),IF(EOMONTH($G${r},0)=EOMONTH(${L}$${E.head},0),N($E${r}),0),0))))`,
      };
    }
    ex.getCell(r, E.mc + 12).value = { formula: `SUM(${EC}${r}:${EN}${r})` };
  }
  const eFmt = { 5: USD, 6: PCT, 7: 'mmm-yy' };
  for (let c = E.mc; c <= E.mc + 12; c++) eFmt[c] = USD;
  bodyBlock(ex, E.first, E.last, 1, E.mc + 12, eFmt);
  for (let r = E.first; r <= E.last; r++) {
    [1, 2, 3, 4, 5, 6, 7].forEach((c) => markInput(ex, r, c));
    ex.getCell(r, 5).numFmt = USD;
    ex.getCell(r, 6).numFmt = PCT;
    ex.getCell(r, 7).numFmt = 'mmm-yy';
    ex.getCell(r, 7).alignment = { horizontal: 'right' };
    ex.getCell(r, E.mc + 12).font = body({ bold: true });
  }
  ex.dataValidations.add(`B${E.first}:B${E.last}`, {
    type: 'list', allowBlank: true, formulae: [deptList],
    showErrorMessage: true, errorStyle: 'stop', errorTitle: 'Department',
    error: 'Choose a department from the list on the Assumptions sheet.',
  });
  ex.dataValidations.add(`C${E.first}:C${E.last}`, {
    type: 'list', allowBlank: true, formulae: [plList],
    showErrorMessage: true, errorStyle: 'stop', errorTitle: 'P&L line',
    error: 'Choose a P&L line from the list on the Assumptions sheet.',
  });
  ex.dataValidations.add(`D${E.first}:D${E.last}`, {
    type: 'list', allowBlank: true, formulae: [`"${AB_METHODS.join(',')}"`],
    showErrorMessage: true, errorStyle: 'stop', errorTitle: 'Method',
    error: 'Choose Monthly, Annual, % of revenue or One-off.',
  });
  const exTot = E.last + 1;
  ex.getCell(exTot, 1).value = 'Total';
  const ef = {};
  for (let c = E.mc; c <= E.mc + 12; c++) {
    ex.getCell(exTot, c).value = { formula: `SUM(${col(c)}${E.first}:${col(c)}${E.last})` };
    ef[c] = USD;
  }
  totalRow(ex, exTot, 1, E.mc + 12, ef);

  // ---------------- Budget (the budgeted P&L) ----------------
  const B = AB.bud;
  const bd = wb.addWorksheet('Budget', { properties: { tabColor: { argb: GREEN_DK } } });
  setup(bd, {
    widths: [34, ...Array(12).fill(11), 13, 11],
    freeze: [1, B.head], landscape: true, titleRow: B.head,
  });
  titleBlock(bd, 1, 'Budgeted Profit and Loss', 'Built from Revenue, Headcount and Expenses', B.mc + 13);
  label(bd, 4, 1, 'Company');
  calc(bd, 4, 2, `Assumptions!$B$${AB.company}`, 'General');
  label(bd, 5, 1, 'Budget year from');
  calc(bd, 5, 2, `DATE(YEAR(Assumptions!$B$${AB.start}),MONTH(Assumptions!$B$${AB.start}),1)`, 'mmm-yy', { align: 'right' });
  for (const r of [4, 5]) {
    bd.getCell(r, 2).border = {};
    bd.getCell(r, 2).font = body({ bold: true });
  }
  note(bd, 5, 4, 'Nothing to type here. Every figure comes from the other sheets.');
  monthHeader(bd, B.head, ['Line'], B.mc, `Assumptions!$B$${AB.start}`, ['Year', '% of revenue']);

  const fromRev = (row) => (L, k) => `Revenue!${col(R.mc + k)}${row}`;
  const fromHc = (row) => (L, k) => `Headcount!${col(H.mc + k)}${row}`;
  const exLine = (name) => ({
    key: name, label: name,
    month: (L, k, o) => `SUMIFS(Expenses!${col(E.mc + k)}$${E.first}:${col(E.mc + k)}$${E.last},Expenses!$C$${E.first}:$C$${E.last},$A${o[name]})`,
  });
  const bSpec = [
    { band: 'REVENUE AND GROSS PROFIT' },
    { key: 'rev', label: 'Revenue', month: fromRev(R.total) },
    { key: 'cogs', label: 'Cost of sales', month: fromRev(R.cTotal) },
    { key: 'gp', label: 'Gross profit', profit: true, month: (L, k, o) => `${L}${o.rev}-${L}${o.cogs}` },
    { key: 'gm', label: 'Gross margin', margin: ['gp', 'rev'] },
    { band: 'OPERATING EXPENSES' },
    { key: 'sal', label: 'Salaries and wages', month: fromHc(sal) },
    { key: 'onc', label: 'Payroll taxes and benefits', month: fromHc(onc) },
    ...OPEX_LINES.map(exLine),
    { key: 'opex', label: 'Total operating expenses', total: true,
      month: (L, k, o) => `SUM(${L}${o.sal}:${L}${o[OPEX_LINES[OPEX_LINES.length - 1]]})` },
    { key: 'ebitda', label: 'EBITDA', profit: true, month: (L, k, o) => `${L}${o.gp}-${L}${o.opex}` },
    exLine('Depreciation and amortization'),
    { key: 'ebit', label: 'Operating profit (EBIT)', profit: true,
      month: (L, k, o) => `${L}${o.ebitda}-${L}${o['Depreciation and amortization']}` },
    exLine('Interest expense'),
    { key: 'pbt', label: 'Profit before tax', profit: true,
      month: (L, k, o) => `${L}${o.ebit}-${L}${o['Interest expense']}` },
    { key: 'tax', label: 'Income tax',
      month: (L, k, o) => `IF($${col(B.mc + 12)}$${o.pbt}<=0,0,${L}${o.pbt}*Assumptions!$B$${AB.tax})` },
    { key: 'np', label: 'Net profit', total: true, month: (L, k, o) => `${L}${o.pbt}-${L}${o.tax}` },
    { key: 'nm', label: 'Net margin', margin: ['np', 'rev'] },
  ];
  const bg = statementGrid(bd, bSpec, { head: B.head, first: B.first, firstMonthCol: B.mc, revenueKey: 'rev' });
  const bo = bg.rowOf;
  const BY = bg.Y;

  // ---------------- Summary ----------------
  const sm = wb.addWorksheet('Summary', { properties: { tabColor: { argb: MINT_PALE } } });
  setup(sm, { widths: [31, 14, 14, 14, 14, 14, 13] });
  titleBlock(sm, 1, 'Budget Summary', 'The year by quarter, by department, and the checks', 7);
  label(sm, 4, 1, 'Company');
  calc(sm, 4, 2, `Assumptions!$B$${AB.company}`, 'General');
  sm.getCell(4, 2).border = {};
  sm.getCell(4, 2).font = body({ bold: true });

  sectionHeading(sm, 6, 1, 'The year by quarter');
  headerRow(sm, 7, ['Line', 'Q1', 'Q2', 'Q3', 'Q4', 'Full year', '% of revenue']);
  const QL = [['Revenue', 'rev'], ['Gross profit', 'gp'], ['Total operating expenses', 'opex'],
    ['EBITDA', 'ebitda'], ['Net profit', 'np']];
  QL.forEach(([text, key], i) => {
    const r = 8 + i;
    sm.getCell(r, 1).value = text;
    for (let q = 0; q < 4; q++) {
      const a = col(B.mc + q * 3);
      const b = col(B.mc + q * 3 + 2);
      sm.getCell(r, 2 + q).value = { formula: `SUM(Budget!${a}${bo[key]}:${b}${bo[key]})` };
    }
    sm.getCell(r, 6).value = { formula: `SUM(B${r}:E${r})` };
    sm.getCell(r, 7).value = { formula: `IFERROR(F${r}/F$8,0)` };
  });
  const qEnd = 8 + QL.length - 1;
  bodyBlock(sm, 8, qEnd, 1, 7, { 2: USD, 3: USD, 4: USD, 5: USD, 6: USD, 7: PCT });
  for (let c = 1; c <= 7; c++) sm.getCell(qEnd, c).font = body({ bold: true });
  for (let c = 1; c <= 7; c++) sm.getCell(qEnd, c).numFmt = c === 7 ? PCT : (c > 1 ? USD : 'General');
  const nmR = qEnd + 1;
  const hcR = qEnd + 2;
  sm.getCell(nmR, 1).value = 'Net margin';
  sm.getCell(hcR, 1).value = 'Headcount at quarter end';
  for (let c = 2; c <= 6; c++) {
    const L = col(c);
    sm.getCell(nmR, c).value = { formula: `IFERROR(${L}${qEnd}/${L}8,0)` };
    const mIdx = c < 6 ? (c - 1) * 3 - 1 : 11;
    sm.getCell(hcR, c).value = { formula: `Headcount!${col(H.mc + mIdx)}${heads}` };
  }
  for (let c = 1; c <= 7; c++) {
    const a = sm.getCell(nmR, c);
    a.font = { name: BODY_FONT, size: 9, italic: true, color: { argb: MUTED } };
    a.border = box;
    if (c > 1 && c < 7) a.numFmt = PCT;
    const b = sm.getCell(hcR, c);
    b.font = body();
    b.border = box;
    b.fill = fill(PAPER);
    if (c > 1 && c < 7) b.numFmt = '0';
  }
  sm.addConditionalFormatting({
    ref: `B8:G${nmR}`,
    rules: [{ type: 'cellIs', operator: 'lessThan', formulae: ['0'], priority: 1,
      style: { font: { color: { argb: RED }, bold: true } } }],
  });
  note(sm, hcR + 1, 1, 'Quarters follow the budget year set on Assumptions.');

  const dHead = hcR + 4;
  sectionHeading(sm, dHead - 1, 1, 'By department');
  headerRow(sm, dHead, ['Department', 'Salaries', 'Other costs', 'Total', 'Share of costs', 'People at year end']);
  const dFirst = dHead + 1;
  const dLast = dFirst + AB_DEPTS.length - 1;
  for (let i = 0; i < AB_DEPTS.length; i++) {
    const r = dFirst + i;
    sm.getCell(r, 1).value = { formula: `Assumptions!$A$${AB.deptFirst + i}` };
    sm.getCell(r, 2).value = { formula: `SUMIFS(Headcount!$${HY}$${H.first}:$${HY}$${H.last},Headcount!$B$${H.first}:$B$${H.last},$A${r})` };
    sm.getCell(r, 3).value = { formula: `SUMIFS(Expenses!$${col(E.mc + 12)}$${E.first}:$${col(E.mc + 12)}$${E.last},Expenses!$B$${E.first}:$B$${E.last},$A${r})` };
    sm.getCell(r, 4).value = { formula: `B${r}+C${r}` };
    sm.getCell(r, 5).value = { formula: `IFERROR(D${r}/D$${dLast + 1},0)` };
    sm.getCell(r, 6).value = {
      formula: `SUMPRODUCT(--(Headcount!$B$${H.first}:$B$${H.last}=$A${r}),--(Headcount!$${HN}$${H.first}:$${HN}$${H.last}>0),Headcount!$C$${H.first}:$C$${H.last})`,
    };
  }
  bodyBlock(sm, dFirst, dLast, 1, 6, { 2: USD, 3: USD, 4: USD, 5: PCT, 6: '0' });
  const dTot = dLast + 1;
  sm.getCell(dTot, 1).value = 'Total';
  for (let c = 2; c <= 6; c++) sm.getCell(dTot, c).value = { formula: `SUM(${col(c)}${dFirst}:${col(c)}${dLast})` };
  totalRow(sm, dTot, 1, 6, { 2: USD, 3: USD, 4: USD, 5: PCT, 6: '0' });
  note(sm, dTot + 1, 1, 'Salaries exclude payroll taxes and benefits, which are budgeted for the company as a whole.');

  const cHead = dTot + 3;
  sectionHeading(sm, cHead, 1, 'Checks');
  label(sm, cHead + 1, 1, 'Seasonal shares add to 100%');
  const s1 = sm.getCell(cHead + 1, 2);
  s1.value = { formula: `IF(ROUND(Assumptions!$B$${AB.seasTotal}-1,6)=0,"Agrees","Out by "&TEXT(Assumptions!$B$${AB.seasTotal}-1,"0.0%"))` };
  s1.font = { name: HEAD_FONT, size: 10, bold: true, color: { argb: GREEN_DK } };
  s1.fill = fill(MINT);
  s1.border = box;
  s1.alignment = { horizontal: 'center' };
  label(sm, cHead + 2, 1, 'Every expense has a P&L line');
  const exLines = [...OPEX_LINES, 'Depreciation and amortization', 'Interest expense']
    .map((n) => `Budget!$${BY}$${bo[n]}`).join('-');
  check(sm, cHead + 2, 2, `Expenses!$${col(E.mc + 12)}$${exTot}-${exLines}`);
  label(sm, cHead + 3, 1, 'Every cost has a department');
  check(sm, cHead + 3, 2, `D${dTot}-Headcount!$${HY}$${sal}-Expenses!$${col(E.mc + 12)}$${exTot}`);
  label(sm, cHead + 4, 1, 'Monthly revenue against annual');
  check(sm, cHead + 4, 2, `Revenue!$${RY}$${R.total}-Revenue!$E$${R.total}`);
  for (let i = 1; i <= 4; i++) sm.getCell(cHead + i, 1).font = body();
  note(sm, cHead + 1, 3, 'Each check should say Agrees.');

  // Open on the result, with the inputs a click away.
  await save(wb, 'annual-business-budget.xlsx');
  setTheme('house');
}

// ---------------------------------------------------------------

const BUILDERS = {
  'monthly-budget-planner': () => budgetPlanner(),
  'invoice-template': () => invoice(),
  'project-tracker-gantt': () => projectTracker(),
  'attendance-tracker': () => attendance(),
  'personal-budget-planner': () => personalBudgetPlanner(),
  'debt-payoff-calculator': () => debtPayoff(),
  'purchase-order': () => purchaseOrder(),
  'accounts-payable-register': () => apRegister(),
  'prepaid-expense-schedule': () => prepaidSchedule(),
  'accrued-expenses-schedule': () => accrualsSchedule(),
  'audit-sample-selector': () => auditSample(),
  'profit-and-loss-statement': () => profitAndLoss(),
  'annual-business-budget': () => annualBudget(),
};

/**
 * With no arguments every template is rebuilt. Name one or more templates to
 * rebuild only those, so adding a workbook does not rewrite the others:
 *   node scripts/build-templates.js audit-sample-selector
 */
async function main() {
  if (!fs.existsSync(OUT)) fs.mkdirSync(OUT, { recursive: true });
  const wanted = process.argv.slice(2);
  for (const w of wanted) if (!BUILDERS[w]) throw new Error(`Unknown template: ${w}`);
  console.log('Building templates:');
  for (const [name, build] of Object.entries(BUILDERS)) {
    if (wanted.length && !wanted.includes(name)) continue;
    await build();
  }
  console.log("Done.");
}

// Exported so the verification script can compute expected values from the same
// source arrays, rather than from the formulas it is supposed to be checking.
module.exports = { MONTHS, INCOME_LINES, EXPENSE_LINES, CATEGORIES, P,
                    DEBTS, EXTRA_PAYMENT, START_SERIAL, HORIZON, D, S,
                    PO_SETTINGS, PO_LINES, PO_LOG, PO_BUCKETS, PO };

if (require.main === module) {
  main().catch((e) => {
    console.error(e);
    process.exit(1);
  });
}
