/**
 * Builds one practice workbook per formula page into public/downloads/practice/.
 *
 * Each workbook has three sheets, all starting from the page's own demo data in
 * A1:D7, so the formulas on the page work in the file exactly as written:
 *
 *   Examples   the page's worked examples, live, with the formula beside each
 *   Exercises  new tasks on the same data, a cell to type in, and a check
 *   Answers    the same tasks with the answer formula filled in
 *
 * The demo data and examples come from content/formulas/*.mdx, so a page and
 * its file cannot drift apart. The exercises live in practice-exercises.js.
 *
 * Every formula cell is written with its result cached, so the file shows real
 * numbers in Protected View and in previews before Excel recalculates. The
 * results come from lib/formula-engine.ts (the same engine as the page) and
 * from the checked answers in practice-exercises.js.
 *
 * Run with:  npm run build:practice
 */

const ExcelJS = require('exceljs');
const matter = require('gray-matter');
const ts = require('typescript');
const path = require('node:path');
const fs = require('node:fs');

const ROOT = path.join(__dirname, '..');
const OUT = path.join(ROOT, 'public', 'downloads', 'practice');
const FORMULAS = path.join(ROOT, 'content', 'formulas');
const EXERCISES = require('./practice-exercises');

// Same palette and conventions as build-templates.js.
const GREEN = 'FF0F6E56';
const GREEN_DK = 'FF0A4A3A';
const MINT = 'FFE1F5EE';
const CREAM = 'FFFFFDF0';
const WHITE = 'FFFFFFFF';
const INK = 'FF141414';
const MUTED = 'FF4A4A48';
const RED = 'FF7A2020';
const LINE = 'FFE4E4E0';
const INPUT = 'FF0000FF';
const FONT = 'Arial';

const fill = (argb) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
const cfFill = (argb) => ({ type: 'pattern', pattern: 'solid', bgColor: { argb } });
const font = (opts = {}) => ({ name: FONT, size: 10, color: { argb: INK }, ...opts });
const thin = { style: 'thin', color: { argb: LINE } };
const box = { top: thin, left: thin, bottom: thin, right: thin };

const DATE_FMT = 'mmm d, yyyy';
const MONEY_FMT = '#,##0.00';

/** Load lib/formula-engine.ts without a TypeScript build step. */
function loadEngine() {
  const src = fs.readFileSync(path.join(ROOT, 'lib', 'formula-engine.ts'), 'utf8');
  const js = ts.transpileModule(src, {
    compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2020 },
  }).outputText;
  const mod = { exports: {} };
  new Function('module', 'exports', 'require', js)(mod, mod.exports, require);
  return mod.exports;
}
const { evaluate } = loadEngine();

/**
 * Functions added after Excel 2010 must be stored with their future-function
 * prefix, or Excel shows #NAME? until the cell is edited.
 */
const PREFIX = {
  XLOOKUP: '_xlfn.XLOOKUP', XMATCH: '_xlfn.XMATCH', FILTER: '_xlfn._xlws.FILTER',
  SORT: '_xlfn._xlws.SORT', SORTBY: '_xlfn.SORTBY', UNIQUE: '_xlfn.UNIQUE',
  IFS: '_xlfn.IFS', SWITCH: '_xlfn.SWITCH', TEXTJOIN: '_xlfn.TEXTJOIN',
  CONCAT: '_xlfn.CONCAT', MAXIFS: '_xlfn.MAXIFS', MINIFS: '_xlfn.MINIFS',
  IFNA: '_xlfn.IFNA', SEQUENCE: '_xlfn.SEQUENCE', LET: '_xlfn.LET',
};
function storeFormula(f) {
  // Leave text inside quotes alone; prefix function names everywhere else.
  return f
    .replace(/^=/, '')
    .split(/("[^"]*")/)
    .map((seg, i) => (i % 2 ? seg : seg.replace(/\b([A-Z][A-Z0-9.]*)\(/g,
      (m, name, off, s) => (s[off - 1] === '.' || !PREFIX[name] ? m : `${PREFIX[name]}(`))))
    .join('');
}

/** Normalize an answer to rows of values. */
function asRows(v) {
  if (Array.isArray(v)) return v.map((r) => (Array.isArray(r) ? r : [r]));
  return [[v]];
}

/** The engine's result for a formula, as rows, or null if it can't evaluate it. */
function engineRows(sheet, formula) {
  const r = evaluate(sheet, formula);
  if (r.spill) return r.spill.map((x) => [x]);
  if (r.error) return [[{ error: r.error }]];
  if (r.value === undefined) return null;
  return [[r.value]];
}

function cellResult(v) {
  if (v && typeof v === 'object' && v.error) return { error: v.error };
  return v;
}

const ROW_H = 15;

function setup(ws, widths) {
  ws.views = [{ showGridLines: false, state: 'frozen', ySplit: 1 }];
  widths.forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  ws.properties.defaultRowHeight = ROW_H;
  ws.getRow(1).height = 20;
}

function header(ws, col, text) {
  const c = ws.getCell(1, col);
  c.value = text;
  c.font = font({ bold: true, color: { argb: WHITE } });
  c.fill = fill(GREEN);
  c.border = box;
  c.alignment = { vertical: 'middle', horizontal: text === '#' ? 'center' : 'left', indent: text === '#' ? 0 : 1 };
}

/** The page's demo data at A1:D7. */
function writeData(ws, demo) {
  demo.headers.forEach((h, j) => header(ws, j + 1, h));
  demo.rows.forEach((row, i) => {
    row.forEach((v, j) => {
      const c = ws.getCell(i + 2, j + 1);
      c.value = v;
      c.font = font();
      c.border = box;
      if ((demo.dates || []).includes(j)) c.numFmt = DATE_FMT;
      else if ((demo.money || []).includes(j)) c.numFmt = MONEY_FMT;
      c.alignment = { vertical: 'top', horizontal: typeof v === 'string' ? 'left' : 'right', indent: 1, wrapText: true };
    });
  });
  // Each data column is as wide as its longest value or header.
  demo.headers.forEach((h, j) => {
    const isDate = (demo.dates || []).includes(j);
    const isMoney = (demo.money || []).includes(j);
    const lengths = [h.length * 1.1, ...demo.rows.map((row) => shownLength(row[j], isDate, isMoney))];
    ws.getColumn(j + 1).width = fitWidth(lengths, 10, 30);
  });
}

/**
 * Number format for a formula's result. Dates stay dates. A whole number from a
 * money column keeps the money format; any other whole number gets a thousands
 * separator; a fraction shows its own decimals, up to two.
 */
function resultFormat(demo, formula, value) {
  if (typeof value !== 'number') return undefined;
  if (/^=EOMONTH|EOMONTH\(.*\)\s*\+/.test(formula)) return DATE_FMT;
  const letters = (demo.money || []).map((j) => String.fromCharCode(65 + j));
  const touchesMoney = letters.some((l) => new RegExp(`\\b${l}\\$?\\d`).test(formula));
  if (Number.isInteger(value)) return touchesMoney ? MONEY_FMT : '#,##0';
  const decimals = Math.min(2, (String(value).split('.')[1] || '').length);
  return decimals === 1 && !touchesMoney ? '#,##0.0' : MONEY_FMT;
}

/**
 * Lines a wrapped value needs in a column of the given width. Excel widths are
 * in digit widths; ordinary Arial text runs a little narrower than digits,
 * Consolas a little wider.
 */
function linesFor(value, width, mono = false) {
  const perChar = mono ? 1.1 : 0.92;
  const usable = Math.max(1, width - 3); // less the indent and cell padding
  return String(value)
    .split('\n')
    .reduce((n, part) => n + Math.max(1, Math.ceil((part.length * perChar) / usable)), 0);
}

/** Make every wrapped cell in a row tall enough to show all of its text. */
function fitRow(ws, row, cells) {
  const lines = Math.max(1, ...cells.map(([v, w, mono]) => linesFor(v, w, mono)));
  if (lines > 1) ws.getRow(row).height = Math.max(16, lines * 13 + 4);
}

/**
 * Merge an item's text cells down over the rows its block takes, so a long
 * task wraps into the block's own rows and the data table beside it keeps its
 * even row heights. Only if the text needs more lines than the block has does
 * the block's last row grow.
 */
function fitBlock(ws, row, rowsInBlock, cells, cols) {
  if (rowsInBlock > 1) for (const c of cols) ws.mergeCells(row, c, row + rowsInBlock - 1, c);
  const lines = Math.max(1, ...cells.map(([v, w, mono]) => linesFor(v, w, mono)));
  const need = lines * 13 + 4;
  const have = rowsInBlock * ROW_H;
  if (need > have) ws.getRow(row + rowsInBlock - 1).height = ROW_H + need - have;
}

/** Characters a value shows as once formatted, for sizing its column. */
function shownLength(v, isDate, isMoney) {
  if (v == null || v === '') return 0;
  if (typeof v === 'object' && v.error) return String(v.error).length;
  if (isDate || v instanceof Date) return 12;
  if (typeof v === 'number') {
    const digits = String(Math.trunc(Math.abs(v))).length;
    const commas = Math.floor((digits - 1) / 3);
    const decimals = isMoney ? 3 : (String(v).split('.')[1] || '').length ? 3 : 0;
    return digits + commas + decimals + (v < 0 ? 2 : 0);
  }
  return String(v).length;
}

/** A width that fits the longest value plus the cell's indent, within limits. */
function fitWidth(lengths, min, max) {
  return Math.min(max, Math.max(min, Math.ceil(Math.max(0, ...lengths) + 4)));
}

/** Landscape, one page wide, header row repeated on every printed page. */
function printSetup(ws, lastCol) {
  ws.pageSetup = {
    paperSize: 1, // US Letter
    orientation: 'landscape',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    horizontalCentered: true,
    margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.3, footer: 0.3 },
    printTitlesRow: '1:1',
    printArea: `A1:${String.fromCharCode(64 + lastCol)}${ws.rowCount}`,
  };
  ws.headerFooter = { oddFooter: '&L&8Explore Excel  ·  exploreexcel.com&R&8&A  ·  page &P of &N' };
}

/**
 * Write a formula with its cached result. A formula that returns several cells
 * is written as an array formula over exactly the range it fills, which every
 * version of Excel opens, and Excel 365 shows the same values.
 */
function writeFormula(ws, row, col, formula, rows, numFmt) {
  const height = rows.length;
  const width = rows[0].length;
  const master = ws.getCell(row, col);
  if (height === 1 && width === 1) {
    master.value = { formula: storeFormula(formula), result: cellResult(rows[0][0]) };
  } else {
    const ref = `${master.address}:${ws.getCell(row + height - 1, col + width - 1).address}`;
    ws.fillFormula(ref, storeFormula(formula), rows.flat().map(cellResult), 'array');
  }
  for (let i = 0; i < height; i++) {
    for (let j = 0; j < width; j++) {
      const c = ws.getCell(row + i, col + j);
      c.font = font();
      const v = rows[i][j];
      c.alignment = { vertical: 'top', horizontal: typeof v === 'number' ? 'right' : 'left', indent: 1, wrapText: typeof v === 'string' };
      if (numFmt) c.numFmt = numFmt;
    }
  }
}

function text(ws, row, col, value, opts = {}) {
  const c = ws.getCell(row, col);
  c.value = value;
  c.font = font(opts.font);
  c.alignment = { wrapText: true, vertical: 'top', horizontal: 'left', indent: 1, ...(opts.align || {}) };
  if (opts.fill) c.fill = fill(opts.fill);
  return c;
}

const EX_W = [16, 16, 16, 14, 3, 32, 18, 60];
const XS_W = [16, 16, 16, 14, 3, 5, 50, 12, 24];
const AN_W = [16, 16, 16, 14, 3, 5, 50, 58, 18];

/** A last sheet in the same layout as the templates' Read me. */
function readMe(wb, fm, slug, count) {
  const ws = wb.addWorksheet('Read me', { properties: { tabColor: { argb: MUTED } } });
  ws.views = [{ showGridLines: false }];
  const WIDTH = 95;
  ws.getColumn(1).width = WIDTH;
  const t = ws.getCell(1, 1);
  t.value = `${fm.name} practice workbook`;
  t.font = font({ size: 15, bold: true, color: { argb: GREEN_DK } });
  ws.getRow(1).height = 24;
  const sub = ws.getCell(2, 1);
  sub.value = `Explore Excel  ·  exploreexcel.com/formulas/${slug}/`;
  sub.font = font({ italic: true, color: { argb: MUTED } });

  // Dynamic array functions are listed on the page as Excel 365 and 2021; spell
  // out the later versions here too.
  const versions = (fm.versions || []).some((v) => /365/.test(v))
    ? 'Excel 365, Excel 2021 and later, and Excel for the web'
    : (fm.versions || []).join(', ');
  const sections = [
    ['What this is', `The data and worked examples from the ${fm.name} page on exploreexcel.com, plus ${count} exercises on the same data. The data starts in A1, so every formula on the page works here exactly as written.`],
    ['The sheets', 'Examples shows each example from the page with its live result and the formula beside it. Exercises gives you a task and a cream cell to type your own formula in. Answers has one formula that works for each task, with its result.'],
    ['Checking your answer', 'Type your formula in the cream cell in column I of Exercises. Column H says Correct when your result matches the Answers sheet and Try again when it does not. A task that returns a list only needs its first value to match. There is often more than one right formula.'],
    ['Changing the data', 'Change any value in A2:D7 and the results update. Each sheet has its own copy of the data, so if you change it on Exercises, make the same change on Answers, or the check will say Try again.'],
  ];
  if (versions && !/^All versions$/i.test(versions)) {
    sections.push(['Excel version', `${fm.name} works in ${versions}. In older versions it shows #NAME?, and the Answers sheet will show #NAME? too.`]);
  }
  let r = 4;
  for (const [h, body] of sections) {
    const hc = ws.getCell(r, 1);
    hc.value = h;
    hc.font = font({ size: 11, bold: true, color: { argb: GREEN_DK } });
    const bc = ws.getCell(r + 1, 1);
    bc.value = body;
    bc.font = font();
    bc.alignment = { wrapText: true, vertical: 'top' };
    ws.getRow(r + 1).height = Math.max(16, linesFor(body, WIDTH) * 13 + 4);
    r += 3;
  }
  ws.pageSetup = {
    paperSize: 1,
    orientation: 'portrait',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    margins: { left: 0.6, right: 0.6, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 },
    printArea: `A1:A${r}`,
  };
}

/** Rows each item takes: its result height, plus one blank row after. */
const blockHeight = (rows) => Math.max(1, rows.length) + 1;

async function build(slug, fm) {
  const demo = fm.demo;
  const sheet = {
    columns: demo.columns, headers: demo.headers, rows: demo.rows,
    money: demo.money, dates: demo.dates,
  };
  const exercises = EXERCISES[slug];
  if (!exercises) throw new Error(`No exercises for ${slug}`);

  const wb = new ExcelJS.Workbook();
  wb.creator = 'Explore Excel';
  wb.company = 'Explore Excel';
  wb.created = new Date();
  wb.calcProperties.fullCalcOnLoad = true;

  // ----- Examples -----
  const ex = wb.addWorksheet('Examples', { properties: { tabColor: { argb: GREEN } } });
  setup(ex, EX_W);
  writeData(ex, demo);
  header(ex, 6, 'Example from the page');
  header(ex, 7, 'Result');
  header(ex, 8, 'Formula');
  const presets = demo.presets.map((p) => {
    const rows = engineRows(sheet, p.formula);
    if (!rows) throw new Error(`${slug}: engine can't evaluate ${p.formula}`);
    return { ...p, rows, fmt: resultFormat(demo, p.formula, rows[0][0]) };
  });
  // The Result column fits its longest value, up to a point; longer text wraps.
  const resultW = fitWidth(
    presets.flatMap((p) => p.rows.flat().map((v) => shownLength(v, p.fmt === DATE_FMT, p.fmt === MONEY_FMT))),
    14, 30,
  );
  ex.getColumn(7).width = resultW;
  let r = 2;
  for (const p of presets) {
    const n = blockHeight(p.rows);
    text(ex, r, 6, p.label);
    writeFormula(ex, r, 7, p.formula, p.rows, p.fmt);
    text(ex, r, 8, p.formula, { font: { name: 'Consolas', color: { argb: MUTED } } });
    const single = p.rows.length === 1 && p.rows[0].length === 1;
    const cells = [[p.label, EX_W[5]], [p.formula, EX_W[7], true]];
    if (single && typeof p.rows[0][0] === 'string') cells.push([p.rows[0][0], resultW]);
    fitBlock(ex, r, n, cells, single ? [6, 7, 8] : [6, 8]);
    r += n;
  }
  printSetup(ex, 8);

  // ----- Exercises and Answers -----
  const xs = wb.addWorksheet('Exercises', { properties: { tabColor: { argb: GREEN_DK } } });
  const an = wb.addWorksheet('Answers', { properties: { tabColor: { argb: MUTED } } });
  for (const ws of [xs, an]) {
    setup(ws, XS_W);
    writeData(ws, demo);
    header(ws, 6, '#');
  }
  header(xs, 7, 'Task');
  header(xs, 8, 'Check');
  header(xs, 9, 'Your formula');
  header(an, 7, 'Task');
  header(an, 8, 'Answer');
  header(an, 9, 'Result');

  r = 2;
  exercises.forEach((e, i) => {
    const rows = asRows(e.answer);
    const eng = engineRows(sheet, e.formula);
    if (eng && JSON.stringify(eng) !== JSON.stringify(rows) && !(eng[0][0] && eng[0][0].error)) {
      console.warn(`  ! ${slug} #${i + 1}: engine gives ${JSON.stringify(eng)}, answer is ${JSON.stringify(rows)}`);
    }
    for (const ws of [xs, an]) {
      text(ws, r, 6, i + 1, { align: { horizontal: 'center', indent: 0 } });
      text(ws, r, 7, e.task);
    }
    const fmt = resultFormat(demo, e.formula, rows[0][0]);

    // Exercises: an input cell, and a check against the Answers sheet.
    const input = xs.getCell(r, 9);
    input.fill = fill(CREAM);
    input.border = box;
    input.font = font({ color: { argb: INPUT } });
    if (fmt) input.numFmt = fmt;
    const ref = `I${r}`;
    xs.getCell(r, 8).value = {
      formula: `IF(ISBLANK(${ref}),"",IF(IFERROR(${ref}=Answers!${ref},FALSE),"Correct","Try again"))`,
      result: '',
    };
    xs.getCell(r, 8).font = font({ bold: true });

    // Answers: the formula as text, and live.
    text(an, r, 8, e.formula, { font: { name: 'Consolas', color: { argb: MUTED } } });
    writeFormula(an, r, 9, e.formula, rows, fmt);
    xs.getCell(r, 8).alignment = { horizontal: 'center', vertical: 'top' };
    const n = blockHeight(rows);
    fitBlock(xs, r, n, [[e.task, XS_W[6]]], [6, 7]);
    fitBlock(an, r, n, [[e.task, AN_W[6]], [e.formula, AN_W[7], true]], [6, 7, 8]);
    r += n;
  });

  xs.addConditionalFormatting({
    ref: `H2:H${r}`,
    rules: [
      { type: 'containsText', operator: 'containsText', text: 'Correct', priority: 1,
        style: { font: { color: { argb: GREEN } }, fill: cfFill(MINT) } },
      { type: 'containsText', operator: 'containsText', text: 'Try again', priority: 2,
        style: { font: { color: { argb: RED } } } },
    ],
  });

  r++;
  const tip = 'Type your formula in the cream cell in column I. Column H says Correct when your result matches the Answers sheet. More on the Read me sheet.';
  xs.mergeCells(r, 7, r, 9);
  text(xs, r, 7, tip, { font: { italic: true, color: { argb: MUTED } } });
  fitRow(xs, r, [[tip, XS_W[6] + XS_W[7] + XS_W[8]]]);
  an.getColumn(8).width = AN_W[7];
  // Result columns on Answers, and the columns an answer spills into on
  // Exercises, fit the longest value they hold.
  const spill = [];
  exercises.forEach((e) => {
    const rows = asRows(e.answer);
    const fmt = resultFormat(demo, e.formula, rows[0][0]);
    rows.forEach((row) => row.forEach((v, k) => {
      (spill[k] = spill[k] || []).push(shownLength(v, fmt === DATE_FMT, fmt === MONEY_FMT));
    }));
  });
  spill.forEach((lengths, k) => {
    an.getColumn(9 + k).width = fitWidth(lengths, 14, 30);
    xs.getColumn(9 + k).width = k === 0 ? XS_W[8] : fitWidth(lengths, 12, 30);
    if (k > 0) header(an, 9 + k, '');
  });
  printSetup(xs, 8 + Math.max(1, spill.length));
  printSetup(an, 8 + Math.max(1, spill.length));

  readMe(wb, fm, slug, exercises.length);

  const file = path.join(OUT, `${slug}-practice.xlsx`);
  await wb.xlsx.writeFile(file);
  console.log(`  ${path.basename(file).padEnd(30)} ${(fs.statSync(file).size / 1024).toFixed(1)} KB`);
}

async function main() {
  fs.mkdirSync(OUT, { recursive: true });
  console.log('Building practice files:');
  const files = fs.readdirSync(FORMULAS).filter((f) => f.endsWith('.mdx')).sort();
  for (const f of files) {
    const { data } = matter(fs.readFileSync(path.join(FORMULAS, f), 'utf8'));
    await build(data.slug || f.replace(/\.mdx$/, ''), data);
  }
  console.log('Done.');
}

if (require.main === module) {
  main().catch((e) => {
    console.error(e);
    process.exit(1);
  });
}

module.exports = { storeFormula };
