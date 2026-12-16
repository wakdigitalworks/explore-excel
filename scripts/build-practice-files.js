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

function setup(ws, widths) {
  ws.views = [{ showGridLines: false, state: 'frozen', ySplit: 1 }];
  widths.forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  ws.properties.defaultRowHeight = 16;
}

function header(ws, col, text) {
  const c = ws.getCell(1, col);
  c.value = text;
  c.font = font({ bold: true, color: { argb: WHITE } });
  c.fill = fill(GREEN);
  c.border = box;
  c.alignment = { vertical: 'middle' };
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
      if (typeof v === 'string') c.alignment = { horizontal: 'left' };
    });
  });
}

/** Number format for a formula's result: dates stay dates, money stays money. */
function resultFormat(demo, formula, value) {
  if (typeof value !== 'number') return undefined;
  if (/^=EOMONTH|EOMONTH\(.*\)\s*\+/.test(formula)) return DATE_FMT;
  return undefined;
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
      c.alignment = { horizontal: 'left', vertical: 'top' };
      if (numFmt) c.numFmt = numFmt;
    }
  }
}

function text(ws, row, col, value, opts = {}) {
  const c = ws.getCell(row, col);
  c.value = value;
  c.font = font(opts.font);
  c.alignment = { wrapText: true, vertical: 'top', ...(opts.align || {}) };
  if (opts.fill) c.fill = fill(opts.fill);
  return c;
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
  setup(ex, [16, 16, 16, 14, 3, 30, 20, 64]);
  writeData(ex, demo);
  header(ex, 6, 'Example from the page');
  header(ex, 7, 'Result');
  header(ex, 8, 'Formula');
  let r = 2;
  for (const p of demo.presets) {
    const rows = engineRows(sheet, p.formula);
    if (!rows) throw new Error(`${slug}: engine can't evaluate ${p.formula}`);
    text(ex, r, 6, p.label);
    writeFormula(ex, r, 7, p.formula, rows, resultFormat(demo, p.formula, rows[0][0]));
    text(ex, r, 8, p.formula, { font: { name: 'Consolas', color: { argb: MUTED } } });
    r += blockHeight(rows);
  }
  r++;
  text(ex, r, 6, `This is the data from the ${fm.name} page on exploreexcel.com. Change any number in A2:D7 and every result updates. The Exercises sheet has tasks to try on the same data.`, { font: { color: { argb: MUTED } } });
  ex.getRow(r).height = 54;

  // ----- Exercises and Answers -----
  const xs = wb.addWorksheet('Exercises', { properties: { tabColor: { argb: GREEN_DK } } });
  const an = wb.addWorksheet('Answers', { properties: { tabColor: { argb: MUTED } } });
  for (const ws of [xs, an]) {
    setup(ws, [16, 16, 16, 14, 3, 5, 52, 12, 22, 18, 18, 18]);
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
      text(ws, r, 6, i + 1, { align: { horizontal: 'center' } });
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
    an.getColumn(8).width = 58;
    writeFormula(an, r, 9, e.formula, rows, fmt);

    r += blockHeight(rows);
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
  text(xs, r, 7, 'Type a formula in the cream cell in column I. Column H says Correct when your result matches the Answers sheet. A list only needs its first value to match. There is often more than one right formula.', { font: { color: { argb: MUTED } } });
  xs.getRow(r).height = 42;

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
