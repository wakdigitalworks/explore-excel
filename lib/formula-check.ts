/**
 * A structural check on formulas written by the AI assistant.
 *
 * It does not calculate anything. It catches the mistakes open models make
 * most often, the ones that stop a formula from being entered in Excel at all
 * or that use a function with the wrong shape:
 *
 *   - an odd number of double quotes ( "">30" )
 *   - unbalanced brackets
 *   - the wrong number of arguments for a common function
 *   - XLOOKUP given a column number, VLOOKUP-style ( XLOOKUP(A2, B:C, 2, FALSE) )
 *
 * Returns null when nothing is wrong, or a short description of the first
 * problem, which the route sends back to the model so it can correct itself.
 */

/** [min, max] argument counts. max of Infinity means "any number". */
const ARITY: Record<string, [number, number]> = {
  ABS: [1, 1],
  AND: [1, Infinity],
  AVERAGE: [1, Infinity],
  AVERAGEIF: [2, 3],
  AVERAGEIFS: [3, Infinity],
  CHOOSE: [2, Infinity],
  CONCAT: [1, Infinity],
  COUNT: [1, Infinity],
  COUNTA: [1, Infinity],
  COUNTBLANK: [1, 1],
  COUNTIF: [2, 2],
  COUNTIFS: [2, Infinity],
  DATE: [3, 3],
  DATEDIF: [3, 3],
  DAY: [1, 1],
  EDATE: [2, 2],
  EOMONTH: [2, 2],
  FILTER: [2, 3],
  FIND: [2, 3],
  HLOOKUP: [3, 4],
  IF: [2, 3],
  IFERROR: [2, 2],
  IFNA: [2, 2],
  IFS: [2, Infinity],
  INDEX: [2, 4],
  ISBLANK: [1, 1],
  ISERROR: [1, 1],
  ISNUMBER: [1, 1],
  ISTEXT: [1, 1],
  LEFT: [1, 2],
  LEN: [1, 1],
  LET: [3, Infinity],
  LOWER: [1, 1],
  MATCH: [2, 3],
  MAX: [1, Infinity],
  MAXIFS: [3, Infinity],
  MID: [3, 3],
  MIN: [1, Infinity],
  MINIFS: [3, Infinity],
  MONTH: [1, 1],
  NETWORKDAYS: [2, 3],
  NOT: [1, 1],
  NOW: [0, 0],
  OR: [1, Infinity],
  PROPER: [1, 1],
  RIGHT: [1, 2],
  ROUND: [2, 2],
  ROUNDDOWN: [2, 2],
  ROUNDUP: [2, 2],
  SEARCH: [2, 3],
  SORT: [1, 4],
  SORTBY: [2, Infinity],
  SUBSTITUTE: [3, 4],
  SUM: [1, Infinity],
  SUMIF: [2, 3],
  SUMIFS: [3, Infinity],
  SUMPRODUCT: [1, Infinity],
  SWITCH: [3, Infinity],
  TEXT: [2, 2],
  TEXTJOIN: [3, Infinity],
  TODAY: [0, 0],
  TRIM: [1, 1],
  UNIQUE: [1, 3],
  UPPER: [1, 1],
  VALUE: [1, 1],
  VLOOKUP: [3, 4],
  WEEKDAY: [1, 2],
  WORKDAY: [2, 3],
  XLOOKUP: [3, 6],
  XMATCH: [2, 4],
  YEAR: [1, 1],
};

/** Functions whose arguments come in fixed-size groups after a lead. */
function groupRule(name: string, n: number): string | null {
  switch (name) {
    case 'SUMIFS':
    case 'AVERAGEIFS':
    case 'MAXIFS':
    case 'MINIFS':
      // sum_range, then range/criteria pairs
      return n % 2 === 1 ? null : `${name} needs a range to add, then range and criteria in pairs`;
    case 'COUNTIFS':
      return n % 2 === 0 ? null : 'COUNTIFS needs range and criteria in pairs';
    case 'IFS':
      return n % 2 === 0 ? null : 'IFS needs test and value in pairs';
    case 'LET':
      return n % 2 === 1 ? null : 'LET needs name and value pairs, then a final calculation';
    default:
      return null;
  }
}

const LITERAL_NUMBER = /^-?\d+(\.\d+)?$/;
const LITERAL_BOOL = /^(TRUE|FALSE)$/i;

interface Call {
  name: string;
  args: string[];
  /** Text of the enclosing argument up to this call, restored when it closes. */
  before: string;
}

export function checkFormula(formula: string): string | null {
  const f = formula.trim();
  if (!f.startsWith('=')) return 'the formula must start with =';
  if (f.length < 2) return 'the formula is empty';

  // Quotes: Excel escapes a quote inside a string by doubling it, so a valid
  // formula always has an even number of them.
  const quotes = (f.match(/"/g) ?? []).length;
  if (quotes % 2 !== 0) {
    return 'the double quotes are unbalanced (a text value or criteria like ">30" must open and close with one quote each)';
  }

  // Walk the formula outside strings, tracking brackets and function calls.
  const stack: Call[] = [];
  const calls: Call[] = [];
  let inString = false;
  let current = '';
  let depth = 0;
  let braces = 0;
  let token = '';

  for (let i = 1; i < f.length; i++) {
    const ch = f[i];

    if (inString) {
      if (ch === '"') {
        if (f[i + 1] === '"') {
          current += '""';
          i++;
          continue;
        }
        inString = false;
      }
      current += ch;
      continue;
    }

    if (ch === '"') {
      inString = true;
      current += ch;
      token = '';
      continue;
    }

    if (ch === '(') {
      const name = token.toUpperCase().replace(/^_XLFN\./, '');
      depth++;
      // The text typed so far belongs to the enclosing argument; the new call
      // starts collecting its own arguments.
      stack.push({ name, args: [], before: current });
      current = '';
      token = '';
      continue;
    }

    if (ch === ')') {
      depth--;
      if (depth < 0) return 'there is a closing bracket with no opening bracket';
      const call = stack.pop() as Call;
      call.args.push(current.trim());
      if (call.args.length === 1 && call.args[0] === '') call.args = [];
      calls.push(call);
      current = call.before + '(…)';
      token = '';
      continue;
    }

    // Commas inside an array constant such as {1,2,3} do not separate arguments.
    if (ch === '{') braces++;
    if (ch === '}') braces--;

    if (ch === ',' && braces === 0 && stack.length > 0) {
      stack[stack.length - 1].args.push(current.trim());
      current = '';
      token = '';
      continue;
    }

    current += ch;
    token = /[A-Za-z0-9_.]/.test(ch) ? token + ch : '';
  }

  if (inString) return 'a text value is missing its closing quote';
  if (depth !== 0) return 'the brackets are unbalanced';

  for (const call of calls) {
    const n = call.args.length;
    const arity = ARITY[call.name];
    if (arity) {
      const [min, max] = arity;
      if (n < min || n > max) {
        const want = max === Infinity ? `at least ${min}` : min === max ? `${min}` : `${min} to ${max}`;
        return `${call.name} takes ${want} arguments but was given ${n}`;
      }
      const group = groupRule(call.name, n);
      if (group) return group;
    }

    if (call.name === 'XLOOKUP') {
      const [, lookupArray, returnArray] = call.args;
      for (const [label, arg] of [
        ['lookup_array', lookupArray],
        ['return_array', returnArray],
      ] as const) {
        if (LITERAL_NUMBER.test(arg) || LITERAL_BOOL.test(arg)) {
          return `XLOOKUP's ${label} must be a range, not ${arg} (XLOOKUP takes lookup_value, lookup_array, return_array; it has no column number)`;
        }
      }
    }
  }

  return null;
}
