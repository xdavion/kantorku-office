import { CellStyle, SheetData, WorkbookModel } from '../types/office';
import { parseCellKey, toCellKey } from '../utils/fileHelpers';

type EvalValue = number | string | boolean;

interface EvalContext {
  workbook: WorkbookModel;
  sheetIndex: number;
  visiting: Set<string>;
}

function toNum(v: EvalValue): number {
  if (typeof v === 'number') return Number.isFinite(v) ? v : 0;
  if (typeof v === 'boolean') return v ? 1 : 0;
  const cleaned = String(v).trim().replace(/,/g, '');
  if (cleaned === '') return 0;
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : NaN;
}

function isErrorVal(v: EvalValue): boolean {
  return typeof v === 'string' && v.startsWith('#') && v.endsWith('!');
}

function resolveSheet(ctx: EvalContext, sheetName?: string): { sheet: SheetData; idx: number } | null {
  if (!sheetName) {
    const sheet = ctx.workbook.sheets[ctx.sheetIndex];
    return sheet ? { sheet, idx: ctx.sheetIndex } : null;
  }
  const clean = sheetName.replace(/^'|'$/g, '').toLowerCase();
  const idx = ctx.workbook.sheets.findIndex((s) => s.name.toLowerCase() === clean);
  if (idx < 0) return null;
  return { sheet: ctx.workbook.sheets[idx], idx };
}

function getCellEvaluated(ctx: EvalContext, key: string, sheetName?: string): EvalValue {
  const target = resolveSheet(ctx, sheetName);
  if (!target) return '#REF!';
  const normalizedKey = key.replace(/\$/g, '').toUpperCase();
  const visitKey = `${target.idx}!${normalizedKey}`;
  if (ctx.visiting.has(visitKey)) return '#REF!';

  const cell = target.sheet.cells[normalizedKey];
  if (!cell || cell.raw === '') return '';

  const raw = cell.raw.trim();
  if (!raw.startsWith('=')) {
    if (raw.toUpperCase() === 'TRUE') return true;
    if (raw.toUpperCase() === 'FALSE') return false;
    const asNum = Number(raw);
    if (raw !== '' && !Number.isNaN(asNum) && Number.isFinite(asNum)) return asNum;
    return cell.raw;
  }

  ctx.visiting.add(visitKey);
  try {
    return evaluateFormulaExpression(raw.slice(1), {
      workbook: ctx.workbook,
      sheetIndex: target.idx,
      visiting: ctx.visiting,
    });
  } finally {
    ctx.visiting.delete(visitKey);
  }
}

function expandRangeValues(ctx: EvalContext, rangeExpr: string): EvalValue[] {
  let sheetName: string | undefined;
  let ref = rangeExpr.trim();
  const bangIdx = ref.indexOf('!');
  if (bangIdx >= 0) {
    sheetName = ref.slice(0, bangIdx);
    ref = ref.slice(bangIdx + 1);
  }
  const parts = ref.split(':');
  if (parts.length !== 2) {
    return [getCellEvaluated(ctx, ref, sheetName)];
  }
  const start = parseCellKey(parts[0]);
  const end = parseCellKey(parts[1]);
  if (!start || !end) return ['#REF!'];

  const minC = Math.min(start.col, end.col);
  const maxC = Math.max(start.col, end.col);
  const minR = Math.min(start.row, end.row);
  const maxR = Math.max(start.row, end.row);
  const vals: EvalValue[] = [];
  for (let r = minR; r <= maxR; r++) {
    for (let c = minC; c <= maxC; c++) {
      vals.push(getCellEvaluated(ctx, toCellKey(c, r), sheetName));
    }
  }
  return vals;
}

function expandRangeMatrix(ctx: EvalContext, rangeExpr: string): EvalValue[][] {
  let sheetName: string | undefined;
  let ref = rangeExpr.trim();
  const bangIdx = ref.indexOf('!');
  if (bangIdx >= 0) {
    sheetName = ref.slice(0, bangIdx);
    ref = ref.slice(bangIdx + 1);
  }
  const parts = ref.split(':');
  if (parts.length !== 2) return [[getCellEvaluated(ctx, ref, sheetName)]];
  const start = parseCellKey(parts[0]);
  const end = parseCellKey(parts[1]);
  if (!start || !end) return [];
  const minC = Math.min(start.col, end.col);
  const maxC = Math.max(start.col, end.col);
  const minR = Math.min(start.row, end.row);
  const maxR = Math.max(start.row, end.row);
  const rows: EvalValue[][] = [];
  for (let r = minR; r <= maxR; r++) {
    const row: EvalValue[] = [];
    for (let c = minC; c <= maxC; c++) {
      row.push(getCellEvaluated(ctx, toCellKey(c, r), sheetName));
    }
    rows.push(row);
  }
  return rows;
}

function splitArgs(expr: string): string[] {
  const args: string[] = [];
  let depth = 0;
  let inQuote = false;
  let cur = '';
  for (let i = 0; i < expr.length; i++) {
    const ch = expr[i];
    if (ch === '"') {
      inQuote = !inQuote;
      cur += ch;
    } else if (!inQuote && ch === '(') {
      depth++;
      cur += ch;
    } else if (!inQuote && ch === ')') {
      depth--;
      cur += ch;
    } else if (!inQuote && depth === 0 && (ch === ',' || ch === ';')) {
      args.push(cur.trim());
      cur = '';
    } else {
      cur += ch;
    }
  }
  if (cur.trim() !== '' || args.length > 0) {
    args.push(cur.trim());
  }
  return args;
}

function matchCriteria(val: EvalValue, criteriaRaw: EvalValue): boolean {
  const critStr = String(criteriaRaw).trim();
  const opMatch = /^(>=|<=|<>|>|<|=)(.*)$/.exec(critStr);
  if (opMatch) {
    const op = opMatch[1];
    const rhsStr = opMatch[2].trim();
    const lhsNum = toNum(val);
    const rhsNum = Number(rhsStr);
    const bothNum = !Number.isNaN(lhsNum) && rhsStr !== '' && !Number.isNaN(rhsNum);
    if (bothNum) {
      if (op === '>=') return lhsNum >= rhsNum;
      if (op === '<=') return lhsNum <= rhsNum;
      if (op === '<>') return lhsNum !== rhsNum;
      if (op === '>') return lhsNum > rhsNum;
      if (op === '<') return lhsNum < rhsNum;
      if (op === '=') return lhsNum === rhsNum;
    }
    const l = String(val).toLowerCase();
    const r = rhsStr.toLowerCase();
    if (op === '=') return l === r;
    if (op === '<>') return l !== r;
    return false;
  }
  if (typeof val === 'number' && !Number.isNaN(Number(critStr)) && critStr !== '') {
    return val === Number(critStr);
  }
  return String(val).toLowerCase() === critStr.toLowerCase();
}

function collectNumericArgs(ctx: EvalContext, rawArgs: string[]): number[] {
  const nums: number[] = [];
  for (const arg of rawArgs) {
    if (!arg) continue;
    if (/^('?[^'!]+?'?!)?\$?[A-Za-z]+\$?\d+:\$?[A-Za-z]+\$?\d+$/.test(arg)) {
      const vals = expandRangeValues(ctx, arg);
      for (const v of vals) {
        if (typeof v === 'number' && Number.isFinite(v)) nums.push(v);
      }
    } else {
      const v = evaluateFormulaExpression(arg, ctx);
      const n = toNum(v);
      if (!Number.isNaN(n) && v !== '') nums.push(n);
    }
  }
  return nums;
}

function evalFunction(name: string, rawArgs: string[], ctx: EvalContext): EvalValue {
  const fn = name.toUpperCase();

  switch (fn) {
    case 'SUM': {
      const nums = collectNumericArgs(ctx, rawArgs);
      return nums.reduce((a, b) => a + b, 0);
    }
    case 'AVERAGE':
    case 'AVG': {
      const nums = collectNumericArgs(ctx, rawArgs);
      return nums.length === 0 ? '#DIV/0!' : nums.reduce((a, b) => a + b, 0) / nums.length;
    }
    case 'MIN': {
      const nums = collectNumericArgs(ctx, rawArgs);
      return nums.length === 0 ? 0 : Math.min(...nums);
    }
    case 'MAX': {
      const nums = collectNumericArgs(ctx, rawArgs);
      return nums.length === 0 ? 0 : Math.max(...nums);
    }
    case 'COUNT': {
      return collectNumericArgs(ctx, rawArgs).length;
    }
    case 'COUNTA': {
      let count = 0;
      for (const arg of rawArgs) {
        if (/^('?[^'!]+?'?!)?\$?[A-Za-z]+\$?\d+:\$?[A-Za-z]+\$?\d+$/.test(arg)) {
          count += expandRangeValues(ctx, arg).filter((v) => v !== '').length;
        } else {
          const v = evaluateFormulaExpression(arg, ctx);
          if (v !== '') count++;
        }
      }
      return count;
    }
    case 'MEDIAN': {
      const nums = collectNumericArgs(ctx, rawArgs).sort((a, b) => a - b);
      if (nums.length === 0) return 0;
      const mid = Math.floor(nums.length / 2);
      return nums.length % 2 === 0 ? (nums[mid - 1] + nums[mid]) / 2 : nums[mid];
    }
    case 'PRODUCT': {
      const nums = collectNumericArgs(ctx, rawArgs);
      return nums.length === 0 ? 0 : nums.reduce((a, b) => a * b, 1);
    }
    case 'ROUND': {
      const n = toNum(evaluateFormulaExpression(rawArgs[0] || '0', ctx));
      const d = toNum(evaluateFormulaExpression(rawArgs[1] || '0', ctx));
      const f = Math.pow(10, d);
      return Math.round(n * f) / f;
    }
    case 'ROUNDUP': {
      const n = toNum(evaluateFormulaExpression(rawArgs[0] || '0', ctx));
      const d = toNum(evaluateFormulaExpression(rawArgs[1] || '0', ctx));
      const f = Math.pow(10, d);
      return Math.ceil(n * f) / f;
    }
    case 'ROUNDDOWN': {
      const n = toNum(evaluateFormulaExpression(rawArgs[0] || '0', ctx));
      const d = toNum(evaluateFormulaExpression(rawArgs[1] || '0', ctx));
      const f = Math.pow(10, d);
      return Math.floor(n * f) / f;
    }
    case 'ABS':
      return Math.abs(toNum(evaluateFormulaExpression(rawArgs[0] || '0', ctx)));
    case 'SQRT': {
      const n = toNum(evaluateFormulaExpression(rawArgs[0] || '0', ctx));
      return n < 0 ? '#NUM!' : Math.sqrt(n);
    }
    case 'INT':
      return Math.floor(toNum(evaluateFormulaExpression(rawArgs[0] || '0', ctx)));
    case 'POWER': {
      const base = toNum(evaluateFormulaExpression(rawArgs[0] || '0', ctx));
      const exp = toNum(evaluateFormulaExpression(rawArgs[1] || '1', ctx));
      return Math.pow(base, exp);
    }
    case 'MOD': {
      const a = toNum(evaluateFormulaExpression(rawArgs[0] || '0', ctx));
      const b = toNum(evaluateFormulaExpression(rawArgs[1] || '1', ctx));
      return b === 0 ? '#DIV/0!' : a % b;
    }
    case 'IF': {
      const cond = evaluateFormulaExpression(rawArgs[0] || 'FALSE', ctx);
      const truthy = typeof cond === 'boolean' ? cond : typeof cond === 'number' ? cond !== 0 : String(cond).toUpperCase() === 'TRUE';
      if (truthy) {
        return rawArgs[1] !== undefined ? evaluateFormulaExpression(rawArgs[1], ctx) : true;
      }
      return rawArgs[2] !== undefined ? evaluateFormulaExpression(rawArgs[2], ctx) : false;
    }
    case 'IFERROR': {
      const val = evaluateFormulaExpression(rawArgs[0] || '', ctx);
      if (isErrorVal(val)) {
        return rawArgs[1] !== undefined ? evaluateFormulaExpression(rawArgs[1], ctx) : '';
      }
      return val;
    }
    case 'AND':
      return rawArgs.every((a) => Boolean(evaluateFormulaExpression(a, ctx)));
    case 'OR':
      return rawArgs.some((a) => Boolean(evaluateFormulaExpression(a, ctx)));
    case 'NOT':
      return !Boolean(evaluateFormulaExpression(rawArgs[0] || 'FALSE', ctx));
    case 'SUMIF': {
      const rangeVals = expandRangeValues(ctx, rawArgs[0] || '');
      const crit = evaluateFormulaExpression(rawArgs[1] || '', ctx);
      const sumVals = rawArgs[2] ? expandRangeValues(ctx, rawArgs[2]) : rangeVals;
      let total = 0;
      for (let i = 0; i < rangeVals.length; i++) {
        if (matchCriteria(rangeVals[i], crit)) {
          const n = toNum(sumVals[i] ?? 0);
          if (!Number.isNaN(n)) total += n;
        }
      }
      return total;
    }
    case 'COUNTIF': {
      const rangeVals = expandRangeValues(ctx, rawArgs[0] || '');
      const crit = evaluateFormulaExpression(rawArgs[1] || '', ctx);
      return rangeVals.filter((v) => matchCriteria(v, crit)).length;
    }
    case 'CONCAT':
    case 'CONCATENATE': {
      return rawArgs
        .map((a) => {
          if (/^('?[^'!]+?'?!)?\$?[A-Za-z]+\$?\d+:\$?[A-Za-z]+\$?\d+$/.test(a)) {
            return expandRangeValues(ctx, a).join('');
          }
          return String(evaluateFormulaExpression(a, ctx));
        })
        .join('');
    }
    case 'LEN':
      return String(evaluateFormulaExpression(rawArgs[0] || '', ctx)).length;
    case 'UPPER':
      return String(evaluateFormulaExpression(rawArgs[0] || '', ctx)).toUpperCase();
    case 'LOWER':
      return String(evaluateFormulaExpression(rawArgs[0] || '', ctx)).toLowerCase();
    case 'TRIM':
      return String(evaluateFormulaExpression(rawArgs[0] || '', ctx)).trim();
    case 'LEFT': {
      const s = String(evaluateFormulaExpression(rawArgs[0] || '', ctx));
      const n = toNum(evaluateFormulaExpression(rawArgs[1] || '1', ctx));
      return s.slice(0, Math.max(0, n));
    }
    case 'RIGHT': {
      const s = String(evaluateFormulaExpression(rawArgs[0] || '', ctx));
      const n = toNum(evaluateFormulaExpression(rawArgs[1] || '1', ctx));
      return n <= 0 ? '' : s.slice(-n);
    }
    case 'MID': {
      const s = String(evaluateFormulaExpression(rawArgs[0] || '', ctx));
      const start = Math.max(1, toNum(evaluateFormulaExpression(rawArgs[1] || '1', ctx)));
      const len = Math.max(0, toNum(evaluateFormulaExpression(rawArgs[2] || '0', ctx)));
      return s.slice(start - 1, start - 1 + len);
    }
    case 'VLOOKUP': {
      const needle = evaluateFormulaExpression(rawArgs[0] || '', ctx);
      const table = expandRangeMatrix(ctx, rawArgs[1] || '');
      const colIdx = toNum(evaluateFormulaExpression(rawArgs[2] || '1', ctx)) - 1;
      for (const row of table) {
        if (String(row[0] ?? '').toLowerCase() === String(needle).toLowerCase()) {
          return row[colIdx] ?? '#REF!';
        }
      }
      return '#N/A';
    }
    case 'TODAY':
      return new Date().toLocaleDateString('id-ID');
    case 'NOW':
      return new Date().toLocaleString('id-ID');
    default:
      return '#NAME?';
  }
}

interface Token {
  type: 'num' | 'str' | 'ident' | 'op' | 'lparen' | 'rparen';
  val: string;
}

function tokenize(expr: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  while (i < expr.length) {
    const ch = expr[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    if (ch === '"') {
      let s = '';
      i++;
      while (i < expr.length && expr[i] !== '"') {
        s += expr[i++];
      }
      i++;
      tokens.push({ type: 'str', val: s });
      continue;
    }
    if (/[0-9.]/.test(ch)) {
      let n = '';
      while (i < expr.length && /[0-9.]/.test(expr[i])) {
        n += expr[i++];
      }
      tokens.push({ type: 'num', val: n });
      continue;
    }
    if (ch === '(') {
      tokens.push({ type: 'lparen', val: '(' });
      i++;
      continue;
    }
    if (ch === ')') {
      tokens.push({ type: 'rparen', val: ')' });
      i++;
      continue;
    }
    const two = expr.slice(i, i + 2);
    if (['>=', '<=', '<>'].includes(two)) {
      tokens.push({ type: 'op', val: two });
      i += 2;
      continue;
    }
    if (['+', '-', '*', '/', '^', '&', '=', '<', '>'].includes(ch)) {
      tokens.push({ type: 'op', val: ch });
      i++;
      continue;
    }
    // Identifier / Function / Sheet!Cell
    if (/[A-Za-z_$']/.test(ch)) {
      let id = '';
      if (ch === "'") {
        id += expr[i++];
        while (i < expr.length && expr[i] !== "'") {
          id += expr[i++];
        }
        if (i < expr.length) id += expr[i++];
      }
      while (i < expr.length && /[A-Za-z0-9_$!:]/.test(expr[i])) {
        id += expr[i++];
      }
      tokens.push({ type: 'ident', val: id });
      continue;
    }
    i++;
  }
  return tokens;
}

function evaluateFormulaExpression(expr: string, ctx: EvalContext): EvalValue {
  const trimmed = expr.trim();
  if (!trimmed) return '';

  // Handle top-level function call directly so ranges inside args work natively
  const tokens = tokenize(trimmed);
  let pos = 0;

  function peek(): Token | undefined {
    return tokens[pos];
  }
  function consume(): Token {
    return tokens[pos++];
  }

  function parseComparison(): EvalValue {
    let left = parseConcat();
    while (peek()?.type === 'op' && ['=', '<>', '<', '<=', '>', '>='].includes(peek()!.val)) {
      const op = consume().val;
      const right = parseConcat();
      if (isErrorVal(left)) return left;
      if (isErrorVal(right)) return right;
      const ln = toNum(left);
      const rn = toNum(right);
      const useNum = typeof left === 'number' || typeof right === 'number';
      if (op === '=') left = useNum && !Number.isNaN(ln) && !Number.isNaN(rn) ? ln === rn : String(left).toLowerCase() === String(right).toLowerCase();
      else if (op === '<>') left = useNum && !Number.isNaN(ln) && !Number.isNaN(rn) ? ln !== rn : String(left).toLowerCase() !== String(right).toLowerCase();
      else if (op === '<') left = ln < rn;
      else if (op === '<=') left = ln <= rn;
      else if (op === '>') left = ln > rn;
      else if (op === '>=') left = ln >= rn;
    }
    return left;
  }

  function parseConcat(): EvalValue {
    let left = parseAddSub();
    while (peek()?.type === 'op' && peek()!.val === '&') {
      consume();
      const right = parseAddSub();
      if (isErrorVal(left)) return left;
      if (isErrorVal(right)) return right;
      left = `${left}${right}`;
    }
    return left;
  }

  function parseAddSub(): EvalValue {
    let left = parseMulDiv();
    while (peek()?.type === 'op' && (peek()!.val === '+' || peek()!.val === '-')) {
      const op = consume().val;
      const right = parseMulDiv();
      if (isErrorVal(left)) return left;
      if (isErrorVal(right)) return right;
      const a = toNum(left);
      const b = toNum(right);
      if (Number.isNaN(a) || Number.isNaN(b)) return '#VALUE!';
      left = op === '+' ? a + b : a - b;
    }
    return left;
  }

  function parseMulDiv(): EvalValue {
    let left = parsePower();
    while (peek()?.type === 'op' && (peek()!.val === '*' || peek()!.val === '/')) {
      const op = consume().val;
      const right = parsePower();
      if (isErrorVal(left)) return left;
      if (isErrorVal(right)) return right;
      const a = toNum(left);
      const b = toNum(right);
      if (Number.isNaN(a) || Number.isNaN(b)) return '#VALUE!';
      if (op === '/' && b === 0) return '#DIV/0!';
      left = op === '*' ? a * b : a / b;
    }
    return left;
  }

  function parsePower(): EvalValue {
    let left = parseUnary();
    while (peek()?.type === 'op' && peek()!.val === '^') {
      consume();
      const right = parseUnary();
      if (isErrorVal(left)) return left;
      if (isErrorVal(right)) return right;
      const a = toNum(left);
      const b = toNum(right);
      if (Number.isNaN(a) || Number.isNaN(b)) return '#VALUE!';
      left = Math.pow(a, b);
    }
    return left;
  }

  function parseUnary(): EvalValue {
    if (peek()?.type === 'op' && (peek()!.val === '-' || peek()!.val === '+')) {
      const op = consume().val;
      const v = parseUnary();
      if (isErrorVal(v)) return v;
      const n = toNum(v);
      if (Number.isNaN(n)) return '#VALUE!';
      return op === '-' ? -n : n;
    }
    return parsePrimary();
  }

  function parsePrimary(): EvalValue {
    const tok = peek();
    if (!tok) return 0;

    if (tok.type === 'num') {
      consume();
      return Number(tok.val);
    }
    if (tok.type === 'str') {
      consume();
      return tok.val;
    }
    if (tok.type === 'lparen') {
      consume();
      const val = parseComparison();
      if (peek()?.type === 'rparen') consume();
      return val;
    }
    if (tok.type === 'ident') {
      consume();
      // Function call?
      if (peek()?.type === 'lparen') {
        consume();
        // Rebuild inner arg string up to matching rparen
        let depth = 1;
        let inner = '';
        while (pos < tokens.length && depth > 0) {
          const t = consume();
          if (t.type === 'lparen') {
            depth++;
            inner += '(';
          } else if (t.type === 'rparen') {
            depth--;
            if (depth > 0) inner += ')';
          } else if (t.type === 'str') {
            inner += `"${t.val}"`;
          } else {
            inner += t.val;
          }
        }
        // Notice tokenizer stripped commas! So let's parse function calls directly from raw string instead
        return '#VALUE!';
      }

      const upper = tok.val.toUpperCase();
      if (upper === 'TRUE') return true;
      if (upper === 'FALSE') return false;

      // Sheet!Cell or Cell ref
      const bangIdx = tok.val.indexOf('!');
      if (bangIdx >= 0) {
        return getCellEvaluated(ctx, tok.val.slice(bangIdx + 1), tok.val.slice(0, bangIdx));
      }
      if (/^\$?[A-Za-z]+\$?\d+$/.test(tok.val)) {
        return getCellEvaluated(ctx, tok.val);
      }
      return '#NAME?';
    }
    return '#VALUE!';
  }

  // Pre-resolve function calls from raw expression string (preserving commas and ranges!)
  const resolved = resolveFunctionsInExpr(trimmed, ctx);
  if (resolved !== trimmed) {
    if (isErrorVal(resolved)) return resolved;
    return evaluateFormulaExpression(resolved, ctx);
  }

  try {
    return parseComparison();
  } catch {
    return '#VALUE!';
  }
}

function resolveFunctionsInExpr(expr: string, ctx: EvalContext): string {
  // Replace innermost function calls FUNC(...) iteratively
  let current = expr;
  let guard = 0;
  while (guard++ < 30) {
    let found = false;
    let inQuote = false;
    for (let i = 0; i < current.length; i++) {
      const ch = current[i];
      if (ch === '"') {
        inQuote = !inQuote;
        continue;
      }
      if (inQuote) continue;
      if (/[A-Za-z]/.test(ch)) {
        let j = i;
        while (j < current.length && /[A-Za-z0-9_]/.test(current[j])) j++;
        if (current[j] === '(') {
          // Find matching ')'
          let depth = 1;
          let k = j + 1;
          let q = false;
          let hasNestedFunc = false;
          while (k < current.length && depth > 0) {
            if (current[k] === '"') q = !q;
            else if (!q) {
              if (current[k] === '(') {
                depth++;
                if (k > 0 && /[A-Za-z0-9_]/.test(current[k - 1])) hasNestedFunc = true;
              } else if (current[k] === ')') {
                depth--;
              }
            }
            k++;
          }
          if (depth === 0 && !hasNestedFunc) {
            const fnName = current.slice(i, j);
            const argsStr = current.slice(j + 1, k - 1);
            const args = splitArgs(argsStr);
            const result = evalFunction(fnName, args, ctx);
            if (isErrorVal(result)) return String(result);
            const literal =
              typeof result === 'string'
                ? `"${result.replace(/"/g, '')}"`
                : typeof result === 'boolean'
                  ? result
                    ? 'TRUE'
                    : 'FALSE'
                  : String(result);
            current = current.slice(0, i) + literal + current.slice(k);
            found = true;
            break;
          }
        }
      }
    }
    if (!found) break;
  }
  return current;
}

export function evaluateCellValue(
  workbook: WorkbookModel,
  sheetIndex: number,
  cellKey: string
): EvalValue {
  const ctx: EvalContext = {
    workbook,
    sheetIndex,
    visiting: new Set<string>(),
  };
  return getCellEvaluated(ctx, cellKey);
}

export function formatCellDisplay(value: EvalValue, style?: CellStyle): string {
  if (value === '' || value === undefined || value === null) return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (typeof value === 'string') return value;

  const fmt = style?.format || 'general';
  if (fmt === 'currency') {
    return new Intl.NumberFormat('id-ID', {
      style: 'currency',
      currency: 'IDR',
      maximumFractionDigits: 0,
    }).format(value);
  }
  if (fmt === 'percent') {
    return `${(value * 100).toFixed(1)}%`;
  }
  if (fmt === 'number') {
    return new Intl.NumberFormat('id-ID', { maximumFractionDigits: 2 }).format(value);
  }
  if (Number.isInteger(value)) return String(value);
  return String(Number(value.toFixed(4)));
}
