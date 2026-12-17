/**
 * Evaluación de fórmulas y recálculo de la hoja.
 * Una pasada recorre todas las fórmulas con caché por celda, detecta referencias
 * circulares y derrama las matrices (ORDENAR, FILTRAR, UNICOS…) en las celdas vecinas.
 */
import { a1 } from '../model/refs';
import { ensureCell, isFormula, MAX_GRID_COLS, MAX_GRID_ROWS, splitKey } from '../model/sheet';
import { compareForSort, typeRank } from '../model/compare';
import { isErr, makeErr, matrix, type Book, type Cell, type CellError, type CellValue, type Matrix, type Sheet } from '../model/types';
import { Fail, resolveFunction, scalar, toNumber, toText, type EvalEnv, type EvalResult, type LazyArg } from './functions';
import { cellAst, parseFormula, type Node } from './parser';

export interface EvalState {
  cache: Map<string, EvalResult>;
  /** Camino de celdas que se están evaluando (para detectar ciclos). */
  path: string[];
  env: EvalEnv;
}

function unknownName(name: string): CellError {
  return makeErr('NAME', `«${name}» no es una función disponible. Consulta la lista en la pestaña Fórmulas.`);
}

function unaryScalar(op: '-' | '+', v: CellValue): CellValue {
  if (isErr(v)) return v;
  const n = toNumber(v);
  return op === '-' ? -n : n;
}

function compare(a: CellValue, b: CellValue): number {
  let x = a;
  let y = b;
  if (x === null) x = typeof y === 'string' ? '' : typeof y === 'boolean' ? false : 0;
  if (y === null) y = typeof x === 'string' ? '' : typeof x === 'boolean' ? false : 0;
  if (typeRank(x) !== typeRank(y)) return typeRank(x) - typeRank(y);
  return compareForSort(x, y, 'asc');
}

function binaryScalar(op: string, a: CellValue, b: CellValue): CellValue {
  if (isErr(a)) return a;
  if (isErr(b)) return b;
  if (op === '&') return toText(a) + toText(b);
  if (op === '=') return compare(a, b) === 0;
  if (op === '<>') return compare(a, b) !== 0;
  if (op === '<') return compare(a, b) < 0;
  if (op === '>') return compare(a, b) > 0;
  if (op === '<=') return compare(a, b) <= 0;
  if (op === '>=') return compare(a, b) >= 0;
  const x = toNumber(a);
  const y = toNumber(b);
  switch (op) {
    case '+':
      return x + y;
    case '-':
      return x - y;
    case '*':
      return x * y;
    case '/':
      return y === 0 ? makeErr('DIV0') : x / y;
    default: {
      const r = Math.pow(x, y);
      return Number.isNaN(r) || !Number.isFinite(r) ? makeErr('NUM') : r;
    }
  }
}

/** Aplica una operación elemento a elemento; los escalares se repiten (difusión estilo Excel). */
function broadcast(fn: (...vals: CellValue[]) => CellValue, ...operands: EvalResult[]): EvalResult {
  if (!operands.some(o => typeof o === 'object' && o !== null && 'rows' in o)) {
    return fn(...(operands as CellValue[]));
  }
  const ms = operands.map(o => (typeof o === 'object' && o !== null && 'rows' in o ? (o as Matrix) : matrix([[o as CellValue]])));
  const height = Math.max(...ms.map(m => m.height));
  const width = Math.max(...ms.map(m => m.width));
  if (ms.some(m => (m.height !== 1 && m.height !== height) || (m.width !== 1 && m.width !== width))) return makeErr('NA', 'Las matrices no tienen el mismo tamaño.');
  const rows: CellValue[][] = [];
  for (let r = 0; r < height; r++) {
    const line: CellValue[] = [];
    for (let c = 0; c < width; c++) {
      line.push(fn(...(ms.map(m => m.rows[m.height === 1 ? 0 : r][m.width === 1 ? 0 : c] ?? null) as CellValue[])));
    }
    rows.push(line);
  }
  return matrix(rows);
}

function evalNode(state: EvalState, node: Node): EvalResult {
  switch (node.k) {
    case 'num':
    case 'str':
    case 'bool':
    case 'err':
      return node.v;
    case 'empty':
      return null;
    case 'unknown':
      return unknownName(node.name);
    case 'ref':
      return cellResult(state, node.ref.row, node.ref.col);
    case 'range': {
      const env = state.env;
      const r1 = node.wholeCols ? 1 : Math.min(node.a.row, node.b.row);
      const r2 = node.wholeCols ? env.sheet.rowCount : Math.max(node.a.row, node.b.row);
      const c1 = Math.min(node.a.col, node.b.col);
      const c2 = Math.max(node.a.col, node.b.col);
      return readRange(state, r1, c1, r2, c2);
    }
    case 'unary': {
      const v = evalNode(state, node.a);
      return broadcast((x: CellValue) => unaryScalar(node.op, x), v);
    }
    case 'postfix': {
      const v = evalNode(state, node.a);
      return broadcast(x => {
        if (isErr(x)) return x;
        return toNumber(x) / 100;
      }, v);
    }
    case 'binary': {
      const a = evalNode(state, node.a);
      const b = evalNode(state, node.b);
      return broadcast((x: CellValue, y: CellValue) => binaryScalar(node.op, x, y), a, b);
    }
    case 'call':
      return callFunction(state, node);
  }
}

/**
 * Funciones que reciben rangos enteros (agregados, búsqueda, matrices dinámicas).
 * Las demás son escalares: si algún argumento es una matriz de varias celdas, se
 * aplican elemento a elemento y el resultado se derrama (IZQUIERDA(A2:A5;1), ESPACIOS(B2:B9)…),
 * igual que en Excel 365.
 */
const ARRAY_FUNCTIONS = new Set([
  'SUM', 'AVERAGE', 'MAX', 'MIN', 'COUNT', 'COUNTA', 'COUNTBLANK', 'SUMPRODUCT', 'PMT',
  'COUNTIF', 'COUNTIFS', 'SUMIF', 'SUMIFS', 'AVERAGEIF', 'AVERAGEIFS', 'MAXIFS', 'MINIFS',
  'VLOOKUP', 'HLOOKUP', 'XLOOKUP', 'INDEX', 'MATCH', 'OFFSET', 'INDIRECT', 'ROWS', 'COLUMNS',
  'SORT', 'SORTBY', 'FILTER', 'UNIQUE', 'SEQUENCE', 'TRANSPOSE', 'TEXTJOIN', 'CHOOSE',
]);

function isMatrix(v: EvalResult | undefined): v is Matrix {
  return typeof v === 'object' && v !== null && 'rows' in v;
}

function callFunction(state: EvalState, node: Extract<Node, { k: 'call' }>): EvalResult {
  const f = resolveFunction(node.name);
  if (!f) return unknownName(node.name);
  const args: LazyArg[] = node.args.map(arg => {
    let memo: { v: EvalResult } | null = null;
    return {
      node: arg,
      get() {
        if (!memo) memo = { v: evalNode(state, arg) };
        return memo.v;
      },
    };
  });
  try {
    // Función escalar con algún rango de varias celdas: difusión elemento a elemento.
    if (!ARRAY_FUNCTIONS.has(f.id)) {
      const values = args.map(arg => arg.get());
      if (values.some(v => isMatrix(v) && v.height * v.width > 1)) {
        return broadcast((...vals: CellValue[]) => {
          const scalarArgs: LazyArg[] = vals.map((v, i) => ({ node: node.args[i] ?? node.args[0], get: () => v }));
          try {
            const r = f.impl(state.env, scalarArgs);
            return isMatrix(r) ? (r.rows[0]?.[0] ?? null) : (r as CellValue);
          } catch (e) {
            // Un error en un elemento solo afecta a ese elemento, como en Excel.
            if (e instanceof Fail) return e.error;
            throw e;
          }
        }, ...values);
      }
    }
    const result = f.impl(state.env, args);
    return result === undefined ? null : result;
  } catch (e) {
    if (e instanceof Fail) return e.error;
    if (e instanceof RangeError) return makeErr('REF', e.message);
    return makeErr('VALUE', e instanceof Error ? e.message : undefined);
  }
}

function readRange(state: EvalState, r1: number, c1: number, r2: number, c2: number): Matrix {
  const rows: CellValue[][] = [];
  for (let r = r1; r <= r2; r++) {
    const line: CellValue[] = [];
    for (let c = c1; c <= c2; c++) line.push(cellResult(state, r, c));
    rows.push(line);
  }
  return matrix(rows);
}

function evalFormulaCell(state: EvalState, cell: Cell, key: string, row: number, col: number): EvalResult {
  const { ast, error } = cellAst(cell, cell);
  if (error || !ast) return makeErr('NAME', error ? `Error de sintaxis: ${error}` : undefined);
  const prevRow = state.env.row;
  const prevCol = state.env.col;
  state.env.row = row;
  state.env.col = col;
  try {
    return evalNode(state, ast);
  } catch (e) {
    if (e instanceof Fail) return e.error;
    if (e instanceof RangeError) return makeErr('NUM', 'La fórmula es demasiado compleja o se llama a sí misma.');
    return makeErr('VALUE', e instanceof Error ? e.message : undefined);
  } finally {
    state.env.row = prevRow;
    state.env.col = prevCol;
  }
}

function cellResult(state: EvalState, row: number, col: number): CellValue {
  const sheet = state.env.sheet;
  const cell = row >= 1 && col >= 1 ? sheet.cells.get(a1(row, col)) : undefined;
  if (!cell) return null;
  if (cell.spilledFrom) return cell.value;
  if (cell.input === '' || !isFormula(cell)) return cell.value;
  const key = a1(row, col);
  // Una celda ya marcada como circular vale 0, aunque en esta pasada tuviera otro valor.
  if (cell.circular) return 0;
  const cached = state.cache.get(key);
  if (cached !== undefined) return scalar(cached);
  const cycleStart = state.path.indexOf(key);
  if (cycleStart >= 0) {
    for (const k of state.path.slice(cycleStart)) {
      const member = sheet.cells.get(k);
      if (member) member.circular = true;
    }
    return 0;
  }
  state.path.push(key);
  try {
    const result = evalFormulaCell(state, cell, key, row, col);
    state.cache.set(key, result);
    return scalar(result);
  } finally {
    state.path.pop();
  }
}

interface PendingSpill {
  key: string;
  cell: Cell;
  m: Matrix;
}

function applySpills(sheet: Sheet, spills: PendingSpill[]): void {
  for (const { key, cell, m } of spills) {
    if (m.height === 0 || m.width === 0) {
      cell.value = makeErr('CALC');
      continue;
    }
    const anchor = splitKey(key);
    if (!anchor) continue;
    let blocked = false;
    for (let r = 0; r < m.height && !blocked; r++) {
      for (let c = 0; c < m.width; c++) {
        if (r === 0 && c === 0) continue;
        const row = anchor.row + r;
        const col = anchor.col + c;
        if (row > MAX_GRID_ROWS || col > MAX_GRID_COLS) {
          blocked = true;
          break;
        }
        const target = sheet.cells.get(a1(row, col));
        if (target && (target.input !== '' || (target.spilledFrom && target.spilledFrom !== key))) {
          blocked = true;
          break;
        }
      }
    }
    if (blocked) {
      cell.value = makeErr('SPILL');
      continue;
    }
    for (let r = 0; r < m.height; r++) {
      for (let c = 0; c < m.width; c++) {
        if (r === 0 && c === 0) continue;
        const target = ensureCell(sheet, anchor.row + r, anchor.col + c);
        target.value = m.rows[r][c];
        target.input = '';
        target.spilledFrom = key;
      }
    }
  }
}

/** Recalcula todas las fórmulas de una hoja. Devuelve avisos (referencias circulares). */
export function recalcSheet(sheet: Sheet, now: Date): string[] {
  for (const cell of sheet.cells.values()) {
    if (cell.circular) cell.circular = undefined;
    if (cell.spilledFrom) {
      delete cell.spilledFrom;
      cell.value = null;
    }
  }
  for (let pass = 0; pass < 2; pass++) {
    for (const cell of sheet.cells.values()) if (cell.circular) cell.circular = undefined;
    const state: EvalState = {
      cache: new Map(),
      path: [],
      env: {
        sheet,
        row: 0,
        col: 0,
        now,
        read: (r1, c1, r2, c2) => readRange(state, r1, c1, r2, c2),
      },
    };
    const spills: PendingSpill[] = [];
    for (const [key, cell] of sheet.cells) {
      if (!isFormula(cell)) continue;
      const p = splitKey(key);
      if (!p) continue;
      const result = evalFormulaCell(state, cell, key, p.row, p.col);
      if (typeof result === 'object' && result !== null && 'rows' in result) {
        spills.push({ key, cell, m: result as Matrix });
        cell.value = (result as Matrix).rows[0]?.[0] ?? null;
      } else {
        cell.value = result as CellValue;
      }
      // Como en Excel, una celda con referencia circular termina mostrando 0.
      if (cell.circular) {
        cell.value = 0;
        state.cache.set(key, 0);
      }
    }
    applySpills(sheet, spills);
  }
  const warnings: string[] = [];
  for (const [key, cell] of sheet.cells) if (cell.circular) warnings.push(`Referencia circular en ${key} (${sheet.name})`);
  return warnings;
}

export function recalcBook(book: Book, now: Date = new Date()): string[] {
  const warnings: string[] = [];
  for (const sheet of book.sheets) warnings.push(...recalcSheet(sheet, now));
  return warnings;
}

/** Evalúa un texto de fórmula como si estuviera en una celda (para pruebas y herramientas). */
export function evaluateText(sheet: Sheet, text: string, at: { row: number; col: number } = { row: 1, col: 1 }, now: Date = new Date()): EvalResult {
  const state: EvalState = {
    cache: new Map(),
    path: [],
    env: {
      sheet,
      row: at.row,
      col: at.col,
      now,
      read: (r1, c1, r2, c2) => readRange(state, r1, c1, r2, c2),
    },
  };
  let ast: Node;
  try {
    ast = parseFormula(text);
  } catch (e) {
    return makeErr('NAME', `Error de sintaxis: ${e instanceof Error ? e.message : String(e)}`);
  }
  try {
    return evalNode(state, ast);
  } catch (e) {
    if (e instanceof Fail) return e.error;
    return makeErr('VALUE', e instanceof Error ? e.message : undefined);
  }
}

/**
 * Entorno de evaluación listo para usar fuera del recálculo (por ejemplo desde VBA):
 * `env.read` lee rangos de la hoja evaluando las fórmulas que encuentre.
 */
export function makeEvalEnv(sheet: Sheet, at: { row: number; col: number } = { row: 1, col: 1 }, now: Date = new Date()): EvalEnv {
  const state: EvalState = {
    cache: new Map(),
    path: [],
    env: { sheet, row: at.row, col: at.col, now, read: () => matrix([[]]) },
  };
  state.env.read = (r1, c1, r2, c2) => readRange(state, r1, c1, r2, c2);
  return state.env;
}
