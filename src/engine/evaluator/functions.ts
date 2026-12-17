/**
 * Funciones de hoja implementadas en el simulador, con sus nombres en español e inglés,
 * la firma que muestra la ayuda y su implementación.
 */
import { compareForSort, typeRank } from '../model/compare';
import { parseRange } from '../model/refs';
import { parseDateSerial, parseNumberText, serialToDate, utcToSerial } from '../model/sheet';
import { isErr, makeErr, matrix, type CellError, type CellValue, type ErrCode, type Matrix, type Sheet } from '../model/types';
import { getProfile } from '../profile';
import type { Node } from './parser';

export class Fail extends Error {
  constructor(readonly error: CellError) {
    super(error.code);
  }
}

export function fail(code: ErrCode, message?: string): never {
  throw new Fail(makeErr(code, message));
}

export interface EvalEnv {
  sheet: Sheet;
  /** Fila y columna de la celda que se está evaluando (para FILA() y COLUMNA()). */
  row: number;
  col: number;
  now: Date;
  /** Lee un rango de la hoja, evaluando sus celdas. */
  read: (r1: number, c1: number, r2: number, c2: number) => Matrix;
}

export type EvalResult = CellValue | Matrix;

export interface LazyArg {
  node: Node;
  get(): EvalResult;
}

type Impl = (env: EvalEnv, args: LazyArg[]) => EvalResult;

export interface FnDef {
  /** Identificador canónico: nombre en inglés. */
  id: string;
  /** Nombres en español; el primero es el principal. */
  es: string[];
  /** Nombres en inglés; el primero es el principal. */
  en: string[];
  /** Firma que muestra la ayuda. */
  sig: string;
  help: string;
  min: number;
  max: number;
  impl: Impl;
}

export function isMatrix(v: EvalResult): v is Matrix {
  return typeof v === 'object' && v !== null && 'rows' in v;
}

export function scalar(v: EvalResult): CellValue {
  return isMatrix(v) ? (v.rows[0]?.[0] ?? null) : v;
}

// ───────────── coerciones ─────────────

export function toNumber(v: CellValue): number {
  if (v === null) return 0;
  if (typeof v === 'number') return Number.isFinite(v) ? v : fail('NUM');
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (isErr(v)) throw new Fail(v);
  const t = v.trim();
  if (t === '') return fail('VALUE', 'Hay texto donde Excel espera un número.');
  const n = parseNumberText(t);
  if (n !== null) return n;
  const d = parseDateSerial(t);
  if (d !== null) return d;
  return fail('VALUE', `«${v}» no es un número.`);
}

export function toText(v: CellValue): string {
  if (v === null) return '';
  if (typeof v === 'number') return String(parseFloat(v.toPrecision(15)));
  if (typeof v === 'boolean') return getProfile().boolean(v);
  if (isErr(v)) throw new Fail(v);
  return v;
}

export function toBool(v: CellValue): boolean {
  if (v === null) return false;
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (isErr(v)) throw new Fail(v);
  const t = v.trim().toUpperCase();
  if (t === 'VERDADERO' || t === 'TRUE') return true;
  if (t === 'FALSO' || t === 'FALSE') return false;
  return fail('VALUE', `«${v}» no es VERDADERO ni FALSO.`);
}

function numOf(arg: LazyArg): number {
  return toNumber(scalar(arg.get()));
}

function textOf(arg: LazyArg): string {
  return toText(scalar(arg.get()));
}

function boolOf(arg: LazyArg): boolean {
  return toBool(scalar(arg.get()));
}

function intOf(arg: LazyArg): number {
  const n = numOf(arg);
  return Number.isFinite(n) ? Math.trunc(n) : n;
}

/** Evalúa un argumento convirtiendo los errores lanzados en valores de error (para SI.ERROR, ESERROR…). */
function tryGet(arg: LazyArg): EvalResult {
  try {
    return arg.get();
  } catch (e) {
    if (e instanceof Fail) return e.error;
    throw e;
  }
}

function isErrArg(arg: LazyArg): boolean {
  return isErr(scalar(tryGet(arg)));
}

function hasArg(args: LazyArg[], i: number): boolean {
  return i < args.length && args[i].node.k !== 'empty';
}

function mat(arg: LazyArg): Matrix {
  const v = arg.get();
  return isMatrix(v) ? v : matrix([[v]]);
}

/** Lanza #¡VALOR! si falta alguno de los `n` primeros argumentos. */
function need(args: LazyArg[], n: number, name: string): void {
  for (let i = 0; i < n; i++) if (!hasArg(args, i)) fail('VALUE', `Falta el argumento ${i + 1} de ${name}.`);
}

/** Números de todos los argumentos: los escalares se convierten; de los rangos solo cuenta los números. */
function numbers(args: LazyArg[]): number[] {
  const out: number[] = [];
  for (const arg of args) {
    const v = arg.get();
    if (isMatrix(v)) {
      for (const row of v.rows) {
        for (const x of row) {
          if (isErr(x)) throw new Fail(x);
          if (typeof x === 'number') out.push(x);
        }
      }
    } else if (v !== null && v !== '') {
      out.push(toNumber(v));
    }
  }
  return out;
}

function sumOf(values: number[]): number {
  let s = 0;
  for (const v of values) s += v;
  return s;
}

function logicals(args: LazyArg[]): boolean[] {
  const out: boolean[] = [];
  for (const arg of args) {
    const v = arg.get();
    if (isMatrix(v)) {
      for (const row of v.rows) for (const x of row) if (typeof x === 'boolean' || typeof x === 'number') out.push(typeof x === 'boolean' ? x : x !== 0);
    } else if (v !== null && v !== '') {
      out.push(toBool(v));
    }
  }
  return out;
}

function roundHalfAway(x: number, digits: number): number {
  const f = Math.pow(10, digits);
  const y = x * f;
  return (Math.sign(y) * Math.round(Math.abs(y) * (1 + Number.EPSILON))) / f;
}

function roundDir(x: number, digits: number, up: boolean): number {
  const f = Math.pow(10, digits);
  const y = Math.abs(x) * f;
  const r = up ? Math.ceil(y - 1e-9) : Math.floor(y + 1e-9);
  return (Math.sign(x) * r) / f;
}

// ───────────── criterios (CONTAR.SI, SUMAR.SI…) ─────────────

type Predicate = (v: CellValue) => boolean;

const MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
const DIAS = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];

function escapeRe(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function wildcardRegExp(pattern: string): RegExp {
  let re = '^';
  for (let i = 0; i < pattern.length; i++) {
    const c = pattern[i];
    if (c === '~' && (pattern[i + 1] === '*' || pattern[i + 1] === '?' || pattern[i + 1] === '~')) re += escapeRe(pattern[++i]);
    else if (c === '*') re += '.*';
    else if (c === '?') re += '.';
    else re += escapeRe(c);
  }
  return new RegExp(`${re}$`, 'i');
}

function numericPredicate(op: string, n: number): Predicate {
  return v => {
    if (op === '<>') return !(v === null || v === '') && v !== n;
    if (typeof v !== 'number') return false;
    switch (op) {
      case '=':
        return v === n;
      case '>':
        return v > n;
      case '<':
        return v < n;
      case '>=':
        return v >= n;
      default:
        return v <= n;
    }
  };
}

/** Convierte un criterio de CONTAR.SI ("=Ana", ">100", "<>", "*pérez*") en un predicado. */
export function makeCriteria(crit: CellValue): Predicate {
  if (isErr(crit)) throw new Fail(crit);
  if (crit === null || crit === '') return v => v === null || v === '';
  if (typeof crit === 'boolean') return v => v === crit;
  if (typeof crit === 'number') return numericPredicate('=', crit);
  const m = /^(<=|>=|<>|=|>|<)?([\s\S]*)$/.exec(crit) as RegExpExecArray;
  const op = m[1] ?? '=';
  const rest = m[2];
  const t = rest.trim();
  const n = t === '' ? null : parseNumberText(t);
  if (n !== null) return numericPredicate(op, n);
  const d = t === '' ? null : parseDateSerial(t);
  if (d !== null) return numericPredicate(op, d);
  if (op === '=' || op === '<>') {
    const re = /[*?~]/.test(rest) ? wildcardRegExp(rest) : null;
    const target = rest.toLowerCase();
    return v => {
      if (typeof v !== 'string' || v === '') return op === '<>' ? v !== null && v !== '' : false;
      const hit = re ? re.test(v) : v.toLowerCase() === target;
      return op === '=' ? hit : !hit;
    };
  }
  const collator = new Intl.Collator('es', { sensitivity: 'base' });
  return v => {
    if (v === null || v === '') return false;
    const c = collator.compare(String(v).toLowerCase(), rest.toLowerCase());
    switch (op) {
      case '>':
        return c > 0;
      case '<':
        return c < 0;
      case '>=':
        return c >= 0;
      default:
        return c <= 0;
    }
  };
}

function reduceMatching(
  target: Matrix,
  iter: Matrix,
  tests: { m: Matrix; p: Predicate }[],
  kind: 'count' | 'sum' | 'avg' | 'max' | 'min',
): number {
  let count = 0;
  let numeric = 0;
  let total = 0;
  let best = kind === 'min' ? Infinity : -Infinity;
  for (let r = 0; r < iter.height; r++) {
    for (let c = 0; c < iter.width; c++) {
      if (!tests.every(t => t.p(t.m.rows[r]?.[c] ?? null))) continue;
      count++;
      if (kind === 'count') continue;
      const v = target.rows[r]?.[c] ?? null;
      if (isErr(v)) throw new Fail(v);
      if (typeof v !== 'number') continue;
      numeric++;
      if (kind === 'sum' || kind === 'avg') total += v;
      else best = kind === 'min' ? Math.min(best, v) : Math.max(best, v);
    }
  }
  if (kind === 'count') return count;
  if (kind === 'sum') return total;
  if (kind === 'avg') return numeric ? total / numeric : fail('DIV0');
  return count ? best : 0;
}

function criteriaPairs(args: LazyArg[], from: number): { m: Matrix; p: Predicate }[] {
  if ((args.length - from) % 2 !== 0 || args.length === from) fail('VALUE', 'Cada rango de criterios necesita su criterio.');
  const out: { m: Matrix; p: Predicate }[] = [];
  for (let i = from; i < args.length; i += 2) {
    if (!hasArg(args, i + 1)) fail('VALUE', 'Falta un criterio.');
    out.push({ m: mat(args[i]), p: makeCriteria(scalar(args[i + 1].get())) });
  }
  return out;
}

// ───────────── búsqueda ─────────────

function sameLookup(a: CellValue, b: CellValue): boolean {
  if (typeof a === 'number' && typeof b === 'number') return a === b;
  if (typeof a === 'string' && typeof b === 'string') return a.toLowerCase() === b.toLowerCase();
  if (typeof a === 'boolean' && typeof b === 'boolean') return a === b;
  return false;
}

function wildcardLookup(a: CellValue, b: CellValue): boolean {
  return typeof a === 'string' && typeof b === 'string' && wildcardRegExp(b).test(a);
}

/** Posición del mayor valor ≤ buscado (o del menor ≥ si se pide) en un vector ordenado. */
function approxIndex(vector: CellValue[], lookup: CellValue, smallerOrEqual: boolean): number | CellError {
  const rank = typeRank(lookup);
  let best = -1;
  for (let i = 0; i < vector.length; i++) {
    const v = vector[i];
    if (isErr(v)) return v;
    if (v === null || v === '') continue;
    if (typeRank(v) !== rank) continue;
    const c = compareForSort(v, lookup, 'asc');
    if (smallerOrEqual ? c <= 0 : c >= 0) best = i;
    else break;
  }
  return best;
}

function column(m: Matrix, c: number): CellValue[] {
  return m.rows.map(r => r[c] ?? null);
}

function rowOf(m: Matrix, r: number): CellValue[] {
  return m.rows[r] ?? [];
}

/** Vector de búsqueda: la primera columna si es más alto que ancho; si no, la primera fila. */
function lookupVector(m: Matrix): CellValue[] {
  return m.height >= m.width ? column(m, 0) : rowOf(m, 0);
}

function returnAt(m: Matrix, i: number): CellValue {
  return m.height >= m.width ? (m.rows[i]?.[0] ?? null) : (m.rows[0]?.[i] ?? null);
}

// ───────────── matrices ─────────────

function sortMatrixByRows(m: Matrix, keys: { col: number; desc: boolean }[]): Matrix {
  const idx = m.rows.map((_, i) => i);
  idx.sort((i, j) => {
    for (const k of keys) {
      const c = compareForSort(m.rows[i][k.col] ?? null, m.rows[j][k.col] ?? null, k.desc ? 'desc' : 'asc');
      if (c !== 0) return c;
    }
    return 0;
  });
  return matrix(idx.map(i => m.rows[i]));
}

function transpose(m: Matrix): Matrix {
  return matrix(m.width === 0 ? [] : Array.from({ length: m.width }, (_, c) => column(m, c)));
}

function rowKey(row: CellValue[]): string {
  return row
    .map(v => (typeof v === 'string' ? `s:${v.toLowerCase()}` : typeof v === 'number' ? `n:${v}` : typeof v === 'boolean' ? `b:${v}` : isErr(v) ? `e:${v.code}` : '_'))
    .join('|');
}

// ───────────── texto y fechas ─────────────

function proper(text: string): string {
  return text.toLowerCase().replace(/(^|[^\p{L}])(\p{L})/gu, (_m, p: string, c: string) => p + c.toUpperCase());
}

function parseValueText(text: string): number {
  const t = text.trim();
  if (t === '') return fail('VALUE', 'La celda está vacía.');
  let body = t;
  let factor = 1;
  if (body.endsWith('%')) {
    factor = 0.01;
    body = body.slice(0, -1);
  }
  body = body.replace(/[$€\s]/g, '');
  const n = parseNumberText(body);
  if (n !== null) return n * factor;
  const d = parseDateSerial(t);
  if (d !== null) return d;
  return fail('VALUE', `«${text}» no se puede convertir en número.`);
}

function applyTextFormat(v: number, fmt: string): string {
  const stripped = fmt.replace(/\[[^\]]*\]/g, '').replace(/"[^"]*"/g, '');
  if (/[dmyhns]/i.test(stripped)) {
    const date = serialToDate(Math.floor(v));
    const pad = (n: number) => String(n).padStart(2, '0');
    const map: Record<string, string> = {
      aaaa: String(date.getUTCFullYear()),
      yyyy: String(date.getUTCFullYear()),
      aa: String(date.getUTCFullYear()).slice(-2),
      yy: String(date.getUTCFullYear()).slice(-2),
      mmmmm: MESES[date.getUTCMonth()][0],
      mmmm: MESES[date.getUTCMonth()],
      mmm: MESES[date.getUTCMonth()].slice(0, 3),
      mm: pad(date.getUTCMonth() + 1),
      m: String(date.getUTCMonth() + 1),
      dddd: DIAS[date.getUTCDay()],
      ddd: DIAS[date.getUTCDay()].slice(0, 3),
      dd: pad(date.getUTCDate()),
      d: String(date.getUTCDate()),
    };
    return fmt.replace(/\\.|aaaa|aa|yyyy|yy|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d/gi, token => (token.startsWith('\\') ? token.slice(1) : (map[token.toLowerCase()] ?? token)));
  }
  const percent = stripped.includes('%');
  const decimals = (/\.(0+#*|#+)/.exec(stripped)?.[1] ?? '').replace(/#/g, '').length;
  const grouping = stripped.includes(',');
  const x = percent ? v * 100 : v;
  const s = x.toLocaleString('en-US', { minimumFractionDigits: decimals, maximumFractionDigits: decimals, useGrouping: grouping });
  return percent ? `${s}%` : s;
}

function serialArg(arg: LazyArg): number {
  const v = scalar(arg.get());
  return typeof v === 'string' ? parseValueText(v) : toNumber(v);
}

function addMonths(serial: number, months: number, endOfMonth: boolean): number {
  const base = serialToDate(Math.floor(serial));
  const target = new Date(Date.UTC(base.getUTCFullYear(), base.getUTCMonth() + months, 1));
  const y = target.getUTCFullYear();
  const m = target.getUTCMonth();
  const lastDay = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
  return utcToSerial(y, m + 1, endOfMonth ? lastDay : Math.min(base.getUTCDate(), lastDay));
}

function nodeBounds(n: Node, sheet: Sheet): { r1: number; c1: number; height: number; width: number } | null {
  if (n.k === 'ref') return { r1: n.ref.row, c1: n.ref.col, height: 1, width: 1 };
  if (n.k !== 'range') return null;
  const r1 = Math.min(n.a.row, n.b.row);
  const c1 = Math.min(n.a.col, n.b.col);
  const height = (n.wholeCols ? sheet.rowCount : Math.max(n.a.row, n.b.row)) - r1 + 1;
  const width = Math.max(n.a.col, n.b.col) - c1 + 1;
  return { r1, c1, height, width };
}

function positionArg(a: LazyArg[], env: EvalEnv, axis: 'row' | 'col'): EvalResult {
  if (!hasArg(a, 0)) return axis === 'row' ? env.row : env.col;
  const b = nodeBounds(a[0].node, env.sheet);
  if (!b) return fail('VALUE', 'Este argumento debe ser una referencia.');
  if (b.height === 1 && b.width === 1) return axis === 'row' ? b.r1 : b.c1;
  const out: CellValue[][] = [];
  for (let r = 0; r < b.height; r++) {
    const line: CellValue[] = [];
    for (let c = 0; c < b.width; c++) line.push(axis === 'row' ? b.r1 + r : b.c1 + c);
    out.push(line);
  }
  return matrix(out);
}

// ───────────── registro ─────────────

function def(id: string, es: string[], en: string[], sig: string, help: string, min: number, max: number, impl: Impl): FnDef {
  return { id, es, en, sig, help, min, max, impl };
}

const INF = Infinity;

const DEFS: FnDef[] = [
  // Agregadas
  def('SUM', ['SUMA'], ['SUM'], 'SUMA(número1; [número2]; …)', 'Suma sus argumentos. En los rangos ignora el texto y las celdas vacías.', 1, INF, (_e, a) => sumOf(numbers(a))),
  def('AVERAGE', ['PROMEDIO'], ['AVERAGE'], 'PROMEDIO(número1; [número2]; …)', 'Media aritmética. Si no hay números devuelve #¡DIV/0!.', 1, INF, (_e, a) => {
    const n = numbers(a);
    return n.length ? sumOf(n) / n.length : fail('DIV0');
  }),
  def('MAX', ['MAX'], ['MAX'], 'MAX(número1; [número2]; …)', 'Devuelve el mayor número.', 1, INF, (_e, a) => {
    const n = numbers(a);
    return n.length ? Math.max(...n) : 0;
  }),
  def('MIN', ['MIN'], ['MIN'], 'MIN(número1; [número2]; …)', 'Devuelve el menor número.', 1, INF, (_e, a) => {
    const n = numbers(a);
    return n.length ? Math.min(...n) : 0;
  }),
  def('COUNT', ['CONTAR'], ['COUNT'], 'CONTAR(valor1; …)', 'Cuenta cuántos valores son números.', 1, INF, (_e, a) => {
    let c = 0;
    for (const arg of a) {
      const v = arg.get();
      if (isMatrix(v)) {
        for (const row of v.rows) for (const x of row) if (typeof x === 'number') c++;
      } else if (typeof v === 'number' || typeof v === 'boolean' || (typeof v === 'string' && parseNumberText(v.trim()) !== null)) c++;
    }
    return c;
  }),
  def('COUNTA', ['CONTARA'], ['COUNTA'], 'CONTARA(valor1; …)', 'Cuenta las celdas que no están vacías.', 1, INF, (_e, a) => {
    let c = 0;
    for (const arg of a) {
      const v = arg.get();
      if (isMatrix(v)) {
        for (const row of v.rows) for (const x of row) if (x !== null) c++;
      } else if (v !== null) c++;
    }
    return c;
  }),
  def('COUNTBLANK', ['CONTAR.BLANCO'], ['COUNTBLANK'], 'CONTAR.BLANCO(rango)', 'Cuenta las celdas vacías de un rango.', 1, 1, (_e, a) => {
    let c = 0;
    for (const row of mat(a[0]).rows) for (const x of row) if (x === null || x === '') c++;
    return c;
  }),

  // Matemáticas
  def('ABS', ['ABS'], ['ABS'], 'ABS(número)', 'Valor absoluto.', 1, 1, (_e, a) => Math.abs(numOf(a[0]))),
  def('SQRT', ['RAIZ'], ['SQRT'], 'RAIZ(número)', 'Raíz cuadrada. Con negativos devuelve #¡NUM!.', 1, 1, (_e, a) => {
    const x = numOf(a[0]);
    return x < 0 ? fail('NUM', 'RAIZ de un número negativo.') : Math.sqrt(x);
  }),
  def('POWER', ['POTENCIA'], ['POWER'], 'POTENCIA(número; potencia)', 'Eleva un número a una potencia.', 2, 2, (_e, a) => Math.pow(numOf(a[0]), numOf(a[1]))),
  def('MOD', ['RESIDUO'], ['MOD'], 'RESIDUO(número; núm_divisor)', 'Resto de la división, con el signo del divisor.', 2, 2, (_e, a) => {
    const n = numOf(a[0]);
    const d = numOf(a[1]);
    if (d === 0) return fail('DIV0');
    const r = n % d;
    return r !== 0 && (r < 0) !== (d < 0) ? r + d : r;
  }),
  def('INT', ['ENTERO'], ['INT'], 'ENTERO(número)', 'Redondea hacia abajo al entero anterior.', 1, 1, (_e, a) => Math.floor(numOf(a[0]))),
  def('TRUNC', ['TRUNCAR'], ['TRUNC'], 'TRUNCAR(número; [núm_decimales])', 'Quita los decimales sin redondear.', 1, 2, (_e, a) => roundDir(numOf(a[0]), hasArg(a, 1) ? intOf(a[1]) : 0, false)),
  def('ROUND', ['REDONDEAR'], ['ROUND'], 'REDONDEAR(número; núm_decimales)', 'Redondea al número de decimales indicado (0,5 sube).', 2, 2, (_e, a) => roundHalfAway(numOf(a[0]), intOf(a[1]))),
  def('ROUNDUP', ['REDONDEAR.MAS'], ['ROUNDUP'], 'REDONDEAR.MAS(número; núm_decimales)', 'Redondea alejándose de cero.', 2, 2, (_e, a) => roundDir(numOf(a[0]), intOf(a[1]), true)),
  def('ROUNDDOWN', ['REDONDEAR.MENOS'], ['ROUNDDOWN'], 'REDONDEAR.MENOS(número; núm_decimales)', 'Redondea hacia cero.', 2, 2, (_e, a) => roundDir(numOf(a[0]), intOf(a[1]), false)),
  def('PI', ['PI'], ['PI'], 'PI()', 'Devuelve 3,14159265358979.', 0, 0, () => Math.PI),
  def('SIGN', ['SIGNO'], ['SIGNO'], 'SIGNO(número)', 'Devuelve -1, 0 o 1 según el signo.', 1, 1, (_e, a) => Math.sign(numOf(a[0]))),
  def('SUMPRODUCT', ['SUMAPRODUCTO'], ['SUMPRODUCT'], 'SUMAPRODUCTO(matriz1; [matriz2]; …)', 'Multiplica elemento a elemento los rangos y suma los resultados.', 1, INF, (_e, a) => {
    const ms = a.map(mat);
    const h = ms[0].height;
    const w = ms[0].width;
    if (ms.some(m => m.height !== h || m.width !== w)) return fail('VALUE', 'Los rangos de SUMAPRODUCTO deben tener el mismo tamaño.');
    let s = 0;
    for (let r = 0; r < h; r++) {
      for (let c = 0; c < w; c++) {
        let p = 1;
        for (const m of ms) {
          const v = m.rows[r][c];
          if (isErr(v)) throw new Fail(v);
          p *= typeof v === 'number' ? v : 0;
        }
        s += p;
      }
    }
    return s;
  }),
  def('PMT', ['PAGO'], ['PMT'], 'PAGO(tasa; nper; va; [vf]; [tipo])', 'Pago periódico de un préstamo. Sale negativo: es dinero que pagas.', 3, 5, (_e, a) => {
    need(a, 3, 'PAGO');
    const rate = numOf(a[0]);
    const nper = numOf(a[1]);
    const pv = numOf(a[2]);
    const fv = hasArg(a, 3) ? numOf(a[3]) : 0;
    const type = hasArg(a, 4) ? boolOf(a[4]) : false;
    if (nper === 0) return fail('NUM');
    if (rate === 0) return -(pv + fv) / nper;
    const p = Math.pow(1 + rate, nper);
    const payment = (rate * (pv * p + fv)) / (1 - p);
    return type ? payment / (1 + rate) : payment;
  }),

  // Lógicas
  def('IF', ['SI'], ['IF'], 'SI(prueba_lógica; [valor_si_verdadero]; [valor_si_falso])', 'Devuelve un valor si la condición es VERDADERO y otro si es FALSO.', 1, 3, (_e, a) => {
    need(a, 1, 'SI');
    if (boolOf(a[0])) return hasArg(a, 1) ? a[1].get() : true;
    return hasArg(a, 2) ? a[2].get() : false;
  }),
  def('IFERROR', ['SI.ERROR'], ['IFERROR'], 'SI.ERROR(valor; valor_si_error)', 'Devuelve `valor`, salvo que sea un error (#N/D, #¡DIV/0!…), en cuyo caso devuelve el segundo argumento.', 2, 2, (_e, a) => {
    need(a, 2, 'SI.ERROR');
    const v = tryGet(a[0]);
    if (!isMatrix(v) && isErr(v)) return a[1].get();
    return v;
  }),
  def('IFNA', ['SI.ND'], ['IFNA'], 'SI.ND(valor; valor_si_nd)', 'Como SI.ERROR, pero solo para el error #N/D.', 2, 2, (_e, a) => {
    need(a, 2, 'SI.ND');
    const v = tryGet(a[0]);
    return !isMatrix(v) && isErr(v) && v.code === '#N/D' ? a[1].get() : v;
  }),
  def('IFS', ['SI.CONJUNTO'], ['IFS'], 'SI.CONJUNTO(prueba_lógica1; valor_si_verdadero1; …)', 'Evalúa varias condiciones por orden y devuelve el valor de la primera que se cumple.', 2, INF, (_e, a) => {
    if (a.length % 2 !== 0) return fail('NA', 'SI.CONJUNTO necesita pares condición-valor.');
    for (let i = 0; i < a.length; i += 2) if (boolOf(a[i])) return a[i + 1].get();
    return fail('NA', 'Ninguna condición se cumplió.');
  }),
  def('AND', ['Y'], ['AND'], 'Y(lógico1; …)', 'VERDADERO si se cumplen todas las condiciones.', 1, INF, (_e, a) => logicals(a).every(Boolean)),
  def('OR', ['O'], ['OR'], 'O(lógico1; …)', 'VERDADERO si se cumple al menos una condición.', 1, INF, (_e, a) => logicals(a).some(Boolean)),
  def('NOT', ['NO'], ['NOT'], 'NO(lógico)', 'Invierte el valor lógico.', 1, 1, (_e, a) => !boolOf(a[0])),
  def('TRUE', ['VERDADERO'], ['TRUE'], 'VERDADERO()', 'Devuelve el valor lógico VERDADERO.', 0, 0, () => true),
  def('FALSE', ['FALSO'], ['FALSE'], 'FALSO()', 'Devuelve el valor lógico FALSO.', 0, 0, () => false),
  def('ISERROR', ['ESERROR'], ['ISERROR'], 'ESERROR(valor)', 'VERDADERO si el valor es cualquier error.', 1, 1, (_e, a) => isErrArg(a[0])),
  def('ISERR', ['ESERR'], ['ISERR'], 'ESERR(valor)', 'VERDADERO si es un error distinto de #N/D.', 1, 1, (_e, a) => {
    const v = scalar(tryGet(a[0]));
    return isErr(v) && v.code !== '#N/D';
  }),
  def('ISNA', ['ESNOD'], ['ISNA'], 'ESNOD(valor)', 'VERDADERO si el valor es el error #N/D.', 1, 1, (_e, a) => {
    const v = scalar(tryGet(a[0]));
    return isErr(v) && v.code === '#N/D';
  }),
  def('ISBLANK', ['ESBLANCO'], ['ISBLANK'], 'ESBLANCO(valor)', 'VERDADERO si la celda está vacía.', 1, 1, (_e, a) => scalar(tryGet(a[0])) === null),
  def('ISNUMBER', ['ESNUMERO'], ['ISNUMBER'], 'ESNUMERO(valor)', 'VERDADERO si el valor es un número.', 1, 1, (_e, a) => typeof scalar(tryGet(a[0])) === 'number'),
  def('ISTEXT', ['ESTEXTO'], ['ISTEXT'], 'ESTEXTO(valor)', 'VERDADERO si el valor es texto.', 1, 1, (_e, a) => typeof scalar(tryGet(a[0])) === 'string'),
  def('ISLOGICAL', ['ESLOGICO'], ['ISLOGICAL'], 'ESLOGICO(valor)', 'VERDADERO si el valor es VERDADERO o FALSO.', 1, 1, (_e, a) => typeof scalar(tryGet(a[0])) === 'boolean'),
  def('NA', ['ND'], ['NA'], 'ND()', 'Devuelve el error #N/D.', 0, 0, () => fail('NA')),

  // Condicionales
  def('COUNTIF', ['CONTAR.SI'], ['COUNTIF'], 'CONTAR.SI(rango; criterio)', 'Cuenta las celdas que cumplen un criterio: ">100", "Ana*", "<>".', 2, 2, (_e, a) => {
    need(a, 2, 'CONTAR.SI');
    const m = mat(a[0]);
    return reduceMatching(m, m, [{ m, p: makeCriteria(scalar(a[1].get())) }], 'count');
  }),
  def('COUNTIFS', ['CONTAR.SI.CONJUNTO'], ['COUNTIFS'], 'CONTAR.SI.CONJUNTO(rango_criterios1; criterio1; …)', 'Cuenta las filas que cumplen todos los criterios a la vez.', 2, INF, (_e, a) => {
    const m = mat(a[0]);
    const tests = criteriaPairs(a, 0);
    return reduceMatching(m, m, tests, 'count');
  }),
  def('SUMIF', ['SUMAR.SI'], ['SUMIF'], 'SUMAR.SI(rango; criterio; [rango_suma])', 'Suma las celdas cuya celda correspondiente del rango cumple el criterio.', 2, 3, (_e, a) => {
    need(a, 2, 'SUMAR.SI');
    const crit = mat(a[0]);
    const target = hasArg(a, 2) ? mat(a[2]) : crit;
    return reduceMatching(target, crit, [{ m: crit, p: makeCriteria(scalar(a[1].get())) }], 'sum');
  }),
  def('SUMIFS', ['SUMAR.SI.CONJUNTO'], ['SUMIFS'], 'SUMAR.SI.CONJUNTO(rango_suma; rango_criterios1; criterio1; …)', 'Suma las celdas que cumplen varias condiciones a la vez.', 3, INF, (_e, a) => {
    const target = mat(a[0]);
    const tests = criteriaPairs(a, 1);
    return reduceMatching(target, tests[0].m, tests, 'sum');
  }),
  def('AVERAGEIF', ['PROMEDIO.SI'], ['AVERAGEIF'], 'PROMEDIO.SI(rango; criterio; [rango_promedio])', 'Promedio de las celdas que cumplen un criterio.', 2, 3, (_e, a) => {
    need(a, 2, 'PROMEDIO.SI');
    const crit = mat(a[0]);
    const target = hasArg(a, 2) ? mat(a[2]) : crit;
    return reduceMatching(target, crit, [{ m: crit, p: makeCriteria(scalar(a[1].get())) }], 'avg');
  }),
  def('AVERAGEIFS', ['PROMEDIO.SI.CONJUNTO'], ['AVERAGEIFS'], 'PROMEDIO.SI.CONJUNTO(rango_promedio; rango_criterios1; criterio1; …)', 'Promedio de las celdas que cumplen varias condiciones.', 3, INF, (_e, a) => {
    const target = mat(a[0]);
    const tests = criteriaPairs(a, 1);
    return reduceMatching(target, tests[0].m, tests, 'avg');
  }),
  def('MAXIFS', ['MAX.SI.CONJUNTO'], ['MAXIFS'], 'MAX.SI.CONJUNTO(rango_máximo; rango_criterios1; criterio1; …)', 'El mayor valor entre los que cumplen las condiciones.', 3, INF, (_e, a) => {
    const target = mat(a[0]);
    const tests = criteriaPairs(a, 1);
    return reduceMatching(target, tests[0].m, tests, 'max');
  }),
  def('MINIFS', ['MIN.SI.CONJUNTO'], ['MINIFS'], 'MIN.SI.CONJUNTO(rango_mínimo; rango_criterios1; criterio1; …)', 'El menor valor entre los que cumplen las condiciones.', 3, INF, (_e, a) => {
    const target = mat(a[0]);
    const tests = criteriaPairs(a, 1);
    return reduceMatching(target, tests[0].m, tests, 'min');
  }),

  // Búsqueda
  def('VLOOKUP', ['BUSCARV'], ['VLOOKUP'], 'BUSCARV(valor_buscado; matriz_buscada; indicador_columnas; [rango_buscado])', 'Busca un valor en la primera columna de una tabla y devuelve el dato de la columna indicada. Usa FALSO (o 0) para coincidencia exacta.', 3, 4, (_e, a) => {
    need(a, 3, 'BUSCARV');
    const lookup = scalar(a[0].get());
    if (isErr(lookup)) throw new Fail(lookup);
    const m = mat(a[1]);
    const colIdx = intOf(a[2]);
    if (colIdx < 1) return fail('VALUE', 'El número de columna debe ser 1 o mayor.');
    if (colIdx > m.width) return fail('REF', `La tabla solo tiene ${m.width} columna(s).`);
    const exact = hasArg(a, 3) && !boolOf(a[3]);
    const first = column(m, 0);
    let idx: number;
    if (exact) {
      idx = typeof lookup === 'string' && /[*?~]/.test(lookup) ? first.findIndex(v => wildcardLookup(v, lookup)) : first.findIndex(v => sameLookup(v, lookup));
      if (idx < 0) return fail('NA', 'El valor no está en la primera columna de la tabla.');
    } else {
      const r = approxIndex(first, lookup, true);
      if (isErr(r)) throw new Fail(r);
      idx = r;
      if (idx < 0) return fail('NA', 'No hay ningún valor menor o igual que el buscado.');
    }
    return m.rows[idx][colIdx - 1] ?? null;
  }),
  def('HLOOKUP', ['BUSCARH'], ['HLOOKUP'], 'BUSCARH(valor_buscado; matriz_buscada; núm_fila; [rango_buscado])', 'Como BUSCARV, pero busca en la primera fila.', 3, 4, (_e, a) => {
    need(a, 3, 'BUSCARH');
    const lookup = scalar(a[0].get());
    if (isErr(lookup)) throw new Fail(lookup);
    const m = mat(a[1]);
    const rowIdx = intOf(a[2]);
    if (rowIdx < 1) return fail('VALUE', 'El número de fila debe ser 1 o mayor.');
    if (rowIdx > m.height) return fail('REF', `La tabla solo tiene ${m.height} fila(s).`);
    const exact = hasArg(a, 3) && !boolOf(a[3]);
    const first = rowOf(m, 0);
    let idx: number;
    if (exact) {
      idx = first.findIndex(v => sameLookup(v, lookup));
      if (idx < 0) return fail('NA', 'El valor no está en la primera fila de la tabla.');
    } else {
      const r = approxIndex(first, lookup, true);
      if (isErr(r)) throw new Fail(r);
      idx = r;
      if (idx < 0) return fail('NA', 'No hay ningún valor menor o igual que el buscado.');
    }
    return m.rows[rowIdx - 1][idx] ?? null;
  }),
  def('XLOOKUP', ['BUSCARX'], ['XLOOKUP'], 'BUSCARX(valor_buscado; matriz_buscada; matriz_devuelta; [si_no_se_encuentra]; [tipo_coincidencia]; [modo_de_búsqueda])', 'Versión moderna de BUSCARV: busca en cualquier dirección y permite decir qué devolver si no encuentra el valor.', 3, 6, (_e, a) => {
    need(a, 3, 'BUSCARX');
    const lookup = a[0].get();
    const lm = mat(a[1]);
    const rm = mat(a[2]);
    if (lm.height !== rm.height || lm.width !== rm.width) return fail('VALUE', 'La matriz buscada y la matriz devuelta deben tener el mismo tamaño.');
    const hasFallback = hasArg(a, 3);
    const matchMode = hasArg(a, 4) ? intOf(a[4]) : 0;
    const reverse = hasArg(a, 5) && intOf(a[5]) < 0;
    const lv = lookupVector(lm);
    const lookups = isMatrix(lookup) ? column(lookup, 0) : [lookup];
    const find = (x: CellValue): number => {
      if (isErr(x)) throw new Fail(x);
      const n = lv.length;
      for (let k = 0; k < n; k++) {
        const i = reverse ? n - 1 - k : k;
        const v = lv[i];
        if (matchMode === 2 ? wildcardLookup(v, x) : sameLookup(v, x)) return i;
      }
      if (matchMode !== -1 && matchMode !== 1) return -1;
      let best = -1;
      let bestDiff = Infinity;
      const rank = typeRank(x);
      for (let i = 0; i < n; i++) {
        const v = lv[i];
        if (v === null || v === '' || isErr(v) || typeRank(v) !== rank) continue;
        const c = compareForSort(v, x, 'asc');
        if (matchMode === -1 ? c <= 0 : c >= 0) {
          const diff = typeof v === 'number' && typeof x === 'number' ? Math.abs(v - x) : 0;
          if (diff <= bestDiff) {
            best = i;
            bestDiff = diff;
          }
        }
      }
      return best;
    };
    const found = lookups.map(find);
    if (found.some(i => i < 0)) return hasFallback ? a[3].get() : fail('NA', 'No se encontró el valor.');
    const results = found.map(i => returnAt(rm, i));
    return results.length === 1 ? results[0] : matrix(results.map(v => [v]));
  }),
  def('INDEX', ['INDICE'], ['INDEX'], 'INDICE(matriz; núm_fila; [núm_columna])', 'Devuelve el valor de la posición indicada de un rango. Con 0 devuelve la fila o la columna completa.', 2, 3, (_e, a) => {
    need(a, 2, 'INDICE');
    const m = mat(a[0]);
    const hasCol = hasArg(a, 2);
    let r = intOf(a[1]);
    let c = hasCol ? intOf(a[2]) : 0;
    if (!hasCol && m.width === 1) c = 1;
    else if (!hasCol && m.height === 1) {
      c = r;
      r = 1;
    }
    if (r > m.height || c > m.width) return fail('REF', 'La posición pedida está fuera del rango.');
    if (r === 0 && c === 0) return m;
    if (r === 0) return matrix(column(m, c - 1).map(v => [v]));
    if (c === 0) return matrix([rowOf(m, r - 1)]);
    return m.rows[r - 1][c - 1] ?? null;
  }),
  def('MATCH', ['COINCIDIR'], ['MATCH'], 'COINCIDIR(valor_buscado; matriz_buscada; [tipo_de_coincidencia])', 'Devuelve la posición (1, 2, 3…) del valor dentro de un rango. Usa 0 para coincidencia exacta.', 2, 3, (_e, a) => {
    need(a, 2, 'COINCIDIR');
    const lookup = scalar(a[0].get());
    if (isErr(lookup)) throw new Fail(lookup);
    const v = lookupVector(mat(a[1]));
    const type = hasArg(a, 2) ? intOf(a[2]) : 1;
    if (type === 0) {
      const i = typeof lookup === 'string' && /[*?~]/.test(lookup) ? v.findIndex(x => wildcardLookup(x, lookup)) : v.findIndex(x => sameLookup(x, lookup));
      return i < 0 ? fail('NA', 'El valor no está en el rango.') : i + 1;
    }
    const r = approxIndex(v, lookup, type > 0);
    if (isErr(r)) throw new Fail(r);
    return r < 0 ? fail('NA', 'No hay un valor adecuado en el rango (debe estar ordenado).') : r + 1;
  }),
  def('CHOOSE', ['ELEGIR'], ['CHOOSE'], 'ELEGIR(núm_indice; valor1; [valor2]; …)', 'Devuelve el valor número n de la lista.', 2, INF, (_e, a) => {
    const i = intOf(a[0]);
    if (i < 1 || i >= a.length) return fail('VALUE', 'El índice está fuera de la lista.');
    return a[i].node.k === 'empty' ? 0 : a[i].get();
  }),
  def('OFFSET', ['DESREF'], ['OFFSET'], 'DESREF(ref; filas; [columnas]; [alto]; [ancho])', 'Devuelve un rango desplazado respecto de una referencia.', 3, 5, (e, a) => {
    need(a, 3, 'DESREF');
    const base = nodeBounds(a[0].node, e.sheet);
    if (!base) return fail('VALUE', 'El primer argumento de DESREF debe ser una referencia.');
    const h = hasArg(a, 3) ? intOf(a[3]) : base.height;
    const w = hasArg(a, 4) ? intOf(a[4]) : base.width;
    if (h <= 0 || w <= 0) return fail('REF', 'El alto y el ancho deben ser mayores que 0.');
    const r1 = base.r1 + intOf(a[1]);
    const c1 = base.c1 + intOf(a[2]);
    if (r1 < 1 || c1 < 1) return fail('REF', 'El rango desplazado sale de la hoja.');
    return e.read(r1, c1, r1 + h - 1, c1 + w - 1);
  }),
  def('INDIRECT', ['INDIRECTO'], ['INDIRECT'], 'INDIRECTO(ref_como_texto)', 'Convierte un texto como "B2" o "B2:D5" en una referencia.', 1, 1, (e, a) => {
    const t = textOf(a[0]);
    const r = parseRange(t, e.sheet.rowCount);
    if (!r) return fail('REF', `«${t}» no es una referencia válida.`);
    return e.read(r.r1, r.c1, r.r2, r.c2);
  }),
  def('ROW', ['FILA'], ['ROW'], 'FILA([ref])', 'Número de fila de una referencia. Sin argumento, el de la celda actual.', 0, 1, (e, a) => positionArg(a, e, 'row')),
  def('COLUMN', ['COLUMNA'], ['COLUMN'], 'COLUMNA([ref])', 'Número de columna de una referencia. Sin argumento, el de la celda actual.', 0, 1, (e, a) => positionArg(a, e, 'col')),
  def('ROWS', ['FILAS'], ['ROWS'], 'FILAS(matriz)', 'Número de filas de un rango.', 1, 1, (_e, a) => mat(a[0]).height),
  def('COLUMNS', ['COLUMNAS'], ['COLUMNS'], 'COLUMNAS(matriz)', 'Número de columnas de un rango.', 1, 1, (_e, a) => mat(a[0]).width),

  // Matrices dinámicas (se derraman en las celdas vecinas)
  def('SORT', ['ORDENAR'], ['SORT'], 'ORDENAR(matriz; [índice_ordenación]; [criterio_ordenación]; [por_columna])', 'Ordena un rango con una fórmula, sin tocar el original. índice = columna por la que se ordena; criterio 1 = ascendente, -1 = descendente.', 1, 4, (_e, a) => {
    const m = mat(a[0]);
    const byCol = hasArg(a, 3) && boolOf(a[3]);
    const index = hasArg(a, 1) ? intOf(a[1]) : 1;
    const desc = hasArg(a, 2) && intOf(a[2]) < 0;
    const size = byCol ? m.height : m.width;
    if (m.height === 0 || m.width === 0) return fail('CALC');
    if (index < 1 || index > size) return fail('VALUE', 'El índice de ordenación está fuera del rango.');
    return byCol ? transpose(sortMatrixByRows(transpose(m), [{ col: index - 1, desc }])) : sortMatrixByRows(m, [{ col: index - 1, desc }]);
  }),
  def('SORTBY', ['ORDENAR.POR'], ['SORTBY'], 'ORDENAR.POR(matriz; por_matriz1; [criterio_ordenación1]; …)', 'Ordena un rango según los valores de otro rango.', 2, INF, (_e, a) => {
    const m = mat(a[0]);
    const keys: { values: CellValue[]; desc: boolean }[] = [];
    for (let i = 1; i < a.length; i += 2) {
      const values = lookupVector(mat(a[i]));
      if (values.length !== m.height) return fail('VALUE', 'El rango de ordenación debe tener el mismo número de filas que la matriz.');
      keys.push({ values, desc: hasArg(a, i + 1) && intOf(a[i + 1]) < 0 });
    }
    const idx = m.rows.map((_, i) => i);
    idx.sort((i, j) => {
      for (const k of keys) {
        const c = compareForSort(k.values[i] ?? null, k.values[j] ?? null, k.desc ? 'desc' : 'asc');
        if (c !== 0) return c;
      }
      return 0;
    });
    return matrix(idx.map(i => m.rows[i]));
  }),
  def('FILTER', ['FILTRAR'], ['FILTER'], 'FILTRAR(matriz; incluir; [si_está_vacío])', 'Devuelve solo las filas cuya condición es VERDADERO.', 2, 3, (_e, a) => {
    const m = mat(a[0]);
    const inc = mat(a[1]);
    const byRows = inc.height === m.height && inc.width === 1;
    const byCols = inc.width === m.width && inc.height === 1;
    if (!byRows && !byCols) return fail('VALUE', 'El rango de condición debe tener el mismo tamaño que la matriz.');
    const flags = byRows ? column(inc, 0) : rowOf(inc, 0);
    const keep: number[] = [];
    flags.forEach((v, i) => {
      if (isErr(v)) throw new Fail(v);
      if (v === true || (typeof v === 'number' && v !== 0)) keep.push(i);
    });
    if (!keep.length) return hasArg(a, 2) ? a[2].get() : fail('CALC', 'Ninguna fila cumple la condición.');
    return byRows ? matrix(keep.map(i => m.rows[i])) : matrix(m.rows.map(r => keep.map(i => r[i] ?? null)));
  }),
  def('UNIQUE', ['UNICOS'], ['UNIQUE'], 'UNICOS(matriz; [por_columna]; [una_vez_exactamente])', 'Devuelve los valores o filas únicos de un rango.', 1, 3, (_e, a) => {
    const m = mat(a[0]);
    const src = hasArg(a, 1) && boolOf(a[1]) ? transpose(m) : m;
    const once = hasArg(a, 2) && boolOf(a[2]);
    const counts = new Map<string, { row: CellValue[]; n: number }>();
    for (const row of src.rows) {
      const k = rowKey(row);
      const hit = counts.get(k);
      if (hit) hit.n++;
      else counts.set(k, { row, n: 1 });
    }
    const out = [...counts.values()].filter(e => !once || e.n === 1).map(e => e.row);
    if (!out.length) return fail('CALC');
    return matrix(out);
  }),
  def('SEQUENCE', ['SECUENCIA'], ['SEQUENCE'], 'SECUENCIA(filas; [columnas]; [inicio]; [paso])', 'Genera una matriz de números consecutivos.', 1, 4, (_e, a) => {
    need(a, 1, 'SECUENCIA');
    const rows = intOf(a[0]);
    const cols = hasArg(a, 1) ? intOf(a[1]) : 1;
    const start = hasArg(a, 2) ? numOf(a[2]) : 1;
    const step = hasArg(a, 3) ? numOf(a[3]) : 1;
    if (rows < 1 || cols < 1 || rows * cols > 10000) return fail('VALUE', 'El tamaño de la matriz no es válido.');
    return matrix(Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_x, c) => start + (r * cols + c) * step)));
  }),
  def('TRANSPOSE', ['TRANSPONER'], ['TRANSPOSE'], 'TRANSPONER(matriz)', 'Intercambia filas por columnas.', 1, 1, (_e, a) => transpose(mat(a[0]))),

  // Texto
  def('CONCATENATE', ['CONCATENAR', 'CONCAT'], ['CONCATENATE', 'CONCAT'], 'CONCATENAR(texto1; …)', 'Une varios textos en uno solo.', 1, INF, (_e, a) => a.map(textOf).join('')),
  def('TEXTJOIN', ['UNIRCADENAS'], ['TEXTJOIN'], 'UNIRCADENAS(delimitador; omitir_vacío; texto1; …)', 'Une textos separados por un delimitador (por ejemplo ", ").', 3, INF, (_e, a) => {
    const delim = textOf(a[0]);
    const skip = boolOf(a[1]);
    const parts: string[] = [];
    for (const arg of a.slice(2)) {
      const v = arg.get();
      if (isMatrix(v)) {
        for (const row of v.rows) for (const x of row) if (!(skip && (x === null || x === ''))) parts.push(toText(x));
      } else if (!(skip && (v === null || v === ''))) parts.push(toText(v));
    }
    return parts.join(delim);
  }),
  def('LEFT', ['IZQUIERDA'], ['LEFT'], 'IZQUIERDA(texto; [núm_de_caracteres])', 'Devuelve los primeros caracteres de un texto.', 1, 2, (_e, a) => textOf(a[0]).slice(0, Math.max(0, hasArg(a, 1) ? intOf(a[1]) : 1))),
  def('RIGHT', ['DERECHA'], ['RIGHT'], 'DERECHA(texto; [núm_de_caracteres])', 'Devuelve los últimos caracteres de un texto.', 1, 2, (_e, a) => {
    const n = Math.max(0, hasArg(a, 1) ? intOf(a[1]) : 1);
    return n === 0 ? '' : textOf(a[0]).slice(-n);
  }),
  def('MID', ['EXTRAE'], ['MID'], 'EXTRAE(texto; posición_inicial; núm_de_caracteres)', 'Devuelve parte de un texto: cuántos caracteres desde qué posición.', 3, 3, (_e, a) => {
    const t = textOf(a[0]);
    const start = intOf(a[1]);
    const len = intOf(a[2]);
    if (start < 1 || len < 0) return fail('VALUE', 'La posición inicial debe ser 1 o mayor.');
    return t.slice(start - 1, start - 1 + len);
  }),
  def('LEN', ['LARGO'], ['LEN'], 'LARGO(texto)', 'Número de caracteres de un texto.', 1, 1, (_e, a) => textOf(a[0]).length),
  def('UPPER', ['MAYUSC'], ['UPPER'], 'MAYUSC(texto)', 'Convierte el texto a mayúsculas.', 1, 1, (_e, a) => textOf(a[0]).toUpperCase()),
  def('LOWER', ['MINUSC'], ['LOWER'], 'MINUSC(texto)', 'Convierte el texto a minúsculas.', 1, 1, (_e, a) => textOf(a[0]).toLowerCase()),
  def('PROPER', ['NOMPROPIO'], ['PROPER'], 'NOMPROPIO(texto)', 'Pone en mayúscula la primera letra de cada palabra.', 1, 1, (_e, a) => proper(textOf(a[0]))),
  def('TRIM', ['ESPACIOS'], ['TRIM'], 'ESPACIOS(texto)', 'Quita los espacios de los extremos y deja uno solo entre palabras.', 1, 1, (_e, a) => textOf(a[0]).replace(/ +/g, ' ').replace(/^ | $/g, '')),
  def('FIND', ['ENCONTRAR'], ['FIND'], 'ENCONTRAR(texto_buscado; dentro_del_texto; [núm_inicial])', 'Posición de un texto dentro de otro, distinguiendo mayúsculas. Si no está, #¡VALOR!.', 2, 3, (_e, a) => {
    const i = textOf(a[1]).indexOf(textOf(a[0]), Math.max(0, (hasArg(a, 2) ? intOf(a[2]) : 1) - 1));
    return i < 0 ? fail('VALUE', 'El texto no se encontró.') : i + 1;
  }),
  def('SEARCH', ['HALLAR'], ['SEARCH'], 'HALLAR(texto_buscado; dentro_del_texto; [núm_inicial])', 'Posición de un texto dentro de otro, sin distinguir mayúsculas. Admite * y ?. Si no está, #¡VALOR!.', 2, 3, (_e, a) => {
    const needle = textOf(a[0]);
    const haystack = textOf(a[1]);
    const from = Math.max(0, (hasArg(a, 2) ? intOf(a[2]) : 1) - 1);
    if (/[*?~]/.test(needle)) {
      const re = wildcardRegExp(needle);
      for (let i = from; i <= haystack.length; i++) if (re.test(haystack.slice(i))) return i + 1;
      return fail('VALUE', 'El texto no se encontró.');
    }
    const i = haystack.toLowerCase().indexOf(needle.toLowerCase(), from);
    return i < 0 ? fail('VALUE', 'El texto no se encontró.') : i + 1;
  }),
  def('SUBSTITUTE', ['SUSTITUIR'], ['SUBSTITUTE'], 'SUSTITUIR(texto; texto_original; texto_nuevo; [núm_de_instancia])', 'Reemplaza un texto por otro (todas las veces o solo la n-ésima).', 3, 4, (_e, a) => {
    const t = textOf(a[0]);
    const from = textOf(a[1]);
    const to = textOf(a[2]);
    if (from === '') return t;
    if (!hasArg(a, 3)) return t.split(from).join(to);
    const n = intOf(a[3]);
    let idx = -1;
    for (let k = 0; k < n; k++) {
      idx = t.indexOf(from, idx + 1);
      if (idx < 0) return t;
    }
    return t.slice(0, idx) + to + t.slice(idx + from.length);
  }),
  def('REPLACE', ['REEMPLAZAR'], ['REPLACE'], 'REEMPLAZAR(texto; posición_inicial; núm_de_caracteres; texto_nuevo)', 'Sustituye parte de un texto por su posición.', 4, 4, (_e, a) => {
    const t = textOf(a[0]);
    const start = intOf(a[1]);
    const len = intOf(a[2]);
    if (start < 1 || len < 0) return fail('VALUE', 'La posición inicial debe ser 1 o mayor.');
    return t.slice(0, start - 1) + textOf(a[3]) + t.slice(start - 1 + len);
  }),
  def('REPT', ['REPETIR'], ['REPT'], 'REPETIR(texto; núm_de_veces)', 'Repite un texto n veces.', 2, 2, (_e, a) => textOf(a[0]).repeat(Math.max(0, intOf(a[1])))),
  def('VALUE', ['VALOR'], ['VALUE'], 'VALOR(texto)', 'Convierte un texto que representa un número ("$1,234.50", "12%") en número.', 1, 1, (_e, a) => parseValueText(textOf(a[0]))),
  def('TEXT', ['TEXTO'], ['TEXT'], 'TEXTO(valor; formato)', 'Convierte un número en texto con el formato indicado: "0.00", "#,##0", "0%", "dd/mm/yyyy".', 2, 2, (_e, a) => applyTextFormat(numOf(a[0]), textOf(a[1]))),
  def('EXACT', ['IGUAL'], ['EXACT'], 'IGUAL(texto1; texto2)', 'VERDADERO si los dos textos son idénticos (distingue mayúsculas).', 2, 2, (_e, a) => textOf(a[0]) === textOf(a[1])),
  def('CHAR', ['CARACTER'], ['CHAR'], 'CARACTER(número)', 'Devuelve el carácter de ese número de código.', 1, 1, (_e, a) => {
    const n = intOf(a[0]);
    if (n < 1 || n > 1114111) return fail('VALUE');
    return String.fromCodePoint(n);
  }),
  def('CODE', ['CODIGO'], ['CODE'], 'CODIGO(texto)', 'Número de código del primer carácter de un texto.', 1, 1, (_e, a) => textOf(a[0]).charCodeAt(0)),

  // Fechas
  def('TODAY', ['HOY'], ['TODAY'], 'HOY()', 'Fecha de hoy (número de serie con formato de fecha).', 0, 0, (e) => {
    const n = e.now;
    return utcToSerial(n.getFullYear(), n.getMonth() + 1, n.getDate());
  }),
  def('NOW', ['AHORA'], ['NOW'], 'AHORA()', 'Fecha y hora actuales.', 0, 0, (e) => {
    const n = e.now;
    return utcToSerial(n.getFullYear(), n.getMonth() + 1, n.getDate()) + (n.getHours() * 3600 + n.getMinutes() * 60 + n.getSeconds()) / 86400;
  }),
  def('DATE', ['FECHA'], ['DATE'], 'FECHA(año; mes; día)', 'Crea una fecha a partir de sus partes.', 3, 3, (_e, a) => {
    need(a, 3, 'FECHA');
    let y = intOf(a[0]);
    if (y >= 0 && y <= 1899) y += 1900;
    const m = intOf(a[1]);
    const d = intOf(a[2]);
    const base = new Date(Date.UTC(y, m - 1, 1));
    const serial = Math.round((base.getTime() - Date.UTC(1899, 11, 30)) / 86_400_000) + (d - 1);
    return serial < 0 ? fail('NUM', 'La fecha es anterior a 1900.') : serial;
  }),
  def('YEAR', ['AÑO'], ['YEAR'], 'AÑO(núm_de_serie)', 'Año de una fecha.', 1, 1, (_e, a) => serialToDate(serialArg(a[0])).getUTCFullYear()),
  def('MONTH', ['MES'], ['MONTH'], 'MES(núm_de_serie)', 'Mes de una fecha (1 a 12).', 1, 1, (_e, a) => serialToDate(serialArg(a[0])).getUTCMonth() + 1),
  def('DAY', ['DIA'], ['DAY'], 'DIA(núm_de_serie)', 'Día del mes de una fecha.', 1, 1, (_e, a) => serialToDate(serialArg(a[0])).getUTCDate()),
  def('WEEKDAY', ['DIASEM'], ['WEEKDAY'], 'DIASEM(núm_de_serie; [tipo])', 'Día de la semana. Tipo 1: 1=domingo…7=sábado. Tipo 2: 1=lunes…7=domingo.', 1, 2, (_e, a) => {
    const dow = serialToDate(serialArg(a[0])).getUTCDay();
    const type = hasArg(a, 1) ? intOf(a[1]) : 1;
    if (type === 3) return dow;
    if (type === 2 || (type >= 11 && type <= 17)) {
      const startOffset = type === 2 ? 0 : type - 11;
      return ((((dow + 6 - startOffset) % 7) + 7) % 7) + 1;
    }
    if (type === 1) return dow + 1;
    return fail('NUM', 'Tipo de DIASEM no válido.');
  }),
  def('WEEKNUM', ['NUM.DE.SEMANA'], ['WEEKNUM'], 'NUM.DE.SEMANA(núm_de_serie; [tipo])', 'Número de semana del año (tipo 1: la semana empieza en domingo; 2: en lunes; 21: norma ISO).', 1, 2, (_e, a) => {
    const serial = Math.floor(serialArg(a[0]));
    const type = hasArg(a, 1) ? intOf(a[1]) : 1;
    const date = serialToDate(serial);
    if (type === 21) {
      const thu = serialToDate(serial + 3 - ((date.getUTCDay() + 6) % 7));
      const jan1 = utcToSerial(thu.getUTCFullYear(), 1, 1);
      return Math.floor((thu.getTime() - serialToDate(jan1).getTime()) / 86_400_000 / 7) + 1;
    }
    const startSunday = type === 1;
    const jan1 = new Date(Date.UTC(date.getUTCFullYear(), 0, 1));
    const doy = Math.round((date.getTime() - jan1.getTime()) / 86_400_000);
    const offset = (jan1.getUTCDay() - (startSunday ? 0 : 1) + 7) % 7;
    return Math.floor((doy + offset) / 7) + 1;
  }),
  def('DAYS', ['DIAS'], ['DAYS'], 'DIAS(fecha_final; fecha_inicial)', 'Días entre dos fechas.', 2, 2, (_e, a) => serialArg(a[0]) - serialArg(a[1])),
  def('EDATE', ['FECHA.MES'], ['EDATE'], 'FECHA.MES(fecha_inicial; meses)', 'La misma fecha n meses antes o después.', 2, 2, (_e, a) => addMonths(serialArg(a[0]), intOf(a[1]), false)),
  def('EOMONTH', ['FIN.MES'], ['EOMONTH'], 'FIN.MES(fecha_inicial; meses)', 'Último día del mes, n meses antes o después.', 2, 2, (_e, a) => addMonths(serialArg(a[0]), intOf(a[1]), true)),
  def('DATEDIF', ['SIFECHA'], ['DATEDIF'], 'SIFECHA(fecha_inicial; fecha_final; unidad)', 'Diferencia entre dos fechas: "Y" años, "M" meses, "D" días, "YM" meses sueltos.', 3, 3, (_e, a) => {
    const start = serialToDate(Math.floor(serialArg(a[0])));
    const end = serialToDate(Math.floor(serialArg(a[1])));
    const unit = textOf(a[2]).toUpperCase();
    if (start.getTime() > end.getTime()) return fail('NUM', 'La fecha inicial es posterior a la final.');
    let months = (end.getUTCFullYear() - start.getUTCFullYear()) * 12 + (end.getUTCMonth() - start.getUTCMonth());
    if (end.getUTCDate() < start.getUTCDate()) months--;
    switch (unit) {
      case 'Y':
        return Math.floor(months / 12);
      case 'M':
        return months;
      case 'D':
        return Math.round((end.getTime() - start.getTime()) / 86_400_000);
      case 'YM':
        return months % 12;
      default:
        return fail('NUM', 'Unidad no válida: usa Y, M, D o YM.');
    }
  }),
  def('HOUR', ['HORA'], ['HOUR'], 'HORA(núm_de_serie)', 'Hora de una hora del día (0 a 23).', 1, 1, (_e, a) => Math.floor((serialArg(a[0]) % 1) * 24)),
  def('MINUTE', ['MINUTO'], ['MINUTE'], 'MINUTO(núm_de_serie)', 'Minuto de una hora (0 a 59).', 1, 1, (_e, a) => Math.floor(((serialArg(a[0]) % 1) * 24) % 1 * 60)),
  def('SECOND', ['SEGUNDO'], ['SECOND'], 'SEGUNDO(núm_de_serie)', 'Segundo de una hora (0 a 59).', 1, 1, (_e, a) => Math.floor((((serialArg(a[0]) % 1) * 24 * 60) % 1) * 60)),
  def('TIME', ['NSHORA'], ['TIME'], 'NSHORA(hora; minuto; segundo)', 'Crea una hora a partir de sus partes.', 3, 3, (_e, a) => {
    need(a, 3, 'NSHORA');
    return (intOf(a[0]) * 3600 + intOf(a[1]) * 60 + intOf(a[2])) / 86400;
  }),
  def('DATEVALUE', ['FECHANUMERO'], ['DATEVALUE'], 'FECHANUMERO(texto_de_fecha)', 'Convierte un texto de fecha en número de serie.', 1, 1, (_e, a) => {
    const d = parseDateSerial(textOf(a[0]));
    return d === null ? fail('VALUE', 'El texto no es una fecha.') : d;
  }),
];

/** Funciones por identificador canónico. */
export const FUNCS: Readonly<Record<string, FnDef>> = Object.fromEntries(DEFS.map(f => [f.id, f]));

const BY_NAME = new Map<string, FnDef>();
for (const f of DEFS) for (const name of [f.id, ...f.es, ...f.en]) BY_NAME.set(name.toUpperCase(), f);

/** Resuelve un nombre de función escrito en español o en inglés. */
export function resolveFunction(name: string): FnDef | null {
  return BY_NAME.get(name.trim().toUpperCase()) ?? null;
}

/** Nombre canónico (inglés) de una función, o el texto en mayúsculas si no se conoce. */
export function canonicalName(name: string): string {
  return resolveFunction(name)?.id ?? name.trim().toUpperCase();
}

/** Llama a una función de hoja con argumentos ya evaluados (lo usa VBA: WorksheetFunction.Sum…). */
export function invokeFunction(id: string, env: EvalEnv, args: EvalResult[]): EvalResult {
  const f = FUNCS[id];
  if (!f) throw new Fail(makeErr('NAME', `La función de hoja «${id}» no está disponible.`));
  // El nodo solo indica presencia del argumento: no puede ser «empty» o las funciones lo tratarían como omitido.
  const lazy: LazyArg[] = args.map(v => ({ node: { k: 'num', v: 0 }, get: () => v }));
  try {
    const result = f.impl(env, lazy);
    return result === undefined ? null : result;
  } catch (e) {
    if (e instanceof Fail) return e.error;
    if (e instanceof RangeError) return makeErr('REF', e.message);
    return makeErr('VALUE', e instanceof Error ? e.message : undefined);
  }
}

/** Catálogo completo para la ayuda y el autocompletado. */
export function functionCatalog(): FnDef[] {
  return DEFS;
}

export { makeErr };
