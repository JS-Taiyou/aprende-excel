/**
 * Modelo de valores del intérprete de VBA: Variant con Empty/Null/Nothing, números
 * (Long, Integer, Double…), texto, lógicos, fechas (serie de Excel), matrices y
 * referencias a objetos. Incluye las coerciones y los operadores con la semántica de VBA.
 */
import type { CellError } from '../model/types';
import { formatDate, parseDateSerial, parseNumberText, serialToDate } from '../model/sheet';
import type { VbaObj } from './objects';

export type NumKind = 'integer' | 'long' | 'single' | 'double' | 'currency';

export interface VbaArray {
  /** Límites de cada dimensión (hi puede ser lo - 1 en una matriz vacía). */
  dims: Array<{ lo: number; hi: number }>;
  /** Elementos fila a fila; longitud = producto de tamaños. */
  data: VbaValue[];
}

export type VbaValue =
  | { k: 'empty' }
  | { k: 'nullv' }
  | { k: 'num'; v: number; t: NumKind }
  | { k: 'str'; v: string }
  | { k: 'bool'; v: boolean }
  | { k: 'date'; v: number }
  | { k: 'obj'; v: VbaObj | null }
  | { k: 'arr'; v: VbaArray }
  | { k: 'cerr'; v: CellError };

/** Errores en tiempo de ejecución; se propagan hasta un manejador On Error o hasta la interfaz. */
export class VbaRuntimeError extends Error {
  constructor(readonly num: number, readonly detail?: string, line?: number) {
    super(detail ?? '');
    this.name = 'VbaRuntimeError';
    this.line = line;
  }
  line?: number;
}

export class ExitSignal extends Error {
  constructor(readonly what: 'for' | 'do' | 'sub' | 'function') {
    super('exit');
    this.name = 'ExitSignal';
  }
}

/** Señal inalcanzable por los manejadores de error: se superó el límite de pasos. */
export class StepLimitError extends Error {
  constructor() {
    super('step-limit');
    this.name = 'StepLimitError';
  }
}

export class EndProgramSignal extends Error {
  constructor() {
    super('end');
    this.name = 'EndProgramSignal';
  }
}

export class VbaCompileError extends Error {
  constructor(readonly detail: string, readonly line: number) {
    super(detail);
    this.name = 'VbaCompileError';
  }
}

const RUNTIME_ERRORS: Record<number, string> = {
  5: 'Llamada a procedimiento o argumento no válidos',
  6: 'Desbordamiento',
  9: 'Subíndice fuera del intervalo',
  10: 'La matriz está fija o está bloqueada temporalmente',
  11: 'División por cero',
  13: 'No coinciden los tipos',
  20: 'Reanudación sin error',
  28: 'Espacio de pila insuficiente',
  35: 'Sub o Function no definida',
  91: 'Variable de objeto o bloque With no establecido',
  94: 'Uso no válido de Null',
  1004: 'Error definido por la aplicación o el objeto',
  424: 'Se requiere un objeto',
  438: 'El objeto no admite esta propiedad o método',
  449: 'Argumento no opcional',
  450: 'Número de argumentos erróneo o asignación de propiedad no válida',
};

/** Texto completo del error tal como lo muestra Excel en español. */
export function errorText(num: number, detail?: string): string {
  const base = RUNTIME_ERRORS[num] ?? 'Error definido por la aplicación o el objeto';
  return detail ? `Error '${num}' en tiempo de ejecución: ${base}: ${detail}` : `Error '${num}' en tiempo de ejecución: ${base}`;
}

/** Descripción básica (la que muestra Err.Description). */
export function baseErrorText(num: number): string {
  return RUNTIME_ERRORS[num] ?? 'Error definido por la aplicación o el objeto';
}

export function rtErr(num: number, detail?: string): never {
  throw new VbaRuntimeError(num, detail);
}

// ───────────── constructores ─────────────

export const EMPTY: VbaValue = { k: 'empty' };
export const NULLV: VbaValue = { k: 'nullv' };
export const NOTHING: VbaValue = { k: 'obj', v: null };

export function mkNum(v: number, t: NumKind = 'double'): VbaValue {
  return { k: 'num', v, t };
}

export function mkLong(v: number): VbaValue {
  return { k: 'num', v: Math.trunc(v), t: 'long' };
}

export function mkStr(v: string): VbaValue {
  return { k: 'str', v };
}

export function mkBool(v: boolean): VbaValue {
  return { k: 'bool', v };
}

export function mkDate(serial: number): VbaValue {
  return { k: 'date', v: serial };
}

export function mkArray(dims: Array<{ lo: number; hi: number }>, fill: VbaValue = EMPTY): { k: 'arr'; v: VbaArray } {
  const data: VbaValue[] = [];
  const size = dims.reduce((n, d) => n * Math.max(d.hi - d.lo + 1, 0), 1);
  for (let i = 0; i < size; i++) data.push(fill);
  return { k: 'arr', v: { dims, data } };
}

// ───────────── texto y números ─────────────

/** Convierte un número en texto como CStr de VBA. */
export function numToStr(v: number): string {
  if (Number.isInteger(v) && Math.abs(v) < 1e15) return String(v);
  return String(parseFloat(v.toPrecision(15)));
}

function pad2(n: number): string {
  return n < 10 ? `0${String(n)}` : String(n);
}

/** Fecha como dd/mm/aaaa (y la hora si tiene parte fraccionaria). */
export function dateToStr(serial: number): string {
  const d = serialToDate(Math.floor(serial));
  const base = formatDate(d);
  const frac = serial - Math.floor(serial);
  if (Math.abs(frac) < 1 / 86400 / 2) return base;
  const t = new Date(Date.UTC(1899, 11, 30) + serial * 86_400_000);
  return `${base} ${pad2(t.getUTCHours())}:${pad2(t.getUTCMinutes())}:${pad2(t.getUTCSeconds())}`;
}

export function boolToStr(v: boolean): string {
  return v ? 'Verdadero' : 'Falso';
}

/** Texto como CStr: los objetos se desreferencian antes (defaultOf). */
export function toDisplay(v: VbaValue): string {
  switch (v.k) {
    case 'empty':
      return '';
    case 'nullv':
      return 'Null';
    case 'num':
      return numToStr(v.v);
    case 'str':
      return v.v;
    case 'bool':
      return boolToStr(v.v);
    case 'date':
      return dateToStr(v.v);
    case 'cerr':
      return v.v.code;
    default:
      rtErr(13, 'No se puede convertir una matriz en texto.');
  }
}

function strToNumber(s: string): number {
  const t = s.trim();
  const n = parseNumberText(t);
  if (n !== null) return n;
  rtErr(13, `«${s}» no se puede convertir en número.`);
}

/** Conversión numérica de VBA (toNumber). Lanza error 13 / 94. */
export function toNumber(v: VbaValue): number {
  switch (v.k) {
    case 'empty':
      return 0;
    case 'num':
      return v.v;
    case 'date':
      return v.v;
    case 'bool':
      return v.v ? -1 : 0;
    case 'str':
      return strToNumber(v.v);
    case 'nullv':
      rtErr(94);
    default:
      rtErr(13);
  }
}

export function toVStr(v: VbaValue): string {
  switch (v.k) {
    case 'empty':
      return '';
    case 'num':
    case 'str':
    case 'bool':
    case 'date':
    case 'cerr':
      return toDisplay(v);
    case 'nullv':
      rtErr(94);
    default:
      rtErr(13);
  }
}

export function toBool(v: VbaValue): boolean {
  switch (v.k) {
    case 'empty':
      return false;
    case 'bool':
      return v.v;
    case 'num':
    case 'date':
      return v.v !== 0;
    case 'str': {
      const t = v.v.trim();
      const n = parseNumberText(t);
      if (n !== null) return n !== 0;
      const u = t.toUpperCase();
      if (u === 'VERDADERO' || u === 'TRUE') return true;
      if (u === 'FALSO' || u === 'FALSE') return false;
      rtErr(13, `«${v.v}» no es un valor lógico.`);
    }
    case 'nullv':
      rtErr(94);
    default:
      rtErr(13);
  }
}

// ───────────── redondeos y límites ─────────────

export function roundHalfEven(x: number): number {
  const f = Math.floor(x);
  const diff = x - f;
  if (diff > 0.5) return f + 1;
  if (diff < 0.5) return f;
  return f % 2 === 0 ? f : f + 1;
}

export function roundHalfEvenDigits(x: number, digits: number): number {
  const f = Math.pow(10, digits);
  return roundHalfEven(x * f * (1 + Number.EPSILON)) / f;
}

const LONG_MAX = 2147483647;
const INT_MAX = 32767;

function checkInt(v: number, max: number): number {
  const r = roundHalfEven(v);
  if (!Number.isFinite(r) || Math.abs(r) > max) rtErr(6);
  return r;
}

/** Tipos canónicos admitidos en declaraciones. */
export const TYPE_NAMES = new Set(['long', 'integer', 'double', 'single', 'currency', 'string', 'boolean', 'date', 'variant', 'object', 'range', 'worksheet', 'workbook']);

/** Etiqueta del tipo para el panel de variables. */
export function typeName(t: string | null): string {
  if (!t) return 'Variant';
  const c = t.toLowerCase();
  if (c === 'integer') return 'Integer';
  if (c === 'long') return 'Long';
  if (c === 'single') return 'Single';
  if (c === 'double') return 'Double';
  if (c === 'currency') return 'Currency';
  if (c === 'string') return 'String';
  if (c === 'boolean') return 'Boolean';
  if (c === 'date') return 'Date';
  if (c === 'object') return 'Object';
  if (c === 'range') return 'Range';
  if (c === 'worksheet') return 'Worksheet';
  if (c === 'workbook') return 'Workbook';
  return 'Variant';
}

/** Coerción al tipo declarado de una variable (la que hace VBA en cada asignación). */
export function coerceToType(v: VbaValue, type: string | null): VbaValue {
  if (!type) return v;
  switch (type.toLowerCase()) {
    case 'long':
      return mkNum(checkInt(toNumber(v), LONG_MAX), 'long');
    case 'integer':
      return mkNum(checkInt(toNumber(v), INT_MAX), 'integer');
    case 'double':
      return mkNum(toNumber(v), 'double');
    case 'single':
      return mkNum(toNumber(v), 'single');
    case 'currency':
      return mkNum(roundHalfEvenDigits(toNumber(v), 4), 'currency');
    case 'string':
      return mkStr(toVStr(v));
    case 'boolean':
      return mkBool(toBool(v));
    case 'date':
      return mkDate(toDateSerial(v));
    case 'variant':
      return v;
    default:
      rtErr(13, `El tipo «${type}» no admite esta asignación; use Set.`);
  }
}

/** Convierte un valor en serie de fecha (CDate). */
export function toDateSerial(v: VbaValue): number {
  switch (v.k) {
    case 'date':
      return v.v;
    case 'num':
      return v.v;
    case 'str': {
      const serial = parseVbaDateString(v.v);
      if (serial === null) rtErr(13, `«${v.v}» no es una fecha válida.`);
      return serial;
    }
    default:
      rtErr(13);
  }
}

export function parseVbaDateString(text: string): number | null {
  const t = text.trim();
  const m = /^(\S+)(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?$/.exec(t);
  if (!m) return null;
  const serial = parseDateSerial(m[1]);
  if (serial === null) return null;
  const frac = m[2] ? (Number(m[2]) * 3600 + Number(m[3]) * 60 + (m[4] ? Number(m[4]) : 0)) / 86400 : 0;
  return serial + frac;
}

// ───────────── operadores ─────────────

function numPair(a: VbaValue, b: VbaValue): [number, number] {
  return [toNumber(a), toNumber(b)];
}

function bothDate(a: VbaValue, b: VbaValue): boolean {
  return a.k === 'date' && b.k === 'date';
}

function anyDate(a: VbaValue, b: VbaValue): boolean {
  return a.k === 'date' || b.k === 'date';
}

function checkFinite(v: number): number {
  if (!Number.isFinite(v)) rtErr(6);
  return v;
}

/** Operadores aritméticos y de concatenación. Los objetos se desreferencian antes. */
export function binOp(op: string, a: VbaValue, b: VbaValue): VbaValue {
  if (op === '&') {
    if (a.k === 'nullv') a = mkStr('');
    if (b.k === 'nullv') b = mkStr('');
    return mkStr(toVStr(a) + toVStr(b));
  }
  if (a.k === 'nullv' || b.k === 'nullv') return NULLV;
  if (op === '+') {
    if (a.k === 'str' && b.k === 'str') return mkStr(a.v + b.v);
    const [x, y] = numPair(a, b);
    checkFinite(x + y);
    return anyDate(a, b) && !bothDate(a, b) ? mkDate(x + y) : mkNum(x + y);
  }
  const [x, y] = numPair(a, b);
  switch (op) {
    case '-': {
      checkFinite(x - y);
      return anyDate(a, b) && !bothDate(a, b) ? mkDate(x - y) : mkNum(x - y);
    }
    case '*':
      return mkNum(checkFinite(x * y));
    case '/':
      if (y === 0) rtErr(11);
      return mkNum(checkFinite(x / y));
    case '\\': {
      const xi = checkInt(x, LONG_MAX);
      const yi = checkInt(y, LONG_MAX);
      if (yi === 0) rtErr(11);
      return mkNum(Math.trunc(xi / yi), 'long');
    }
    case 'Mod': {
      const xi = checkInt(x, LONG_MAX);
      const yi = checkInt(y, LONG_MAX);
      if (yi === 0) rtErr(11);
      return mkNum(xi % yi, 'long');
    }
    case '^': {
      const r = Math.pow(x, y);
      if (Number.isNaN(r)) rtErr(5, 'base negativa con exponente fraccionario');
      return mkNum(checkFinite(r));
    }
    default:
      rtErr(13, `Operador «${op}» no soportado.`);
  }
}

function textRank(v: VbaValue): number {
  // Fecha y número comparan como número (nivel 0); texto 1; lógico 2.
  if (v.k === 'num' || v.k === 'date') return 0;
  if (v.k === 'str') return 1;
  if (v.k === 'bool') return 2;
  rtErr(13);
}

function compareTexts(a: string, b: string, textMode: boolean): number {
  if (textMode) {
    const x = a.toLowerCase();
    const y = b.toLowerCase();
    return x < y ? -1 : x > y ? 1 : 0;
  }
  return a < b ? -1 : a > b ? 1 : 0;
}

function emptyAs(v: VbaValue, like: VbaValue): VbaValue {
  if (like.k === 'str') return mkStr('');
  if (like.k === 'bool') return mkBool(false);
  return mkNum(0);
}

/** Comparaciones = <> < > <= >=. Devuelve bool o Null. */
export function compareOp(op: string, a: VbaValue, b: VbaValue, textMode: boolean): VbaValue {
  if (a.k === 'nullv' || b.k === 'nullv') return NULLV;
  if (a.k === 'cerr' || b.k === 'cerr' || a.k === 'arr' || b.k === 'arr') rtErr(13);
  let x = a.k === 'empty' ? emptyAs(a, b) : a;
  let y = b.k === 'empty' ? emptyAs(b, a) : b;
  const rx = textRank(x);
  const ry = textRank(y);
  let c: number;
  if (rx !== ry) c = rx - ry;
  else if (rx === 0) c = (x as { v: number }).v - (y as { v: number }).v;
  else if (rx === 1) c = compareTexts((x as { v: string }).v, (y as { v: string }).v, textMode);
  else c = ((x as { v: boolean }).v ? 1 : 0) - ((y as { v: boolean }).v ? 1 : 0);
  switch (op) {
    case '=':
      return mkBool(c === 0);
    case '<>':
      return mkBool(c !== 0);
    case '<':
      return mkBool(c < 0);
    case '>':
      return mkBool(c > 0);
    case '<=':
      return mkBool(c <= 0);
    default:
      return mkBool(c >= 0);
  }
}

/** Operadores lógicos y a nivel de bits: And, Or, Xor, Eqv, Imp, Not. */
export function logicalOp(op: string, a: VbaValue, b: VbaValue): VbaValue {
  if (a.k === 'nullv' || b.k === 'nullv') return NULLV;
  if (a.k === 'bool' && b.k === 'bool') {
    const x = a.v;
    const y = b.v;
    switch (op) {
      case 'And':
        return mkBool(x && y);
      case 'Or':
        return mkBool(x || y);
      case 'Xor':
        return mkBool(x !== y);
      case 'Eqv':
        return mkBool(x === y);
      default:
        return mkBool(!x || y);
    }
  }
  const x = toLongBits(toNumber(a));
  const y = toLongBits(toNumber(b));
  switch (op) {
    case 'And':
      return mkNum(x & y, 'long');
    case 'Or':
      return mkNum(x | y, 'long');
    case 'Xor':
      return mkNum(x ^ y, 'long');
    case 'Eqv':
      return mkNum(~(x ^ y), 'long');
    default:
      return mkNum(~x | y, 'long');
  }
}

function toLongBits(n: number): number {
  return roundHalfEven(n) | 0;
}

export function notOp(a: VbaValue): VbaValue {
  if (a.k === 'nullv') return NULLV;
  if (a.k === 'bool') return mkBool(!a.v);
  return mkNum(~toLongBits(toNumber(a)), 'long');
}

/** Operador Like con *, ?, # y [a-z] / [!abc]. */
export function likeMatch(text: string, pattern: string, textMode: boolean): boolean {
  let re = '^';
  let i = 0;
  while (i < pattern.length) {
    const c = pattern[i];
    if (c === '*') {
      re += '[\\s\\S]*';
      i++;
    } else if (c === '?') {
      re += '[\\s\\S]';
      i++;
    } else if (c === '#') {
      re += '[0-9]';
      i++;
    } else if (c === '[') {
      const close = pattern.indexOf(']', i + 1);
      if (close < 0) {
        re += escapeRe(c);
        i++;
        continue;
      }
      let body = pattern.slice(i + 1, close);
      const neg = body.startsWith('!');
      if (neg) body = body.slice(1);
      re += `[${neg ? '^' : ''}${escapeClass(body)}]`;
      i = close + 1;
    } else {
      re += escapeRe(c);
      i++;
    }
  }
  const full = new RegExp(`${re}$`, textMode ? 'i' : '');
  return full.test(text);
}

function escapeRe(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function escapeClass(s: string): string {
  return s.replace(/\\/g, '\\\\').replace(/^\^/, '\\^').replace(/]/g, '\\]');
}
