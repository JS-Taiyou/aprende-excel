/**
 * Funciones integradas de VBA (MsgBox, InputBox, RGB, texto, fechas, conversiones…)
 * y las constantes predefinidas (vb…, xl…). Las funciones de hoja (Sum, CountIf…)
 * se resuelven aparte, en el intérprete.
 */
import { parseNumberText, serialToDate, utcToSerial } from '../model/sheet';
import { formatNumber } from '../model/sheet';
import { mkArray, mkBool, mkDate, mkNum, mkStr, NULLV, numToStr, parseVbaDateString, rtErr, roundHalfEven, roundHalfEvenDigits, toDateSerial, toDisplay, toNumber, toBool, toVStr, EMPTY, type VbaArray, type VbaValue } from './values';
import type { VbaObj } from './objects';

export type DialogAnswer = 'ok' | 'yes' | 'no' | 'cancel' | string | null;

/** Eventos que el intérprete puede emitir durante una instrucción. */
export type RtEvent =
  | { kind: 'line'; line: number }
  | { kind: 'output'; text: string }
  | { kind: 'msgbox'; text: string; title: string; buttons: 'ok' | 'yesNo' | 'yesNoCancel'; respond(result: 'ok' | 'yes' | 'no' | 'cancel'): void }
  | { kind: 'inputbox'; prompt: string; title: string; defaultValue: string; respond(text: string | null): void };

export type RtGen<T> = Generator<RtEvent, T, DialogAnswer | undefined>;

export interface BuiltinCtx {
  now: Date;
  rand(): number;
  seedRandom(seed?: number): void;
  errNumber(): number;
  errDescription(): string;
  clearErr(): void;
  compareText: boolean;
  deref(v: VbaValue): VbaValue;
}

type BuiltinImpl = (ctx: BuiltinCtx, args: Array<VbaValue | undefined>) => RtGen<VbaValue>;

interface BuiltinDef {
  /** Nombres de parámetros para los argumentos con nombre (MsgBox prompt:=…). */
  params?: string[];
  impl: BuiltinImpl;
}

const B = (params: string[] | undefined, impl: BuiltinImpl): BuiltinDef => ({ params, impl });

function arg(args: Array<VbaValue | undefined>, i: number): VbaValue | undefined {
  return args[i];
}

function need(args: Array<VbaValue | undefined>, i: number, fn: string, param: string): VbaValue {
  const v = args[i];
  if (v === undefined) rtErr(449, `falta el argumento «${param}» de ${fn}.`);
  return v;
}

/** Argumento textual con desreferencia de objetos. */
function s(ctx: BuiltinCtx, args: Array<VbaValue | undefined>, i: number, fn: string, param: string): string {
  return toVStr(ctx.deref(need(args, i, fn, param)));
}

function n(ctx: BuiltinCtx, args: Array<VbaValue | undefined>, i: number, fn: string, param: string): number {
  return toNumber(ctx.deref(need(args, i, fn, param)));
}

function optS(ctx: BuiltinCtx, args: Array<VbaValue | undefined>, i: number, fallback: string): string {
  const v = args[i];
  return v === undefined ? fallback : toVStr(ctx.deref(v));
}

function optN(ctx: BuiltinCtx, args: Array<VbaValue | undefined>, i: number, fallback: number): number {
  const v = args[i];
  return v === undefined ? fallback : toNumber(ctx.deref(v));
}

// ───────────── registro ─────────────

export const BUILTINS: Record<string, BuiltinDef> = {
  msgbox: B(['prompt', 'buttons', 'title'], function* (ctx, args) {
    const text = s(ctx, args, 0, 'MsgBox', 'prompt');
    const buttons = Math.round(optN(ctx, args, 1, 0));
    const style = ((buttons % 16) + 16) % 16;
    const kind: 'ok' | 'yesNo' | 'yesNoCancel' = style === 3 ? 'yesNoCancel' : style === 4 ? 'yesNo' : 'ok';
    const title = optS(ctx, args, 2, 'Microsoft Excel');
    const answer = yield { kind: 'msgbox', text, title, buttons: kind, respond: () => {} };
    const code = answer === 'yes' ? 6 : answer === 'no' ? 7 : answer === 'cancel' ? 2 : 1;
    return mkNum(code, 'long');
  }),
  inputbox: B(['prompt', 'title', 'default'], function* (ctx, args) {
    const prompt = s(ctx, args, 0, 'InputBox', 'prompt');
    const title = optS(ctx, args, 1, 'Microsoft Excel');
    const defaultValue = optS(ctx, args, 2, '');
    const answer = yield { kind: 'inputbox', prompt, title, defaultValue, respond: () => {} };
    return mkStr(answer ?? '');
  }),
  rgb: B(undefined, function* (ctx, args) {
    const clamp = (v: number) => Math.max(0, Math.min(255, Math.round(v)));
    const r = clamp(n(ctx, args, 0, 'RGB', 'red'));
    const g = clamp(n(ctx, args, 1, 'RGB', 'green'));
    const b = clamp(n(ctx, args, 2, 'RGB', 'blue'));
    return mkNum(r + g * 256 + b * 65536, 'long');
  }),
  iif: B(undefined, function* (ctx, args) {
    const cond = toBool(ctx.deref(need(args, 0, 'IIf', 'condition')));
    return cond ? ctx.deref(arg(args, 1) ?? NULLV) : ctx.deref(arg(args, 2) ?? NULLV);
  }),
  array: B(undefined, function* (_ctx, args) {
    const arr = mkArray([{ lo: 0, hi: args.length - 1 }]);
    arr.v.data = args.map(a => a ?? NULLV);
    return arr;
  }),
  isarray: B(undefined, function* (_ctx, args) {
    const v = arg(args, 0);
    return mkBool(!!v && v.k === 'arr');
  }),
  isempty: B(undefined, function* (_ctx, args) {
    const v = arg(args, 0);
    return mkBool(!v || v.k === 'empty');
  }),
  isnull: B(undefined, function* (_ctx, args) {
    const v = arg(args, 0);
    return mkBool(!!v && v.k === 'nullv');
  }),
  isnothing: B(undefined, function* (_ctx, args) {
    const v = arg(args, 0);
    return mkBool(!v || (v.k === 'obj' && v.v === null));
  }),
  isobject: B(undefined, function* (_ctx, args) {
    const v = arg(args, 0);
    return mkBool(!v || v.k === 'obj');
  }),
  isnumeric: B(undefined, function* (ctx, args) {
    const v = ctx.deref(arg(args, 0) ?? NULLV);
    if (v.k === 'num' || v.k === 'date' || v.k === 'bool' || v.k === 'empty') return mkBool(true);
    if (v.k === 'str') {
      const t = v.v.trim().replace(/^[$€]\s*/, '');
      return mkBool(t !== '' && parseNumberText(t) !== null);
    }
    return mkBool(false);
  }),
  iserror: B(undefined, function* (_ctx, args) {
    const v = arg(args, 0);
    return mkBool(!!v && v.k === 'cerr');
  }),
  isdate: B(undefined, function* (ctx, args) {
    const v = ctx.deref(arg(args, 0) ?? NULLV);
    if (v.k === 'date') return mkBool(true);
    if (v.k === 'str') return mkBool(parseVbaDateString(v.v) !== null);
    return mkBool(false);
  }),
  ismissing: B(undefined, function* (_ctx, args) {
    return mkBool(arg(args, 0) === undefined);
  }),
  ubound: B(undefined, function* (_ctx, args) {
    const v = need(args, 0, 'UBound', 'array');
    if (v.k !== 'arr') rtErr(13, 'UBound necesita una matriz.');
    const dim = Math.max(1, Math.round(optN2(args, 1, 1)));
    const d = v.v.dims[dim - 1];
    if (!d) rtErr(9, `la dimensión ${dim} no existe.`);
    return mkNum(d.hi, 'long');
  }),
  lbound: B(undefined, function* (_ctx, args) {
    const v = need(args, 0, 'LBound', 'array');
    if (v.k !== 'arr') rtErr(13, 'LBound necesita una matriz.');
    const dim = Math.max(1, Math.round(optN2(args, 1, 1)));
    const d = v.v.dims[dim - 1];
    if (!d) rtErr(9, `la dimensión ${dim} no existe.`);
    return mkNum(d.lo, 'long');
  }),
  len: B(undefined, function* (ctx, args) {
    return mkNum(toVStr(ctx.deref(need(args, 0, 'Len', 'text'))).length, 'long');
  }),
  lenb: B(undefined, function* (ctx, args) {
    return mkNum(toVStr(ctx.deref(need(args, 0, 'LenB', 'text'))).length, 'long');
  }),
  left: B(undefined, function* (ctx, args) {
    const t = s(ctx, args, 0, 'Left', 'text');
    const len = Math.max(0, Math.round(optN(ctx, args, 1, 1)));
    return mkStr(t.slice(0, len));
  }),
  right: B(undefined, function* (ctx, args) {
    const t = s(ctx, args, 0, 'Right', 'text');
    const len = Math.max(0, Math.round(optN(ctx, args, 1, 1)));
    return mkStr(len === 0 ? '' : t.slice(-len));
  }),
  mid: B(undefined, function* (ctx, args) {
    const t = s(ctx, args, 0, 'Mid', 'text');
    const start = Math.round(n(ctx, args, 1, 'Mid', 'start'));
    if (start < 1) rtErr(5, 'la posición inicial de Mid debe ser 1 o mayor.');
    const len = args[2] === undefined ? t.length : Math.max(0, Math.round(toNumber(ctx.deref(args[2]))));
    return mkStr(t.slice(start - 1, start - 1 + len));
  }),
  instr: B(undefined, function* (ctx, args) {
    // InStr([start,] text, sub [, compare])
    let start = 1;
    let textIdx: number;
    let subIdx: number;
    if (args.length >= 3) {
      start = Math.max(1, Math.round(toNumber(ctx.deref(need(args, 0, 'InStr', 'start')))));
      textIdx = 1;
      subIdx = 2;
    } else {
      textIdx = 0;
      subIdx = 1;
    }
    const text = s(ctx, args, textIdx, 'InStr', 'text');
    const sub = s(ctx, args, subIdx, 'InStr', 'sub');
    const cmp = args.length >= 4 && args[3] !== undefined ? Math.round(toNumber(ctx.deref(args[3]))) : -1;
    const ci = cmp === 1 || (cmp === -1 && ctx.compareText);
    const from = Math.min(start - 1, text.length);
    const idx = ci ? text.toLowerCase().indexOf(sub.toLowerCase(), from) : text.indexOf(sub, from);
    return mkNum(idx + 1, 'long');
  }),
  instrrev: B(undefined, function* (ctx, args) {
    const text = s(ctx, args, 0, 'InStrRev', 'text');
    const sub = s(ctx, args, 1, 'InStrRev', 'sub');
    const startArg = args[2];
    let start = startArg === undefined ? text.length : Math.round(toNumber(ctx.deref(startArg)));
    if (start === -1) start = text.length;
    const cmp = args.length >= 4 && args[3] !== undefined ? Math.round(toNumber(ctx.deref(args[3]))) : -1;
    const ci = cmp === 1 || (cmp === -1 && ctx.compareText);
    if (start <= 0 || start > text.length) return mkNum(0, 'long');
    const hay = ci ? text.toLowerCase() : text;
    const needle = ci ? sub.toLowerCase() : sub;
    const idx = hay.lastIndexOf(needle, start - 1);
    return mkNum(idx + 1, 'long');
  }),
  trim: B(undefined, function* (ctx, args) {
    return mkStr(s(ctx, args, 0, 'Trim', 'text').replace(/^ +| +$/g, ''));
  }),
  ltrim: B(undefined, function* (ctx, args) {
    return mkStr(s(ctx, args, 0, 'LTrim', 'text').replace(/^ +/, ''));
  }),
  rtrim: B(undefined, function* (ctx, args) {
    return mkStr(s(ctx, args, 0, 'RTrim', 'text').replace(/ +$/, ''));
  }),
  ucase: B(undefined, function* (ctx, args) {
    return mkStr(s(ctx, args, 0, 'UCase', 'text').toUpperCase());
  }),
  lcase: B(undefined, function* (ctx, args) {
    return mkStr(s(ctx, args, 0, 'LCase', 'text').toLowerCase());
  }),
  strconv: B(undefined, function* (ctx, args) {
    const t = s(ctx, args, 0, 'StrConv', 'text');
    const conv = Math.round(n(ctx, args, 1, 'StrConv', 'conversion'));
    if (conv === 1) return mkStr(t.toUpperCase());
    if (conv === 2) return mkStr(t.toLowerCase());
    if (conv === 3) return mkStr(t.toLowerCase().replace(/(^|[^\p{L}])(\p{L})/gu, (_m, p: string, c: string) => p + c.toUpperCase()));
    if (conv === 64 || conv === 128) return mkStr(t); // ancho simple/medio: sin efecto
    rtErr(5, 'el tipo de conversión de StrConv no es válido.');
  }),
  replace: B(undefined, function* (ctx, args) {
    const expr = s(ctx, args, 0, 'Replace', 'text');
    const find = s(ctx, args, 1, 'Replace', 'find');
    const repl = s(ctx, args, 2, 'Replace', 'replacement');
    const start = Math.max(1, Math.round(optN(ctx, args, 3, 1)));
    const count = Math.round(optN(ctx, args, 4, -1));
    const cmp = Math.round(optN(ctx, args, 5, -1));
    const ci = cmp === 1 || (cmp === -1 && ctx.compareText);
    if (start > expr.length) return mkStr('');
    const tail = expr.slice(start - 1);
    if (find === '' || count === 0) return mkStr(tail);
    let out = '';
    let rest = tail;
    let done = 0;
    while (rest.length > 0 && (count < 0 || done < count)) {
      const idx = ci ? rest.toLowerCase().indexOf(find.toLowerCase()) : rest.indexOf(find);
      if (idx < 0) break;
      out += rest.slice(0, idx) + repl;
      rest = rest.slice(idx + find.length);
      done++;
    }
    return mkStr(out + rest);
  }),
  split: B(undefined, function* (ctx, args) {
    const text = optS(ctx, args, 0, '');
    const sep = optS(ctx, args, 1, ' ');
    const limit = Math.round(optN(ctx, args, 2, -1));
    const cmp = Math.round(optN(ctx, args, 3, -1));
    const ci = cmp === 1 || (cmp === -1 && ctx.compareText);
    if (text === '' || limit === 0) return mkArray([{ lo: 0, hi: -1 }]);
    let parts: string[];
    if (limit < 0) {
      parts = ci ? splitCI(text, sep, ci) : text.split(sep);
    } else {
      parts = [];
      let rest = text;
      while (parts.length < limit - 1) {
        const idx = ci ? rest.toLowerCase().indexOf(sep.toLowerCase()) : rest.indexOf(sep);
        if (idx < 0) break;
        parts.push(rest.slice(0, idx));
        rest = rest.slice(idx + sep.length);
      }
      parts.push(rest);
    }
    const arr = mkArray([{ lo: 0, hi: parts.length - 1 }]);
    arr.v.data = parts.map(mkStr);
    return arr;
  }),
  join: B(undefined, function* (ctx, args) {
    const v = ctx.deref(need(args, 0, 'Join', 'array'));
    const sep = optS(ctx, args, 1, ' ');
    if (v.k !== 'arr') return mkStr(toDisplay(v));
    return mkStr(v.v.data.map(e => toVStr(ctx.deref(e))).join(sep));
  }),
  chr: B(undefined, function* (_ctx, args) {
    const code = Math.round(arg(args, 0) !== undefined ? toNumber(arg(args, 0)!) : rtErr(449, 'falta el argumento «code» de Chr.'));
    if (code < 0) rtErr(5, 'el código de Chr debe ser 0 o mayor.');
    return mkStr(String.fromCharCode(code));
  }),
  chrw: B(undefined, function* (_ctx, args) {
    const code = Math.round(arg(args, 0) !== undefined ? toNumber(arg(args, 0)!) : rtErr(449, 'falta el argumento «code» de ChrW.'));
    if (code < 0) rtErr(5, 'el código de ChrW debe ser 0 o mayor.');
    return mkStr(String.fromCharCode(code));
  }),
  asc: B(undefined, function* (ctx, args) {
    const t = s(ctx, args, 0, 'Asc', 'text');
    if (t.length === 0) rtErr(5, 'Asc necesita una cadena con al menos un carácter.');
    return mkNum(t.charCodeAt(0), 'long');
  }),
  str: B(undefined, function* (ctx, args) {
    const v = ctx.deref(need(args, 0, 'Str', 'number'));
    if (v.k !== 'num' && v.k !== 'date') rtErr(13, 'Str necesita un número.');
    const text = numToStr(v.v);
    return mkStr(v.v >= 0 ? ` ${text}` : text);
  }),
  val: B(undefined, function* (ctx, args) {
    const t = s(ctx, args, 0, 'Val', 'text');
    const m = /^\s*[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/.exec(t);
    return mkNum(m ? Number(m[0]) : 0);
  }),
  cint: B(undefined, function* (ctx, args) {
    const v = roundHalfEven(toNumber(ctx.deref(need(args, 0, 'CInt', 'value'))));
    if (Math.abs(v) > 32767) rtErr(6);
    return mkNum(v, 'integer');
  }),
  clng: B(undefined, function* (ctx, args) {
    const v = roundHalfEven(toNumber(ctx.deref(need(args, 0, 'CLng', 'value'))));
    if (Math.abs(v) > 2147483647) rtErr(6);
    return mkNum(v, 'long');
  }),
  cdbl: B(undefined, function* (ctx, args) {
    return mkNum(toNumber(ctx.deref(need(args, 0, 'CDbl', 'value'))));
  }),
  csng: B(undefined, function* (ctx, args) {
    return mkNum(toNumber(ctx.deref(need(args, 0, 'CSng', 'value'))), 'single');
  }),
  ccur: B(undefined, function* (ctx, args) {
    return mkNum(roundHalfEvenDigits(toNumber(ctx.deref(need(args, 0, 'CCur', 'value'))), 4), 'currency');
  }),
  cstr: B(undefined, function* (ctx, args) {
    return mkStr(toDisplay(ctx.deref(need(args, 0, 'CStr', 'value'))));
  }),
  cbool: B(undefined, function* (ctx, args) {
    return mkBool(toBool(ctx.deref(need(args, 0, 'CBool', 'value'))));
  }),
  cdate: B(undefined, function* (ctx, args) {
    return mkDate(toDateSerial(ctx.deref(need(args, 0, 'CDate', 'value'))));
  }),
  format: B(undefined, function* (ctx, args) {
    const v = ctx.deref(need(args, 0, 'Format', 'value'));
    const fmt = args[1] === undefined ? undefined : toVStr(ctx.deref(args[1]));
    return mkStr(formatValue(v, fmt));
  }),
  int: B(undefined, function* (ctx, args) {
    return mkNum(Math.floor(toNumber(ctx.deref(need(args, 0, 'Int', 'number')))));
  }),
  fix: B(undefined, function* (ctx, args) {
    return mkNum(Math.trunc(toNumber(ctx.deref(need(args, 0, 'Fix', 'number')))));
  }),
  abs: B(undefined, function* (ctx, args) {
    return mkNum(Math.abs(toNumber(ctx.deref(need(args, 0, 'Abs', 'number')))));
  }),
  round: B(undefined, function* (ctx, args) {
    const x = toNumber(ctx.deref(need(args, 0, 'Round', 'number')));
    const digits = Math.max(0, Math.round(optN(ctx, args, 1, 0)));
    return mkNum(roundHalfEvenDigits(x, digits));
  }),
  sqr: B(undefined, function* (ctx, args) {
    const x = toNumber(ctx.deref(need(args, 0, 'Sqr', 'number')));
    if (x < 0) rtErr(5, 'Sqr de un número negativo.');
    return mkNum(Math.sqrt(x));
  }),
  sgn: B(undefined, function* (ctx, args) {
    return mkNum(Math.sign(toNumber(ctx.deref(need(args, 0, 'Sgn', 'number')))), 'long');
  }),
  rnd: B(undefined, function* (ctx, args) {
    const seedArg = args[0];
    if (seedArg !== undefined) {
      const v = toNumber(ctx.deref(seedArg));
      if (v < 0) ctx.seedRandom(v);
      else if (v === 0) return mkNum(ctx.rand());
    }
    return mkNum(ctx.rand());
  }),
  randomize: B(undefined, function* (ctx, args) {
    ctx.seedRandom(args[0] === undefined ? undefined : toNumber(ctx.deref(args[0])));
    return mkNum(0, 'long');
  }),
  string: B(undefined, function* (ctx, args) {
    const count = Math.round(n(ctx, args, 0, 'String', 'count'));
    if (count < 0) rtErr(5, 'el número de caracteres de String no puede ser negativo.');
    const ch = ctx.deref(need(args, 1, 'String', 'character'));
    const c = ch.k === 'str' ? (ch.v.length ? ch.v[0] : ' ') : String.fromCharCode(Math.round(toNumber(ch)));
    return mkStr(c.repeat(count));
  }),
  space: B(undefined, function* (ctx, args) {
    const count = Math.round(n(ctx, args, 0, 'Space', 'count'));
    if (count < 0) rtErr(5, 'el número de espacios de Space no puede ser negativo.');
    return mkStr(' '.repeat(count));
  }),
  year: B(undefined, function* (ctx, args) {
    return mkNum(serialToDate(Math.floor(toNumber(ctx.deref(need(args, 0, 'Year', 'date'))))).getUTCFullYear(), 'long');
  }),
  month: B(undefined, function* (ctx, args) {
    return mkNum(serialToDate(Math.floor(toNumber(ctx.deref(need(args, 0, 'Month', 'date'))))).getUTCMonth() + 1, 'long');
  }),
  day: B(undefined, function* (ctx, args) {
    return mkNum(serialToDate(Math.floor(toNumber(ctx.deref(need(args, 0, 'Day', 'date'))))).getUTCDate(), 'long');
  }),
  weekday: B(undefined, function* (ctx, args) {
    const serial = Math.floor(toNumber(ctx.deref(need(args, 0, 'Weekday', 'date'))));
    const dow = serialToDate(serial).getUTCDay();
    const type = Math.round(optN(ctx, args, 1, 1));
    if (type === 3) return mkNum(dow, 'long');
    if (type === 2 || (type >= 11 && type <= 17)) {
      const offset = type === 2 ? 0 : type - 11;
      return mkNum((((dow + 6 - offset) % 7) + 7) % 7 + 1, 'long');
    }
    return mkNum(dow + 1, 'long');
  }),
  hour: B(undefined, function* (ctx, args) {
    return mkNum(Math.floor((toNumber(ctx.deref(need(args, 0, 'Hour', 'time'))) % 1) * 24), 'long');
  }),
  minute: B(undefined, function* (ctx, args) {
    return mkNum(Math.floor(((toNumber(ctx.deref(need(args, 0, 'Minute', 'time'))) * 24) % 1) * 60), 'long');
  }),
  second: B(undefined, function* (ctx, args) {
    return mkNum(Math.floor(((toNumber(ctx.deref(need(args, 0, 'Second', 'time'))) * 24 * 60) % 1) * 60), 'long');
  }),
  date: B(undefined, function* (ctx) {
    return mkDate(todaySerial(ctx.now));
  }),
  now: B(undefined, function* (ctx) {
    return mkDate(nowSerial(ctx.now));
  }),
  time: B(undefined, function* (ctx) {
    return mkDate(nowSerial(ctx.now) % 1);
  }),
  timer: B(undefined, function* (ctx) {
    return mkNum((nowSerial(ctx.now) % 1) * 86400);
  }),
  dateadd: B(undefined, function* (ctx, args) {
    const interval = s(ctx, args, 0, 'DateAdd', 'interval');
    const count = Math.round(n(ctx, args, 1, 'DateAdd', 'number'));
    const serial = toNumber(ctx.deref(need(args, 2, 'DateAdd', 'date')));
    return mkDate(dateAddSerial(interval, count, serial));
  }),
  datediff: B(undefined, function* (ctx, args) {
    const interval = s(ctx, args, 0, 'DateDiff', 'interval').toLowerCase();
    const d1 = toNumber(ctx.deref(need(args, 1, 'DateDiff', 'date1')));
    const d2 = toNumber(ctx.deref(need(args, 2, 'DateDiff', 'date2')));
    return mkNum(dateDiffSerial(interval, d1, d2), 'long');
  }),
  dateserial: B(undefined, function* (ctx, args) {
    let y = Math.round(n(ctx, args, 0, 'DateSerial', 'year'));
    if (y >= 0 && y <= 99) y += 1900;
    const m = Math.round(n(ctx, args, 1, 'DateSerial', 'month'));
    const d = Math.round(n(ctx, args, 2, 'DateSerial', 'day'));
    const base = new Date(Date.UTC(y, m - 1, 1));
    const serial = Math.round((base.getTime() - Date.UTC(1899, 11, 30)) / 86_400_000) + (d - 1);
    if (serial < 0) rtErr(6, 'la fecha es anterior a 1900.');
    return mkDate(serial);
  }),
  datevalue: B(undefined, function* (ctx, args) {
    const serial = parseVbaDateString(s(ctx, args, 0, 'DateValue', 'date'));
    if (serial === null) rtErr(13, `no es una fecha válida.`);
    return mkDate(serial);
  }),
  environ: B(undefined, function* (ctx, args) {
    void s(ctx, args, 0, 'Environ', 'name');
    return mkStr('');
  }),
  typename: B(undefined, function* (_ctx, args) {
    const v = arg(args, 0);
    if (!v) return mkStr('Empty');
    switch (v.k) {
      case 'empty':
        return mkStr('Empty');
      case 'nullv':
        return mkStr('Null');
      case 'num':
        return mkStr(v.t === 'integer' ? 'Integer' : v.t === 'long' ? 'Long' : v.t === 'single' ? 'Single' : v.t === 'currency' ? 'Currency' : 'Double');
      case 'str':
        return mkStr('String');
      case 'bool':
        return mkStr('Boolean');
      case 'date':
        return mkStr('Date');
      case 'obj':
        return mkStr(v.v === null ? 'Nothing' : objTypeName(v.v));
      case 'arr':
        return mkStr('Variant()');
      case 'cerr':
        return mkStr('Error');
    }
  }),
};

function objTypeName(obj: VbaObj): string {
  switch (obj.kind) {
    case 'range':
      return 'Range';
    case 'sheet':
      return 'Worksheet';
    case 'workbook':
      return 'Workbook';
    case 'application':
      return 'Application';
    case 'worksheetfunction':
      return 'WorksheetFunction';
    case 'worksheets':
      return 'Worksheets';
    case 'err':
      return 'ErrObject';
    default:
      return 'Object';
  }
}

function optN2(args: Array<VbaValue | undefined>, i: number, fallback: number): number {
  const v = args[i];
  return v === undefined ? fallback : toNumber(v);
}

function splitCI(text: string, sep: string, ci: boolean): string[] {
  if (sep === '') return [text];
  if (!ci) return text.split(sep);
  const out: string[] = [];
  let rest = text;
  for (;;) {
    const idx = rest.toLowerCase().indexOf(sep.toLowerCase());
    if (idx < 0) break;
    out.push(rest.slice(0, idx));
    rest = rest.slice(idx + sep.length);
  }
  out.push(rest);
  return out;
}

// ───────────── fechas ─────────────

export function todaySerial(now: Date): number {
  return utcToSerial(now.getFullYear(), now.getMonth() + 1, now.getDate());
}

export function nowSerial(now: Date): number {
  return todaySerial(now) + (now.getHours() * 3600 + now.getMinutes() * 60 + now.getSeconds()) / 86400;
}

const DATE_INTERVALS = new Set(['d', 'y', 'w', 'ww', 'm', 'yyyy', 'h', 'n', 's']);

function dateAddSerial(interval: string, count: number, serial: number): number {
  const iv = interval.toLowerCase();
  if (!DATE_INTERVALS.has(iv)) rtErr(5, `el intervalo «${interval}» de DateAdd no es válido (usa d, m, yyyy, ww, h, n o s).`);
  if (iv === 'h') return serial + count / 24;
  if (iv === 'n') return serial + count / 1440;
  if (iv === 's') return serial + count / 86400;
  if (iv === 'd' || iv === 'y' || iv === 'w') return Math.floor(serial) + count;
  if (iv === 'ww') return Math.floor(serial) + count * 7;
  // m o yyyy: añade meses conservando el día
  const base = serialToDate(Math.floor(serial));
  const months = iv === 'm' ? count : count * 12;
  const target = new Date(Date.UTC(base.getUTCFullYear(), base.getUTCMonth() + months, 1));
  const y = target.getUTCFullYear();
  const m = target.getUTCMonth();
  const lastDay = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
  return utcToSerial(y, m + 1, Math.min(base.getUTCDate(), lastDay));
}

function dateDiffSerial(interval: string, d1: number, d2: number): number {
  const iv = interval.toLowerCase();
  if (!DATE_INTERVALS.has(iv)) rtErr(5, `el intervalo «${interval}» de DateDiff no es válido (usa d, m, yyyy, ww, h, n o s).`);
  if (iv === 'h') return Math.trunc((d2 - d1) * 24);
  if (iv === 'n') return Math.trunc((d2 - d1) * 1440);
  if (iv === 's') return Math.trunc((d2 - d1) * 86400);
  const days = Math.floor(d2) - Math.floor(d1);
  if (iv === 'd' || iv === 'y' || iv === 'w') return days;
  if (iv === 'ww') return Math.trunc(days / 7);
  const a = serialToDate(Math.floor(d1));
  const b = serialToDate(Math.floor(d2));
  if (iv === 'm') return (b.getUTCFullYear() - a.getUTCFullYear()) * 12 + (b.getUTCMonth() - a.getUTCMonth());
  return b.getUTCFullYear() - a.getUTCFullYear(); // yyyy
}

// ───────────── Format ─────────────

const MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
const DIAS = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];

/** Format(valor, formato): formatos con nombre, patrones numéricos y de fecha. */
export function formatValue(v: VbaValue, fmt: string | undefined): string {
  if (fmt === undefined || fmt === '') return toDisplay(v);
  const named = fmt.trim().toLowerCase();
  if (v.k === 'str' && (named === '@' || fmt.trim() === '@')) return v.v;
  // Formatos con nombre
  if (named === 'general') return toDisplay(v);
  if (named === 'currency') return formatNumber(toNumber(v), 'currency');
  if (named === 'standard') return formatNumber(toNumber(v), 'decimal');
  if (named === 'fixed') return toNumber(v).toFixed(2);
  if (named === 'percent') return formatNumber(toNumber(v), 'percent');
  if (named === 'scientific') return toNumber(v).toExponential(2);
  if (named === 'yes/no') return toBool(v) ? 'Sí' : 'No';
  if (named === 'true/false') return toBool(v) ? 'Verdadero' : 'Falso';
  if (named === 'on/off') return toBool(v) ? 'Activo' : 'Inactivo';
  if (named === 'short date') return fmtDatePattern(toNumber(v), 'dd/mm/yyyy');
  if (named === 'long date') {
    const d = serialToDate(Math.floor(toNumber(v)));
    return `${DIAS[d.getUTCDay()]}, ${d.getUTCDate()} de ${MESES[d.getUTCMonth()]} de ${d.getUTCFullYear()}`;
  }
  if (named === 'medium date') return fmtDatePattern(toNumber(v), 'dd/mmm/yy');
  if (named === 'short time') return fmtDatePattern(toNumber(v), 'hh:mm');
  if (named === 'long time') return fmtDatePattern(toNumber(v), 'hh:mm:ss');
  if (named === 'medium time') return fmtDatePattern(toNumber(v), 'hh:mm AM/PM');
  const stripped = fmt.replace(/\[[^\]]*\]/g, '').replace(/"[^"]*"/g, '').replace(/\\./g, '');
  if (isDateFmt(stripped)) return fmtDatePattern(toNumber(v), fmt);
  return fmtNumberPattern(toNumber(v), stripped, fmt);
}

function isDateFmt(stripped: string): boolean {
  const rest = stripped.replace(/[\d #,.:;%$€()[\]"/\\-]/g, '');
  if (!rest) return false;
  return [...rest.toLowerCase()].every(c => 'dmyhsampt'.includes(c));
}

function fmtDatePattern(serial: number, fmt: string): string {
  const d = serialToDate(Math.floor(serial));
  const frac = serial - Math.floor(serial);
  const t = new Date(Date.UTC(1899, 11, 30) + serial * 86_400_000);
  const pad2 = (x: number) => String(x).padStart(2, '0');
  const map: Record<string, string> = {
    yyyy: String(d.getUTCFullYear()),
    yy: String(d.getUTCFullYear()).slice(-2),
    mmmm: MESES[d.getUTCMonth()],
    mmm: MESES[d.getUTCMonth()].slice(0, 3),
    mm: pad2(d.getUTCMonth() + 1),
    m: String(d.getUTCMonth() + 1),
    dddd: DIAS[d.getUTCDay()],
    ddd: DIAS[d.getUTCDay()].slice(0, 3),
    dd: pad2(d.getUTCDate()),
    d: String(d.getUTCDate()),
    hh: pad2(frac > 0 ? t.getUTCHours() : 0),
    h: String(frac > 0 ? t.getUTCHours() : 0),
    nn: pad2(frac > 0 ? t.getUTCMinutes() : 0),
    n: String(frac > 0 ? t.getUTCMinutes() : 0),
    ss: pad2(frac > 0 ? t.getUTCSeconds() : 0),
    s: String(frac > 0 ? t.getUTCSeconds() : 0),
    'am/pm': t.getUTCHours() < 12 ? 'a.m.' : 'p.m.',
  };
  return fmt.replace(/\\.|am\/pm|dddd|ddd|yyyy|yy|mmmm|mmm|mm|nn|hh|ss|dd|[^A-Za-z0-9]+|[A-Za-z]+/gi, token => {
    if (token.startsWith('\\')) return token.slice(1);
    const lower = token.toLowerCase();
    if (map[lower] !== undefined) return map[lower];
    if (/^[^A-Za-z0-9]+$/.test(token)) return token;
    return token.replace(/[a-z]/gi, ch => (lower.includes(ch.toLowerCase()) ? '' : ch));
  });
}

function fmtNumberPattern(value: number, stripped: string, original: string): string {
  const percent = stripped.includes('%');
  const x = percent ? value * 100 : value;
  const decMatch = /\.(0+#*)/.exec(stripped);
  const decimals = decMatch ? decMatch[1].replace(/#/g, '').length : 0;
  const extraDecimals = decMatch ? decMatch[1].length - decimals : 0;
  const grouping = stripped.includes(',');
  const intPart = stripped.split('.')[0] ?? '';
  const minInt = (intPart.match(/0/g) ?? []).length;
  const fixed = x.toLocaleString('en-US', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals + extraDecimals,
    useGrouping: grouping,
    minimumIntegerDigits: Math.max(1, Math.min(20, minInt)),
  });
  let out = percent ? `${fixed}%` : fixed;
  // Textos literales entre comillas del formato original
  for (const m of original.matchAll(/"([^"]*)"/g)) out += m[1];
  return out;
}

// ───────────── constantes ─────────────

const NUM_CONSTS: Record<string, number> = {
  vbokonly: 0,
  vbokcancel: 1,
  vbabortretryignore: 2,
  vbyesnocancel: 3,
  vbyesno: 4,
  vbretrycancel: 5,
  vbcritical: 16,
  vbquestion: 32,
  vbexclamation: 48,
  vbinformation: 64,
  vbdefaultbutton1: 0,
  vbdefaultbutton2: 256,
  vbdefaultbutton3: 512,
  vbok: 1,
  vbcancel: 2,
  vbabort: 3,
  vbretry: 4,
  vbignore: 5,
  vbyes: 6,
  vbno: 7,
  vbbinarycompare: 0,
  vbtextcompare: 1,
  vbdatabasecompare: 2,
  vbuppercase: 1,
  vblowercase: 2,
  vbpropercase: 3,
  vbsunday: 0,
  vbmonday: 1,
  vbtuesday: 2,
  vbwednesday: 3,
  vbthursday: 4,
  vbfriday: 5,
  vbsaturday: 6,
  xlguess: 0,
  xlyes: 1,
  xlno: 2,
  xlascending: 1,
  xldescending: 2,
  xltoptobottom: 1,
  xllefttoright: 2,
  xlwhole: 1,
  xlpart: 2,
  xlup: -4162,
  xldown: -4121,
  xltoleft: -4151,
  xltoright: -4159,
  xlcenter: -4108,
  xlleft: -4131,
  xlright: -4152,
  xltop: -4160,
  xlbottom: -4107,
  xlnone: -4142,
  xledgeleft: 7,
  xledgetop: 8,
  xledgebottom: 9,
  xledgeright: 10,
  xlinsidevertical: 11,
  xlinsidehorizontal: 12,
  xlcontinuous: 1,
  xlthin: 2,
};

export const BUILTIN_CONSTS: Record<string, VbaValue> = {
  vbcrlf: mkStr('\r\n'),
  vbnewline: mkStr('\r\n'),
  vblf: mkStr('\n'),
  vbcr: mkStr('\r'),
  vbtab: mkStr('\t'),
  vbback: mkStr('\b'),
  vbnullstring: mkStr(''),
  vbnullchar: mkStr('\0'),
  vbobjecterror: mkNum(-2147221504, 'long'),
  ...Object.fromEntries(Object.entries(NUM_CONSTS).map(([k, v]) => [k, mkNum(v, 'long')])),
};

export const BUILTIN_FUNCTION_NAMES = new Set(Object.keys(BUILTINS));
export const BUILTIN_CONST_NAMES = new Set(Object.keys(BUILTIN_CONSTS));

/** Busca una función integrada por nombre (insensible a mayúsculas). */
export function findBuiltin(name: string): BuiltinDef | null {
  return BUILTINS[name.toLowerCase()] ?? null;
}

/** Convierte la respuesta de MsgBox en su constante numérica. */
export function msgBoxAnswerCode(answer: DialogAnswer): number {
  if (answer === 'yes') return 6;
  if (answer === 'no') return 7;
  if (answer === 'cancel') return 2;
  return 1;
}

/** Acceso a un elemento de matriz con validación de límites. */
export function arrayElement(arr: VbaArray, idx: number[]): { value: VbaValue; set(v: VbaValue): void } {
  if (arr.dims.length === 0) rtErr(9, 'la matriz no está dimensionada (usa ReDim).');
  if (idx.length !== arr.dims.length) {
    rtErr(9, idx.length === 1 && arr.dims.length > 1 ? 'la matriz necesita dos índices.' : 'los índices no coinciden con las dimensiones.');
  }
  let flat = 0;
  for (let d = 0; d < idx.length; d++) {
    const dim = arr.dims[d];
    if (idx[d] < dim.lo || idx[d] > dim.hi) rtErr(9, `el índice ${idx[d]} está fuera de ${dim.lo} a ${dim.hi}.`);
    const size = dim.hi - dim.lo + 1;
    flat = flat * size + (idx[d] - dim.lo);
  }
  return {
    value: arr.data[flat] ?? EMPTY,
    set(v: VbaValue) {
      arr.data[flat] = v;
    },
  };
}
