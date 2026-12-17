/**
 * Analizador léxico del subconjunto de VBA: une las líneas continuadas con « _»,
 * quita los comentarios ('…' y Rem) y produce líneas lógicas con sus tokens.
 * Las instrucciones se separan con «:» (el analizador sintáctico la trata como token).
 */
import { parseDateSerial } from '../model/sheet';

export class VbaSyntaxError extends Error {
  constructor(readonly detail: string, readonly line: number) {
    super(detail);
    this.name = 'VbaSyntaxError';
  }
}

export interface Tok {
  t: 'id' | 'num' | 'str' | 'date' | 'op';
  /** Texto original; los identificadores conservan sus mayúsculas/minúsculas. */
  text: string;
  /** Valor numérico (para num) o serie de fecha (para date). */
  num?: number;
  /** Línea lógica (1-based, tras unir las continuaciones). */
  line: number;
}

export interface SrcLine {
  no: number;
  toks: Tok[];
}

const ID_START = /[\p{L}_]/u;
const ID_PART = /[\p{L}\p{N}_]/u;
const NUM_RE = /^(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/;
const HEX_RE = /^[0-9A-Fa-f]+/;
const OCT_RE = /^[0-7]+/;
const OPS2 = ['<=', '>=', '<>', ':='];
const OPS1 = '+-*/\\^&=<>(),;:.';

/** Sufijos de tipo VBA que se aceptan y se ignoran (x%, n&, s$, v!, d#, c@). */
const SUFFIX = '%$&!#@';

export function lexLines(code: string): SrcLine[] {
  const physical = code.split(/\r\n|\r|\n/);
  const out: SrcLine[] = [];
  let i = 0;
  while (i < physical.length) {
    const no = i + 1;
    const toks: Tok[] = [];
    for (;;) {
      const cont = lexPhysical(physical[i], no, toks);
      i++;
      if (!cont) break;
      if (i >= physical.length) {
        throw new VbaSyntaxError('La última línea termina con un carácter de continuación «_» sin línea siguiente.', no);
      }
    }
    out.push({ no, toks });
  }
  return out;
}

/** Analiza una línea física añadiendo sus tokens a `toks`. Devuelve true si continúa en la siguiente. */
function lexPhysical(text: string, line: number, toks: Tok[]): boolean {
  let p = 0;
  while (p < text.length) {
    const ch = text[p];
    if (ch === ' ' || ch === '\t' || ch === '\f' || ch === '\v') {
      p++;
      continue;
    }
    // Comentarios: apóstrofo en cualquier punto; Rem al inicio de una instrucción.
    if (ch === "'") return false;
    if (ID_START.test(ch) && atStatementStart(toks) && text.slice(p, p + 3).toLowerCase() === 'rem' && !ID_PART.test(text[p + 3] ?? ' ')) {
      return false;
    }
    if (ch === '_') {
      // Solo vale como continuación: el resto de la línea debe ser espacio en blanco.
      if (text.slice(p + 1).trim() !== '') {
        throw new VbaSyntaxError('Uso no válido del carácter de continuación «_».', line);
      }
      return true;
    }
    if (ch === '"') {
      p = lexString(text, p, line, toks);
      continue;
    }
    if (ch === '#') {
      p = lexDateLiteral(text, p, line, toks);
      continue;
    }
    if (/[0-9]/.test(ch) || (ch === '.' && /[0-9]/.test(text[p + 1] ?? ''))) {
      p = lexNumber(text, p, line, toks);
      continue;
    }
    if (ch === '&' && /[HhOo]/.test(text[p + 1] ?? '')) {
      p = lexHexOctal(text, p, line, toks);
      continue;
    }
    if (ID_START.test(ch)) {
      p = lexIdent(text, p, line, toks);
      continue;
    }
    const two = text.slice(p, p + 2);
    if (OPS2.includes(two)) {
      toks.push({ t: 'op', text: two, line });
      p += 2;
      continue;
    }
    if (OPS1.includes(ch)) {
      toks.push({ t: 'op', text: ch, line });
      p++;
      continue;
    }
    throw new VbaSyntaxError(`Carácter no válido: «${ch}».`, line);
  }
  return false;
}

function atStatementStart(toks: Tok[]): boolean {
  return toks.length === 0 || (toks[toks.length - 1].t === 'op' && toks[toks.length - 1].text === ':');
}

function lexString(text: string, p: number, line: number, toks: Tok[]): number {
  let i = p + 1;
  let out = '';
  for (;;) {
    if (i >= text.length) throw new VbaSyntaxError('Falta la comilla de cierre de la cadena de texto.', line);
    if (text[i] === '"') {
      if (text[i + 1] === '"') {
        out += '"';
        i += 2;
        continue;
      }
      break;
    }
    out += text[i];
    i++;
  }
  toks.push({ t: 'str', text: out, line });
  return i + 1;
}

function lexNumber(text: string, p: number, line: number, toks: Tok[]): number {
  const m = NUM_RE.exec(text.slice(p));
  if (!m) throw new VbaSyntaxError('Número no válido.', line);
  const value = Number(m[0]);
  let end = p + m[0].length;
  // Sufijo de tipo opcional (10&, 5%, 2.5#…): se ignora.
  if (SUFFIX.includes(text[end] ?? '')) end++;
  toks.push({ t: 'num', text: m[0], num: value, line });
  return end;
}

function lexHexOctal(text: string, p: number, line: number, toks: Tok[]): number {
  const kind = text[p + 1].toLowerCase();
  const body = text.slice(p + 2);
  const m = kind === 'h' ? HEX_RE.exec(body) : OCT_RE.exec(body);
  if (!m) throw new VbaSyntaxError('Literal hexadecimal o octal no válido.', line);
  const value = parseInt(m[0], kind === 'h' ? 16 : 8);
  let end = p + 2 + m[0].length;
  if (SUFFIX.includes(text[end] ?? '')) end++;
  toks.push({ t: 'num', text: `&${kind.toUpperCase()}${m[0]}`, num: value, line });
  return end;
}

function lexIdent(text: string, p: number, line: number, toks: Tok[]): number {
  let i = p;
  while (i < text.length && ID_PART.test(text[i])) i++;
  const word = text.slice(p, i);
  if (SUFFIX.includes(text[i] ?? '')) i++;
  toks.push({ t: 'id', text: word, line });
  return i;
}

/** Literal de fecha #15/03/2025#, #2025-03-15#, #10:30:00# o #15/03/2025 10:30#. */
function lexDateLiteral(text: string, p: number, line: number, toks: Tok[]): number {
  const end = text.indexOf('#', p + 1);
  if (end < 0) throw new VbaSyntaxError('Falta el «#» de cierre del literal de fecha.', line);
  const body = text.slice(p + 1, end).trim();
  const serial = parseVbaDateLiteral(body);
  if (serial === null) throw new VbaSyntaxError(`Literal de fecha no válido: «#${body}#».`, line);
  toks.push({ t: 'date', text: body, num: serial, line });
  return end + 1;
}

export function parseVbaDateLiteral(body: string): number | null {
  const [datePart, timePart] = body.split(/\s+/);
  const serial = datePart ? parseDateSerial(datePart) : 0;
  if (datePart && serial === null) return null;
  let frac = 0;
  if (timePart) {
    const m = /^(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?$/.exec(timePart);
    if (!m) return null;
    const h = Number(m[1]);
    const mi = Number(m[2]);
    const s = m[3] ? Number(m[3]) : 0;
    if (h > 23 || mi > 59 || s > 59) return null;
    frac = (h * 3600 + mi * 60 + s) / 86400;
  }
  return (serial ?? 0) + frac;
}

/** Serie de Excel para una hora del día (para DateSerial/TimeSerial y conversión de horas). */
export function timeOfDayFraction(h: number, m: number, s: number): number {
  return (h * 3600 + m * 60 + s) / 86400;
}
