/**
 * Analizador de fórmulas de Excel: tokenizador + descenso recursivo.
 * Acepta nombres de función en español o inglés y `;` o `,` como separador de argumentos.
 * Guarda las posiciones de cada referencia para poder desplazar fórmulas al copiarlas.
 */
import { lettersToCol } from '../model/refs';
import { ERR_TEXT, makeErr, type CellError, type ErrCode } from '../model/types';

export const MAX_FORMULA_COL = 16384;
export const MAX_FORMULA_ROW = 1048576;

export class FormulaSyntaxError extends Error {}

function syn(message: string): FormulaSyntaxError {
  return new FormulaSyntaxError(message);
}

export interface CellRefTok {
  row: number;
  col: number;
  absRow: boolean;
  absCol: boolean;
}

export type Node =
  | { k: 'num'; v: number }
  | { k: 'str'; v: string }
  | { k: 'bool'; v: boolean }
  | { k: 'err'; v: CellError }
  | { k: 'ref'; ref: CellRefTok }
  | { k: 'range'; a: CellRefTok; b: CellRefTok; wholeCols: boolean }
  | { k: 'unary'; op: '-' | '+'; a: Node }
  | { k: 'postfix'; op: '%'; a: Node }
  | { k: 'binary'; op: string; a: Node; b: Node }
  | { k: 'call'; name: string; args: Node[] }
  | { k: 'unknown'; name: string }
  | { k: 'empty' };

type TokType = 'num' | 'str' | 'ref' | 'range' | 'func' | 'ident' | 'op' | 'lp' | 'rp' | 'sep' | 'err';

export interface Tok {
  t: TokType;
  /** Posición inicial en el texto de la fórmula (sin el «=» inicial). */
  s: number;
  /** Posición final (exclusiva). */
  e: number;
  text: string;
  v?: number | string | CellError;
  a?: CellRefTok;
  b?: CellRefTok;
  wholeCols?: boolean;
}

const NUM_RE = /(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?/y;
const CELL_RE = /(\$?)([A-Za-z]{1,3})(\$?)([0-9]+)/y;
const COL_RANGE_RE = /(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![0-9(])/y;
const IDENT_RE = /[\p{L}_][\p{L}\p{N}_.]*/uy;
const ERR_RE = /#[^\s(),;"^&=<>\[\]{}]+/y;

const ERR_CODE_TO_KEY = new Map<string, ErrCode>();
for (const key of Object.keys(ERR_TEXT) as ErrCode[]) ERR_CODE_TO_KEY.set(ERR_TEXT[key], key);
// También se admiten los códigos en inglés (#N/A, #DIV/0!…): se puede escribir en cualquier idioma.
const ERR_EN_TO_ES: Record<string, ErrCode> = { '#DIV/0!': 'DIV0', '#NAME?': 'NAME', '#VALUE!': 'VALUE', '#REF!': 'REF', '#N/A': 'NA', '#NUM!': 'NUM', '#NULL!': 'NULL', '#SPILL!': 'SPILL', '#CALC!': 'CALC' };
for (const [text, key] of Object.entries(ERR_EN_TO_ES)) ERR_CODE_TO_KEY.set(text, key);

function isLetter(ch: string): boolean {
  return /\p{L}/u.test(ch);
}

function cellRef(m: RegExpExecArray): CellRefTok {
  return { absCol: m[1] === '$', col: lettersToCol(m[2]), absRow: m[3] === '$', row: Number(m[4]) };
}

function refValid(r: CellRefTok): boolean {
  return r.col >= 1 && r.col <= MAX_FORMULA_COL && r.row >= 1 && r.row <= MAX_FORMULA_ROW;
}

function skipSpaces(src: string, i: number): number {
  while (src[i] === ' ' || src[i] === '\t') i++;
  return i;
}

/** Tokeniza el cuerpo de una fórmula (sin «=»). Lanza FormulaSyntaxError si hay caracteres no válidos. */
export function tokenize(src: string): Tok[] {
  const out: Tok[] = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i];
    if (ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r') {
      i++;
      continue;
    }
    if (ch === '"') {
      let j = i + 1;
      let text = '';
      for (;;) {
        if (j >= src.length) throw syn('Faltan comillas de cierre en el texto.');
        if (src[j] === '"') {
          if (src[j + 1] === '"') {
            text += '"';
            j += 2;
            continue;
          }
          break;
        }
        text += src[j++];
      }
      out.push({ t: 'str', s: i, e: j + 1, text: src.slice(i, j + 1), v: text });
      i = j + 1;
      continue;
    }
    if (ch === '#') {
      ERR_RE.lastIndex = i;
      const m = ERR_RE.exec(src);
      if (!m) throw syn('Error no reconocido.');
      // Se queda con el prefijo que sea un código conocido, para no tragarse «*2» en «#N/A*2».
      let text = m[0];
      while (text.length > 1 && !ERR_CODE_TO_KEY.has(text.toUpperCase())) text = text.slice(0, -1);
      const key = ERR_CODE_TO_KEY.get(text.toUpperCase());
      out.push({
        t: 'err',
        s: i,
        e: i + text.length,
        text,
        v: key ? makeErr(key) : makeErr('NAME', `«${text}» no es un código de error de Excel.`),
      });
      i += text.length;
      continue;
    }
    if (/[0-9]/.test(ch) || (ch === '.' && /[0-9]/.test(src[i + 1] ?? ''))) {
      NUM_RE.lastIndex = i;
      const m = NUM_RE.exec(src);
      if (!m) throw syn('Número no válido.');
      out.push({ t: 'num', s: i, e: i + m[0].length, text: m[0], v: Number(m[0]) });
      i += m[0].length;
      continue;
    }
    if (ch === '$' || isLetter(ch)) {
      CELL_RE.lastIndex = i;
      const cm = CELL_RE.exec(src);
      if (cm) {
        const after = src[i + cm[0].length] ?? '';
        const ref = cellRef(cm);
        if (refValid(ref) && after !== '(' && !isLetter(after) && !/[0-9_]/.test(after)) {
          const j = skipSpaces(src, i + cm[0].length);
          if (src[j] === ':') {
            const k = skipSpaces(src, j + 1);
            CELL_RE.lastIndex = k;
            const cm2 = CELL_RE.exec(src);
            if (cm2) {
              const b = cellRef(cm2);
              if (refValid(b)) {
                out.push({ t: 'range', s: i, e: k + cm2[0].length, text: src.slice(i, k + cm2[0].length), a: ref, b, wholeCols: false });
                i = k + cm2[0].length;
                continue;
              }
            }
          }
          out.push({ t: 'ref', s: i, e: i + cm[0].length, text: cm[0], a: ref });
          i += cm[0].length;
          continue;
        }
      }
      COL_RANGE_RE.lastIndex = i;
      const cr = COL_RANGE_RE.exec(src);
      if (cr) {
        const c1 = lettersToCol(cr[2]);
        const c2 = lettersToCol(cr[4]);
        if (c1 >= 1 && c2 >= 1) {
          out.push({
            t: 'range',
            s: i,
            e: i + cr[0].length,
            text: cr[0],
            a: { row: 1, col: Math.min(c1, c2), absRow: true, absCol: cr[1] === '$' },
            b: { row: MAX_FORMULA_ROW, col: Math.max(c1, c2), absRow: true, absCol: cr[3] === '$' },
            wholeCols: true,
          });
          i += cr[0].length;
          continue;
        }
      }
      IDENT_RE.lastIndex = i;
      const im = IDENT_RE.exec(src);
      if (im) {
        const j = skipSpaces(src, i + im[0].length);
        if (src[j] === '(') {
          out.push({ t: 'func', s: i, e: j, text: im[0], v: im[0].toUpperCase() });
          i = j;
          continue;
        }
        out.push({ t: 'ident', s: i, e: i + im[0].length, text: im[0], v: im[0].toUpperCase() });
        i += im[0].length;
        continue;
      }
      throw syn(`No se reconoce «${src.slice(i, i + 8)}».`);
    }
    const two = src.slice(i, i + 2);
    if (two === '<>' || two === '<=' || two === '>=' || two === '=>' || two === '=<') {
      if (two === '=>' || two === '=<') throw syn(`Operador no válido «${two}». Usa >= o <=.`);
      out.push({ t: 'op', s: i, e: i + 2, text: two });
      i += 2;
      continue;
    }
    if ('=<>+-*/^&%'.includes(ch)) {
      out.push({ t: 'op', s: i, e: i + 1, text: ch });
      i++;
      continue;
    }
    if (ch === '(') {
      out.push({ t: 'lp', s: i, e: i + 1, text: ch });
      i++;
      continue;
    }
    if (ch === ')') {
      out.push({ t: 'rp', s: i, e: i + 1, text: ch });
      i++;
      continue;
    }
    if (ch === ';' || ch === ',') {
      out.push({ t: 'sep', s: i, e: i + 1, text: ch });
      i++;
      continue;
    }
    throw syn(`Carácter no válido «${ch}».`);
  }
  return out;
}

class Parser {
  i = 0;
  constructor(private readonly toks: Tok[]) {}

  peek(): Tok | undefined {
    return this.toks[this.i];
  }

  next(): Tok | undefined {
    return this.toks[this.i++];
  }

  isOp(...texts: string[]): boolean {
    const t = this.peek();
    return !!t && t.t === 'op' && texts.includes(t.text);
  }

  expr(): Node {
    return this.comparison();
  }

  private comparison(): Node {
    let a = this.concat();
    for (;;) {
      const t = this.peek();
      if (!t || t.t !== 'op' || !['=', '<>', '<', '>', '<=', '>='].includes(t.text)) return a;
      this.next();
      a = { k: 'binary', op: t.text, a, b: this.concat() };
    }
  }

  private concat(): Node {
    let a = this.additive();
    while (this.isOp('&')) {
      this.next();
      a = { k: 'binary', op: '&', a, b: this.additive() };
    }
    return a;
  }

  private additive(): Node {
    let a = this.multiplicative();
    for (;;) {
      if (this.isOp('+')) {
        this.next();
        a = { k: 'binary', op: '+', a, b: this.multiplicative() };
      } else if (this.isOp('-')) {
        this.next();
        a = { k: 'binary', op: '-', a, b: this.multiplicative() };
      } else return a;
    }
  }

  private multiplicative(): Node {
    let a = this.power();
    for (;;) {
      if (this.isOp('*')) {
        this.next();
        a = { k: 'binary', op: '*', a, b: this.power() };
      } else if (this.isOp('/')) {
        this.next();
        a = { k: 'binary', op: '/', a, b: this.power() };
      } else return a;
    }
  }

  private power(): Node {
    let a = this.unary();
    // En Excel «^» se asocia a la izquierda: 2^3^2 = (2^3)^2 = 64.
    while (this.isOp('^')) {
      this.next();
      a = { k: 'binary', op: '^', a, b: this.unary() };
    }
    return a;
  }

  private unary(): Node {
    if (this.isOp('-')) {
      this.next();
      return { k: 'unary', op: '-', a: this.unary() };
    }
    if (this.isOp('+')) {
      this.next();
      return { k: 'unary', op: '+', a: this.unary() };
    }
    return this.postfix();
  }

  private postfix(): Node {
    let a = this.primary();
    while (this.isOp('%')) {
      this.next();
      a = { k: 'postfix', op: '%', a };
    }
    return a;
  }

  private args(): Node[] {
    const out: Node[] = [];
    if (!this.peek() || this.peek()!.t !== 'lp') throw syn('Falta «(» después del nombre de la función.');
    this.next();
    if (this.peek()?.t === 'rp') {
      this.next();
      return out;
    }
    for (;;) {
      const t = this.peek();
      if (!t) throw syn('Falta «)» al final de la función.');
      if (t.t === 'sep' || t.t === 'rp') out.push({ k: 'empty' });
      else out.push(this.expr());
      const after = this.peek();
      if (!after) throw syn('Falta «)» al final de la función.');
      if (after.t === 'sep') {
        this.next();
        continue;
      }
      if (after.t === 'rp') {
        this.next();
        break;
      }
      throw syn('Falta «;» entre dos argumentos.');
    }
    return out;
  }

  private primary(): Node {
    const t = this.peek();
    if (!t) throw syn('La fórmula está incompleta.');
    switch (t.t) {
      case 'num':
        this.next();
        return { k: 'num', v: t.v as number };
      case 'str':
        this.next();
        return { k: 'str', v: t.v as string };
      case 'err':
        this.next();
        return { k: 'err', v: t.v as CellError };
      case 'ref':
        this.next();
        return { k: 'ref', ref: t.a as CellRefTok };
      case 'range':
        this.next();
        return { k: 'range', a: t.a as CellRefTok, b: t.b as CellRefTok, wholeCols: !!t.wholeCols };
      case 'func': {
        this.next();
        return { k: 'call', name: t.v as string, args: this.args() };
      }
      case 'ident': {
        this.next();
        const name = t.v as string;
        if (name === 'VERDADERO' || name === 'TRUE') return { k: 'bool', v: true };
        if (name === 'FALSO' || name === 'FALSE') return { k: 'bool', v: false };
        return { k: 'unknown', name };
      }
      case 'lp': {
        this.next();
        const e = this.expr();
        const close = this.peek();
        if (!close || close.t !== 'rp') throw syn('Falta «)».');
        this.next();
        return e;
      }
      default:
        throw syn(`No se esperaba «${t.text}».`);
    }
  }
}

const astCache = new WeakMap<object, { input: string; ast: Node | null; error: string | null }>();

/** Analiza una fórmula completa (con o sin «=»). Lanza FormulaSyntaxError. */
export function parseFormula(text: string): Node {
  const src = text.startsWith('=') ? text.slice(1) : text;
  const toks = tokenize(src);
  if (toks.length === 0) throw syn('La fórmula está vacía.');
  const p = new Parser(toks);
  const node = p.expr();
  if (p.i !== toks.length) throw syn('Hay texto de más al final de la fórmula.');
  return node;
}

/** Versión con caché por celda: devuelve el AST o el mensaje de error. */
export function cellAst(cell: { input: string }, cacheKey: object): { ast: Node | null; error: string | null } {
  const hit = astCache.get(cacheKey);
  if (hit && hit.input === cell.input) return { ast: hit.ast, error: hit.error };
  let entry: { input: string; ast: Node | null; error: string | null };
  try {
    entry = { input: cell.input, ast: parseFormula(cell.input), error: null };
  } catch (e) {
    entry = { input: cell.input, ast: null, error: e instanceof Error ? e.message : String(e) };
  }
  astCache.set(cacheKey, entry);
  return { ast: entry.ast, error: entry.error };
}

/** Mensaje de error de sintaxis o null si la fórmula es válida. */
export function validateFormula(text: string): string | null {
  try {
    parseFormula(text);
    return null;
  } catch (e) {
    return e instanceof FormulaSyntaxError ? e.message : 'La fórmula no es válida.';
  }
}

function shiftRef(r: CellRefTok, dr: number, dc: number): string | null {
  const row = r.absRow ? r.row : r.row + dr;
  const col = r.absCol ? r.col : r.col + dc;
  if (row < 1 || col < 1) return null;
  return (r.absCol ? '$' : '') + lettersOf(col) + (r.absRow ? '$' : '') + row;
}

function lettersOf(col: number): string {
  let s = '';
  for (let c = col; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(((c - 1) % 26) + 65) + s;
  return s;
}

/**
 * Desplaza una fórmula como lo hace Excel al copiarla o arrastrarla: las referencias
 * relativas se mueven (dr, dc) y las absolutas ($A$1) no. Las que salen de la hoja
 * se convierten en #¡REF!. El resto del texto se conserva tal cual.
 */
export function shiftFormula(input: string, dr: number, dc: number): string {
  if (!input.startsWith('=')) return input;
  const body = input.slice(1);
  let toks: Tok[];
  try {
    toks = tokenize(body);
  } catch {
    return input;
  }
  let out = '';
  let pos = 0;
  for (const t of toks) {
    out += body.slice(pos, t.s);
    pos = t.e;
    if (t.t === 'ref' && t.a) {
      const s = shiftRef(t.a, dr, dc);
      out += s ?? ERR_TEXT.REF;
    } else if (t.t === 'range' && t.a && t.b) {
      const a = shiftRef(t.a, dr, dc) ?? ERR_TEXT.REF;
      const b = shiftRef(t.b, dr, dc) ?? ERR_TEXT.REF;
      out += `${a}:${b}`;
    } else {
      out += t.text;
    }
  }
  out += body.slice(pos);
  return '=' + out;
}

/** Funciones a las que llama una fórmula, identificadas por el texto tal como aparece (en mayúsculas). */
export function functionNamesIn(input: string): string[] {
  const names: string[] = [];
  try {
    for (const t of tokenize(input.startsWith('=') ? input.slice(1) : input)) if (t.t === 'func') names.push(t.v as string);
  } catch {
    return names;
  }
  return names;
}

/** Fórmula en forma normal: mayúsculas, sin espacios, «;» como separador y nombres de función canónicos. */
export function normalizeFormula(input: string, canon: (name: string) => string): string {
  try {
    const body = input.startsWith('=') ? input.slice(1) : input;
    const toks = tokenize(body);
    let out = '';
    for (const t of toks) {
      if (t.t === 'func') out += canon(t.v as string);
      else if (t.t === 'sep') out += ';';
      else if (t.t === 'str') out += `"${(t.v as string).replace(/"/g, '""')}"`;
      else out += t.text.toUpperCase();
    }
    return '=' + out;
  } catch {
    return input;
  }
}

