/**
 * Referencias de una fórmula en edición (A1, B2:D10, Hoja!A1): dónde están en el texto, a qué
 * rango apuntan y de qué color se pintan, como hace Excel mientras se edita una celda.
 */
import { parseRange, type RangeRef } from '../../engine/model/refs';

/** Colores de Excel para las referencias, en orden de aparición. */
export const REF_COLORS = ['#2563eb', '#dc2626', '#16a34a', '#7c3aed', '#0891b2', '#ea580c', '#be185d', '#ca8a04'];

export interface FormulaRef {
  /** Índices en el texto: [start, end). */
  start: number;
  end: number;
  text: string;
  /** Rango en la hoja activa, o null si apunta a otra hoja o está fuera de la cuadrícula. */
  range: RangeRef | null;
  color: string;
}

const REF_RE = /\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?/gi;
const SHEET_QUOTED_RE = /'[^']*'!$/;
const SHEET_PLAIN_RE = /[\p{L}\p{N}_]+!$/u;

/** true si `index` cae dentro de un texto entre comillas (se ignoran las comillas dobles «""»). */
function insideQuotes(text: string, index: number): boolean {
  let inString = false;
  for (let i = 0; i < index; i++) {
    if (text[i] !== '"') continue;
    if (inString && text[i + 1] === '"') i++;
    else inString = !inString;
  }
  return inString;
}

/**
 * Extrae las referencias de una fórmula. Ignora lo que está entre comillas, los nombres de
 * función (LOG10, ATAN2) y los números en notación científica (1.5E2).
 */
export function findFormulaRefs(draft: string, activeSheet: string, rowCount: number): FormulaRef[] {
  const out: FormulaRef[] = [];
  const colorByRef = new Map<string, string>();
  for (const match of draft.matchAll(REF_RE)) {
    const start = match.index;
    const text = match[0];
    const end = start + text.length;
    if (insideQuotes(draft, start)) continue;
    // Lo que precede: una hoja («Hoja!» o «'Mi hoja'!») o nada; nunca una letra, dígito o punto.
    const before = draft.slice(0, start);
    let sheet: string | null = null;
    const quoted = SHEET_QUOTED_RE.exec(before);
    const plain = SHEET_PLAIN_RE.exec(before);
    if (quoted) {
      sheet = quoted[0].slice(1, quoted[0].length - 2);
    } else if (plain) {
      const prefix = before.slice(0, plain.index);
      if (/[\p{L}\p{N}_.]$/u.test(prefix)) continue;
      sheet = plain[0].slice(0, -1);
    } else if (/[\p{L}\p{N}_.]$/u.test(before)) {
      continue;
    }
    // Lo que sigue no puede ser una letra, un dígito o un paréntesis («A1B», «A1(» no son referencias).
    if (/[\p{L}\p{N}(]/u.test(draft[end] ?? '')) continue;
    const onActiveSheet = sheet === null || sheet.toLowerCase() === activeSheet.toLowerCase();
    const range = onActiveSheet ? parseRange(text.replace(/\$/g, ''), rowCount) : null;
    const key = (sheet ? `${sheet}!` : '') + text.toUpperCase();
    let color = colorByRef.get(key);
    if (!color) {
      color = REF_COLORS[colorByRef.size % REF_COLORS.length];
      colorByRef.set(key, color);
    }
    out.push({ start, end, text, range, color });
  }
  return out;
}

/** Parte el texto en fragmentos coloreables: los que no son referencia llevan color null. */
export function splitByRefs(text: string, refs: FormulaRef[]): Array<{ text: string; color: string | null }> {
  const parts: Array<{ text: string; color: string | null }> = [];
  let cursor = 0;
  for (const ref of refs) {
    if (ref.start > cursor) parts.push({ text: text.slice(cursor, ref.start), color: null });
    parts.push({ text: text.slice(ref.start, ref.end), color: ref.color });
    cursor = ref.end;
  }
  if (cursor < text.length) parts.push({ text: text.slice(cursor), color: null });
  return parts;
}
