/** Direcciones de celda (A1) y rangos: análisis, formato y recorrido. */

export const MAX_COL = 16384;
export const MAX_ROW = 1048576;

export interface Pos {
  row: number;
  col: number;
}

export interface RangeRef {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

export function colToLetters(col: number): string {
  let s = '';
  for (let c = col; c > 0; c = Math.floor((c - 1) / 26)) {
    s = String.fromCharCode(((c - 1) % 26) + 65) + s;
  }
  return s;
}

export function lettersToCol(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) {
    const d = ch.charCodeAt(0) - 64;
    if (d < 1 || d > 26) return 0;
    n = n * 26 + d;
  }
  return n;
}

/** Dirección A1 sin $: a1(7, 2) = "B7". */
export function a1(row: number, col: number): string {
  return colToLetters(col) + row;
}

const A1_RE = /^\$?([A-Za-z]{1,3})\$?(\d+)$/;
const COL_RANGE_RE = /^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})$/;

export function parseA1(text: string): Pos | null {
  const m = A1_RE.exec(text.trim());
  if (!m) return null;
  const col = lettersToCol(m[1]);
  const row = Number(m[2]);
  if (col < 1 || col > MAX_COL || row < 1 || row > MAX_ROW) return null;
  return { row, col };
}

export function rangeAddress(r: RangeRef): string {
  return r.r1 === r.r2 && r.c1 === r.c2 ? a1(r.r1, r.c1) : `${a1(r.r1, r.c1)}:${a1(r.r2, r.c2)}`;
}

export function normalizeAddress(text: string): string {
  const r = parseRange(text);
  return r ? rangeAddress(r) : text.trim().toUpperCase();
}

/**
 * Analiza "B7", "B7:D9" o "A:C" (columnas completas: filas 1..fullRows).
 * Devuelve null si no es un rango válido.
 */
export function parseRange(text: string, fullRows = 1): RangeRef | null {
  const t = text.replace(/\s+/g, '').toUpperCase();
  if (!t) return null;
  const whole = COL_RANGE_RE.exec(t);
  if (whole) {
    const c1 = lettersToCol(whole[1]);
    const c2 = lettersToCol(whole[2]);
    if (c1 < 1 || c2 < 1 || c1 > MAX_COL || c2 > MAX_COL) return null;
    return { r1: 1, r2: fullRows, c1: Math.min(c1, c2), c2: Math.max(c1, c2) };
  }
  const parts = t.split(':');
  if (parts.length > 2) return null;
  const a = parseA1(parts[0]);
  const b = parts.length === 2 ? parseA1(parts[1]) : a;
  if (!a || !b) return null;
  return {
    r1: Math.min(a.row, b.row),
    r2: Math.max(a.row, b.row),
    c1: Math.min(a.col, b.col),
    c2: Math.max(a.col, b.col),
  };
}

export function rangeHeight(r: RangeRef): number {
  return r.r2 - r.r1 + 1;
}

export function rangeWidth(r: RangeRef): number {
  return r.c2 - r.c1 + 1;
}

export function rangeCount(r: RangeRef): number {
  return rangeHeight(r) * rangeWidth(r);
}

/** Recorre el rango fila por fila. */
export function* iterRange(r: RangeRef): Generator<Pos> {
  for (let row = r.r1; row <= r.r2; row++) {
    for (let col = r.c1; col <= r.c2; col++) {
      yield { row, col };
    }
  }
}

export function rangesEqual(a: RangeRef, b: RangeRef): boolean {
  return a.r1 === b.r1 && a.r2 === b.r2 && a.c1 === b.c1 && a.c2 === b.c2;
}

/** ¿`outer` contiene por completo a `inner`? */
export function covers(outer: RangeRef, inner: RangeRef): boolean {
  return outer.r1 <= inner.r1 && outer.c1 <= inner.c1 && outer.r2 >= inner.r2 && outer.c2 >= inner.c2;
}

export function inRange(r: RangeRef, pos: Pos): boolean {
  return pos.row >= r.r1 && pos.row <= r.r2 && pos.col >= r.c1 && pos.col <= r.c2;
}

/** Intersección de dos rangos (null si no se tocan). */
export function intersect(a: RangeRef, b: RangeRef): RangeRef | null {
  const r1 = Math.max(a.r1, b.r1);
  const c1 = Math.max(a.c1, b.c1);
  const r2 = Math.min(a.r2, b.r2);
  const c2 = Math.min(a.c2, b.c2);
  return r1 <= r2 && c1 <= c2 ? { r1, c1, r2, c2 } : null;
}

/** Unión rectangular mínima que contiene ambos rangos. */
export function union(a: RangeRef, b: RangeRef): RangeRef {
  return {
    r1: Math.min(a.r1, b.r1),
    c1: Math.min(a.c1, b.c1),
    r2: Math.max(a.r2, b.r2),
    c2: Math.max(a.c2, b.c2),
  };
}
