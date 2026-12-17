/**
 * Lectura y escritura de alto nivel sobre el libro: la usan el intérprete de VBA,
 * las comprobaciones de los retos y la interfaz.
 */
import { rangeAddress, type Pos, type RangeRef } from './refs';
import { cellDisplay, createSheet, ensureCell, getCell, resolveRange, setInput, setValueLiteral, usedRange } from './sheet';
import { isErr, type Book, type CellFormat, type CellValue, type Sheet } from './types';

export function valueAt(sheet: Sheet, address: string): CellValue {
  const cell = sheet.cells.get(address.toUpperCase());
  return cell ? cell.value : null;
}

/** Lo que muestra la barra de fórmulas: la fórmula si la hay; si no, el texto escrito. */
export function inputAt(sheet: Sheet, address: string): string {
  return sheet.cells.get(address.toUpperCase())?.input ?? '';
}

export function displayAt(sheet: Sheet, address: string): string {
  return cellDisplay(sheet.cells.get(address.toUpperCase()));
}

export function formatAt(sheet: Sheet, address: string): CellFormat {
  return sheet.cells.get(address.toUpperCase())?.format ?? {};
}

export function hasContent(sheet: Sheet, row: number, col: number): boolean {
  const cell = getCell(sheet, row, col);
  return !!cell && cell.input !== '';
}

export function valuesOf(sheet: Sheet, range: RangeRef): CellValue[][] {
  const out: CellValue[][] = [];
  for (let r = range.r1; r <= range.r2; r++) {
    const line: CellValue[] = [];
    for (let c = range.c1; c <= range.c2; c++) line.push(getCell(sheet, r, c)?.value ?? null);
    out.push(line);
  }
  return out;
}

/** Escribe una matriz de valores en un rango (por posición). */
export function writeValues(sheet: Sheet, range: RangeRef, values: CellValue[][]): void {
  values.forEach((line, r) => {
    line.forEach((v, c) => {
      if (range.r1 + r > range.r2 || range.c1 + c > range.c2) return;
      setValueLiteral(ensureCell(sheet, range.r1 + r, range.c1 + c), v);
    });
  });
}

/** Escribe una fórmula o un literal en una celda (como `.Formula = "=..."` o `.Value = 5`). */
export function writeAt(sheet: Sheet, address: string, input: string): void {
  const r = resolveRange(sheet, address);
  if (!r) throw new Error(`«${address}» no es una celda válida.`);
  const cell = ensureCell(sheet, r.r1, r.c1);
  delete cell.spilledFrom;
  setInput(cell, input);
}

/** Imita Ctrl+Flecha desde una celda. */
export function endJump(sheet: Sheet, row: number, col: number, direction: 'up' | 'down' | 'left' | 'right'): Pos {
  const maxRow = sheet.rowCount;
  const maxCol = sheet.colCount;
  if (direction === 'up' || direction === 'down') {
    if (!hasContent(sheet, row, col)) {
      let r = row;
      while (direction === 'up' ? r > 1 : r < maxRow) {
        const next = direction === 'up' ? r - 1 : r + 1;
        if (hasContent(sheet, next, col)) return { row: next, col };
        r = next;
      }
      return { row: r, col };
    }
    let r = row;
    for (;;) {
      const next = direction === 'up' ? r - 1 : r + 1;
      if (next < 1 || next > maxRow || !hasContent(sheet, next, col)) return { row: r, col };
      r = next;
    }
  }
  if (!hasContent(sheet, row, col)) {
    let c = col;
    while (direction === 'left' ? c > 1 : c < maxCol) {
      const next = direction === 'left' ? c - 1 : c + 1;
      if (hasContent(sheet, row, next)) return { row, col: next };
      c = next;
    }
    return { row, col: c };
  }
  let c = col;
  for (;;) {
    const next = direction === 'left' ? c - 1 : c + 1;
    if (next < 1 || next > maxCol || !hasContent(sheet, row, next)) return { row, col: c };
    c = next;
  }
}

/** Bloque delimitado por filas y columnas vacías que contiene la celda (CurrentRegion). */
export function currentRegion(sheet: Sheet, row: number, col: number): RangeRef {
  const used = usedRange(sheet);
  if (!used || row < used.r1 || row > used.r2 || col < used.c1 || col > used.c2) return { r1: row, r2: row, c1: col, c2: col };
  let r1 = row;
  let r2 = row;
  let c1 = col;
  let c2 = col;
  const rowHas = (r: number) => {
    for (let c = c1; c <= c2; c++) if (hasContent(sheet, r, c)) return true;
    return false;
  };
  const colHas = (c: number) => {
    for (let r = r1; r <= r2; r++) if (hasContent(sheet, r, c)) return true;
    return false;
  };
  for (let changed = true; changed; ) {
    changed = false;
    while (r1 > used.r1 && rowHas(r1 - 1)) {
      r1--;
      changed = true;
    }
    while (r2 < used.r2 && rowHas(r2 + 1)) {
      r2++;
      changed = true;
    }
    while (c1 > used.c1 && colHas(c1 - 1)) {
      c1--;
      changed = true;
    }
    while (c2 < used.c2 && colHas(c2 + 1)) {
      c2++;
      changed = true;
    }
  }
  return { r1, r2, c1, c2 };
}

export function address(range: RangeRef): string {
  return rangeAddress(range);
}

export function addSheet(book: Book, name: string): Sheet {
  const sheet = createSheet(name);
  book.sheets.push(sheet);
  return sheet;
}

export function ensureSheet(book: Book, name: string): Sheet {
  const existing = book.sheets.find(s => s.name.toLowerCase() === name.trim().toLowerCase());
  return existing ?? addSheet(book, name);
}

export function isCellValueError(v: unknown): boolean {
  return isErr(v);
}
