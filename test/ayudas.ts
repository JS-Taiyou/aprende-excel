import { recalcBook } from '../src/engine/evaluator/evaluator';
import { writeCell } from '../src/engine/model/ops';
import { createBook, type CellInit, type SheetInit } from '../src/engine/model/sheet';
import type { Book, CellValue } from '../src/engine/model/types';

/** Fecha fija para que HOY() y AHORA() den resultados reproducibles. */
export const AHORA = new Date(2026, 3, 15, 10, 30, 0);

export function libro(filas: (CellInit | null)[][], extra: Partial<SheetInit> = {}, recalcular = true): Book {
  const b = createBook([{ name: 'Hoja1', ...extra, rows: filas }]);
  if (recalcular) recalcBook(b, AHORA);
  return b;
}

/** Escribe una fórmula (o un literal), recalcula y devuelve el valor de esa celda. */
export function f(b: Book, celda: string, formula: string, hoja?: string): CellValue {
  writeCell(b, hoja, celda, formula);
  recalcBook(b, AHORA);
  return b.sheets.find(s => (hoja ? s.name === hoja : true))!.cells.get(celda)!.value;
}

export function v(b: Book, celda: string, hoja = 0): CellValue {
  return b.sheets[hoja].cells.get(celda)?.value ?? null;
}

export function errCode(value: CellValue): string {
  return typeof value === 'object' && value !== null && 'code' in value ? String(value.code) : `(no es error: ${String(value)})`;
}
