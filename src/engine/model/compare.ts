/**
 * Orden de valores de Excel, usado por las comparaciones de fórmulas y por Ordenar:
 * números < texto < FALSO < VERDADERO < errores; las celdas vacías y los errores van al final.
 */
import type { CellValue } from './types';
import { isErr } from './types';

const collator = new Intl.Collator('es', { sensitivity: 'base', numeric: false });

/** Orden entre tipos de Excel: 0 número, 1 texto, 2 lógico, 3 error. */
export function typeRank(v: CellValue): number {
  if (typeof v === 'number') return 0;
  if (typeof v === 'string') return 1;
  if (typeof v === 'boolean') return 2;
  return 3;
}

/**
 * Compara dos valores no vacíos y no error. Devuelve <0, 0 o >0.
 * Las cadenas se comparan sin distinguir mayúsculas ni acentos.
 */
export function compareValues(a: CellValue, b: CellValue): number {
  const ra = typeRank(a);
  const rb = typeRank(b);
  if (ra !== rb) return ra - rb;
  if (typeof a === 'number' && typeof b === 'number') return a - b;
  if (typeof a === 'string' && typeof b === 'string') return collator.compare(a, b);
  if (typeof a === 'boolean' && typeof b === 'boolean') return (a ? 1 : 0) - (b ? 1 : 0);
  return 0;
}

/** true si dos valores son "iguales" al estilo Excel (texto sin mayúsculas/acentos). */
export function valuesEqual(a: CellValue, b: CellValue): boolean {
  if (a === null || b === null) return a === b;
  return compareValues(a, b) === 0;
}

/**
 * Comparador para ordenar: vacíos y errores siempre al final; el resto según `direction`.
 * Devuelve también el "peso" usado, para que quien llame pueda tratar los casos finales.
 */
export function compareForSort(a: CellValue, b: CellValue, direction: 'asc' | 'desc'): number {
  const aEmpty = a === null || a === '';
  const bEmpty = b === null || b === '';
  if (aEmpty || bEmpty) return aEmpty ? (bEmpty ? 0 : 1) : -1;
  if (isErr(a) || isErr(b)) {
    if (isErr(a) && isErr(b)) return 0;
    return isErr(a) ? 1 : -1;
  }
  const c = compareValues(a, b);
  return direction === 'asc' ? c : -c;
}

/** Compara como número con tolerancia; para texto ignora mayúsculas, acentos y extremos. */
export function looseEquals(a: CellValue, b: CellValue, tolerance = 1e-6): boolean {
  if (typeof a === 'number' && typeof b === 'number') return Math.abs(a - b) <= tolerance;
  if (typeof a === 'boolean' || typeof b === 'boolean') return a === b;
  if (typeof a === 'string' && typeof b === 'string') return fold(a) === fold(b);
  return a === b;
}

/** Minúsculas, sin acentos y sin espacios en los extremos. */
export function fold(text: string): string {
  return text
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim()
    .toLowerCase();
}
