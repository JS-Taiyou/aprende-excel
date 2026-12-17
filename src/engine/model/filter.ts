/**
 * Autofiltro (Datos → Filtro): evaluación de criterios por columna y filas ocultas.
 * El estado vive en `sheet.autoFilter`; las filas ocultas se **derivan** en cada
 * repintado (si el alumno edita un dato, el filtro se reaplica solo).
 */
import { cellDisplay, getCell } from './sheet';
import { fold } from './compare';
import { rangeAddress, rangesEqual, type RangeRef } from './refs';
import type { AutoFilter, Book, Cell, ColumnFilter, FilterCondition, FilterOperator, Sheet } from './types';
import { resolveSheet, type SheetRef } from './ops';

/** Una celda cuenta como vacía si no existe, no tiene valor o su valor es cadena vacía. Los espacios NO cuentan como vacíos (igual que Excel). */
export function isBlankCell(cell: Cell | undefined): boolean {
  return !cell || cell.value === null || cell.value === '';
}

/** Clave con la que la lista de valores identifica una celda: lo que muestra Excel; '' si está vacía. */
export function filterValueKey(cell: Cell | undefined): string {
  return isBlankCell(cell) ? '' : cellDisplay(cell);
}

/** ¿La columna tiene algún criterio o lista de valores que oculte filas? */
export function columnHasFilter(filter: ColumnFilter | undefined): boolean {
  return !!filter && (filter.conditions.length > 0 || filter.values !== undefined);
}

export function hasActiveFilter(sheet: Sheet): boolean {
  const af = sheet.autoFilter;
  return !!af && Object.values(af.columns).some(columnHasFilter);
}

export function conditionText(cond: FilterCondition): string {
  const v = cond.value;
  switch (cond.op) {
    case 'gt':
      return `> ${v}`;
    case 'lt':
      return `< ${v}`;
    case 'gte':
      return `>= ${v}`;
    case 'lte':
      return `<= ${v}`;
    case 'eq':
      return `= ${v}`;
    case 'ne':
      return `<> ${v}`;
    case 'begins':
      return `empieza con «${v}»`;
    case 'ends':
      return `termina en «${v}»`;
    case 'contains':
      return `contiene «${v}»`;
    case 'notContains':
      return `no contiene «${v}»`;
    case 'blanks':
      return 'vacías';
    case 'nonBlanks':
      return 'no vacías';
  }
}

/** ¿La celda cumple una condición? Las comparaciones numéricas solo aplican a números; el texto se compara sin mayúsculas ni acentos. */
export function conditionMatches(cell: Cell | undefined, cond: FilterCondition): boolean {
  const value = cell?.value ?? null;
  const text = filterValueKey(cell);
  const target = cond.value;
  switch (cond.op) {
    case 'blanks':
      return isBlankCell(cell);
    case 'nonBlanks':
      return !isBlankCell(cell);
    case 'gt':
    case 'lt':
    case 'gte':
    case 'lte':
      return typeof value === 'number' && typeof target === 'number' && compare(value, target, cond.op);
    case 'eq':
    case 'ne': {
      const same = typeof value === 'number' && typeof target === 'number' ? value === target : fold(text) === fold(String(target ?? ''));
      return cond.op === 'eq' ? same : !same;
    }
    case 'begins':
      return text.toLowerCase().startsWith(String(target ?? '').toLowerCase());
    case 'ends':
      return text.toLowerCase().endsWith(String(target ?? '').toLowerCase());
    case 'contains':
      return text.toLowerCase().includes(String(target ?? '').toLowerCase());
    case 'notContains':
      return !text.toLowerCase().includes(String(target ?? '').toLowerCase());
  }
}

function compare(a: number, b: number, op: FilterOperator): boolean {
  switch (op) {
    case 'gt':
      return a > b;
    case 'lt':
      return a < b;
    case 'gte':
      return a >= b;
    default:
      return a <= b;
  }
}

/** ¿La fila pasa todos los filtros activos? */
export function rowPasses(sheet: Sheet, row: number, autoFilter: AutoFilter): boolean {
  for (const [colText, filter] of Object.entries(autoFilter.columns)) {
    if (!columnHasFilter(filter)) continue;
    const cell = getCell(sheet, row, Number(colText));
    if (filter.values && !filter.values.includes(filterValueKey(cell))) return false;
    if (filter.conditions.length) {
      const results = filter.conditions.map(cond => conditionMatches(cell, cond));
      if (filter.conjunction === 'and' ? !results.every(Boolean) : !results.some(Boolean)) return false;
    }
  }
  return true;
}

/** Filas de datos (sin encabezados) que quedan ocultas por el autofiltro. */
export function hiddenRows(sheet: Sheet): Set<number> {
  const hidden = new Set<number>();
  const af = sheet.autoFilter;
  if (!af || !hasActiveFilter(sheet)) return hidden;
  for (let row = af.range.r1 + 1; row <= af.range.r2; row++) if (!rowPasses(sheet, row, af)) hidden.add(row);
  return hidden;
}

/** Filas de datos que siguen visibles con el autofiltro. */
export function visibleRows(sheet: Sheet): number[] {
  const out: number[] = [];
  const af = sheet.autoFilter;
  if (!af) return out;
  for (let row = af.range.r1 + 1; row <= af.range.r2; row++) if (rowPasses(sheet, row, af)) out.push(row);
  return out;
}

export interface DistinctValue {
  key: string;
  count: number;
  numeric: boolean;
}

/** Valores distintos de una columna dentro del rango, como en la lista del filtro: números primero, luego texto, vacíos al final. */
export function distinctValues(sheet: Sheet, range: RangeRef, col: number): DistinctValue[] {
  const counts = new Map<string, DistinctValue>();
  for (let row = range.r1 + 1; row <= range.r2; row++) {
    const cell = getCell(sheet, row, col);
    const key = filterValueKey(cell);
    const hit = counts.get(key);
    if (hit) hit.count++;
    else counts.set(key, { key, count: 1, numeric: typeof cell?.value === 'number' });
  }
  const list = [...counts.values()];
  const collator = new Intl.Collator('es', { sensitivity: 'base', numeric: true });
  return list.sort((a, b) => {
    if (a.key === '') return 1;
    if (b.key === '') return -1;
    if (a.numeric !== b.numeric) return a.numeric ? -1 : 1;
    if (a.numeric && b.numeric) return Number(a.key.replace(/[^0-9.-]/g, '')) - Number(b.key.replace(/[^0-9.-]/g, ''));
    return collator.compare(a.key, b.key);
  });
}

/** ¿Todos los valores no vacíos de la columna son números? Decide qué condiciones ofrece el cuadro de filtro. */
export function columnIsNumeric(sheet: Sheet, range: RangeRef, col: number): boolean {
  let seen = false;
  for (let row = range.r1 + 1; row <= range.r2; row++) {
    const cell = getCell(sheet, row, col);
    if (isBlankCell(cell)) continue;
    seen = true;
    if (typeof cell?.value !== 'number') return false;
  }
  return seen;
}

// ───────────── cambios (registran la acción del alumno) ─────────────

/** Activa (o quita) el autofiltro de una tabla. Sin rango, lo quita. */
export function setAutoFilter(book: Book, sheet: SheetRef, range: RangeRef | null): void {
  const target = resolveSheet(book, sheet);
  target.autoFilter = range ? { range: { ...range }, columns: {} } : null;
  book.actions.push({ type: 'filter', sheet: target.name, range: range ? rangeAddress(range) : '', cleared: !range });
}

/** Si la tabla ya tiene el filtro, lo quita; si no, lo pone. */
export function toggleAutoFilter(book: Book, sheet: SheetRef, range: RangeRef): void {
  const target = resolveSheet(book, sheet);
  setAutoFilter(book, target, target.autoFilter && rangesEqual(target.autoFilter.range, range) ? null : range);
}

/** Cambia (o quita, con null) el filtro de una columna. La columna debe estar dentro del rango del autofiltro. */
export function setColumnFilter(book: Book, sheet: SheetRef, col: number, filter: ColumnFilter | null): void {
  const target = resolveSheet(book, sheet);
  if (!target.autoFilter) throw new Error('Activa el filtro de la tabla antes de filtrar una columna.');
  const af = target.autoFilter;
  if (col < af.range.c1 || col > af.range.c2) throw new Error(`La columna ${col} queda fuera del rango filtrado.`);
  if (filter) af.columns[col] = { ...filter, conditions: [...filter.conditions], values: filter.values ? [...filter.values] : undefined };
  else delete af.columns[col];
  book.actions.push({ type: 'filter', sheet: target.name, range: rangeAddress(af.range), column: col, cleared: !filter });
}

/** Quita los criterios de todas las columnas; los botones de filtro siguen puestos. */
export function clearFilters(book: Book, sheet: SheetRef): void {
  const target = resolveSheet(book, sheet);
  if (!target.autoFilter) return;
  target.autoFilter.columns = {};
  book.actions.push({ type: 'filter', sheet: target.name, range: rangeAddress(target.autoFilter.range), cleared: true });
}
