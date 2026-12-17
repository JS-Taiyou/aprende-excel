/**
 * Operaciones sobre el libro que comparten la interfaz, el intérprete de VBA y las
 * soluciones de las lecciones: escribir, borrar, formato, copiar, rellenar
 * (controlador de relleno), ordenar y eliminar celdas. Ninguna recalcula: el llamador
 * lo hace con `recalcBook` después.
 */
import { compareForSort, fold } from './compare';
import { shiftFormula } from '../evaluator/parser';
import { inRange, iterRange, lettersToCol, parseA1, rangeAddress, rangeHeight, rangeWidth, union, type RangeRef } from './refs';
import { clearCell, clearCellFormat, getCell, setInput, setValueLiteral, sheetByName, splitKey } from './sheet';
import type { Book, Cell, CellFormat, CellValue, Orientation, Sheet, SortLevel } from './types';

/** Hoja por nombre, por índice (base 0, como `Book.active`), por objeto, o la activa si es `undefined`. */
export type SheetRef = string | number | Sheet | undefined;

export function resolveSheet(book: Book, ref: SheetRef): Sheet {
  if (ref === undefined || ref === null) return book.sheets[0];
  if (typeof ref === 'string') {
    const s = sheetByName(book, ref);
    if (!s) throw new Error(`No existe la hoja «${ref}».`);
    return s;
  }
  if (typeof ref === 'number') {
    const s = book.sheets[ref];
    if (!s) throw new Error(`No existe la hoja número ${ref + 1}.`);
    return s;
  }
  return ref;
}

function needPos(address: string): { row: number; col: number } {
  const p = parseA1(address);
  if (!p) throw new Error(`«${address}» no es una dirección de celda válida.`);
  return p;
}

/** Escribe en una celda lo mismo que si el usuario lo tecleara. */
export function writeCell(book: Book, sheet: SheetRef, address: string, input: string): void {
  const target = resolveSheet(book, sheet);
  const p = needPos(address);
  const existing = getCell(target, p.row, p.col);
  if (existing?.spilledFrom) {
    throw new Error(`No se puede cambiar parte de una matriz: ${address} pertenece al rango derramado de ${existing.spilledFrom}.`);
  }
  setInput(getOrCreate(target, p.row, p.col), input);
}

export function writeValue(book: Book, sheet: SheetRef, address: string, value: CellValue): void {
  const target = resolveSheet(book, sheet);
  const p = needPos(address);
  setValueLiteral(getOrCreate(target, p.row, p.col), value);
}

function getOrCreate(sheet: Sheet, row: number, col: number): Cell {
  return getCell(sheet, row, col) ?? blank(sheet, row, col);
}

function blank(sheet: Sheet, row: number, col: number): Cell {
  const cell: Cell = { input: '', value: null, format: {} };
  sheet.cells.set(colToKey(col, row), cell);
  if (row > sheet.rowCount) sheet.rowCount = Math.min(row, 200);
  if (col > sheet.colCount) sheet.colCount = Math.min(col, 30);
  return cell;
}

function colToKey(col: number, row: number): string {
  let s = '';
  for (let c = col; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(((c - 1) % 26) + 65) + s;
  return s + row;
}

export function clearRange(book: Book, sheet: SheetRef, range: RangeRef, what: 'contents' | 'formats' | 'all' = 'contents'): void {
  const target = resolveSheet(book, sheet);
  for (const { row, col } of iterRange(range)) {
    const cell = getCell(target, row, col);
    if (!cell) continue;
    if (what !== 'formats') clearCell(cell);
    if (what !== 'contents') clearCellFormat(cell);
  }
}

/** Aplica un formato a un rango. Las propiedades `undefined` se quitan; las ausentes no cambian. */
export function applyFormat(book: Book, sheet: SheetRef, range: RangeRef, patch: Partial<CellFormat>): void {
  const target = resolveSheet(book, sheet);
  for (const { row, col } of iterRange(range)) {
    const cell = getOrCreate(target, row, col);
    const next = { ...cell.format };
    for (const key of Object.keys(patch) as (keyof CellFormat)[]) {
      const value = patch[key];
      if (value === undefined) delete next[key];
      else (next as Record<string, unknown>)[key] = value;
    }
    cell.format = next;
  }
}
type Snapshot = { input: string; value: CellValue; format: CellFormat } | null;

function snap(sheet: Sheet, row: number, col: number): Snapshot {
  const c = getCell(sheet, row, col);
  if (!c) return null;
  if (c.input === '' && !c.spilledFrom && Object.keys(c.format).length === 0) return null;
  return { input: c.input, value: c.value, format: { ...c.format } };
}

function put(sheet: Sheet, row: number, col: number, s: Snapshot, dr: number, dc: number): void {
  const cell = getOrCreate(sheet, row, col);
  if (!s) {
    if (cell.spilledFrom) delete cell.spilledFrom;
    clearCell(cell);
    return;
  }
  delete cell.spilledFrom;
  cell.format = { ...s.format };
  if (s.input.startsWith('=')) setInput(cell, shiftFormula(s.input, dr, dc));
  else if (s.input !== '' || s.value === null) setInput(cell, s.input);
  else setValueLiteral(cell, s.value);
}
function snapshotRange(sheet: Sheet, r: RangeRef): Snapshot[][] {
  const out: Snapshot[][] = [];
  for (let row = r.r1; row <= r.r2; row++) {
    const line: Snapshot[] = [];
    for (let col = r.c1; col <= r.c2; col++) line.push(snap(sheet, row, col));
    out.push(line);
  }
  return out;
}

/** Copia (o corta) un rango a otra posición, desplazando las fórmulas como al pegar. */
export function copyCells(book: Book, src: { sheet: SheetRef; range: RangeRef }, dst: { sheet: SheetRef; address: string }, cut = false): void {
  const from = resolveSheet(book, src.sheet);
  const to = resolveSheet(book, dst.sheet);
  const r = src.range;
  const p = needPos(dst.address);
  const snaps = snapshotRange(from, r);
  for (const { row, col } of iterRange(r)) {
    put(to, p.row + row - r.r1, p.col + col - r.c1, snaps[row - r.r1][col - r.c1], p.row - r.r1, p.col - r.c1);
  }
  if (cut) clearRange(book, from, r, 'contents');
}

const DIAS_SEMANA = ['lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado', 'domingo'];
const MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];

function nextInList(text: string, list: string[], n: number): string | null {
  const i = list.findIndex(x => x === text.toLowerCase());
  if (i < 0) return null;
  const item = list[(((i + n) % list.length) + list.length) % list.length];
  return text === text.toUpperCase() ? item.toUpperCase() : text[0] === text[0].toUpperCase() ? item[0].toUpperCase() + item.slice(1) : item;
}

/** Si el valor puede continuar una serie (fecha, día, mes, texto numerado), devuelve el valor a n pasos. */
export function seriesValue(value: CellValue, format: CellFormat, n: number): CellValue | null {
  if (typeof value === 'number') return format.number === 'date' ? value + n : null;
  if (typeof value !== 'string') return null;
  const week = nextInList(value, DIAS_SEMANA, n);
  if (week !== null) return week;
  const month = nextInList(value, MESES, n);
  if (month !== null) return month;
  const m = /^(.+?)(\d+)$/.exec(value);
  if (m) {
    const next = Number(m[2]) + n;
    if (next < 0) return null;
    return m[1] + String(next).padStart(m[2].length, '0');
  }
  return null;
}

type SeriesItem = { value: CellValue; format?: CellFormat };

/**
 * Si el origen es una serie continuable (una fecha, «lunes», «Producto1» o dos o más
 * números), devuelve la función que calcula el valor de cada celda del relleno.
 * Si no, devuelve null y el relleno copia el patrón.
 */
function seriesFor(snaps: Snapshot[][], from: RangeRef, vertical: boolean, horizontal: boolean): ((row: number, col: number) => SeriesItem | null) | null {
  if (snaps.length === 0 || snaps[0].length === 0) return null;
  const alongRows = vertical && !horizontal;
  const alongCols = horizontal && !vertical;
  if (!alongRows && !alongCols) return null;
  const cells = alongRows ? snaps.map(line => line[0]) : snaps[0];
  const start = alongRows ? from.r1 : from.c1;
  const distance = (row: number, col: number) => (alongRows ? row - start : col - start);
  if (cells.length === 1) {
    const c = cells[0];
    if (!c || c.input.startsWith('=') || seriesValue(c.value, c.format, 1) === null) return null;
    return (row, col) => {
      const value = seriesValue(c.value, c.format, distance(row, col));
      return value === null ? null : { value, format: c.format };
    };
  }
  const nums: number[] = [];
  for (const c of cells) {
    if (!c || c.input.startsWith('=') || typeof c.value !== 'number' || c.format.number === 'date') return null;
    nums.push(c.value);
  }
  let slope: number;
  if (nums.length === 2) slope = nums[1] - nums[0];
  else {
    const n = nums.length;
    const mx = (n - 1) / 2;
    const my = nums.reduce((a, b) => a + b, 0) / n;
    let num = 0;
    let den = 0;
    for (let i = 0; i < n; i++) {
      num += (i - mx) * (nums[i] - my);
      den += (i - mx) ** 2;
    }
    slope = den === 0 ? 0 : num / den;
  }
  return (row, col) => ({ value: nums[0] + slope * distance(row, col) });
}

/** Relleno hacia abajo/la derecha como el controlador de relleno: copia fórmulas ajustando referencias o continúa series. */
export function fillRange(book: Book, sheet: SheetRef, from: RangeRef, to: RangeRef): void {
  const target = resolveSheet(book, sheet);
  const area = union(from, to);
  const fh = rangeHeight(from);
  const fw = rangeWidth(from);
  const snaps = snapshotRange(target, from);
  const vertical = area.r2 > from.r2 || area.r1 < from.r1;
  const horizontal = area.c2 > from.c2 || area.c1 < from.c1;
  const series = seriesFor(snaps, from, vertical, horizontal);
  for (const { row, col } of iterRange(area)) {
    if (inRange(from, { row, col })) continue;
    if (series) {
      const item = series(row, col);
      if (!item) continue;
      const cell = getOrCreate(target, row, col);
      delete cell.spilledFrom;
      setValueLiteral(cell, item.value);
      if (item.format) cell.format = { ...item.format };
      continue;
    }
    const rr = ((row - from.r1) % fh + fh) % fh;
    const cc = ((col - from.c1) % fw + fw) % fw;
    put(target, row, col, snaps[rr][cc], row - (from.r1 + rr), col - (from.c1 + cc));
  }
}

export interface SortOptions {
  headers: boolean;
  orientation: Orientation;
  levels: SortLevel[];
}

/** Prepara las claves de ordenación de cada nivel para comparar dos registros (filas o columnas). */
function sortComparer(records: Snapshot[][], levels: SortLevel[], axis: 'col' | 'row', range: RangeRef): ((i: number, j: number) => number) {
  const keys = levels.map(level => {
    let offset: number;
    if (axis === 'col') offset = (level.column ? lettersToCol(level.column) : range.c1) - range.c1;
    else offset = (level.row ?? range.r1) - range.r1;
    if (offset < 0 || offset >= (axis === 'col' ? rangeWidth(range) : rangeHeight(range))) {
      throw new Error(`El nivel de ordenación queda fuera del rango ${rangeAddress(range)}.`);
    }
    const by = level.by ?? 'value';
    const order = (level.order ?? []).map(o => (typeof o === 'string' && by === 'cellColor' ? o.toLowerCase() : o));
    const rank = (rec: Snapshot[]): number => {
      const cell = rec[offset];
      if (!cell) return -1;
      if (by === 'cellColor') return cell.format.fill ? order.findIndex(o => o === cell.format.fill!.toLowerCase()) : -1;
      return order.findIndex(o => (typeof o === 'number' ? typeof cell.value === 'number' && o === cell.value : typeof cell.value === 'string' && fold(o) === fold(cell.value)));
    };
    return { offset, desc: level.direction === 'desc', by, rank };
  });
  return (i, j) => {
    for (const k of keys) {
      if (k.by === 'value') {
        const c = compareForSort(records[i][k.offset]?.value ?? null, records[j][k.offset]?.value ?? null, k.desc ? 'desc' : 'asc');
        if (c !== 0) return c;
      } else {
        const a = k.rank(records[i]);
        const b = k.rank(records[j]);
        if (a !== b) return a < 0 ? 1 : b < 0 ? -1 : a - b;
      }
    }
    return 0;
  };
}

/**
 * Ordena un rango como el cuadro de diálogo Datos → Ordenar. Las filas (o columnas)
 * se mueven enteras, como en Excel, y la acción queda registrada en `book.actions`.
 */
export function sortRange(book: Book, sheet: SheetRef, range: RangeRef, opts: SortOptions): void {
  const target = resolveSheet(book, sheet);
  const first = opts.headers ? 1 : 0;
  const records: Snapshot[][] = [];
  let count: number;
  if (opts.orientation === 'leftToRight') {
    count = rangeWidth(range) - first;
    for (let i = 0; i < count; i++) {
      const line: Snapshot[] = [];
      for (let row = range.r1; row <= range.r2; row++) line.push(snap(target, row, range.c1 + first + i));
      records.push(line);
    }
  } else {
    count = rangeHeight(range) - first;
    for (let i = 0; i < count; i++) {
      const line: Snapshot[] = [];
      for (let col = range.c1; col <= range.c2; col++) line.push(snap(target, range.r1 + first + i, col));
      records.push(line);
    }
  }
  book.actions.push({
    type: 'sort',
    sheet: target.name,
    range: rangeAddress(range),
    headers: opts.headers,
    orientation: opts.orientation,
    levels: opts.levels,
  });
  if (count < 2) return;
  const order = records.map((_, i) => i);
  order.sort(sortComparer(records, opts.levels, opts.orientation === 'leftToRight' ? 'row' : 'col', range));
  for (let i = 0; i < count; i++) {
    const rec = records[order[i]];
    if (opts.orientation === 'leftToRight') {
      for (let row = 0; row < rangeHeight(range); row++) put(target, range.r1 + row, range.c1 + first + i, rec[row], 0, 0);
    } else {
      for (let col = 0; col < rangeWidth(range); col++) put(target, range.r1 + first + i, range.c1 + col, rec[col], 0, 0);
    }
  }
}

/** Elimina celdas y corre las vecinas para cerrar el hueco (como Suprimir → desplazar celdas). */
export function deleteCells(book: Book, sheet: SheetRef, range: RangeRef, shift: 'up' | 'left'): void {
  const target = resolveSheet(book, sheet);
  const inside = (p: { row: number; col: number }) => inRange(range, p);
  const inBand = (p: { row: number; col: number }) =>
    shift === 'up' ? p.col >= range.c1 && p.col <= range.c2 && p.row > range.r2 : p.row >= range.r1 && p.row <= range.r2 && p.col > range.c2;
  const entries = [...target.cells].map(([k, cell]) => ({ p: splitKey(k)!, cell }));
  for (const { p } of entries) if (p && inside(p)) target.cells.delete(colToKey(p.col, p.row));
  const moving = entries.filter(e => e.p && inBand(e.p)).sort((a, b) => (shift === 'up' ? a.p.row - b.p.row : a.p.col - b.p.col));
  const size = shift === 'up' ? rangeHeight(range) : rangeWidth(range);
  for (const { p, cell } of moving) {
    target.cells.delete(colToKey(p.col, p.row));
    target.cells.set(shift === 'up' ? colToKey(p.col, p.row - size) : colToKey(p.col - size, p.row), cell);
  }
  book.actions.push({ type: 'edit', sheet: target.name, range: rangeAddress(range) });
}

/** Clave de comparación entre filas: el texto sin mayúsculas ni acentos (Excel no distingue mayúsculas en los duplicados). */
function duplicateKey(value: CellValue): CellValue | string {
  return typeof value === 'string' ? fold(value) : value;
}

/**
 * Datos → Quitar duplicados: elimina del rango las filas cuyos valores (en todas
 * las columnas, o solo en `columns`) ya aparecieron antes y sube las siguientes.
 * Solo mueve las celdas dentro del rango, como Excel. Devuelve cuántas quitó.
 */
export function removeDuplicates(book: Book, sheet: SheetRef, range: RangeRef, headers: boolean, columns?: number[]): number {
  const target = resolveSheet(book, sheet);
  const first = headers ? 1 : 0;
  const keyColumns: number[] = [];
  for (let col = range.c1; col <= range.c2; col++) if (!columns?.length || columns.includes(col)) keyColumns.push(col);
  const seen = new Set<string>();
  const kept: Snapshot[][] = [];
  let removed = 0;
  for (let row = range.r1 + first; row <= range.r2; row++) {
    const key = JSON.stringify(keyColumns.map(col => duplicateKey(getCell(target, row, col)?.value ?? null)));
    if (seen.has(key)) {
      removed++;
      continue;
    }
    seen.add(key);
    const line: Snapshot[] = [];
    for (let col = range.c1; col <= range.c2; col++) line.push(snap(target, row, col));
    kept.push(line);
  }
  book.actions.push({ type: 'removeDuplicates', sheet: target.name, range: rangeAddress(range), headers });
  const total = rangeHeight(range) - first;
  for (let i = 0; i < total; i++) {
    const row = range.r1 + first + i;
    for (let col = 0; col < rangeWidth(range); col++) put(target, row, range.c1 + col, i < kept.length ? kept[i][col] : null, 0, 0);
  }
  return removed;
}
