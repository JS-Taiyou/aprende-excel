/**
 * Modelo de la hoja: creación desde el JSON de las lecciones, lectura y escritura de
 * celdas, interpretación de lo que escribe el usuario (número, fecha, texto, fórmula)
 * y formato para mostrar. Las fórmulas se evalúan en `evaluator/`.
 */
import { a1, lettersToCol, parseA1, parseRange, rangeAddress, type Pos, type RangeRef } from './refs';
import { getProfile } from '../profile';
import { isErr, type Align, type Book, type Cell, type CellFormat, type CellValue, type NumberFormatId, type Sheet } from './types';

export const DEFAULT_ROWS = 40;
export const DEFAULT_COLS = 12;
export const MAX_GRID_ROWS = 200;
export const MAX_GRID_COLS = 30;

const DAY_MS = 86_400_000;
/** Excel cuenta los días desde el 30/12/1899 (serie 1 = 31/12/1899). */
const EXCEL_EPOCH_UTC = Date.UTC(1899, 11, 30);

const NUMBER_RE = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;
const GROUPED_NUMBER_RE = /^[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?$/;
const DATE_DMY_RE = /^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$/;
const DATE_ISO_RE = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/;

export interface CellInitObject {
  v?: number | string | boolean | null;
  format?: NumberFormatId;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  fill?: string;
  color?: string;
  align?: Align;
}

export type CellInit = number | string | boolean | null | undefined | CellInitObject;

export interface SheetInit {
  name: string;
  gridRows?: number;
  gridCols?: number;
  widths?: Record<string, number>;
  columnFormats?: Record<string, NumberFormatId>;
  rows?: (CellInit | null)[][];
}

export function createSheet(name = 'Hoja1', rowCount = DEFAULT_ROWS, colCount = DEFAULT_COLS): Sheet {
  return {
    name,
    rowCount: Math.min(Math.max(rowCount, 1), MAX_GRID_ROWS),
    colCount: Math.min(Math.max(colCount, 1), MAX_GRID_COLS),
    cells: new Map(),
    widths: new Map(),
    charts: [],
    autoFilter: null,
  };
}

export function createBook(inits: SheetInit[] = []): Book {
  const sheets = inits.length ? inits.map(init => initSheet(init)) : [createSheet('Hoja1')];
  return { sheets, active: 0, revision: 0, actions: [] };
}

export function initSheet(init: SheetInit): Sheet {
  const sheet = createSheet(init.name, init.gridRows ?? DEFAULT_ROWS, init.gridCols ?? DEFAULT_COLS);
  for (const [letters, width] of Object.entries(init.widths ?? {})) {
    const col = lettersToCol(letters);
    if (col >= 1) sheet.widths.set(col, width);
  }
  (init.rows ?? []).forEach((row, r) => {
    row.forEach((cellInit, c) => {
      if (cellInit !== null && cellInit !== undefined) initCell(sheet, r + 1, c + 1, cellInit);
    });
  });
  const used = usedRange(sheet);
  for (const [letters, format] of Object.entries(init.columnFormats ?? {})) {
    const col = lettersToCol(letters);
    if (col < 1 || !used) continue;
    for (let row = 2; row <= used.r2; row++) {
      const cell = getCell(sheet, row, col);
      if (cell && !cell.format.number) cell.format = { ...cell.format, number: format };
    }
  }
  return sheet;
}

export function initCell(sheet: Sheet, row: number, col: number, init: CellInit): void {
  if (init === null || init === undefined) return;
  if (typeof init === 'object') {
    const cell = ensureCell(sheet, row, col);
    cell.format = {
      number: init.format,
      bold: init.bold || undefined,
      italic: init.italic || undefined,
      underline: init.underline || undefined,
      fill: init.fill,
      color: init.color,
      align: init.align,
    };
    if (init.v !== undefined) {
      if (typeof init.v === 'string' && init.format === 'date') {
        const serial = parseDateSerial(init.v);
        if (serial !== null) {
          cell.input = String(serial);
          cell.value = serial;
          return;
        }
      }
      setValueLiteral(cell, init.v);
    }
    return;
  }
  const cell = ensureCell(sheet, row, col);
  if (typeof init === 'number') {
    cell.input = String(init);
    cell.value = init;
  } else {
    setInput(cell, String(init));
  }
}

export function getCell(sheet: Sheet, row: number, col: number): Cell | undefined {
  return sheet.cells.get(a1(row, col));
}

export function getCellAt(sheet: Sheet, address: string): Cell | undefined {
  const p = parseA1(address);
  return p ? getCell(sheet, p.row, p.col) : undefined;
}

/** Devuelve la celda, creándola si no existe. Amplía la cuadrícula si hace falta (hasta el máximo). */
export function ensureCell(sheet: Sheet, row: number, col: number): Cell {
  if (row < 1 || col < 1 || row > MAX_GRID_ROWS || col > MAX_GRID_COLS) {
    throw new RangeError(`La celda ${a1(Math.max(row, 1), Math.max(col, 1))} está fuera de la cuadrícula.`);
  }
  if (row > sheet.rowCount) sheet.rowCount = row;
  if (col > sheet.colCount) sheet.colCount = col;
  const k = a1(row, col);
  let cell = sheet.cells.get(k);
  if (!cell) {
    cell = { input: '', value: null, format: {} };
    sheet.cells.set(k, cell);
  }
  return cell;
}

export function isFormula(cell: Cell | undefined): boolean {
  return !!cell && cell.input.startsWith('=');
}

export function isEmptyCell(cell: Cell | undefined): boolean {
  return !cell || (cell.input === '' && cell.value === null);
}

/** Convierte un texto numérico en número ("1499", "1,499.5", "3.5e2"); null si no lo es. */
export function parseNumberText(text: string): number | null {
  if (NUMBER_RE.test(text)) return Number(text);
  if (GROUPED_NUMBER_RE.test(text)) return Number(text.replace(/,/g, ''));
  return null;
}

export function serialToDate(serial: number): Date {
  return new Date(EXCEL_EPOCH_UTC + Math.floor(serial) * DAY_MS);
}

export function dateToSerial(date: Date): number {
  return utcToSerial(date.getUTCFullYear(), date.getUTCMonth() + 1, date.getUTCDate());
}

export function utcToSerial(year: number, month: number, day: number): number {
  return Math.round((Date.UTC(year, month - 1, day) - EXCEL_EPOCH_UTC) / DAY_MS);
}

function validDateParts(year: number, month: number, day: number): boolean {
  if (month < 1 || month > 12 || day < 1) return false;
  const d = new Date(Date.UTC(year, month - 1, day));
  return d.getUTCFullYear() === year && d.getUTCMonth() === month - 1 && d.getUTCDate() === day;
}

/** Convierte "15/03/2025" o "2025-03-15" en número de serie de fecha; null si no es una fecha válida. */
export function parseDateSerial(text: string): number | null {
  const t = text.trim();
  const dmy = DATE_DMY_RE.exec(t);
  if (dmy) {
    let year = Number(dmy[3]);
    if (year < 100) year += 2000;
    const month = Number(dmy[2]);
    const day = Number(dmy[1]);
    return validDateParts(year, month, day) ? utcToSerial(year, month, day) : null;
  }
  const iso = DATE_ISO_RE.exec(t);
  if (iso) {
    const year = Number(iso[1]);
    const month = Number(iso[2]);
    const day = Number(iso[3]);
    return validDateParts(year, month, day) ? utcToSerial(year, month, day) : null;
  }
  return null;
}

function pad2(n: number): string {
  return n < 10 ? `0${n}` : String(n);
}

export function formatDate(date: Date): string {
  return `${pad2(date.getUTCDate())}/${pad2(date.getUTCMonth() + 1)}/${date.getUTCFullYear()}`;
}

function generalNumber(v: number): string {
  if (Number.isInteger(v) && Math.abs(v) < 1e15) return String(v);
  return String(parseFloat(v.toPrecision(11)));
}

export function formatNumber(v: number, format: NumberFormatId): string {
  if (!Number.isFinite(v)) return '#¡NUM!';
  switch (format) {
    case 'integer':
      return v.toLocaleString('en-US', { maximumFractionDigits: 0 });
    case 'decimal':
      return v.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    case 'currency':
      return v.toLocaleString('en-US', { style: 'currency', currency: 'USD', minimumFractionDigits: 2, maximumFractionDigits: 2 });
    case 'percent':
      return `${(v * 100).toLocaleString('en-US', { maximumFractionDigits: 2 })}%`;
    case 'date':
      return formatDate(serialToDate(v));
    default:
      return generalNumber(v);
  }
}

/** Texto que muestra Excel en la celda, aplicando su formato. */
export function cellDisplay(cell: Cell | undefined): string {
  if (!cell) return '';
  const v = cell.value;
  if (v === null || v === undefined) return '';
  const profile = getProfile();
  if (isErr(v)) return profile.error(v.code);
  if (typeof v === 'boolean') return profile.boolean(v);
  if (typeof v === 'number') return formatNumber(v, cell.format.number ?? 'general');
  return v;
}

/**
 * Guarda lo que escribió el usuario y calcula el valor literal.
 * Las fórmulas (empiezan por =) se evalúan en el siguiente recálculo.
 */
export function setInput(cell: Cell, input: string): void {
  cell.input = input;
  cell.circular = undefined;
  if (input.startsWith('=')) {
    cell.value = null;
    return;
  }
  if (input.startsWith("'")) {
    cell.value = input.slice(1);
    return;
  }
  const t = input.trim();
  // Solo la cadena vacía deja la celda vacía: Excel conserva los espacios como texto
  // (una celda con solo espacios NO está vacía: ESBLANCO es falso y CONTARA la cuenta).
  if (input === '') {
    cell.value = null;
    return;
  }
  const n = parseNumberText(t);
  if (n !== null) {
    cell.value = n;
    return;
  }
  const serial = parseDateSerial(t);
  if (serial !== null) {
    cell.value = serial;
    if (!cell.format.number || cell.format.number === 'general') cell.format = { ...cell.format, number: 'date' };
    return;
  }
  if (/^(verdadero|true)$/i.test(t)) {
    cell.value = true;
    return;
  }
  if (/^(falso|false)$/i.test(t)) {
    cell.value = false;
    return;
  }
  cell.value = input;
}

/**
 * Escribe un valor directamente (lo usan VBA y las soluciones de las lecciones).
 * Las cadenas se interpretan igual que si se teclearan: una que empieza por = es una fórmula.
 */
export function setValueLiteral(cell: Cell, value: CellValue): void {
  if (value === null || value === undefined) {
    clearCell(cell);
    return;
  }
  if (typeof value === 'number') {
    cell.input = String(value);
    cell.value = value;
    cell.circular = undefined;
    return;
  }
  if (isErr(value)) {
    cell.input = value.code;
    cell.value = value;
    cell.circular = undefined;
    return;
  }
  setInput(cell, typeof value === 'boolean' ? getProfile().boolean(value) : value);
}

export function clearCell(cell: Cell): void {
  cell.input = '';
  cell.value = null;
  cell.circular = undefined;
  delete cell.spilledFrom;
}

export function clearCellFormat(cell: Cell): void {
  cell.format = {};
}

export function sheetAt(book: Book, index: number): Sheet {
  return book.sheets[index] ?? book.sheets[0];
}

export function sheetByName(book: Book, name: string): Sheet | undefined {
  const n = name.trim().toLowerCase();
  return book.sheets.find(s => s.name.toLowerCase() === n);
}

/** Rango mínimo que contiene todas las celdas con contenido. */
export function usedRange(sheet: Sheet): RangeRef | null {
  let r1 = Infinity;
  let c1 = Infinity;
  let r2 = 0;
  let c2 = 0;
  for (const [k, cell] of sheet.cells) {
    if (cell.input === '') continue;
    const p = splitKey(k);
    if (!p) continue;
    if (p.row < r1) r1 = p.row;
    if (p.col < c1) c1 = p.col;
    if (p.row > r2) r2 = p.row;
    if (p.col > c2) c2 = p.col;
  }
  return r2 === 0 ? null : { r1, c1, r2, c2 };
}

/** Última fila con contenido en una columna (0 si está vacía). */
export function lastRowWithData(sheet: Sheet, col: number): number {
  let last = 0;
  for (const [k, cell] of sheet.cells) {
    if (cell.input === '') continue;
    const p = splitKey(k);
    if (p && p.col === col && p.row > last) last = p.row;
  }
  return last;
}

/** Clave "B7" → { row: 7, col: 2 }. */
export function splitKey(key: string): Pos | null {
  let i = 0;
  while (i < key.length && key.charCodeAt(i) >= 65) i++;
  const col = lettersToCol(key.slice(0, i));
  const row = Number(key.slice(i));
  return col >= 1 && row >= 1 ? { row, col } : null;
}

/**
 * Resuelve un texto de rango dentro de una hoja. Las columnas completas ("A:A")
 * se recortan al rango usado para no recorrer filas vacías.
 */
export function resolveRange(sheet: Sheet, text: string): RangeRef | null {
  const r = parseRange(text, sheet.rowCount);
  if (!r) return null;
  const trimmed = text.replace(/\s+/g, '');
  if (/^\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}$/.test(trimmed)) {
    const used = usedRange(sheet);
    if (used) r.r2 = Math.max(used.r2, r.r1);
  }
  return r;
}

export function addressOf(range: RangeRef): string {
  return rangeAddress(range);
}

export function cloneBook(book: Book): Book {
  return structuredClone(book);
}

export function formatPatch(cell: Cell): CellFormat {
  return cell.format;
}
