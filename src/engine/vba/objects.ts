/**
 * Modelo de objetos de Excel para VBA: Range, Worksheet, Workbook, Application,
 * WorksheetFunction, Interior, Font, Borders, Err, Debug y las colecciones
 * Worksheets/Rows/Columns. Los objetos son vistas sobre el libro simulado.
 */
import { displayAt, currentRegion, endJump, writeValues } from '../model/api';
import { applyFormat, clearRange, copyCells, deleteCells, sortRange } from '../model/ops';
import {
  cellDisplay,
  createSheet,
  ensureCell,
  getCell,
  resolveRange,
  setValueLiteral,
  sheetByName,
  splitKey,
  usedRange,
} from '../model/sheet';
import { colToLetters, lettersToCol, rangeAddress, rangeHeight, rangeWidth, type Pos, type RangeRef } from '../model/refs';
import { isErr, matrix, type Book, type CellValue, type Matrix, type NumberFormatId, type Sheet } from '../model/types';
import { functionCatalog, invokeFunction } from '../evaluator/functions';
import { makeEvalEnv } from '../evaluator/evaluator';
import { validateFormula } from '../evaluator/parser';
import { likeMatch, mkArray, mkBool, mkNum, mkStr, rtErr, toNumber, toVStr, VbaRuntimeError, EMPTY, type VbaArray, type VbaValue } from './values';

export type RangeObj = { kind: 'range'; sheet: Sheet; ref: RangeRef };

export type VbaObj =
  | RangeObj
  | { kind: 'sheet'; sheet: Sheet }
  | { kind: 'workbook' }
  | { kind: 'application' }
  | { kind: 'worksheetfunction' }
  | { kind: 'worksheets' }
  | { kind: 'interior'; range: RangeObj }
  | { kind: 'font'; range: RangeObj }
  | { kind: 'borders'; range: RangeObj }
  | { kind: 'rng-rows'; range: RangeObj }
  | { kind: 'rng-cols'; range: RangeObj }
  | { kind: 'rng-cells'; range: RangeObj }
  | { kind: 'sheet-rows'; sheet: Sheet }
  | { kind: 'sheet-cols'; sheet: Sheet }
  | { kind: 'err' }
  | { kind: 'debug' };

/** Nombres globales de objeto que el intérprete resuelve sin variable. */
export const GLOBAL_NAMES = new Set([
  'range', 'cells', 'rows', 'columns', 'worksheets', 'sheets', 'activesheet', 'activecell', 'selection',
  'thisworkbook', 'application', 'worksheetfunction', 'err', 'debug',
]);

/** Nombres de funciones de hoja (español e inglés) válidos como llamada directa. */
export const WORKSHEET_FUNCTION_NAMES = new Set<string>(
  functionCatalog().flatMap(f => [f.id, ...f.es, ...f.en]).map(n => n.toLowerCase()),
);

/** Portapapeles interno para Copy/Cut sin destino. */
export interface Clipboard {
  sheet: Sheet;
  ref: RangeRef;
  cut: boolean;
}

/** Servicios que el modelo de objetos necesita del intérprete. */
export interface ObjCtx {
  book: Book;
  now: Date;
  activeSheet(): Sheet;
  selection(): { sheet: Sheet; ref: RangeRef } | null;
  setSelection(sheet: Sheet, ref: RangeRef): void;
  activeCell(): { sheet: Sheet; pos: Pos };
  setActiveCell(sheet: Sheet, pos: Pos): void;
  /** Lee una celda evaluando su fórmula si aún no tiene valor calculado. */
  lazyValue(sheet: Sheet, row: number, col: number): VbaValue;
  markDirty(): void;
  compareText: boolean;
  setClipboard(c: Clipboard | null): void;
  clearErr(): void;
  errNumber(): VbaValue;
  errDescription(): VbaValue;
  setErrNumber(n: number): void;
  setErrDescription(d: string): void;
}

// ───────────── colores ─────────────

/**
 * Paleta clásica de Excel para Interior.ColorIndex (índices 1–56), con los valores
 * definidos para este simulador.
 */
const PALETTE: string[] = [
  '',
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000',
  '000080', '808000', '800080', '008080', '808080', 'C0C0C0', '9999FF', '993366', 'FFFFCC', 'CCFFFF',
  '660066', 'FF8080', '0066CC', 'CCCCCC', '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000',
  '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '993366', 'FFCC99', '6610EE', 'FF50FF',
  'CC6600', '999999', '0080FF', '99CCFF', 'FFFFCC', 'CCFFCC', 'CCFFFF', '9999FF', '993366', '333399',
  '666699', '800000', 'FF6633', '339966', '99CC33', 'FF99CC',
];

const XL_NONE = -4142;

export function longToColorHex(n: number): string {
  const v = Math.max(0, Math.min(0xffffff, Math.round(n)));
  const r = v & 0xff;
  const g = (v >> 8) & 0xff;
  const b = (v >> 16) & 0xff;
  const hex = (x: number) => x.toString(16).toUpperCase().padStart(2, '0');
  return `#${hex(r)}${hex(g)}${hex(b)}`;
}

export function colorHexToLong(hex: string): number {
  const m = /^#?([0-9a-fA-F]{6})$/.exec(hex);
  if (!m) return 0;
  const r = parseInt(m[1].slice(0, 2), 16);
  const g = parseInt(m[1].slice(2, 4), 16);
  const b = parseInt(m[1].slice(4, 6), 16);
  return r + g * 256 + b * 65536;
}

// ───────────── formatos numéricos ─────────────

/** Mapa de un formato de Excel al id del simulador (el más cercano; nunca falla). */
export function numberFormatToId(fmt: string): NumberFormatId {
  const t = fmt.trim();
  if (!t || /^general$/i.test(t)) return 'general';
  const stripped = t.replace(/\[[^\]]*\]/g, '').replace(/"[^"]*"/g, '').replace(/\\./g, '');
  const hasCurrency = /[$€]/.test(t);
  if (isDatePattern(stripped)) return 'date';
  if (hasCurrency) return 'currency';
  if (stripped.includes('%')) return 'percent';
  if (stripped.includes('.')) return 'decimal';
  if (/[0#]/.test(stripped)) return 'integer';
  return 'general';
}

function isDatePattern(stripped: string): boolean {
  const rest = stripped.replace(/[\d #,.:;%$€()[\]"/\\-]/g, '');
  if (!rest) return false;
  return /^[A-Za-zÁÉÍÓÚÑáéíóúñ]+$/.test(rest) && [...rest.toLowerCase()].every(c => 'dmyhs'.includes(c));
}

export function idToNumberFormat(id: NumberFormatId): string {
  switch (id) {
    case 'integer':
      return '0';
    case 'decimal':
      return '0.00';
    case 'currency':
      return '$#,##0.00';
    case 'percent':
      return '0%';
    case 'date':
      return 'dd/mm/yyyy';
    default:
      return 'General';
  }
}

// ───────────── alineaciones ─────────────

const XL_H_ALIGN: Record<string, 'left' | 'center' | 'right'> = {
  '-4131': 'left',
  '-4108': 'center',
  '-4152': 'right',
  '1': 'left', // xlGeneral: se resuelve como izquierda
};

function alignFromValue(v: VbaValue): 'left' | 'center' | 'right' | undefined {
  if (v.k === 'str') {
    const s = v.v.toLowerCase();
    if (s === 'left') return 'left';
    if (s === 'center' || s === 'centre') return 'center';
    if (s === 'right') return 'right';
    return undefined;
  }
  const n = Math.round(toNumber(v));
  return XL_H_ALIGN[String(n)];
}

function alignToXl(align: string | undefined): number {
  if (align === 'center') return -4108;
  if (align === 'right') return -4152;
  if (align === 'left') return -4131;
  return 1; // xlGeneral
}

// ───────────── utilidades de rango ─────────────

export function makeRange(sheet: Sheet, ref: RangeRef): RangeObj {
  return { kind: 'range', sheet, ref };
}

/** Envuelve un objeto del modelo en un valor Variant de objeto. */
function wrapV(v: VbaObj): VbaValue {
  return { k: 'obj', v };
}

export function resolveRangeText(sheet: Sheet, text: string): RangeRef {
  const r = resolveRange(sheet, text);
  if (!r) rtErr(1004, `«${text}» no es una referencia válida.`);
  return r;
}

function boundsCheck(ref: RangeRef): RangeRef {
  if (ref.r1 < 1 || ref.c1 < 1 || ref.r2 > 200 || ref.c2 > 30) {
    rtErr(1004, 'la referencia resultante está fuera de la hoja.');
  }
  return ref;
}

function absoluteAddress(ref: RangeRef): string {
  const cell = (r: number, c: number) => `$${colToLetters(c)}$${r}`;
  return ref.r1 === ref.r2 && ref.c1 === ref.c2 ? cell(ref.r1, ref.c1) : `${cell(ref.r1, ref.c1)}:${cell(ref.r2, ref.c2)}`;
}

export function vbaToCellValue(v: VbaValue): CellValue {
  switch (v.k) {
    case 'empty':
    case 'nullv':
      return null;
    case 'num':
    case 'str':
    case 'bool':
    case 'date':
    case 'cerr':
      return v.v;
    default:
      rtErr(13, 'No se puede escribir una matriz o un objeto en una celda.');
  }
}

export function cellValueToVba(v: CellValue): VbaValue {
  if (v === null) return EMPTY;
  if (typeof v === 'number') return mkNum(v);
  if (typeof v === 'boolean') return mkBool(v);
  if (isErr(v)) return { k: 'cerr', v };
  return mkStr(v);
}

/** Filas de una matriz VBA, recorriendo sus dimensiones. */
export function arrayRows(v: VbaArray): VbaValue[][] {
  const d0 = v.dims[0];
  if (v.dims.length === 1) {
    const line: VbaValue[] = [];
    for (let i = d0.lo; i <= d0.hi; i++) line.push(v.data[i - d0.lo] ?? EMPTY);
    return [line];
  }
  const d1 = v.dims[1];
  const rows: VbaValue[][] = [];
  for (let r = d0.lo; r <= d0.hi; r++) {
    const line: VbaValue[] = [];
    for (let c = d1.lo; c <= d1.hi; c++) {
      line.push(v.data[(r - d0.lo) * (d1.hi - d1.lo + 1) + (c - d1.lo)] ?? EMPTY);
    }
    rows.push(line);
  }
  return rows;
}

export function flatIndex2(arr: VbaArray, i: number, j: number): number {
  const d0 = arr.dims[0];
  const d1 = arr.dims[1] ?? d0;
  return (i - d0.lo) * (d1.hi - d1.lo + 1) + (j - d1.lo);
}

/** Inserta celdas desplazando las vecinas hacia abajo o a la derecha (lo contrario de deleteCells). */
export function insertCells(sheet: Sheet, ref: RangeRef, shift: 'down' | 'right'): void {
  const size = shift === 'down' ? rangeHeight(ref) : rangeWidth(ref);
  const entries: Array<{ p: Pos; cell: NonNullable<ReturnType<typeof getCell>> }> = [];
  for (const [k, cell] of sheet.cells) {
    const p = splitKey(k);
    if (p) entries.push({ p, cell });
  }
  const moving = shift === 'down'
    ? entries.filter(e => e.p.col >= ref.c1 && e.p.col <= ref.c2 && e.p.row >= ref.r1).sort((a, b) => b.p.row - a.p.row)
    : entries.filter(e => e.p.row >= ref.r1 && e.p.row <= ref.r2 && e.p.col >= ref.c1).sort((a, b) => b.p.col - a.p.col);
  if (moving.some(e => (shift === 'down' ? e.p.row + size > 200 : e.p.col + size > 30))) {
    rtErr(1004, shift === 'down' ? 'no hay espacio para insertar filas.' : 'no hay espacio para insertar columnas.');
  }
  for (const e of moving) {
    sheet.cells.delete(colToLetters(e.p.col) + e.p.row);
    const np: Pos = shift === 'down' ? { row: e.p.row + size, col: e.p.col } : { row: e.p.row, col: e.p.col + size };
    sheet.cells.set(colToLetters(np.col) + np.row, e.cell);
  }
  const maxRow = moving.reduce((m, e) => Math.max(m, shift === 'down' ? e.p.row + size : e.p.row), 0);
  const maxCol = moving.reduce((m, e) => Math.max(m, shift === 'right' ? e.p.col + size : e.p.col), 0);
  if (maxRow > sheet.rowCount) sheet.rowCount = Math.min(maxRow, 200);
  if (maxCol > sheet.colCount) sheet.colCount = Math.min(maxCol, 30);
}

/** Inserta filas completas (EntireRow.Insert): desplaza todas las columnas hacia abajo. */
export function insertRows(sheet: Sheet, atRow: number, count: number): void {
  insertCells(sheet, { r1: atRow, r2: atRow + count - 1, c1: 1, c2: 30 }, 'down');
}

// ───────────── escritura de valores ─────────────

function validateFormulaText(text: string): void {
  if (!text.startsWith('=')) return;
  const err = validateFormula(text);
  if (err) rtErr(1004, `la fórmula «${text}» no es válida: ${err}`);
}

function writeCellAt(range: RangeObj, row: number, col: number, v: VbaValue): void {
  let cv: CellValue;
  switch (v.k) {
    case 'empty':
    case 'nullv':
      cv = null;
      break;
    case 'num':
    case 'date':
      cv = v.v;
      break;
    case 'str':
      validateFormulaText(v.v);
      cv = v.v;
      break;
    case 'bool':
      cv = v.v;
      break;
    case 'cerr':
      cv = v.v;
      break;
    default:
      rtErr(13);
  }
  try {
    const cell = ensureCell(range.sheet, row, col);
    setValueLiteral(cell, cv);
    if (v.k === 'date' && (!cell.format.number || cell.format.number === 'general')) {
      cell.format = { ...cell.format, number: 'date' };
    }
  } catch (e) {
    if (e instanceof RangeError) rtErr(1004, e.message);
    throw e;
  }
}


function chunkRows(flat: CellValue[], width: number): CellValue[][] {
  const rows: CellValue[][] = [];
  for (let i = 0; i < flat.length; i += Math.max(1, width)) rows.push(flat.slice(i, i + Math.max(1, width)));
  return rows.length > 0 ? rows : [[]];
}

/** Range.Value = … : escalar (todas las celdas) o matriz escrita por posición. */
function rangeSetValue(range: RangeObj, value: VbaValue, ctx: ObjCtx): void {
  let v = value;
  while (v.k === 'obj' && v.v) v = defaultOf(v.v, ctx);
  if (v.k === 'arr') {
    // Como en Excel: una matriz se escribe por posición; si es de una dimensión
    // se rellena fila a fila a lo ancho del rango.
    const rows: CellValue[][] = v.v.dims.length === 1
      ? chunkRows(v.v.data.map(x => vbaToCellValue(x)), rangeWidth(range.ref))
      : arrayRows(v.v).map(line => line.map(x => vbaToCellValue(x)));
    try {
      writeValues(range.sheet, range.ref, rows);
    } catch (e) {
      if (e instanceof RangeError) rtErr(1004, e.message);
      throw e;
    }
    ctx.markDirty();
    return;
  }
  for (let r = range.ref.r1; r <= range.ref.r2; r++) {
    for (let c = range.ref.c1; c <= range.ref.c2; c++) writeCellAt(range, r, c, v);
  }
  ctx.markDirty();
}

/** .Value / .Value2 de lectura: escalar si es una celda; matriz 2-D si son varias. */
export function rangeGetValue(range: RangeObj, ctx: ObjCtx): VbaValue {
  const { sheet, ref } = range;
  if (ref.r1 === ref.r2 && ref.c1 === ref.c2) return ctx.lazyValue(sheet, ref.r1, ref.c1);
  const h = rangeHeight(ref);
  const w = rangeWidth(ref);
  const arr = mkArray([{ lo: 1, hi: h }, { lo: 1, hi: w }]);
  let i = 0;
  for (let r = ref.r1; r <= ref.r2; r++) {
    for (let c = ref.c1; c <= ref.c2; c++) arr.v.data[i++] = ctx.lazyValue(sheet, r, c);
  }
  return arr;
}

// ───────────── acceso a miembros ─────────────

export function defaultOf(obj: VbaObj, ctx: ObjCtx): VbaValue {
  if (obj.kind === 'range') return rangeGetValue(obj, ctx);
  if (obj.kind === 'err') return ctx.errNumber();
  rtErr(13, 'El objeto no tiene una propiedad predeterminada.');
}

/** Texto descriptivo para el panel de variables. */
export function objDesc(obj: VbaObj | null): string {
  if (!obj) return 'Nothing';
  switch (obj.kind) {
    case 'range':
      return `Range("${rangeAddress(obj.ref)}")`;
    case 'sheet':
      return `Worksheets("${obj.sheet.name}")`;
    case 'workbook':
      return 'ThisWorkbook';
    case 'application':
      return 'Application';
    case 'worksheetfunction':
      return 'WorksheetFunction';
    case 'worksheets':
      return 'Worksheets';
    case 'interior':
      return 'Interior';
    case 'font':
      return 'Font';
    case 'borders':
      return 'Borders';
    case 'err':
      return 'Err';
    case 'debug':
      return 'Debug';
    default:
      return 'Object';
  }
}

export function getMember(obj: VbaObj, name: string, ctx: ObjCtx): VbaValue {
  const prop = name.toLowerCase();
  switch (obj.kind) {
    case 'range':
      return rangeGet(obj, prop, ctx);
    case 'sheet':
      return sheetGet(obj.sheet, prop, ctx);
    case 'workbook':
      if (prop === 'worksheets' || prop === 'sheets') return wrapV({ kind: 'worksheets' });
      if (prop === 'activesheet') return wrapV({ kind: 'sheet', sheet: ctx.activeSheet() });
      if (prop === 'name') return mkStr('Libro1');
      break;
    case 'application':
      if (prop === 'worksheetfunction') return wrapV({ kind: 'worksheetfunction' });
      if (prop === 'activecell') {
        const ac = ctx.activeCell();
        return wrapV(makeRange(ac.sheet, { r1: ac.pos.row, r2: ac.pos.row, c1: ac.pos.col, c2: ac.pos.col }));
      }
      if (prop === 'activesheet') return wrapV({ kind: 'sheet', sheet: ctx.activeSheet() });
      if (prop === 'selection') {
        const sel = ctx.selection();
        return sel ? wrapV(makeRange(sel.sheet, sel.ref)) : { k: 'obj', v: null };
      }
      if (prop === 'worksheets' || prop === 'sheets') return wrapV({ kind: 'worksheets' });
      if (prop === 'thisworkbook') return wrapV({ kind: 'workbook' });
      if (prop === 'name') return mkStr('Microsoft Excel');
      if (prop === 'version') return mkStr('16.0');
      break;
    case 'worksheets':
      if (prop === 'count') return mkNum(ctx.book.sheets.length, 'long');
      if (prop === 'application') return wrapV({ kind: 'application' });
      break;
    case 'interior':
      return interiorGet(obj.range, prop);
    case 'font':
      return fontGet(obj.range, prop);
    case 'borders':
      return mkNum(0);
    case 'rng-rows':
    case 'sheet-rows':
      if (prop === 'count') return mkNum(obj.kind === 'rng-rows' ? rangeHeight(obj.range.ref) : obj.sheet.rowCount, 'long');
      break;
    case 'rng-cols':
    case 'sheet-cols':
      if (prop === 'count') return mkNum(obj.kind === 'rng-cols' ? rangeWidth(obj.range.ref) : obj.sheet.colCount, 'long');
      break;
    case 'rng-cells':
      if (prop === 'count') return mkNum(rangeHeight(obj.range.ref) * rangeWidth(obj.range.ref), 'long');
      break;
    case 'err':
      if (prop === 'number') return ctx.errNumber();
      if (prop === 'description') return ctx.errDescription();
      if (prop === 'source') return mkStr('');
      break;
    case 'debug':
      break;
    case 'worksheetfunction':
      if (prop === 'parent' || prop === 'application') return wrapV({ kind: 'application' });
      break;
  }
  rtErr(438, `la propiedad «${name}»`);
}

function sheetGet(sheet: Sheet, prop: string, ctx: ObjCtx): VbaValue {
  if (prop === 'name') return mkStr(sheet.name);
  if (prop === 'usedrange') {
    const used = usedRange(sheet);
    return wrapV(makeRange(sheet, used ? { ...used } : { r1: 1, r2: 1, c1: 1, c2: 1 }));
  }
  if (prop === 'rows') return wrapV({ kind: 'sheet-rows', sheet });
  if (prop === 'columns') return wrapV({ kind: 'sheet-cols', sheet });
  if (prop === 'cells') {
    return wrapV({ kind: 'rng-cells', range: makeRange(sheet, { r1: 1, r2: sheet.rowCount, c1: 1, c2: sheet.colCount }) });
  }
  if (prop === 'index') return mkNum(ctx.book.sheets.indexOf(sheet) + 1, 'long');
  if (prop === 'application') return wrapV({ kind: 'application' });
  if (prop === 'parent') return wrapV({ kind: 'workbook' });
  rtErr(438, `la propiedad «${prop}»`);
}

function rangeGet(range: RangeObj, prop: string, ctx: ObjCtx): VbaValue {
  const { sheet, ref } = range;
  if (prop === 'value' || prop === 'value2') return rangeGetValue(range, ctx);
  if (prop === 'formula') {
    if (ref.r1 === ref.r2 && ref.c1 === ref.c2) {
      return mkStr(getCell(sheet, ref.r1, ref.c1)?.input ?? '');
    }
    const arr = mkArray([{ lo: 1, hi: rangeHeight(ref) }, { lo: 1, hi: rangeWidth(ref) }]);
    let i = 0;
    for (let r = ref.r1; r <= ref.r2; r++) for (let c = ref.c1; c <= ref.c2; c++) arr.v.data[i++] = mkStr(getCell(sheet, r, c)?.input ?? '');
    return arr;
  }
  if (prop === 'text') {
    if (ref.r1 === ref.r2 && ref.c1 === ref.c2) return mkStr(displayAt(sheet, rangeAddress(ref)));
    const arr = mkArray([{ lo: 1, hi: rangeHeight(ref) }, { lo: 1, hi: rangeWidth(ref) }]);
    let i = 0;
    for (let r = ref.r1; r <= ref.r2; r++) for (let c = ref.c1; c <= ref.c2; c++) arr.v.data[i++] = mkStr(cellDisplay(getCell(sheet, r, c)));
    return arr;
  }
  if (prop === 'row') return mkNum(ref.r1, 'long');
  if (prop === 'column') return mkNum(ref.c1, 'long');
  if (prop === 'count') return mkNum(rangeHeight(ref) * rangeWidth(ref), 'long');
  if (prop === 'address') return mkStr(absoluteAddress(ref));
  if (prop === 'rows') return wrapV({ kind: 'rng-rows', range });
  if (prop === 'columns') return wrapV({ kind: 'rng-cols', range });
  if (prop === 'cells') return wrapV({ kind: 'rng-cells', range });
  if (prop === 'entirerow') {
    const used = usedRange(sheet);
    return wrapV(makeRange(sheet, { r1: ref.r1, r2: ref.r2, c1: used ? used.c1 : ref.c1, c2: used ? used.c2 : ref.c2 }));
  }
  if (prop === 'entirecolumn') {
    const used = usedRange(sheet);
    return wrapV(makeRange(sheet, { r1: used ? used.r1 : ref.r1, r2: used ? used.r2 : ref.r2, c1: ref.c1, c2: ref.c2 }));
  }
  if (prop === 'currentregion') {
    return wrapV(makeRange(sheet, currentRegion(sheet, ref.r1, ref.c1)));
  }
  if (prop === 'interior') return wrapV({ kind: 'interior', range });
  if (prop === 'font') return wrapV({ kind: 'font', range });
  if (prop === 'borders') return wrapV({ kind: 'borders', range });
  if (prop === 'numberformat' || prop === 'numberformatlocal') {
    const cell = getCell(sheet, ref.r1, ref.c1);
    return mkStr(idToNumberFormat(cell?.format.number ?? 'general'));
  }
  if (prop === 'columnwidth') return mkNum(sheet.widths.get(ref.c1) ?? 8.43);
  if (prop === 'rowheight') return mkNum(15);
  if (prop === 'horizontalalignment') return mkNum(alignToXl(getCell(sheet, ref.r1, ref.c1)?.format.align), 'long');
  if (prop === 'verticalalignment') return mkNum(-4107, 'long'); // xlBottom; el modelo no guarda alineación vertical
  if (prop === 'worksheet' || prop === 'parent') return wrapV({ kind: 'sheet', sheet });
  if (prop === 'application') return wrapV({ kind: 'application' });
  rtErr(438, `la propiedad «${prop}»`);
}

function interiorGet(range: RangeObj, prop: string): VbaValue {
  const cell = getCell(range.sheet, range.ref.r1, range.ref.c1);
  if (prop === 'color') return mkNum(cell?.format.fill ? colorHexToLong(cell.format.fill) : 0xffffff, 'long');
  if (prop === 'colorindex') {
    const fill = cell?.format.fill;
    if (!fill) return mkNum(XL_NONE, 'long');
    const idx = PALETTE.findIndex(c => `#${c}` === fill.toUpperCase());
    return mkNum(idx >= 0 ? idx : 0, 'long');
  }
  if (prop === 'pattern') return mkNum(0);
  rtErr(438, `la propiedad «${prop}»`);
}

function fontGet(range: RangeObj, prop: string): VbaValue {
  const cell = getCell(range.sheet, range.ref.r1, range.ref.c1);
  if (prop === 'bold') return mkBool(!!cell?.format.bold);
  if (prop === 'italic') return mkBool(!!cell?.format.italic);
  if (prop === 'color') return mkNum(cell?.format.color ? colorHexToLong(cell.format.color) : 0, 'long');
  if (prop === 'colorindex') {
    const color = cell?.format.color;
    if (!color) return mkNum(1, 'long');
    const idx = PALETTE.findIndex(c => `#${c}` === color.toUpperCase());
    return mkNum(idx >= 0 ? idx : 0, 'long');
  }
  if (prop === 'size') return mkNum(11);
  if (prop === 'name') return mkStr('Calibri');
  rtErr(438, `la propiedad «${prop}»`);
}

export function setMember(obj: VbaObj, name: string, value: VbaValue, ctx: ObjCtx): void {
  const prop = name.toLowerCase();
  switch (obj.kind) {
    case 'range':
      rangeSet(obj, prop, value, ctx);
      return;
    case 'sheet':
      if (prop === 'name') {
        const nm = toVStr(value).trim();
        if (!nm) rtErr(1004, 'el nombre de la hoja no puede estar vacío.');
        const other = sheetByName(ctx.book, nm);
        if (other && other !== obj.sheet) rtErr(1004, `ya existe una hoja llamada «${nm}».`);
        obj.sheet.name = nm;
        ctx.markDirty();
        return;
      }
      break;
    case 'interior':
      if (prop === 'color') {
        applyFormat(ctx.book, obj.range.sheet, obj.range.ref, { fill: longToColorHex(toNumber(value)) });
        ctx.markDirty();
        return;
      }
      if (prop === 'colorindex') {
        const n = Math.round(toNumber(value));
        applyFormat(ctx.book, obj.range.sheet, obj.range.ref, { fill: n >= 1 && n <= 56 ? PALETTE[n] : undefined });
        ctx.markDirty();
        return;
      }
      if (prop === 'pattern') return;
      break;
    case 'font':
      if (prop === 'bold') {
        applyFormat(ctx.book, obj.range.sheet, obj.range.ref, { bold: toBoolV(value) });
        ctx.markDirty();
        return;
      }
      if (prop === 'italic') {
        applyFormat(ctx.book, obj.range.sheet, obj.range.ref, { italic: toBoolV(value) });
        ctx.markDirty();
        return;
      }
      if (prop === 'color') {
        applyFormat(ctx.book, obj.range.sheet, obj.range.ref, { color: longToColorHex(toNumber(value)) });
        ctx.markDirty();
        return;
      }
      if (prop === 'colorindex') {
        const n = Math.round(toNumber(value));
        applyFormat(ctx.book, obj.range.sheet, obj.range.ref, { color: n >= 1 && n <= 56 ? `#${PALETTE[n]}` : undefined });
        ctx.markDirty();
        return;
      }
      if (prop === 'size' || prop === 'name' || prop === 'underline' || prop === 'strikethrough') return;
      break;
    case 'borders':
      return; // se acepta cualquier propiedad sin efecto
    case 'err':
      if (prop === 'number') {
        ctx.setErrNumber(Math.round(toNumber(value)));
        return;
      }
      if (prop === 'description') {
        ctx.setErrDescription(toVStr(value));
        return;
      }
      return;
    case 'debug':
      return;
    default:
      break;
  }
  rtErr(438, `la propiedad «${name}»`);
}

function toBoolV(v: VbaValue): boolean {
  if (v.k === 'bool') return v.v;
  return toNumber(v) !== 0;
}

function rangeSet(range: RangeObj, prop: string, value: VbaValue, ctx: ObjCtx): void {
  const { sheet, ref } = range;
  if (prop === 'value' || prop === 'value2' || prop === 'formula' || prop === 'formular1c1') {
    rangeSetValue(range, value, ctx);
    return;
  }
  if (prop === 'numberformat' || prop === 'numberformatlocal') {
    applyFormat(ctx.book, sheet, ref, { number: numberFormatToId(toVStr(value)) });
    ctx.markDirty();
    return;
  }
  if (prop === 'columnwidth') {
    const w = toNumber(value);
    for (let c = ref.c1; c <= ref.c2; c++) sheet.widths.set(c, w);
    ctx.markDirty();
    return;
  }
  if (prop === 'rowheight') return;
  if (prop === 'horizontalalignment') {
    applyFormat(ctx.book, sheet, ref, { align: alignFromValue(value) });
    ctx.markDirty();
    return;
  }
  if (prop === 'verticalalignment') return;
  rtErr(438, `la propiedad «${prop}»`);
}

// ───────────── llamadas a métodos ─────────────

export interface MemberArg {
  name?: string;
  value: VbaValue;
}

function named(args: MemberArg[], name: string): VbaValue | undefined {
  const hit = args.find(a => a.name?.toLowerCase() === name.toLowerCase());
  return hit ? hit.value : undefined;
}

function positional(args: MemberArg[]): VbaValue[] {
  return args.filter(a => !a.name).map(a => a.value);
}

function argAsRange(v: VbaValue | undefined): RangeObj | null {
  if (v && v.k === 'obj' && v.v?.kind === 'range') return v.v;
  return null;
}

function argAsSheet(v: VbaValue | undefined): Sheet | null {
  if (v && v.k === 'obj' && v.v) {
    if (v.v.kind === 'sheet') return v.v.sheet;
    if (v.v.kind === 'range') return v.v.sheet;
  }
  return null;
}

function strArg(v: VbaValue | undefined): string | null {
  return v && v.k === 'str' ? v.v : null;
}

export function callMember(obj: VbaObj, name: string, args: MemberArg[], ctx: ObjCtx): VbaValue {
  const method = name.toLowerCase();
  switch (obj.kind) {
    case 'range':
      return rangeCall(obj, method, args, ctx);
    case 'sheet':
      if (method === 'cells') {
        const grid: VbaObj = { kind: 'rng-cells', range: makeRange(obj.sheet, { r1: 1, r2: obj.sheet.rowCount, c1: 1, c2: obj.sheet.colCount }) };
        return collectionItem(grid, args);
      }
      if (method === 'rows' || method === 'columns') {
        const collObj: VbaObj = method === 'rows' ? { kind: 'sheet-rows', sheet: obj.sheet } : { kind: 'sheet-cols', sheet: obj.sheet };
        if (args.length === 0) return wrapV(collObj);
        return collectionItem(collObj, args);
      }
      if (method === 'usedrange') {
        const used = usedRange(obj.sheet);
        return wrapV(makeRange(obj.sheet, used ? { ...used } : { r1: 1, r2: 1, c1: 1, c2: 1 }));
      }
      if (method === 'range') {
        const vals = positional(args);
        const asRef = (v: VbaValue | undefined): RangeRef => {
          if (v && v.k === 'str') return resolveRangeText(obj.sheet, v.v);
          if (v && v.k === 'obj' && v.v?.kind === 'range') return v.v.ref;
          rtErr(1004, 'no es una referencia válida.');
        };
        const ref = asRef(vals[0]);
        if (vals.length === 2) {
          const other = asRef(vals[1]);
          return wrapV(makeRange(obj.sheet, {
            r1: Math.min(ref.r1, other.r1), r2: Math.max(ref.r2, other.r2),
            c1: Math.min(ref.c1, other.c1), c2: Math.max(ref.c2, other.c2),
          }));
        }
        return wrapV(makeRange(obj.sheet, ref));
      }
      if (method === 'activate' || method === 'select') {
        ctx.book.active = Math.max(0, ctx.book.sheets.indexOf(obj.sheet));
        ctx.setSelection(obj.sheet, { r1: 1, r2: 1, c1: 1, c2: 1 });
        ctx.setActiveCell(obj.sheet, { row: 1, col: 1 });
        return EMPTY;
      }
      break;
    case 'workbook':
      if (method === 'activate') return EMPTY;
      if (method === 'worksheets' || method === 'sheets') return worksheetsItem(args, ctx);
      if (method === 'activesheet') return wrapV({ kind: 'sheet', sheet: ctx.activeSheet() });
      break;
    case 'worksheets':
      if (method === 'add') return worksheetsAdd(args, ctx);
      if (method === 'item') return worksheetsItem(args, ctx);
      break;
    case 'application':
    case 'worksheetfunction':
      if (obj.kind === 'application' && (method === 'calculate' || method === 'quit' || method === 'wait')) return EMPTY;
      return worksheetFunctionCall(name, args, ctx);
    case 'err':
      if (method === 'clear') {
        ctx.clearErr();
        return EMPTY;
      }
      if (method === 'raise') {
        const nums = positional(args);
        const num = nums.length > 0 ? Math.round(toNumber(nums[0])) : 0;
        const desc = nums.length > 1 && nums[1].k === 'str' ? nums[1].v : undefined;
        throw new VbaRuntimeError(num || 5, desc);
      }
      break;
    case 'debug':
      if (method === 'print') return mkStr(args.map(a => toVStr(a.value)).join(' '));
      break;
    case 'borders':
      return EMPTY;
    case 'rng-rows':
    case 'rng-cols':
    case 'rng-cells':
    case 'sheet-rows':
    case 'sheet-cols':
      if (method === 'item') return collectionItem(obj, args);
      break;
    case 'interior':
    case 'font':
      break;
  }
  rtErr(438, `el método «${name}»`);
}

function rangeCall(range: RangeObj, method: string, args: MemberArg[], ctx: ObjCtx): VbaValue {
  const { sheet, ref } = range;
  const mark = () => ctx.markDirty();
  if (method === 'select' || method === 'activate') {
    ctx.setSelection(sheet, ref);
    ctx.setActiveCell(sheet, { row: ref.r1, col: ref.c1 });
    return EMPTY;
  }
  if (method === 'clear') {
    clearRange(ctx.book, sheet, ref, 'all');
    mark();
    return EMPTY;
  }
  if (method === 'clearcontents') {
    clearRange(ctx.book, sheet, ref, 'contents');
    mark();
    return EMPTY;
  }
  if (method === 'clearformats') {
    clearRange(ctx.book, sheet, ref, 'formats');
    mark();
    return EMPTY;
  }
  if (method === 'copy' || method === 'cut') {
    const dest = argAsRange(named(args, 'destination') ?? positional(args)[0]);
    if (dest) {
      try {
        copyCells(
          ctx.book,
          { sheet, range: ref },
          { sheet: dest.sheet, address: rangeAddress({ r1: dest.ref.r1, r2: dest.ref.r1, c1: dest.ref.c1, c2: dest.ref.c1 }) },
          method === 'cut',
        );
      } catch (e) {
        if (e instanceof RangeError) rtErr(1004, e.message);
        throw e;
      }
      mark();
    } else {
      ctx.setClipboard({ sheet, ref, cut: method === 'cut' });
    }
    return EMPTY;
  }
  if (method === 'delete') {
    const shiftVal = positional(args)[0];
    const shift: 'up' | 'left' = shiftVal !== undefined && Math.round(toNumber(shiftVal)) === -4151 ? 'left' : 'up';
    try {
      deleteCells(ctx.book, sheet, ref, shift);
    } catch (e) {
      if (e instanceof RangeError) rtErr(1004, e.message);
      throw e;
    }
    mark();
    return EMPTY;
  }
  if (method === 'insert') {
    const used = usedRange(sheet);
    const coversAllCols = !!used && ref.c1 <= used.c1 && ref.c2 >= used.c2;
    const shiftVal = positional(args)[0];
    if (shiftVal !== undefined && Math.round(toNumber(shiftVal)) === -4151) {
      insertCells(sheet, ref, 'right');
    } else if (coversAllCols) {
      insertRows(sheet, ref.r1, rangeHeight(ref));
    } else {
      insertCells(sheet, ref, 'down');
    }
    mark();
    return EMPTY;
  }
  if (method === 'sort') return rangeSort(range, args, ctx);
  if (method === 'autofit') return EMPTY;
  // Formas invocadas de sub-objetos: Range.Borders(x) / Range.Rows(1)…
  if (method === 'borders') return wrapV({ kind: 'borders', range });
  if (method === 'interior') return wrapV({ kind: 'interior', range });
  if (method === 'font') return wrapV({ kind: 'font', range });
  if (method === 'rows') return wrapV({ kind: 'rng-rows', range });
  if (method === 'columns') return wrapV({ kind: 'rng-cols', range });
  if (method === 'cells') return wrapV({ kind: 'rng-cells', range });
  if (method === 'end') {
    const dir = Math.round(toNumber(positional(args)[0] ?? mkNum(-4162)));
    const map: Record<number, 'up' | 'down' | 'left' | 'right'> = { '-4162': 'up', '-4121': 'down', '-4151': 'left', '-4159': 'right' };
    const d = map[dir];
    if (!d) rtErr(5, 'la dirección de End no es válida (usa xlUp, xlDown, xlToLeft o xlToRight).');
    const fromRow = d === 'up' || d === 'left' ? ref.r1 : ref.r2;
    const fromCol = d === 'up' || d === 'left' ? ref.c1 : ref.c2;
    const pos = endJump(sheet, fromRow, fromCol, d);
    return wrapV(makeRange(sheet, { r1: pos.row, r2: pos.row, c1: pos.col, c2: pos.col }));
  }
  if (method === 'offset' || method === 'resize') {
    const vals = positional(args);
    if (method === 'offset') {
      const dr = vals.length > 0 ? Math.trunc(toNumber(vals[0])) : 0;
      const dc = vals.length > 1 ? Math.trunc(toNumber(vals[1])) : 0;
      const h = rangeHeight(ref);
      const w = rangeWidth(ref);
      return wrapV(makeRange(sheet, boundsCheck({ r1: ref.r1 + dr, r2: ref.r1 + dr + h - 1, c1: ref.c1 + dc, c2: ref.c1 + dc + w - 1 })));
    }
    const rows = vals.length > 0 ? Math.trunc(toNumber(vals[0])) : rangeHeight(ref);
    const cols = vals.length > 1 ? Math.trunc(toNumber(vals[1])) : rangeWidth(ref);
    if (rows < 1 || cols < 1) rtErr(1004, 'Resize necesita tamaños mayores que cero.');
    return wrapV(makeRange(sheet, boundsCheck({ r1: ref.r1, r2: ref.r1 + rows - 1, c1: ref.c1, c2: ref.c1 + cols - 1 })));
  }
  if (method === 'item') return collectionItem({ kind: 'rng-cells', range }, args);
  rtErr(438, `el método «${method}»`);
}

function collectionItem(
  coll: Extract<VbaObj, { kind: 'rng-rows' | 'rng-cols' | 'rng-cells' | 'sheet-rows' | 'sheet-cols' }>,
  args: MemberArg[],
): VbaValue {
  const vals = positional(args);
  const i = vals.length > 0 ? Math.round(toNumber(vals[0])) : 0;
  const wrap = (range: RangeObj) => wrapV(range);
  if (coll.kind === 'rng-rows') {
    if (i < 1 || i > rangeHeight(coll.range.ref)) rtErr(9, `la fila ${i} está fuera del rango.`);
    const r = coll.range.ref.r1 + i - 1;
    return wrap(makeRange(coll.range.sheet, { r1: r, r2: r, c1: coll.range.ref.c1, c2: coll.range.ref.c2 }));
  }
  if (coll.kind === 'rng-cols') {
    const letter = strArg(vals[0]);
    if (letter) {
      const col = lettersToCol(letter);
      if (col < coll.range.ref.c1 || col > coll.range.ref.c2) rtErr(9, `la columna ${letter} está fuera del rango.`);
      return wrap(makeRange(coll.range.sheet, { r1: coll.range.ref.r1, r2: coll.range.ref.r2, c1: col, c2: col }));
    }
    if (i < 1 || i > rangeWidth(coll.range.ref)) rtErr(9, `la columna ${i} está fuera del rango.`);
    const c = coll.range.ref.c1 + i - 1;
    return wrap(makeRange(coll.range.sheet, { r1: coll.range.ref.r1, r2: coll.range.ref.r2, c1: c, c2: c }));
  }
  if (coll.kind === 'sheet-rows') {
    if (i < 1 || i > 200) rtErr(1004, 'la fila está fuera de la hoja.');
    const used = usedRange(coll.sheet);
    return wrap(makeRange(coll.sheet, { r1: i, r2: i, c1: used ? used.c1 : 1, c2: used ? used.c2 : 1 }));
  }
  if (coll.kind === 'sheet-cols') {
    const col = strArg(vals[0]) ? lettersToCol(strArg(vals[0])!) : i;
    if (col < 1 || col > 30) rtErr(1004, 'la columna está fuera de la hoja.');
    const used = usedRange(coll.sheet);
    return wrap(makeRange(coll.sheet, { r1: used ? used.r1 : 1, r2: used ? used.r2 : 1, c1: col, c2: col }));
  }
  // rng-cells: índices relativos; la columna puede ser número o letra ("A").
  const base = coll.range.ref;
  const w = rangeWidth(base);
  if (vals.length > 1) {
    const colLetter = strArg(vals[1]);
    const j = colLetter ? lettersToCol(colLetter) : Math.round(toNumber(vals[1]));
    const r = Math.round(toNumber(vals[0]));
    return wrap(makeRange(coll.range.sheet, boundsCheck({ r1: base.r1 + r - 1, r2: base.r1 + r - 1, c1: base.c1 + j - 1, c2: base.c1 + j - 1 })));
  }
  const j = ((i - 1) % w) + 1;
  const r = Math.floor((i - 1) / w) + 1;
  return wrap(makeRange(coll.range.sheet, boundsCheck({ r1: base.r1 + r - 1, r2: base.r1 + r - 1, c1: base.c1 + j - 1, c2: base.c1 + j - 1 })));
}

function worksheetsAdd(args: MemberArg[], ctx: ObjCtx): VbaValue {
  const afterSheet = argAsSheet(named(args, 'after'));
  const beforeSheet = argAsSheet(named(args, 'before'));
  let insertAt: number;
  if (beforeSheet) insertAt = ctx.book.sheets.indexOf(beforeSheet);
  else if (afterSheet) insertAt = ctx.book.sheets.indexOf(afterSheet) + 1;
  else insertAt = ctx.book.sheets.indexOf(ctx.activeSheet());
  let idx = ctx.book.sheets.length + 1;
  let name = `Hoja${idx}`;
  while (sheetByName(ctx.book, name)) {
    idx++;
    name = `Hoja${idx}`;
  }
  const sheet = createSheet(name);
  ctx.book.sheets.splice(Math.max(0, Math.min(insertAt, ctx.book.sheets.length)), 0, sheet);
  ctx.markDirty();
  return wrapV({ kind: 'sheet', sheet });
}

function worksheetsItem(args: MemberArg[], ctx: ObjCtx): VbaValue {
  const v = positional(args)[0] ?? named(args, 'index');
  if (!v) rtErr(449, 'Worksheets necesita un nombre o un número.');
  if (v.k === 'str') {
    const sheet = sheetByName(ctx.book, v.v);
    if (!sheet) rtErr(9, `no hay ninguna hoja llamada «${v.v}».`);
    return wrapV({ kind: 'sheet', sheet });
  }
  const n = Math.round(toNumber(v));
  const sheet = ctx.book.sheets[n - 1];
  if (!sheet) rtErr(9, `no existe la hoja número ${n}.`);
  return wrapV({ kind: 'sheet', sheet });
}

/** .Sort Key1:=…, Order1:=…, Header:=… (o posicional: clave, orden, cabecera). */
function rangeSort(range: RangeObj, args: MemberArg[], ctx: ObjCtx): VbaValue {
  const pos = positional(args);
  const key1 = named(args, 'key1') ?? pos[0];
  if (!key1) rtErr(450, 'Sort necesita Key1.');
  const keys: Array<{ key: VbaValue; desc: boolean }> = [{ key: key1, desc: isDesc(named(args, 'order1') ?? pos[1]) }];
  const headerVal = named(args, 'header') ?? (pos.length === 3 ? pos[2] : undefined);
  const key2 = named(args, 'key2') ?? (pos.length > 3 ? pos[2] : undefined);
  if (key2) keys.push({ key: key2, desc: isDesc(named(args, 'order2') ?? pos[3]) });
  const key3 = named(args, 'key3');
  if (key3) keys.push({ key: key3, desc: isDesc(named(args, 'order3') ?? pos[5]) });

  let headers: boolean;
  if (headerVal !== undefined) headers = Math.round(toNumber(headerVal)) === 1; // xlYes = 1
  else headers = guessHeaders(range, ctx);

  const levels = keys.map(k => {
    if (k.key.k === 'obj' && k.key.v?.kind === 'range') {
      return {
        column: colToLetters(k.key.v.ref.c1),
        row: k.key.v.ref.r1,
        direction: (k.desc ? 'desc' : 'asc') as 'desc' | 'asc',
      };
    }
    const n = Math.round(toNumber(k.key));
    if (n < 1) rtErr(1004, 'la clave de ordenación no es válida.');
    return { column: colToLetters(n), row: undefined as number | undefined, direction: (k.desc ? 'desc' : 'asc') as 'desc' | 'asc' };
  });
  try {
    sortRange(ctx.book, range.sheet, range.ref, { headers, orientation: 'topToBottom', levels });
  } catch (e) {
    if (e instanceof RangeError) rtErr(1004, e.message);
    if (e instanceof Error && e.message.includes('fuera del rango')) rtErr(1004, e.message);
    throw e;
  }
  ctx.markDirty();
  return EMPTY;
}

function isDesc(v: VbaValue | undefined): boolean {
  if (!v) return false;
  return Math.round(toNumber(v)) === 2; // xlDescending = 2
}

function guessHeaders(range: RangeObj, ctx: ObjCtx): boolean {
  if (rangeHeight(range.ref) < 2) return false;
  const firstRow = rangeCellValues(range, ctx)[0] ?? [];
  const allText = firstRow.every(v => typeof v === 'string' && v !== '');
  if (!allText || firstRow.length === 0) return false;
  for (let r = range.ref.r1 + 1; r <= range.ref.r2; r++) {
    for (let c = range.ref.c1; c <= range.ref.c2; c++) {
      const v = ctx.lazyValue(range.sheet, r, c);
      if (v.k === 'num' || v.k === 'bool' || v.k === 'date') return true;
    }
  }
  return false;
}

/** Matriz de valores de un rango (evaluando fórmulas pendientes) como CellValue. */
export function rangeCellValues(range: RangeObj, ctx: ObjCtx): CellValue[][] {
  const out: CellValue[][] = [];
  for (let r = range.ref.r1; r <= range.ref.r2; r++) {
    const line: CellValue[] = [];
    for (let c = range.ref.c1; c <= range.ref.c2; c++) line.push(vbaToCellValue(ctx.lazyValue(range.sheet, r, c)));
    out.push(line);
  }
  return out;
}

// ───────────── funciones de hoja desde VBA ─────────────

function argToWsValue(v: VbaValue, ctx: ObjCtx): CellValue | Matrix {
  if (v.k === 'obj' && v.v) return argToWsValue(defaultOf(v.v, ctx), ctx);
  if (v.k === 'arr') {
    return matrix(arrayRows(v.v).map(line => line.map(x => (x.k === 'obj' || x.k === 'arr' ? null : vbaToCellValue(x)))));
  }
  return vbaToCellValue(v);
}

/** Llama a una función de hoja (Sum, CountIf, SUMA…) con valores VBA. */
export function worksheetFunctionCall(name: string, args: MemberArg[], ctx: ObjCtx): VbaValue {
  const def = functionCatalog().find(f => [f.id, ...f.es, ...f.en].some(n => n.toLowerCase() === name.toLowerCase()));
  if (!def) rtErr(438, `la función de hoja «${name}»`);
  const wsArgs = args.map(a => argToWsValue(a.value, ctx));
  const env = makeEvalEnv(ctx.activeSheet(), { row: 1, col: 1 }, ctx.now);
  const result = invokeFunction(def.id, env, wsArgs);
  if (isErr(result)) {
    rtErr(1004, `No se puede obtener la propiedad ${capitalize(name)} de la clase WorksheetFunction.`);
  }
  if (typeof result === 'object' && result !== null && 'rows' in result) {
    const m = result as Matrix;
    if (m.height === 1 && m.width === 1) return cellValueToVba(m.rows[0][0] ?? null);
    const arr = mkArray([{ lo: 1, hi: m.height }, { lo: 1, hi: m.width }]);
    let i = 0;
    for (const row of m.rows) for (const v of row) arr.v.data[i++] = cellValueToVba(v);
    return arr;
  }
  return cellValueToVba(result as CellValue);
}

function capitalize(name: string): string {
  return name.charAt(0).toUpperCase() + name.slice(1);
}

/** Operador Like con el modo de comparación del módulo. */
export function vbaLike(text: string, pattern: string, ctx: ObjCtx): boolean {
  return likeMatch(text, pattern, ctx.compareText);
}
