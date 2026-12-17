/**
 * Comprobaciones de los retos: cada `check` de una lección se evalúa contra el estado
 * actual del libro, las acciones del alumno, su selección y su código VBA.
 * Son agnósticas del idioma de Excel: comparan funciones por su nombre canónico.
 */
import { covers, lettersToCol, parseRange, rangeAddress, rangesEqual, type Pos, type RangeRef } from '../model/refs';
import { compareForSort, fold, looseEquals } from '../model/compare';
import { getCell } from '../model/sheet';
import { chartData } from '../model/charts';
import { conditionText, filterValueKey, visibleRows } from '../model/filter';
import type { Action, Book, Cell, CellFormat, CellValue, ChartType, FilterCondition, Orientation, SortLevel } from '../model/types';
import { canonicalName, resolveFunction } from '../evaluator/functions';
import { functionNamesIn, normalizeFormula, shiftFormula } from '../evaluator/parser';
import { validators } from './validators';

export interface CellExpectation {
  ref: string;
  value?: CellValue | CellValue[];
  tolerance?: number;
  formula?: boolean;
  template?: string;
  uses?: string[];
  notUses?: string[];
  contains?: string[];
  notContains?: string[];
}

export interface SortedDetail {
  range: string;
  headers?: boolean;
  orientation?: Orientation;
  levels: SortLevel[];
  integrity?: boolean;
}

export interface OrderDetail {
  range: string;
  column: string;
  sequence: CellValue[];
}

export type FormatDetail = { range: string; format?: string; fill?: string } & Partial<Omit<CellFormat, 'fill' | 'number'>>;

export interface ActionDetail {
  action: 'sort' | 'macro' | 'removeDuplicates';
  rangeCovers?: string;
}

export interface ChartDetail {
  /** Tipo de gráfico esperado (si se omite, cualquiera). */
  type?: ChartType;
  /** El rango de datos del gráfico debe abarcar al menos este rango. */
  rangeCovers?: string;
  /** Número de series (una por columna, o por fila). */
  series?: number;
  /** Número de categorías (una por fila, o por columna). */
  categories?: number;
  /** Si se indica, las series deben ir en columnas (false) o en filas (true). */
  seriesInRows?: boolean;
}

export interface FilterDetail {
  /** El autofiltro debe abarcar al menos este rango (encabezados incluidos). */
  rangeCovers?: string;
  /** Criterios que deben estar aplicados: columna y una condición que debe aparecer entre las suyas. */
  filters?: Array<{ column: string; op: FilterCondition['op']; value?: string | number }>;
  /** Valores (de `keyColumn`, por defecto la primera columna del rango) que deben ser exactamente las filas visibles. */
  visible?: (string | number)[];
  keyColumn?: string;
  /** Solo el número de filas que deben verse. */
  visibleCount?: number;
}

export interface CodeDetail {
  contains?: string[];
  notContains?: string[];
}

export interface SelectDetail {
  range: string;
}

export interface ValidatorDetail {
  name: string;
  params?: unknown;
}

export interface CheckContext {
  book: Book;
  /** Estado inicial del reto (para comprobar que las filas no se desalinearon). */
  initialBook: Book;
  actions: Action[];
  selection: RangeRef;
  vbaCode: string;
}

export interface CheckResult {
  ok: boolean;
  /** Texto de la lección: qué se espera. */
  description: string;
  /** Pista concreta generada al fallar (qué celda, qué valor…). */
  hint?: string;
}

export type CheckLike = { type: string; description: string; detail: unknown };

type Verdict = { ok: true } | { ok: false; hint: string };

const OK: Verdict = { ok: true };
const bad = (hint: string): Verdict => ({ ok: false, hint });

function show(value: CellValue): string {
  if (value === null || value === '') return 'vacía';
  if (typeof value === 'object') return value.code;
  if (typeof value === 'boolean') return value ? 'VERDADERO' : 'FALSO';
  return String(value);
}

function columnNumber(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

function addressOf(pos: Pos): string {
  let letters = '';
  for (let c = pos.col; c > 0; c = Math.floor((c - 1) / 26)) letters = String.fromCharCode(((c - 1) % 26) + 65) + letters;
  return letters + pos.row;
}

function activeSheet(book: Book): Book['sheets'][number] {
  return book.sheets[book.active] ?? book.sheets[0];
}

function valueMatches(actual: CellValue, expected: CellValue, tolerance: number): boolean {
  if (expected === null || expected === '') return actual === null || actual === '';
  if (typeof actual === 'object' && actual !== null) return typeof expected === 'object' && expected !== null && actual.code === expected.code;
  return looseEquals(actual, expected, tolerance);
}

function displayName(name: string): string {
  const def = resolveFunction(name);
  if (!def) return name;
  return def.es[0] === def.en[0] ? def.es[0] : `${def.es[0]} (${def.en[0]})`;
}

function checkExpectation(book: Book, exp: CellExpectation): Verdict {
  const range = parseRange(exp.ref, 255);
  if (!range) return bad(`La referencia «${exp.ref}» del reto no es válida.`);
  const sheet = activeSheet(book);
  const cells: Array<{ pos: Pos; address: string; cell: Cell | undefined }> = [];
  for (let row = range.r1; row <= range.r2; row++) {
    for (let col = range.c1; col <= range.c2; col++) cells.push({ pos: { row, col }, address: addressOf({ row, col }), cell: getCell(sheet, row, col) });
  }
  const tolerance = exp.tolerance ?? 1e-6;

  if (exp.formula) {
    const missing = cells.find(c => !c.cell || !c.cell.input.startsWith('='));
    if (missing) return bad(`${missing.address} debe contener una fórmula (empieza por =).`);
  }

  if (exp.template) {
    const template = exp.template.startsWith('=') ? exp.template : `=${exp.template}`;
    const first = cells[0].pos;
    for (const entry of cells) {
      // Como al arrastrar: cada celda lleva la plantilla desplazada desde la primera.
      const expected = shiftFormula(template, entry.pos.row - first.row, entry.pos.col - first.col);
      const actual = entry.cell?.input ?? '';
      if (normalizeFormula(actual, canonicalName) !== normalizeFormula(expected, canonicalName)) {
        return bad(`${entry.address} debe contener una fórmula equivalente a ${expected}.`);
      }
    }
  }

  for (const entry of cells) {
    const uses = entry.cell ? functionNamesIn(entry.cell.input).map(canonicalName) : [];
    const text = entry.cell?.input ?? '';
    for (const name of exp.uses ?? []) if (!uses.includes(resolveFunction(name)?.id ?? name.toUpperCase())) return bad(`${entry.address} debe usar la función ${displayName(name)}.`);
    for (const name of exp.notUses ?? []) if (uses.includes(resolveFunction(name)?.id ?? name.toUpperCase())) return bad(`${entry.address} no debe usar ${displayName(name)}.`);
    for (const pattern of exp.contains ?? []) if (!new RegExp(pattern, 'i').test(text)) return bad(`En ${entry.address} falta «${pattern.replace(/\\(.)/g, '$1')}».`);
    for (const pattern of exp.notContains ?? []) if (new RegExp(pattern, 'i').test(text)) return bad(`${entry.address} no debe contener «${pattern.replace(/\\(.)/g, '$1')}».`);
  }

  if (exp.value !== undefined) {
    const expectedList: CellValue[] = Array.isArray(exp.value) ? exp.value : cells.map(() => exp.value as CellValue);
    if (!Array.isArray(exp.value) || expectedList.length === cells.length) {
      for (let i = 0; i < cells.length; i++) {
        const actual = cells[i].cell?.value ?? null;
        if (!valueMatches(actual, expectedList[i], tolerance)) return bad(`${cells[i].address} debería mostrar ${show(expectedList[i])} y muestra ${show(actual)}.`);
      }
    } else {
      return bad(`La lista de valores esperados tiene ${expectedList.length} elementos y el rango ${cells.length} celdas.`);
    }
  }
  return OK;
}

/** Claves de ordenación: para cada nivel, de qué celda toma el valor (o el orden en una lista de colores/valores). */
function sortKeys(levels: SortLevel[], range: RangeRef, byRows: boolean) {
  return levels.map(level => {
    const offset = byRows ? (level.column ? columnNumber(level.column) - range.c1 : 0) : (level.row ?? range.r1) - range.r1;
    const order = level.order ?? [];
    const byColor = level.by === 'cellColor';
    const byList = level.by === 'list';
    const rank = (cell: Cell | undefined): number => {
      if (!cell) return -1;
      return order.findIndex(o =>
        byColor ? typeof o === 'string' && o.toLowerCase() === (cell.format.fill ?? '').toLowerCase() : typeof o === 'string' ? typeof cell.value === 'string' && fold(o) === fold(cell.value) : cell.value === o,
      );
    };
    return {
      offset,
      desc: level.direction === 'desc',
      compare: (a: Cell | undefined, b: Cell | undefined) => {
        if (byColor || byList) {
          const ra = rank(a);
          const rb = rank(b);
          if (ra === rb) return 0;
          if (ra < 0) return 1;
          if (rb < 0) return -1;
          return (ra - rb) * (level.direction === 'desc' && byList ? -1 : 1);
        }
        return compareForSort(a?.value ?? null, b?.value ?? null, level.direction);
      },
    };
  });
}

/** Filas (o columnas) de datos del rango, cada una como lista de celdas. */
function dataLines(sheet: Book['sheets'][number], range: RangeRef, byRows: boolean, headers: boolean): Array<Array<Cell | undefined>> {
  const lines: Array<Array<Cell | undefined>> = [];
  const records = byRows ? range.r2 - range.r1 + 1 : range.c2 - range.c1 + 1;
  const length = byRows ? range.c2 - range.c1 + 1 : range.r2 - range.r1 + 1;
  for (let i = headers ? 1 : 0; i < records; i++) {
    const line: Array<Cell | undefined> = [];
    for (let j = 0; j < length; j++) line.push(byRows ? getCell(sheet, range.r1 + i, range.c1 + j) : getCell(sheet, range.r1 + j, range.c1 + i));
    lines.push(line);
  }
  return lines;
}

function checkSorted(ctx: CheckContext, detail: SortedDetail): Verdict {
  const range = parseRange(detail.range, 255);
  if (!range) return bad(`El rango «${detail.range}» del reto no es válido.`);
  const byRows = (detail.orientation ?? 'topToBottom') !== 'leftToRight';
  const lines = dataLines(activeSheet(ctx.book), range, byRows, !!detail.headers);
  const keys = sortKeys(detail.levels, range, byRows);
  for (let i = 1; i < lines.length; i++) {
    for (const key of keys) {
      const c = key.compare(lines[i - 1][key.offset], lines[i][key.offset]);
      if (c > 0) {
        const where = byRows ? cellAddress(range.c1 + key.offset, range.r1 + (detail.headers ? 1 : 0) + i) : cellAddress(range.c1 + (detail.headers ? 1 : 0) + i, range.r1 + key.offset);
        return bad(`Aún no está en orden: revisa ${where} respecto a la fila anterior.`);
      }
      if (c !== 0) break;
    }
  }
  if (detail.integrity !== false) {
    const signature = (line: Array<Cell | undefined>) => JSON.stringify(line.map(c => (c ? [c.input, c.value && typeof c.value === 'object' ? c.value.code : c.value] : null)));
    const counts = (list: string[]) => {
      const map = new Map<string, number>();
      for (const item of list) map.set(item, (map.get(item) ?? 0) + 1);
      return map;
    };
    const now = counts(lines.map(signature));
    const before = counts(dataLines(ctx.initialBook.sheets[ctx.initialBook.active] ?? ctx.initialBook.sheets[0], range, byRows, !!detail.headers).map(signature));
    const same = [...now].every(([key, n]) => before.get(key) === n) && [...before].every(([key, n]) => now.get(key) === n);
    if (!same) return bad('Las filas ya no coinciden con los datos originales: alguna columna quedó desalineada. Pulsa Deshacer y ordena con toda la tabla seleccionada.');
  }
  return OK;
}

function cellAddress(col: number, row: number): string {
  return addressOf({ row, col });
}

function checkOrder(ctx: CheckContext, detail: OrderDetail): Verdict {
  const range = parseRange(detail.range, 255);
  if (!range) return bad(`El rango «${detail.range}» del reto no es válido.`);
  const sheet = activeSheet(ctx.book);
  const col = columnNumber(detail.column);
  const actual: CellValue[] = [];
  for (let row = range.r1; row <= range.r2; row++) actual.push(getCell(sheet, row, col)?.value ?? null);
  if (actual.length !== detail.sequence.length) return bad(`Se esperaban ${detail.sequence.length} filas en ${detail.range} y hay ${actual.length}.`);
  for (let i = 0; i < actual.length; i++) {
    if (!looseEquals(actual[i], detail.sequence[i])) return bad(`En ${addressOf({ row: range.r1 + i, col })} debería estar ${show(detail.sequence[i])} y hay ${show(actual[i])}.`);
  }
  return OK;
}

const FORMAT_LABEL: Record<string, string> = {
  general: 'General',
  integer: 'número sin decimales',
  decimal: 'número con decimales',
  currency: 'moneda',
  percent: 'porcentaje',
  date: 'fecha',
};

function checkFormat(ctx: CheckContext, detail: FormatDetail): Verdict {
  const range = parseRange(detail.range, 255);
  if (!range) return bad(`El rango «${detail.range}» del reto no es válido.`);
  const sheet = activeSheet(ctx.book);
  const number = detail.format as CellFormat['number'] | undefined;
  for (let row = range.r1; row <= range.r2; row++) {
    for (let col = range.c1; col <= range.c2; col++) {
      const format = getCell(sheet, row, col)?.format ?? {};
      const address = addressOf({ row, col });
      if (detail.bold !== undefined && !!format.bold !== detail.bold) return bad(detail.bold ? `${address} debe estar en negrita.` : `${address} no debe estar en negrita.`);
      if (detail.italic !== undefined && !!format.italic !== detail.italic) return bad(detail.italic ? `${address} debe estar en cursiva.` : `${address} no debe estar en cursiva.`);
      if (detail.align && format.align !== detail.align) return bad(`${address} debe tener alineación ${detail.align === 'left' ? 'a la izquierda' : detail.align === 'right' ? 'a la derecha' : 'centrada'}.`);
      if (number && format.number !== number) return bad(`${address} debe tener formato de ${FORMAT_LABEL[number] ?? number}.`);
      if (detail.color && (format.color ?? '').toLowerCase() !== detail.color.toLowerCase()) return bad(`${address} debe tener color de fuente ${detail.color}.`);
      if (detail.fill) {
        const has = !!format.fill;
        const expected = detail.fill.toLowerCase();
        if (expected === 'any' && !has) return bad(`${address} debe tener algún color de relleno.`);
        if (expected === 'none' && has) return bad(`${address} no debe tener color de relleno.`);
        if (expected !== 'any' && expected !== 'none' && (format.fill ?? '').toLowerCase() !== expected) return bad(`${address} debe tener relleno ${detail.fill}.`);
      }
    }
  }
  return OK;
}

function checkAction(ctx: CheckContext, detail: ActionDetail): Verdict {
  const rangeText = typeof detail.rangeCovers === 'string' ? detail.rangeCovers : null;
  const target = rangeText ? parseRange(rangeText, 255) : null;
  if (detail.action === 'sort' || detail.action === 'removeDuplicates') {
    const wanted = detail.action;
    const found = ctx.actions.some(action => {
      if (wanted === 'sort' && action.type !== 'sort') return false;
      if (wanted === 'removeDuplicates' && action.type !== 'removeDuplicates') return false;
      if (action.type === 'macro') return false;
      if (!target) return true;
      const range = parseRange(action.range, 255);
      return !!range && covers(range, target);
    });
    if (found) return OK;
    if (detail.action === 'sort') return bad(rangeText && target ? `Usa el cuadro Ordenar abarcando al menos ${rangeText.toUpperCase()}.` : 'Usa la herramienta Ordenar de la pestaña Datos.');
    return bad(rangeText && target ? `Usa Datos → Quitar duplicados con toda la tabla seleccionada (al menos ${rangeText.toUpperCase()}).` : 'Usa Datos → Quitar duplicados.');
  }
  return ctx.actions.some(action => action.type === 'macro' && action.completed) ? OK : bad('Ejecuta la macro hasta el final sin errores.');
}

/** Gráfico: existe uno en la hoja con el tipo y los datos esperados. */
function checkChart(ctx: CheckContext, detail: ChartDetail): Verdict {
  const sheet = activeSheet(ctx.book);
  if (!sheet.charts.length) return bad('Aún no hay ningún gráfico en la hoja. Selecciona los datos y usa Insertar → Gráfico.');
  const target = detail.rangeCovers ? parseRange(detail.rangeCovers, 255) : null;
  let closest: { chart: (typeof sheet.charts)[number]; problems: string[] } | null = null;
  for (const chart of sheet.charts) {
    const data = chartData(sheet, chart);
    const problems: string[] = [];
    if (detail.type && chart.type !== detail.type) problems.push('tipo');
    if (target && !covers(chart.range, target)) problems.push('rango');
    if (detail.seriesInRows !== undefined && chart.seriesInRows !== detail.seriesInRows) problems.push('orientacion');
    if (detail.series !== undefined && data.series.length !== detail.series) problems.push('series');
    if (detail.categories !== undefined && data.categories.length !== detail.categories) problems.push('categorias');
    if (!problems.length) return OK;
    if (!closest || problems.length < closest.problems.length) closest = { chart, problems };
  }
  const chart = closest!.chart;
  const data = chartData(sheet, chart);
  const what = detail.type ? { column: 'de columnas agrupadas', bar: 'de barras', line: 'de línea', pie: 'circular', combo: 'de columnas y línea' }[detail.type] : '';
  if (closest!.problems.includes('tipo')) return bad(`El gráfico debe ser ${what}. Al insertarlo, elige «${{ column: 'Columna agrupada', bar: 'Barra agrupada', line: 'Línea', pie: 'Circular', combo: 'Columna y línea' }[detail.type!]}».`);
  if (closest!.problems.includes('rango')) return bad(`El gráfico toma sus datos de ${rangeAddress(chart.range)}; debe abarcar al menos ${detail.rangeCovers!.toUpperCase()} (encabezados incluidos).`);
  if (closest!.problems.includes('orientacion')) return bad(detail.seriesInRows ? 'Las series deben ir en filas: marca «Series por filas» al insertar el gráfico.' : 'Cada columna debe ser una serie: deja «Series por columnas» al insertar el gráfico.');
  if (closest!.problems.includes('series')) return bad(`El gráfico tiene ${data.series.length} ${data.series.length === 1 ? 'serie' : 'series'} y debe tener ${detail.series}. Revisa el rango de datos: una serie por cada columna (o fila) de valores, sin contar la de categorías.`);
  return bad(`El gráfico tiene ${data.categories.length} categorías y debe tener ${detail.categories}. Revisa que el rango incluya todas las filas (o columnas) de datos.`);
}

/** Autofiltro: activo sobre la tabla, con los criterios y las filas visibles esperadas. */
function checkFiltered(ctx: CheckContext, detail: FilterDetail): Verdict {
  const sheet = activeSheet(ctx.book);
  const af = sheet.autoFilter;
  if (!af) return bad('Activa el autofiltro: con una celda de la tabla seleccionada, Datos → Filtro.');
  const target = detail.rangeCovers ? parseRange(detail.rangeCovers, 255) : null;
  if (target && !covers(af.range, target)) return bad(`El filtro está sobre ${rangeAddress(af.range)} y debe abarcar al menos ${detail.rangeCovers!.toUpperCase()}. Vuelve a activarlo con una celda de la tabla.`);
  for (const expected of detail.filters ?? []) {
    const col = lettersToCol(expected.column);
    const filter = af.columns[col];
    if (!filter?.conditions.length) return bad(`Falta el criterio de la columna ${expected.column.toUpperCase()}: abre su flecha de filtro y usa «Filtro personalizado».`);
    const ok = filter.conditions.some(cond => {
      if (cond.op !== expected.op) return false;
      if (expected.value === undefined) return true;
      // Números se comparan como números; el texto sin mayúsculas ni acentos.
      return typeof cond.value === 'number' || typeof expected.value === 'number' ? Number(cond.value) === Number(expected.value) : fold(String(cond.value ?? '')) === fold(String(expected.value));
    });
    if (!ok) return bad(`El criterio de la columna ${expected.column.toUpperCase()} debe incluir «${conditionText({ op: expected.op, value: expected.value })}»; ahora tiene ${filter.conditions.map(conditionText).join(' y ')}.`);
  }
  const rows = visibleRows(sheet);
  if (detail.visible) {
    const keyCol = detail.keyColumn ? lettersToCol(detail.keyColumn) : af.range.c1;
    const actual = rows.map(row => fold(filterValueKey(getCell(sheet, row, keyCol)))).sort();
    const expected = detail.visible.map(v => fold(String(v))).sort();
    const sameSet = actual.length === expected.length && actual.every((v, i) => v === expected[i]);
    if (!sameSet) {
      if (actual.length !== expected.length) return bad(`Con el filtro deben verse ${expected.length} ${expected.length === 1 ? 'fila' : 'filas'} y se ven ${actual.length}. Revisa el criterio.`);
      return bad(`Las filas visibles no son las esperadas: revisa el criterio de la columna ${detail.filters?.[detail.filters.length - 1]?.column.toUpperCase() ?? String.fromCharCode(64 + af.range.c1)}.`);
    }
  }
  if (detail.visibleCount !== undefined && rows.length !== detail.visibleCount) {
    return bad(`Con el filtro deben verse ${detail.visibleCount} ${detail.visibleCount === 1 ? 'fila' : 'filas'} y se ven ${rows.length}.`);
  }
  return OK;
}

/** Quita comentarios y el contenido de las cadenas para buscar palabras clave. */
function stripVba(code: string): string {
  return code
    .split('\n')
    .map(line => line.replace(/"([^"]|"")*"/g, '""').replace(/'.*$/, ''))
    .join('\n');
}

/** ¿Aparece `word` como palabra completa (sin distinguir mayúsculas)? */
function hasWord(code: string, word: string): boolean {
  const escaped = word.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return new RegExp(`(^|[^\\p{L}\\p{N}_])${escaped}(?=[^\\p{L}\\p{N}_]|$)`, 'iu').test(code);
}

function checkCode(ctx: CheckContext, detail: CodeDetail): Verdict {
  const code = stripVba(ctx.vbaCode);
  for (const word of detail.contains ?? []) if (!hasWord(code, word)) return bad(`Tu macro debe usar ${word}.`);
  for (const word of detail.notContains ?? []) if (hasWord(code, word)) return bad(`Tu macro no debe usar ${word}.`);
  return OK;
}

function checkSelect(ctx: CheckContext, detail: SelectDetail): Verdict {
  const range = parseRange(detail.range, 255);
  if (!range) return bad(`La selección «${detail.range}» del reto no es válida.`);
  return rangesEqual(ctx.selection, range) ? OK : bad(`Selecciona exactamente ${detail.range.toUpperCase()} (haz clic en la primera celda y arrastra hasta la última).`);
}

/** Evalúa una comprobación. Devuelve `ok` o una pista concreta del fallo. */
export function runCheck(check: CheckLike, ctx: CheckContext): Verdict {
  const detail = (check.detail ?? {}) as Record<string, unknown>;
  try {
    switch (check.type) {
      case 'cells':
        for (const exp of (detail.cells as CellExpectation[]) ?? []) {
          const verdict = checkExpectation(ctx.book, exp);
          if (!verdict.ok) return verdict;
        }
        return OK;
      case 'sorted':
        return checkSorted(ctx, detail as unknown as SortedDetail);
      case 'order':
        return checkOrder(ctx, detail as unknown as OrderDetail);
      case 'format':
        return checkFormat(ctx, detail as unknown as FormatDetail);
      case 'action':
        return checkAction(ctx, detail as unknown as ActionDetail);
      case 'chart':
        return checkChart(ctx, detail as unknown as ChartDetail);
      case 'filtered':
        return checkFiltered(ctx, detail as unknown as FilterDetail);
      case 'code':
        return checkCode(ctx, detail as unknown as CodeDetail);
      case 'select':
        return checkSelect(ctx, detail as unknown as SelectDetail);
      case 'validator': {
        const { name, params } = detail as unknown as ValidatorDetail;
        const validator = validators[name];
        if (!validator) return bad(`Validador no registrado: ${name}.`);
        const result = validator(ctx, params);
        return result === true ? OK : bad(typeof result === 'string' ? result : 'No se cumplió la condición.');
      }
      default:
        return bad(`Tipo de comprobación desconocido: ${check.type}.`);
    }
  } catch (error) {
    return bad(`Error al comprobar: ${error instanceof Error ? error.message : String(error)}`);
  }
}

/** Evalúa todas las comprobaciones de un reto. */
export function runChecks(checks: CheckLike[], ctx: CheckContext): CheckResult[] {
  return checks.map(check => {
    const verdict = runCheck(check, ctx);
    return verdict.ok ? { ok: true, description: check.description } : { ok: false, description: check.description, hint: verdict.hint };
  });
}
