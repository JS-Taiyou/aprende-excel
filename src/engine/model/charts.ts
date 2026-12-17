/**
 * Gráficos insertados en una hoja (Insertar → Gráfico): lectura de los datos del
 * rango, alta/baja/movimiento del gráfico. El dibujo vive en los componentes.
 */
import { cellDisplay, getCell, usedRange } from './sheet';
import { rangeAddress, type Pos, type RangeRef } from './refs';
import { resolveSheet, type SheetRef } from './ops';
import type { Book, ChartDef, ChartType, Sheet } from './types';

export type ChartInput = Omit<ChartDef, 'id' | 'anchor' | 'width' | 'height'>;

export interface ChartSeriesData {
  name: string;
  values: (number | null)[];
}

export interface ChartData {
  categories: string[];
  series: ChartSeriesData[];
}

/** Tamaño por defecto de un gráfico recién insertado, en píxeles. */
export const DEFAULT_CHART_WIDTH = 480;
export const DEFAULT_CHART_HEIGHT = 300;

export const CHART_TYPE_LABEL: Record<ChartType, string> = {
  column: 'Columna agrupada',
  bar: 'Barra agrupada',
  line: 'Línea',
  pie: 'Circular',
  combo: 'Columna y línea',
};

/** Título por defecto de un gráfico nuevo (el alumno no lo edita en el simulador). */
export function defaultChartTitle(type: ChartType, seriesCount: number): string {
  switch (type) {
    case 'column':
      return seriesCount > 1 ? 'Columnas agrupadas' : 'Columnas';
    case 'bar':
      return 'Barras';
    case 'line':
      return 'Línea';
    case 'pie':
      return 'Circular';
    case 'combo':
      return 'Columnas y línea';
  }
}

/**
 * Datos que dibuja el gráfico: categorías (primera columna, o primera fila si las
 * series van en filas), nombre de cada serie y sus valores numéricos (null si la
 * celda no es un número). Se recalcula en cada repintado: si cambia la hoja, cambia el gráfico.
 */
export function chartData(sheet: Sheet, chart: ChartDef): ChartData {
  const { range } = chart;
  const first = chart.hasHeaders ? 1 : 0;
  const categories: string[] = [];
  const series: ChartSeriesData[] = [];
  if (chart.seriesInRows) {
    const rows = range.r2 - range.r1 + 1 - first;
    for (let col = range.c1 + first; col <= range.c2; col++) categories.push(labelAt(sheet, range.r1, col, col - range.c1 - first + 1));
    for (let i = 0; i < rows; i++) {
      const row = range.r1 + first + i;
      const values: (number | null)[] = [];
      for (let col = range.c1 + first; col <= range.c2; col++) values.push(numberAt(sheet, row, col));
      series.push({ name: labelAt(sheet, row, range.c1, i + 1), values });
    }
  } else {
    const cols = range.c2 - range.c1 + 1 - first;
    for (let row = range.r1 + first; row <= range.r2; row++) categories.push(labelAt(sheet, row, range.c1, row - range.r1 - first + 1));
    for (let i = 0; i < cols; i++) {
      const col = range.c1 + first + i;
      const values: (number | null)[] = [];
      for (let row = range.r1 + first; row <= range.r2; row++) values.push(numberAt(sheet, row, col));
      series.push({ name: labelAt(sheet, range.r1, col, i + 1), values });
    }
  }
  return { categories, series };
}

function labelAt(sheet: Sheet, row: number, col: number, index: number): string {
  const text = cellDisplay(getCell(sheet, row, col));
  return text !== '' ? text : `${index}`;
}

function numberAt(sheet: Sheet, row: number, col: number): number | null {
  const value = getCell(sheet, row, col)?.value;
  return typeof value === 'number' ? value : null;
}

/** Posición por defecto: a la derecha de los datos, en la primera fila usada. */
export function defaultChartAnchor(sheet: Sheet, range: RangeRef): Pos {
  const used = usedRange(sheet);
  const right = Math.max(used?.c2 ?? range.c2, range.c2);
  return { row: Math.min(used?.r1 ?? range.r1, range.r1), col: Math.min(right + 1, sheet.colCount) };
}

/** Id determinista y sin colisiones: un número más que el mayor ya usado en el libro. */
function nextChartId(book: Book): string {
  let max = 0;
  for (const sheet of book.sheets) {
    for (const chart of sheet.charts) {
      const m = /^grafico-(\d+)$/.exec(chart.id);
      if (m) max = Math.max(max, Number(m[1]));
    }
  }
  return `grafico-${max + 1}`;
}

/** Inserta un gráfico a partir de un rango y registra la acción del alumno. */
export function addChart(book: Book, sheet: SheetRef, input: ChartInput, anchor?: Pos): ChartDef {
  const target = resolveSheet(book, sheet);
  const chart: ChartDef = {
    ...input,
    range: { ...input.range },
    id: nextChartId(book),
    anchor: anchor ?? defaultChartAnchor(target, input.range),
    width: DEFAULT_CHART_WIDTH,
    height: DEFAULT_CHART_HEIGHT,
  };
  target.charts.push(chart);
  book.actions.push({ type: 'chart', sheet: target.name, chartType: chart.type, range: rangeAddress(chart.range) });
  return chart;
}

export function updateChart(book: Book, sheet: SheetRef, id: string, patch: Partial<Omit<ChartDef, 'id'>>): void {
  const target = resolveSheet(book, sheet);
  const chart = target.charts.find(c => c.id === id);
  if (chart) Object.assign(chart, patch);
}

export function removeChart(book: Book, sheet: SheetRef, id: string): void {
  const target = resolveSheet(book, sheet);
  const index = target.charts.findIndex(c => c.id === id);
  if (index >= 0) target.charts.splice(index, 1);
}
