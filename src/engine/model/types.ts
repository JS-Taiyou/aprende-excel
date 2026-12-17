/**
 * Tipos de datos del libro simulado: valores, celdas, hojas y acciones del alumno.
 * Todo son datos planos (sin clases) para poder clonarlos con structuredClone
 * (deshacer/rehacer, instantáneas iniciales de los retos).
 */
import type { Pos, RangeRef } from './refs';

export type NumberFormatId = 'general' | 'integer' | 'decimal' | 'currency' | 'percent' | 'date';
export type Align = 'left' | 'center' | 'right';

export type ErrCode = 'DIV0' | 'NAME' | 'VALUE' | 'REF' | 'NA' | 'NUM' | 'NULL' | 'SPILL' | 'CALC';

/** Códigos de error tal como los muestra Excel en español. */
export const ERR_TEXT: Record<ErrCode, string> = {
  DIV0: '#¡DIV/0!',
  NAME: '#¿NOMBRE?',
  VALUE: '#¡VALOR!',
  REF: '#¡REF!',
  NA: '#N/D',
  NUM: '#¡NUM!',
  NULL: '#NULO!',
  SPILL: '#¡DESBORDAMIENTO!',
  CALC: '#¡CALC!',
};

const ERR_DEFAULT_MESSAGE: Record<ErrCode, string> = {
  DIV0: 'División entre cero.',
  NAME: 'Excel no reconoce ese nombre de función.',
  VALUE: 'Un argumento tiene un tipo de dato que la función no admite.',
  REF: 'La referencia ya no apunta a una celda válida.',
  NA: 'Valor no disponible: no se encontró lo que se buscaba.',
  NUM: 'Valor numérico no válido para esta operación.',
  NULL: 'Los rangos no tienen el mismo tamaño.',
  SPILL: 'El rango derramado está bloqueado por otras celdas.',
  CALC: 'La matriz de resultados está vacía.',
};

export interface CellError {
  readonly code: string;
  readonly message: string;
}

export type CellValue = number | string | boolean | CellError | null;

export function makeErr(code: ErrCode, message?: string): CellError {
  return { code: ERR_TEXT[code], message: message ?? ERR_DEFAULT_MESSAGE[code] };
}

export function isErr(v: unknown): v is CellError {
  return typeof v === 'object' && v !== null && typeof (v as CellError).code === 'string' && 'message' in v;
}

/** Matriz de valores (resultado de un rango o de una función de matriz). */
export interface Matrix {
  readonly rows: CellValue[][];
  readonly height: number;
  readonly width: number;
}

export function matrix(rows: CellValue[][]): Matrix {
  const height = rows.length;
  const width = rows.reduce((w, r) => Math.max(w, r.length), 0);
  const padded = width === 0 ? rows.map(() => [] as CellValue[]) : rows.map(r => (r.length === width ? r : [...r, ...Array<CellValue>(width - r.length).fill(null)]));
  return { rows: padded, height, width };
}

export function matrixFrom(values: CellValue[][]): Matrix {
  return matrix(values);
}

export interface CellFormat {
  number?: NumberFormatId;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  /** Color de relleno, #RRGGBB. */
  fill?: string;
  /** Color de fuente, #RRGGBB. */
  color?: string;
  align?: Align;
}

export interface Cell {
  /** Texto tal como lo escribió el usuario (fórmula si empieza por =). */
  input: string;
  value: CellValue;
  format: CellFormat;
  /** Dirección de la celda origen si forma parte de un rango derramado por una fórmula de matriz. */
  spilledFrom?: string;
  /** true si en el último recálculo se detectó referencia circular. */
  circular?: boolean;
}

/** Tipos de gráfico que sabe dibujar el simulador. */
export type ChartType = 'column' | 'bar' | 'line' | 'pie' | 'combo';

/** Gráfico insertado en una hoja a partir de un rango (Datos → Insertar gráfico). */
export interface ChartDef {
  id: string;
  type: ChartType;
  /** Rango de datos: encabezados de serie en la primera fila (o columna) y categorías en la primera columna (o fila). */
  range: RangeRef;
  /** true si cada fila es una serie (las categorías van en la primera fila). Por defecto, cada columna es una serie. */
  seriesInRows: boolean;
  /** true si la primera fila y la primera columna son encabezados (nombres de serie y categorías). */
  hasHeaders: boolean;
  title?: string;
  /** Celda de la esquina superior izquierda del gráfico. */
  anchor: Pos;
  /** Tamaño del gráfico en píxeles. */
  width: number;
  height: number;
}

export interface Sheet {
  name: string;
  rowCount: number;
  colCount: number;
  /** Clave: dirección A1 en mayúsculas (p. ej. "B7"). */
  cells: Map<string, Cell>;
  /** Ancho de columna en caracteres, por índice de columna (1 = A). */
  widths: Map<number, number>;
  /** Gráficos insertados (flotan sobre la cuadrícula). */
  charts: ChartDef[];
  /** Autofiltro activo (Datos → Filtro), con el criterio de cada columna. */
  autoFilter: AutoFilter | null;
}

export type Orientation = 'topToBottom' | 'leftToRight';
export type SortBy = 'value' | 'cellColor' | 'list';

export type FilterOperator =
  | 'eq'
  | 'ne'
  | 'gt'
  | 'lt'
  | 'gte'
  | 'lte'
  | 'begins'
  | 'ends'
  | 'contains'
  | 'notContains'
  | 'blanks'
  | 'nonBlanks';

export interface FilterCondition {
  op: FilterOperator;
  /** Texto o número con el que se compara (no aplica a `blanks` / `nonBlanks`). */
  value?: string | number;
}

/** Filtro de una columna: hasta dos condiciones (unidas por Y u O) y, opcionalmente, la lista de valores marcados. */
export interface ColumnFilter {
  conditions: FilterCondition[];
  conjunction: 'and' | 'or';
  /** Claves de los valores que deben verse (texto tal como se muestra; '' = vacías). Sin lista, todos. */
  values?: string[];
}

export interface AutoFilter {
  /** Rango de la tabla, encabezados incluidos. */
  range: RangeRef;
  /** Criterios por número de columna absoluta (1 = A). Solo las columnas con filtro activo. */
  columns: Record<number, ColumnFilter>;
}

export interface SortLevel {
  /** Letra absoluta de la columna por la que se ordena (orientación de arriba a abajo). */
  column?: string;
  /** Fila por la que se ordena (orientación de izquierda a derecha). */
  row?: number;
  direction: 'asc' | 'desc';
  by?: SortBy;
  /** Para `cellColor`: rellenos en orden de prioridad. Para `list`: valores en el orden deseado. */
  order?: (string | number)[];
}

export type Action =
  | { type: 'sort'; sheet: string; range: string; headers: boolean; orientation: Orientation; levels: SortLevel[] }
  | { type: 'macro'; name: string; completed: boolean; error?: string }
  | { type: 'edit'; sheet: string; range: string }
  | { type: 'format'; sheet: string; range: string; patch: Partial<CellFormat> }
  | { type: 'clear'; sheet: string; range: string }
  | { type: 'select'; sheet: string; range: string }
  | { type: 'chart'; sheet: string; chartType: ChartType; range: string }
  | { type: 'filter'; sheet: string; range: string; column?: number; cleared: boolean }
  | { type: 'removeDuplicates'; sheet: string; range: string; headers: boolean };

export interface Book {
  sheets: Sheet[];
  active: number;
  /** Contador que aumenta tras cada cambio visible (para que la interfaz repinte). */
  revision: number;
  /** Registro de acciones del alumno dentro del reto (lo leen las comprobaciones). */
  actions: Action[];
}
