/**
 * Contrato de las lecciones: tipos y esquema de validación (zod).
 * Lo comparten el Worker (valida al sembrar y al servir) y la web (tipos).
 * Formato documentado en docs/esquema-lecciones.md.
 */
import { z } from 'zod';

export const levelSchema = z.enum(['basico', 'intermedio', 'avanzado']);
export const categorySchema = z.enum(['fundamentos', 'ordenar', 'formulas', 'texto-fechas', 'graficas', 'macros']);
export const numberFormatSchema = z.enum(['general', 'integer', 'decimal', 'currency', 'percent', 'date']);
export const alignSchema = z.enum(['left', 'center', 'right']);
export const checkTypeSchema = z.enum(['cells', 'sorted', 'order', 'format', 'action', 'code', 'select', 'validator', 'chart', 'filtered']);
export const orientationSchema = z.enum(['topToBottom', 'leftToRight']);
export const sortBySchema = z.enum(['value', 'cellColor', 'list']);
export const chartTypeSchema = z.enum(['column', 'bar', 'line', 'pie', 'combo']);
export const filterOperatorSchema = z.enum(['eq', 'ne', 'gt', 'lt', 'gte', 'lte', 'begins', 'ends', 'contains', 'notContains', 'blanks', 'nonBlanks']);
export const filterConditionSchema = z.object({ op: filterOperatorSchema, value: z.union([z.string(), z.number()]).optional() });

export const cellValueSchema = z.union([z.number(), z.string(), z.boolean(), z.null()]);

export const cellInitSchema = z.union([
  z.number(),
  z.string(),
  z.boolean(),
  z.null(),
  z.object({
    v: cellValueSchema.optional(),
    format: numberFormatSchema.optional(),
    bold: z.boolean().optional(),
    italic: z.boolean().optional(),
    fill: z.string().regex(/^#[0-9A-Fa-f]{6}$/).optional(),
    color: z.string().regex(/^#[0-9A-Fa-f]{6}$/).optional(),
    align: alignSchema.optional(),
  }),
]);

export const sheetInitSchema = z.object({
  name: z.string().min(1).max(31),
  gridRows: z.number().int().min(8).max(200).optional(),
  gridCols: z.number().int().min(4).max(30).optional(),
  widths: z.record(z.string(), z.number().positive()).optional(),
  columnFormats: z.record(z.string(), numberFormatSchema).optional(),
  rows: z.array(z.array(cellInitSchema.nullable().optional())).optional(),
});

export const stepSchema = z.object({
  title: z.string().min(1),
  text: z.string().min(1),
  code: z.string().optional(),
  language: z.enum(['formula', 'vba', 'text']).optional(),
  tip: z.string().optional(),
});

export const checkSchema = z.object({
  type: checkTypeSchema,
  description: z.string().min(1),
  detail: z.unknown(),
});

export const exerciseSchema = z.object({
  scenario: z.string().min(1),
  instructions: z.array(z.string().min(1)).min(1),
  sheets: z.array(sheetInitSchema).min(1),
  vba: z.object({ initialCode: z.string(), entryPoint: z.string().optional() }).optional(),
  checks: z.array(checkSchema).min(1),
  hints: z.array(z.string()).optional(),
  solution: z.string().optional(),
});

const hex = z.string().regex(/^#[0-9A-Fa-f]{6}$/);

export const sortLevelSchema = z.object({
  column: z.string().optional(),
  row: z.number().int().positive().optional(),
  direction: z.enum(['asc', 'desc']),
  by: sortBySchema.optional(),
  order: z.array(z.union([z.string(), z.number()])).optional(),
});

export const solutionOpSchema = z.discriminatedUnion('op', [
  z.object({ op: z.literal('select'), range: z.string(), sheet: z.string().optional() }),
  z.object({ op: z.literal('write'), cell: z.string(), value: z.union([z.string(), z.number(), z.boolean()]), sheet: z.string().optional() }),
  z.object({ op: z.literal('copy'), from: z.string(), to: z.string(), cut: z.boolean().optional(), sheet: z.string().optional() }),
  z.object({ op: z.literal('fill'), from: z.string(), to: z.string(), sheet: z.string().optional() }),
  z.object({
    op: z.literal('format'),
    range: z.string(),
    sheet: z.string().optional(),
    format: numberFormatSchema.optional(),
    bold: z.boolean().optional(),
    italic: z.boolean().optional(),
    fill: hex.optional(),
    color: hex.optional(),
    align: alignSchema.optional(),
  }),
  z.object({
    op: z.literal('sort'),
    range: z.string(),
    sheet: z.string().optional(),
    headers: z.boolean(),
    orientation: orientationSchema.optional(),
    levels: z.array(sortLevelSchema).min(1),
  }),
  z.object({ op: z.literal('clear'), range: z.string(), sheet: z.string().optional(), what: z.enum(['contents', 'formats', 'all']).optional() }),
  z.object({
    op: z.literal('chart'),
    range: z.string(),
    type: chartTypeSchema,
    sheet: z.string().optional(),
    seriesInRows: z.boolean().optional(),
    hasHeaders: z.boolean().optional(),
    title: z.string().optional(),
    /** Celda de la esquina superior izquierda del gráfico (por defecto, a la derecha de los datos). */
    anchor: z.string().optional(),
  }),
  z.object({
    op: z.literal('filter'),
    range: z.string(),
    sheet: z.string().optional(),
    /** Columna (letra) a la que se aplica el criterio. Sin columna, solo activa el autofiltro. */
    column: z.string().optional(),
    conditions: z.array(filterConditionSchema).optional(),
    conjunction: z.enum(['and', 'or']).optional(),
    /** Valores marcados en la lista (texto tal como se muestra; '' = vacías). */
    values: z.array(z.string()).optional(),
    /** true: quita los criterios (de todas las columnas o solo de `column`). */
    clear: z.boolean().optional(),
  }),
  z.object({
    op: z.literal('removeDuplicates'),
    range: z.string(),
    sheet: z.string().optional(),
    headers: z.boolean(),
    /** Letras de las columnas que definen el duplicado (por defecto, todas). */
    columns: z.array(z.string()).optional(),
  }),
  z.object({ op: z.literal('vba'), code: z.string() }),
  z.object({ op: z.literal('runMacro'), name: z.string().optional() }),
]);

export const lessonSchema = z.object({
  id: z.string().regex(/^[a-z0-9]+(-[a-z0-9]+)*$/),
  title: z.string().min(1).max(80),
  summary: z.string().min(1).max(300),
  level: levelSchema,
  category: categorySchema,
  duration: z.number().int().min(1).max(120),
  order: z.number().int().min(0),
  tags: z.array(z.string()).min(1),
  concepts: z.array(z.string()).min(1),
  prerequisites: z.array(z.string()).optional(),
  steps: z.array(stepSchema).min(2).max(8),
  exercise: exerciseSchema.optional(),
  solution: z.array(solutionOpSchema).optional(),
});

export type Level = z.infer<typeof levelSchema>;
export type Category = z.infer<typeof categorySchema>;
export type NumberFormatId = z.infer<typeof numberFormatSchema>;
export type Align = z.infer<typeof alignSchema>;
export type CheckType = z.infer<typeof checkTypeSchema>;
export type CellValueJson = z.infer<typeof cellValueSchema>;
export type CellInit = z.infer<typeof cellInitSchema>;
export type CellInitObject = Extract<z.infer<typeof cellInitSchema>, object>;
export type SheetInit = z.infer<typeof sheetInitSchema>;
export type Step = z.infer<typeof stepSchema>;
export type Check = z.infer<typeof checkSchema>;
export type Exercise = z.infer<typeof exerciseSchema>;
export type SortLevel = z.infer<typeof sortLevelSchema>;
export type SolutionOp = z.infer<typeof solutionOpSchema>;
export type Lesson = z.infer<typeof lessonSchema>;

export type LessonSummary = Pick<Lesson, 'id' | 'title' | 'summary' | 'level' | 'category' | 'duration' | 'order' | 'concepts' | 'prerequisites'> & {
  hasExercise: boolean;
};

export const LEVEL_LABEL: Record<Level, string> = {
  basico: 'Básico',
  intermedio: 'Intermedio',
  avanzado: 'Avanzado',
};

export const LEVEL_ORDER: Level[] = ['basico', 'intermedio', 'avanzado'];

export const CATEGORY_LABEL: Record<Category, string> = {
  fundamentos: 'Fundamentos',
  ordenar: 'Ordenar y organizar datos',
  formulas: 'Fórmulas y funciones',
  'texto-fechas': 'Texto y fechas',
  graficas: 'Gráficas',
  macros: 'Macros y VBA',
};

export const CATEGORY_ORDER: Category[] = ['fundamentos', 'formulas', 'texto-fechas', 'ordenar', 'graficas', 'macros'];

export const CATEGORY_DESCRIPTION: Record<Category, string> = {
  fundamentos: 'Moverse por la hoja, introducir datos, formatos y referencias.',
  ordenar: 'Ordenar, filtrar y quitar duplicados: criterios, listas personalizadas y colores.',
  formulas: 'SUMA, SI, BUSCARV, BUSCARX, CONTAR.SI y funciones de búsqueda.',
  'texto-fechas': 'Limpiar texto, extraer datos y calcular con fechas.',
  graficas: 'Columnas agrupadas, líneas, circulares y ejes secundarios a partir de una tabla.',
  macros: 'Automatizar con VBA: bucles, condiciones, colores y depuración paso a paso.',
};
