/**
 * Motor de gráficos, autofiltro y quitar duplicados: las comprobaciones `chart` y
 * `filtered`, las operaciones de solución correspondientes y cómo conviven con
 * deshacer/rehacer. Se usan lecciones en memoria (no hacen falta archivos).
 */
import { describe, expect, it } from 'vitest';
import type { Check, Lesson } from '../shared/lesson';
import { ExerciseSession } from '../src/engine/retos/session';
import { applySolution } from '../src/engine/retos/solutions';
import { chartData } from '../src/engine/model/charts';
import { hiddenRows, visibleRows } from '../src/engine/model/filter';
import { getCell } from '../src/engine/model/sheet';

const MESES = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];

function lesson(id: string, rows: (string | number | null)[][], checks: Check[], solution: Lesson['solution']): Lesson {
  return {
    id,
    title: id,
    summary: 'x',
    level: 'basico',
    category: 'ordenar',
    duration: 5,
    order: 1,
    tags: ['x'],
    concepts: ['filtrar'],
    steps: [{ title: 'a', text: 'a' }, { title: 'b', text: 'b' }],
    exercise: { scenario: 'x', instructions: ['x'], sheets: [{ name: 'Hoja1', rows }], checks },
    solution,
  };
}

function rowsVentas(): (string | number | null)[][] {
  return [['Mes', '2024', '2025'], ...MESES.map((m, i) => [m, 100 + i * 10, 120 + i * 12])];
}

const EMPLEADOS: (string | number | null)[][] = [
  ['ID', 'Nombre', 'Asistencias', 'Correo'],
  [1, 'Rosa Aguilar', 12, 'rosa@correo.mx'],
  [2, 'Andrés Bermúdez', 8, 'andres@correo.mx'],
  [3, 'Lucía Cárdenas', 11, '   '],
  [4, 'Alicia Duarte', 14, 'alicia@correo.mx'],
  [5, 'Mario Escobar', 9, ''],
  [6, 'Ana Fuentes', 10, 'ana@correo.mx'],
];

describe('gráficos', () => {
  const checks: Check[] = [
    { type: 'chart', description: 'Gráfico de columnas', detail: { type: 'column', rangeCovers: 'A1:C13', series: 2, categories: 12 } },
  ];

  it('sin gráfico la comprobación falla con una pista', () => {
    const session = new ExerciseSession(lesson('grafica', rowsVentas(), checks, []).exercise!);
    const [result] = session.check();
    expect(result.ok).toBe(false);
    expect(result.hint).toMatch(/Insertar/);
  });

  it('la solución inserta el gráfico con 2 series y 12 categorías', () => {
    const l = lesson('grafica', rowsVentas(), checks, [{ op: 'chart', range: 'A1:C13', type: 'column' }]);
    const session = new ExerciseSession(l.exercise!);
    applySolution(session, l.solution!);
    expect(session.check().every(r => r.ok)).toBe(true);
    const chart = session.sheet.charts[0];
    const data = chartData(session.sheet, chart);
    expect(data.series.map(s => s.name)).toEqual(['2024', '2025']);
    expect(data.categories).toEqual(MESES);
    expect(data.series[1].values[0]).toBe(120);
    // Deshacer quita el gráfico.
    session.undo();
    expect(session.sheet.charts).toHaveLength(0);
    session.redo();
    expect(session.sheet.charts).toHaveLength(1);
  });

  it('un gráfico de un solo año (una serie) no cumple', () => {
    const l = lesson('grafica', rowsVentas(), checks, [{ op: 'chart', range: 'A1:B13', type: 'column' }]);
    const session = new ExerciseSession(l.exercise!);
    applySolution(session, l.solution!);
    const [result] = session.check();
    expect(result.ok).toBe(false);
    expect(result.hint).toMatch(/abarcar al menos A1:C13/);
  });

  it('series en filas se detectan y el tipo equivocado se señala', () => {
    const l = lesson('grafica', rowsVentas(), checks, [{ op: 'chart', range: 'A1:C13', type: 'line', seriesInRows: true }]);
    const session = new ExerciseSession(l.exercise!);
    applySolution(session, l.solution!);
    const [result] = session.check();
    expect(result.ok).toBe(false);
    expect(result.hint).toMatch(/columnas agrupadas/);
  });
});

describe('autofiltro', () => {
  const checks: Check[] = [
    {
      type: 'filtered',
      description: 'Solo quien tiene más de 10 asistencias',
      detail: { rangeCovers: 'A1:D7', filters: [{ column: 'C', op: 'gt', value: 10 }], visible: [1, 3, 4] },
    },
  ];

  it('sin filtro activo falla y pide Datos → Filtro', () => {
    const session = new ExerciseSession(lesson('filtro', EMPLEADOS, checks, []).exercise!);
    const [result] = session.check();
    expect(result.ok).toBe(false);
    expect(result.hint).toMatch(/Datos → Filtro/);
  });

  it('la solución activa el filtro y deja ver solo las tres filas esperadas', () => {
    const l = lesson('filtro', EMPLEADOS, checks, [{ op: 'filter', range: 'A1:D7', column: 'C', conditions: [{ op: 'gt', value: 10 }] }]);
    const session = new ExerciseSession(l.exercise!);
    applySolution(session, l.solution!);
    expect(session.check().every(r => r.ok)).toBe(true);
    expect(visibleRows(session.sheet)).toEqual([2, 4, 5]);
    expect([...hiddenRows(session.sheet)]).toEqual([3, 6, 7]);
    expect(getCell(session.sheet, 3, 1)?.value).toBe(2); // los datos siguen ahí, solo ocultos
    session.undo();
    expect(hiddenRows(session.sheet).size).toBe(0);
  });

  it('un criterio distinto no cumple', () => {
    const l = lesson('filtro', EMPLEADOS, checks, [{ op: 'filter', range: 'A1:D7', column: 'C', conditions: [{ op: 'gte', value: 10 }] }]);
    const session = new ExerciseSession(l.exercise!);
    applySolution(session, l.solution!);
    const [result] = session.check();
    expect(result.ok).toBe(false);
    expect(result.hint).toMatch(/> 10/);
  });

  it('las celdas con solo espacios no cuentan como vacías (como en Excel)', () => {
    const l = lesson('filtro', EMPLEADOS, checks, [{ op: 'filter', range: 'A1:D7', column: 'D', conditions: [{ op: 'nonBlanks' }] }]);
    const session = new ExerciseSession(l.exercise!);
    applySolution(session, l.solution!);
    // «   » y '' son distintas para el filtro: solo la fila con '' queda oculta.
    expect(visibleRows(session.sheet)).toEqual([2, 3, 4, 5, 7]);
  });
});

describe('quitar duplicados', () => {
  const rows: (string | number | null)[][] = [
    ['Producto', 'Categoría'],
    ['Pan', 'Despensa'],
    ['Pan', 'Despensa'],
    ['Jabón', 'Limpieza'],
    ['pan', 'Despensa'],
    ['Leche', 'Despensa'],
  ];
  const checks: Check[] = [
    { type: 'cells', description: 'Sin repetidos', detail: { cells: [{ ref: 'A2:B4', value: ['Pan', 'Despensa', 'Jabón', 'Limpieza', 'Leche', 'Despensa'] }] } },
    { type: 'cells', description: 'Nada debajo', detail: { cells: [{ ref: 'A5:B6', value: null }] } },
    { type: 'action', description: 'Usó la herramienta', detail: { action: 'removeDuplicates', rangeCovers: 'A1:B6' } },
  ];

  it('la solución quita las filas repetidas (sin distinguir mayúsculas) y sube las demás', () => {
    const l = lesson('duplicados', rows, checks, [{ op: 'removeDuplicates', range: 'A1:B6', headers: true }]);
    const session = new ExerciseSession(l.exercise!);
    expect(session.check().every(r => r.ok)).toBe(false);
    applySolution(session, l.solution!);
    expect(session.check().map(r => r.hint ?? 'ok')).toEqual(['ok', 'ok', 'ok']);
  });
});
