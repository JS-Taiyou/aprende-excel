/**
 * Sesión de un reto: el libro con el que practica el alumno, su estado inicial,
 * deshacer/rehacer, la selección, el código VBA y la evaluación de las comprobaciones.
 * Se consume desde React con `useSyncExternalStore`.
 */
import { recalcBook } from '../evaluator/evaluator';
import { applyFormat, clearRange, fillRange, removeDuplicates, sortRange, writeCell } from '../model/ops';
import { addChart, removeChart, updateChart, type ChartInput } from '../model/charts';
import { clearFilters, setAutoFilter, setColumnFilter, toggleAutoFilter } from '../model/filter';
import { inRange, parseRange, type Pos, type RangeRef } from '../model/refs';
import { cloneBook, createBook } from '../model/sheet';
import type { Book, CellFormat, ChartDef, ColumnFilter } from '../model/types';
import type { Exercise } from '../../../shared/lesson';
import { runChecks, type CheckContext, type CheckResult } from './checks';

const MAX_UNDO = 100;

function signature(book: Book): string {
  const parts: string[] = [];
  for (const sheet of book.sheets) {
    const entries = [...sheet.cells].map(([key, cell]) => `${key}=${cell.input}|${cell.format.number ?? ''}${cell.format.bold ? 'B' : ''}${cell.format.italic ? 'I' : ''}${cell.format.underline ? 'U' : ''}${cell.format.fill ?? ''}${cell.format.color ?? ''}${cell.format.align ?? ''}`);
    entries.sort();
    parts.push(`${sheet.name}:${entries.join(';')}`);
    // Gráficos y autofiltro también cuentan como cambios (deshacer/rehacer los restaura).
    parts.push(`${sheet.name}:graficos=${JSON.stringify(sheet.charts)}`);
    parts.push(`${sheet.name}:filtro=${JSON.stringify(sheet.autoFilter)}`);
  }
  return parts.join('\n');
}

export class ExerciseSession {
  readonly exercise: Exercise;
  book: Book;
  private readonly initial: Book;
  vbaCode: string;
  selection: RangeRef = { r1: 1, c1: 1, r2: 1, c2: 1 };
  /** Celda desde la que se extiende la selección (celda activa). */
  anchor: Pos = { row: 1, col: 1 };
  /** Avisos del último recálculo (referencias circulares). */
  warnings: string[] = [];
  private undoStack: Book[] = [];
  private redoStack: Book[] = [];
  private listeners = new Set<() => void>();
  private version = 0;

  constructor(exercise: Exercise) {
    this.exercise = exercise;
    this.initial = createBook(exercise.sheets);
    recalcBook(this.initial);
    this.book = cloneBook(this.initial);
    this.vbaCode = exercise.vba?.initialCode ?? '';
  }

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener);
    return () => {
      this.listeners.delete(listener);
    };
  };

  getVersion = (): number => this.version;

  private emit(): void {
    this.version++;
    for (const listener of this.listeners) listener();
  }

  get sheet(): Book['sheets'][number] {
    return this.book.sheets[this.book.active] ?? this.book.sheets[0];
  }

  get canUndo(): boolean {
    return this.undoStack.length > 0;
  }

  get canRedo(): boolean {
    return this.redoStack.length > 0;
  }

  /** Cambia el nombre de la hoja activa sin que cuente como modificación. */
  setActiveSheet(index: number): void {
    if (index < 0 || index >= this.book.sheets.length || index === this.book.active) return;
    this.book.active = index;
    this.anchor = { row: 1, col: 1 };
    this.selection = { r1: 1, c1: 1, r2: 1, c2: 1 };
    this.emit();
  }

  select(range: RangeRef, anchor?: Pos): void {
    this.selection = { ...range };
    if (anchor) this.anchor = { ...anchor };
    this.emit();
  }

  selectAddress(address: string): void {
    const range = parseRange(address, this.sheet.rowCount);
    if (!range) return;
    this.select(range, { row: range.r1, col: range.c1 });
  }

  /**
   * Aplica un cambio con deshacer y recálculo. Si el cambio no altera el libro
   * (por ejemplo escribir el mismo valor), no se guarda en el historial.
   */
  commit(mutate: (book: Book) => void): void {
    const before = signature(this.book);
    const snapshot = cloneBook(this.book);
    mutate(this.book);
    recalcBook(this.book);
    if (signature(this.book) !== before) {
      this.undoStack.push(snapshot);
      if (this.undoStack.length > MAX_UNDO) this.undoStack.shift();
      this.redoStack = [];
    }
    this.emit();
  }

  /** Guarda un punto de deshacer antes de una ejecución por pasos (una macro). */
  checkpoint(): void {
    this.undoStack.push(cloneBook(this.book));
    if (this.undoStack.length > MAX_UNDO) this.undoStack.shift();
    this.redoStack = [];
  }

  /** Recalcula y repinta sin guardar historial (después de cada paso de una macro). */
  refresh(): void {
    recalcBook(this.book);
    this.emit();
  }

  undo(): void {
    const previous = this.undoStack.pop();
    if (!previous) return;
    this.redoStack.push(cloneBook(this.book));
    this.book = previous;
    recalcBook(this.book);
    this.emit();
  }

  redo(): void {
    const next = this.redoStack.pop();
    if (!next) return;
    this.undoStack.push(cloneBook(this.book));
    this.book = next;
    recalcBook(this.book);
    this.emit();
  }

  /** Vuelve a la hoja inicial del reto. */
  reset(): void {
    this.undoStack = [];
    this.redoStack = [];
    this.book = cloneBook(this.initial);
    this.anchor = { row: 1, col: 1 };
    this.selection = { r1: 1, c1: 1, r2: 1, c2: 1 };
    this.emit();
  }

  setVbaCode(code: string): void {
    if (code === this.vbaCode) return;
    this.vbaCode = code;
    this.emit();
  }

  // ── operaciones del alumno ──

  write(address: string, input: string): void {
    this.commit(book => writeCell(book, book.active, address, input));
  }

  format(range: RangeRef, patch: Partial<CellFormat>): void {
    this.commit(book => applyFormat(book, book.active, range, patch));
  }

  clear(range: RangeRef, what: 'contents' | 'formats' | 'all' = 'contents'): void {
    this.commit(book => clearRange(book, book.active, range, what));
  }

  fill(from: RangeRef, to: RangeRef): void {
    this.commit(book => fillRange(book, book.active, from, to));
  }

  sort(range: RangeRef, options: Parameters<typeof sortRange>[3]): void {
    this.commit(book => sortRange(book, book.active, range, options));
  }

  /** Datos → Quitar duplicados sobre un rango (todas las columnas o solo algunas). */
  removeDuplicates(range: RangeRef, headers: boolean, columns?: number[]): void {
    this.commit(book => removeDuplicates(book, book.active, range, headers, columns));
  }

  // ── gráficos ──

  addChart(input: ChartInput, anchor?: Pos): ChartDef {
    let chart: ChartDef | null = null;
    this.commit(book => {
      chart = addChart(book, book.active, input, anchor);
    });
    return chart!;
  }

  updateChart(id: string, patch: Partial<Omit<ChartDef, 'id'>>): void {
    this.commit(book => updateChart(book, book.active, id, patch));
  }

  removeChart(id: string): void {
    this.commit(book => removeChart(book, book.active, id));
  }

  // ── autofiltro ──

  /** Pone o quita los botones de filtro de la tabla (Datos → Filtro). */
  toggleFilter(range: RangeRef): void {
    this.commit(book => toggleAutoFilter(book, book.active, range));
  }

  setAutoFilter(range: RangeRef | null): void {
    this.commit(book => setAutoFilter(book, book.active, range));
  }

  setColumnFilter(col: number, filter: ColumnFilter | null): void {
    this.commit(book => setColumnFilter(book, book.active, col, filter));
  }

  clearFilters(): void {
    this.commit(book => clearFilters(book, book.active));
  }

  /** ¿Una celda forma parte de la selección actual? */
  isSelected(pos: Pos): boolean {
    return inRange(this.selection, pos);
  }

  // ── evaluación ──

  context(): CheckContext {
    return { book: this.book, initialBook: this.initial, actions: this.book.actions, selection: this.selection, vbaCode: this.vbaCode };
  }

  check(): CheckResult[] {
    return this.exercise.checks.length ? runChecks(this.exercise.checks, this.context()) : [];
  }

  get solved(): boolean {
    const results = this.check();
    return this.exercise.checks.length > 0 && results.every(r => r.ok);
  }
}
