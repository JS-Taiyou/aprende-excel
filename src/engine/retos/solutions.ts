/**
 * Reproduce la `solution` de una lección sobre una sesión: lo usan los tests
 * (cada reto debe poder resolverse) y el botón «Aplicar solución» de la interfaz.
 */
import { lettersToCol, parseRange, rangesEqual, type RangeRef } from '../model/refs';
import { runMacroSync } from '../vba';
import { copyCells } from '../model/ops';
import type { SolutionOp } from '../../../shared/lesson';
import type { ExerciseSession } from './session';
import type { CellFormat } from '../model/types';

function rangeOf(text: string): RangeRef | null {
  return parseRange(text, 9999);
}

function activateSheet(session: ExerciseSession, name: string): void {
  const index = session.book.sheets.findIndex(sheet => sheet.name.toLowerCase() === name.toLowerCase());
  if (index < 0) throw new Error(`La solución usa la hoja «${name}» y no existe en el reto.`);
  session.book.active = index;
}

function runMacro(session: ExerciseSession, name?: string): void {
  const code = session.vbaCode || session.exercise.vba?.initialCode || '';
  session.checkpoint();
  const result = runMacroSync(session.book, code, name ?? session.exercise.vba?.entryPoint ?? '');
  session.refresh();
  if (!result.ok) throw new Error(`La solución ejecutó la macro con error: ${result.error}${result.line ? ` (línea ${result.line})` : ''}`);
}

/** Aplica las operaciones de la solución, en orden. */
export function applySolution(session: ExerciseSession, ops: SolutionOp[]): void {
  for (const op of ops) {
    if ('sheet' in op && op.sheet !== undefined) activateSheet(session, op.sheet);
    switch (op.op) {
      case 'select': {
        const range = rangeOf(op.range);
        if (range) session.select(range, { row: range.r1, col: range.c1 });
        break;
      }
      case 'write':
        session.write(op.cell, String(op.value));
        break;
      case 'copy': {
        const from = rangeOf(op.from);
        if (!from) throw new Error(`La solución copia el rango «${op.from}» y no es válido.`);
        session.commit(book => copyCells(book, { sheet: book.active, range: from }, { sheet: book.active, address: op.to }, op.cut ?? false));
        break;
      }
      case 'fill': {
        const from = rangeOf(op.from);
        const to = rangeOf(op.to);
        if (from && to) session.fill(from, to);
        break;
      }
      case 'format': {
        const range = rangeOf(op.range);
        if (range) session.format(range, Object.fromEntries(Object.entries({ number: op.format, bold: op.bold, italic: op.italic, fill: op.fill, color: op.color, align: op.align }).filter(([, value]) => value !== undefined)) as Partial<CellFormat>);
        break;
      }
      case 'sort': {
        const range = rangeOf(op.range);
        if (range) session.sort(range, { headers: op.headers, orientation: op.orientation ?? 'topToBottom', levels: op.levels });
        break;
      }
      case 'clear': {
        const range = rangeOf(op.range);
        if (range) session.clear(range, op.what ?? 'contents');
        break;
      }
      case 'chart': {
        const range = rangeOf(op.range);
        if (!range) throw new Error(`La solución usa el rango «${op.range}» y no es válido.`);
        const anchor = op.anchor ? rangeOf(op.anchor) : null;
        session.addChart({ type: op.type, range, seriesInRows: op.seriesInRows ?? false, hasHeaders: op.hasHeaders ?? true, title: op.title }, anchor ? { row: anchor.r1, col: anchor.c1 } : undefined);
        break;
      }
      case 'filter': {
        const range = rangeOf(op.range);
        if (!range) throw new Error(`La solución usa el rango «${op.range}» y no es válido.`);
        if (op.clear) {
          if (op.column) session.setColumnFilter(lettersToCol(op.column), null);
          else session.clearFilters();
          break;
        }
        const sheet = session.book.sheets[session.book.active];
        if (!sheet.autoFilter || !rangesEqual(sheet.autoFilter.range, range)) session.setAutoFilter(range);
        if (op.column) session.setColumnFilter(lettersToCol(op.column), { conditions: op.conditions ?? [], conjunction: op.conjunction ?? 'and', values: op.values });
        break;
      }
      case 'removeDuplicates': {
        const range = rangeOf(op.range);
        if (range) session.removeDuplicates(range, op.headers, op.columns?.map(lettersToCol));
        break;
      }
      case 'vba':
        session.setVbaCode(op.code);
        break;
      case 'runMacro':
        runMacro(session, op.name);
        break;
    }
  }
}
