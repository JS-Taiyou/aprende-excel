/**
 * Validadores con nombre para comprobaciones que no caben en los tipos genéricos
 * (`{ "type": "validator", "detail": { "name": "…" } }`).
 * Cada uno recibe el contexto del reto y sus parámetros, y devuelve true, false o
 * un texto en español explicando el fallo.
 */
import { getCell } from '../model/sheet';
import { parseRange } from '../model/refs';
import type { Action } from '../model/types';
import type { CheckContext } from './checks';

export type Validator = (ctx: CheckContext, params: unknown) => boolean | string;

function paramsOf(params: unknown): Record<string, unknown> {
  return (params ?? {}) as Record<string, unknown>;
}

export const validators: Record<string, Validator> = {
  /** Ninguna acción de ordenación pudo desalinear la tabla: si ordenó, abarcó `range` completo. */
  ordenCompleta: (ctx, params) => {
    const { range } = paramsOf(params);
    const target = typeof range === 'string' ? parseRange(range, 255) : null;
    if (!target) return 'Parámetro «range» no válido en el validador ordenCompleta.';
    const partial = ctx.actions.find((action): action is Extract<Action, { type: 'sort' }> => {
      if (action.type !== 'sort') return false;
      const sorted = parseRange(action.range, 255);
      return !!sorted && !coversRange(sorted, target);
    });
    return partial ? `Ordenaste solo ${partial.range}. Selecciona toda la tabla (${String(range).toUpperCase()}) antes de ordenar.` : true;
  },

  /** Todas las celdas de un rango tienen el mismo relleno (o el indicado). */
  sinDuplicados: (ctx, params) => {
    const { range } = paramsOf(params);
    const target = typeof range === 'string' ? parseRange(range, 255) : null;
    if (!target) return 'Parámetro «range» no válido en el validador sinDuplicados.';
    const sheet = ctx.book.sheets[ctx.book.active] ?? ctx.book.sheets[0];
    const seen = new Set<string>();
    for (let row = target.r1; row <= target.r2; row++) {
      for (let col = target.c1; col <= target.c2; col++) {
        const cell = getCell(sheet, row, col);
        if (!cell || cell.input === '') continue;
        const key = JSON.stringify([cell.input, cell.value]);
        if (seen.has(key)) return `Sigue habiendo valores repetidos en ${String(range).toUpperCase()}.`;
        seen.add(key);
      }
    }
    return true;
  },
};

function coversRange(outer: { r1: number; c1: number; r2: number; c2: number }, inner: { r1: number; c1: number; r2: number; c2: number }): boolean {
  return outer.r1 <= inner.r1 && outer.c1 <= inner.c1 && outer.r2 >= inner.r2 && outer.c2 >= inner.c2;
}
