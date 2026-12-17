/**
 * Lógica pura para insertar referencias en modo punto del editor de fórmulas.
 *
 * Regla: después de seleccionar una celda o rango en modo punto, la siguiente
 * selección de celda/rango SIN escribir texto debe reemplazar la referencia
 * anterior. Si se ha escrito cualquier texto (operador u otro), la siguiente
 * selección se inserta normalmente en la posición del cursor.
 */

/** Estado de la última inserción realizada en modo punto. */
export interface PointInsertion {
  /** Borrador completo tal como quedó tras la inserción. */
  draft: string;
  /** Inicio de la referencia insertada dentro del borrador. */
  from: number;
  /** Fin de la referencia insertada dentro del borrador (posición del cursor). */
  to: number;
  /** Texto de la referencia insertada (celda o rango). */
  ref: string;
}

/** Resultado de aplicar una referencia en modo punto. */
export interface PointEditResult {
  /** Borrador resultante. */
  draft: string;
  /** Nueva posición del cursor. */
  caret: number;
  /** Estado actualizado de la última inserción. */
  last: PointInsertion;
}

/**
 * Inserta o reemplaza una referencia en modo punto.
 *
 * - Si `last` existe y el borrador/cursor coinciden exactamente con el estado
 *   dejado por la última inserción, se reemplaza la referencia anterior.
 * - En cualquier otro caso se inserta en la posición actual del cursor.
 */
export function applyPointReference(
  draft: string,
  caret: number,
  ref: string,
  last: PointInsertion | null
): PointEditResult {
  if (last && last.draft === draft && last.to === caret) {
    const newDraft = draft.slice(0, last.from) + ref + draft.slice(last.to);
    const newCaret = last.from + ref.length;
    const next: PointInsertion = { draft: newDraft, from: last.from, to: newCaret, ref };
    return { draft: newDraft, caret: newCaret, last: next };
  }
  const newDraft = draft.slice(0, caret) + ref + draft.slice(caret);
  const newCaret = caret + ref.length;
  const next: PointInsertion = { draft: newDraft, from: caret, to: newCaret, ref };
  return { draft: newDraft, caret: newCaret, last: next };
}
