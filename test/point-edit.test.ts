import { describe, expect, it } from 'vitest';
import { applyPointReference } from '../src/components/excel/point-edit';

describe('applyPointReference', () => {
  it('reemplaza la celda anterior cuando no se ha escrito texto', () => {
    // '=' -> click D2 -> click E2 debe dar '=E2'
    const first = applyPointReference('=', 1, 'D2', null);
    expect(first.draft).toBe('=D2');
    expect(first.caret).toBe(3);

    const second = applyPointReference(first.draft, first.caret, 'E2', first.last);
    expect(second.draft).toBe('=E2');
    expect(second.caret).toBe(3);
  });

  it('reemplaza el rango anterior cuando no se ha escrito texto', () => {
    // '=' -> click D2 -> arrastrar D2:D5 -> click E2 debe dar '=E2'
    const first = applyPointReference('=', 1, 'D2', null);
    const dragged = applyPointReference(first.draft, first.caret, 'D2:D5', first.last);
    expect(dragged.draft).toBe('=D2:D5');
    expect(dragged.caret).toBe(6);

    const second = applyPointReference(dragged.draft, dragged.caret, 'E2', dragged.last);
    expect(second.draft).toBe('=E2');
    expect(second.caret).toBe(3);
  });

  it('inserta después de escribir un operador', () => {
    // '=' -> click D2 -> '+' -> click E2 debe dar '=D2+E2'
    const first = applyPointReference('=', 1, 'D2', null);
    const afterOperator = applyPointReference('=D2+', 4, 'E2', first.last);
    expect(afterOperator.draft).toBe('=D2+E2');
    expect(afterOperator.caret).toBe(6);
  });

  it('inserta después de escribir otro texto', () => {
    // '=SUM(' -> click D2 -> ')' -> click E2 debe dar '=SUM(D2)E2'
    const first = applyPointReference('=SUM(', 5, 'D2', null);
    const afterText = applyPointReference('=SUM(D2)', 8, 'E2', first.last);
    expect(afterText.draft).toBe('=SUM(D2)E2');
    expect(afterText.caret).toBe(10);
  });

  it('inserta normalmente cuando se mueve el cursor tras la última selección', () => {
    const first = applyPointReference('=', 1, 'D2', null);
    const movedCaret = applyPointReference('=D2', 1, 'E2', first.last);
    expect(movedCaret.draft).toBe('=E2D2');
    expect(movedCaret.caret).toBe(3);
  });

  it('reemplaza rangos arrastrados sucesivamente', () => {
    const first = applyPointReference('=', 1, 'D2', null);
    const r1 = applyPointReference(first.draft, first.caret, 'D2:D5', first.last);
    const r2 = applyPointReference(r1.draft, r1.caret, 'D2:D8', r1.last);
    expect(r2.draft).toBe('=D2:D8');
    expect(r2.caret).toBe(6);
  });
});
