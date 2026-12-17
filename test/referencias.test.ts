import { describe, expect, it } from 'vitest';
import { findFormulaRefs, splitByRefs, REF_COLORS } from '../src/components/excel/ref-highlights';
import type { FormulaRef } from '../src/components/excel/ref-highlights';

const RC = REF_COLORS;

function ranges(refs: FormulaRef[]) {
  return refs.map(r => ({
    start: r.start,
    end: r.end,
    text: r.text,
    range: r.range,
    color: r.color,
  }));
}

describe('findFormulaRefs / splitByRefs', () => {
  it('detecta referencias simples en =SUMA(A1:B3;C5)', () => {
    const refs = findFormulaRefs('=SUMA(A1:B3;C5)', 'Hoja1', 100);
    expect(ranges(refs)).toEqual([
      { start: 6, end: 11, text: 'A1:B3', range: { r1: 1, c1: 1, r2: 3, c2: 2 }, color: RC[0] },
      { start: 12, end: 14, text: 'C5', range: { r1: 5, c1: 3, r2: 5, c2: 3 }, color: RC[1] },
    ]);
    expect(splitByRefs('=SUMA(A1:B3;C5)', refs)).toEqual([
      { text: '=SUMA(', color: null },
      { text: 'A1:B3', color: RC[0] },
      { text: ';', color: null },
      { text: 'C5', color: RC[1] },
      { text: ')', color: null },
    ]);
  });

  it('repite el mismo color para la misma referencia', () => {
    const refs = findFormulaRefs('=A1+A1', 'Hoja1', 100);
    expect(refs).toHaveLength(2);
    expect(refs[0].color).toBe(refs[1].color);
    expect(refs[0].color).toBe(RC[0]);
    expect(splitByRefs('=A1+A1', refs)).toEqual([
      { text: '=', color: null },
      { text: 'A1', color: RC[0] },
      { text: '+', color: null },
      { text: 'A1', color: RC[0] },
    ]);
  });

  it('usa colores distintos para referencias distintas', () => {
    const refs = findFormulaRefs('=A1+B2', 'Hoja1', 100);
    expect(refs).toHaveLength(2);
    expect(refs[0].color).not.toBe(refs[1].color);
    expect(refs[0].color).toBe(RC[0]);
    expect(refs[1].color).toBe(RC[1]);
  });

  it('acepta referencias absolutas $A$1:$B$2', () => {
    const refs = findFormulaRefs('=$A$1:$B$2', 'Hoja1', 100);
    expect(ranges(refs)).toEqual([
      { start: 1, end: 10, text: '$A$1:$B$2', range: { r1: 1, c1: 1, r2: 2, c2: 2 }, color: RC[0] },
    ]);
  });

  it('ignora texto entre comillas dobles', () => {
    const refs = findFormulaRefs('="A1"+B2', 'Hoja1', 100);
    expect(refs).toHaveLength(1);
    expect(refs[0].text).toBe('B2');
    expect(splitByRefs('="A1"+B2', refs)).toEqual([
      { text: '="A1"+', color: null },
      { text: 'B2', color: RC[0] },
    ]);
  });

  it('no confunde nombres de función LOG10 ni ATAN2 con referencias', () => {
    const refs10 = findFormulaRefs('=LOG10(A1)', 'Hoja1', 100);
    expect(refs10.map(r => r.text)).toEqual(['A1']);

    const refs2 = findFormulaRefs('=ATAN2(A1,B1)', 'Hoja1', 100);
    expect(refs2.map(r => r.text)).toEqual(['A1', 'B1']);
  });

  it('ignora números en notación científica como 1.5E2', () => {
    const refs = findFormulaRefs('=1.5E2+A1', 'Hoja1', 100);
    expect(refs).toHaveLength(1);
    expect(refs[0].text).toBe('A1');
  });

  it('referencia a otra hoja tiene range null pero conserva color', () => {
    const refs = findFormulaRefs('=Hoja2!A1', 'Inventario', 100);
    expect(refs).toHaveLength(1);
    expect(refs[0].text).toBe('A1');
    expect(refs[0].range).toBeNull();
    expect(refs[0].color).toBe(RC[0]);
  });

  it('referencia con nombre de la hoja activa conserva su rango', () => {
    const refs = findFormulaRefs('=Inventario!A1', 'Inventario', 100);
    expect(refs).toHaveLength(1);
    expect(refs[0].text).toBe('A1');
    expect(refs[0].range).toEqual({ r1: 1, c1: 1, r2: 1, c2: 1 });
    expect(refs[0].color).toBe(RC[0]);
  });
});
