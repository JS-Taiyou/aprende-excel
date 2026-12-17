/**
 * Explicador de fórmulas: la frase respeta el orden de operaciones, las partes se
 * cortan por el operador de menor jerarquía y los pasos siguen el cálculo de Excel.
 */
import { describe, expect, it } from 'vitest';
import { explainFormula } from '../src/engine/explain';
import { profileFor } from '../src/engine/profile';
import { createBook } from '../src/engine/model/sheet';
import type { Sheet } from '../src/engine/model/types';

/** Hoja mínima para la fórmula de ejemplo: números en A, un valor en B5 y un rango en C10:C15. */
function hojaDemo(): Sheet {
  const book = createBook([
    {
      name: 'Hoja1',
      rows: [['Ventas'], [120], [340], [85], [410, 25], [230], [95], [180], [], [null, null, 12], [null, null, 18], [null, null, 30], [null, null, 9], [null, null, 22], [null, null, 15]],
    },
  ]);
  return book.sheets[0];
}

describe('explicador de fórmulas', () => {
  it('cuenta en palabras el ejemplo, con el orden de operaciones y las tres partes', () => {
    const e = explainFormula('=SUM(A:A)/7-B5+SUM(C10:C15)', { profile: profileFor('es'), sheet: hojaDemo(), at: { row: 5, col: 5 } });
    expect(e.ok).toBe(true);
    expect(e.sentence).toBe('La suma de toda la columna A dividida entre 7, menos el valor de la celda B5, más la suma del rango C10 a C15.');
    expect(e.parts.map(p => p.text)).toEqual(['SUM(A:A)/7', 'B5', 'SUM(C10:C15)']);
    expect(e.parts.map(p => p.description)).toEqual(['La suma de toda la columna A dividida entre 7', 'El valor de la celda B5', 'La suma del rango C10 a C15']);
    expect(e.refs.map(r => [r.formula, r.label, r.color])).toEqual([
      ['A:A', 'columna A', 0],
      ['B5', 'B5', 1],
      ['C10:C15', 'C10 a C15', 2],
    ]);
    // 1,460 / 7 = 208.571…; menos 25 = 183.571…; más 106 = 289.571…
    expect(e.result?.display).toBe('289.57142857');
    expect(e.result?.error).toBe(false);
    expect(e.steps.map(s => s.expr)).toEqual(['SUM(A:A)', 'SUM(A:A)/7', 'SUM(A:A)/7-B5', 'SUM(C10:C15)', 'SUM(A:A)/7-B5+SUM(C10:C15)']);
    expect(e.steps.map(s => s.value ?? '')[0]).toBe('1460');
    // Cada paso muestra la operación tal como se escribe: los paréntesis conservan su valor.
    expect(e.steps.map(s => s.value)).toEqual(['1460', '208.57142857', '183.57142857', '106', '289.57142857']);
    // Cada función tiene su color: el nombre y sus paréntesis en la fórmula, su trozo en la frase y su paso.
    expect(e.calls.map(c => [c.name, c.color])).toEqual([['SUM', 0], ['SUM', 1]]);
    // Cada trozo sabe a qué función (subrayado) y a qué referencia (color de texto) pertenece.
    expect(e.spans).toEqual([
      { text: 'La suma de toda la ', call: 0, ref: -1 },
      { text: 'columna A', call: 0, ref: 0 },
      { text: ' dividida entre 7, menos el valor de la celda ', call: -1, ref: -1 },
      { text: 'B5', call: -1, ref: 1 },
      { text: ', más ', call: -1, ref: -1 },
      { text: 'la suma del rango ', call: 1, ref: -1 },
      { text: 'C10 a C15', call: 1, ref: 2 },
      { text: '.', call: -1, ref: -1 },
    ]);
    expect(e.spans.map(span => span.text).join('')).toBe(e.sentence);
    expect(e.steps.map(step => step.call)).toEqual([0, undefined, undefined, 1, undefined]);
    // Cada token de referencia lleva el color de su referencia y la parte a la que pertenece.
    const a = e.tokens.find(t => t.text === 'A:A');
    const b5 = e.tokens.find(t => t.text === 'B5');
    expect([a?.kind, a?.color, a?.part]).toEqual(['reference', 0, 0]);
    expect([b5?.kind, b5?.color, b5?.part]).toEqual(['reference', 1, 1]);
    const sums = e.tokens.filter(t => t.text === 'SUM');
    expect(sums.map(t => [t.kind, t.call])).toEqual([['function', 0], ['function', 1]]);
    // Los paréntesis de cada llamada comparten el color de su función.
    expect(e.tokens.filter(t => t.kind === 'paren').map(t => t.call)).toEqual([0, 0, 1, 1]);
    expect(e.notes.some(n => n.includes('columna entera'))).toBe(true);
  });

  it('deja claro que multiplica antes de sumar', () => {
    const e = explainFormula('=A1+B1*2');
    expect(e.sentence).toBe('El valor de la celda A1 más (el valor de la celda B1 por 2).');
    expect(e.parts.map(p => p.text)).toEqual(['A1', 'B1*2']);
    expect(e.notes.some(n => n.includes('multiplica y divide antes de sumar'))).toBe(true);
  });

  it('muestra los paréntesis que el alumno escribió', () => {
    const e = explainFormula('=(A1+B1)*2');
    expect(e.sentence).toBe('(El valor de la celda A1 más el valor de la celda B1) por 2.');
    expect(e.parts.map(p => p.text)).toEqual(['(A1+B1)', '2']);
    // Sin los paréntesis del paso final, el valor cambiaría.
    expect(e.steps.map(s => s.expr)).toEqual(['A1+B1', '(A1+B1)*2']);
    const conDatos = explainFormula('=(A1+B1)*2', { sheet: createBook([{ name: 'Hoja1', rows: [[3, 4]] }]).sheets[0] });
    expect(conDatos.steps.map(s => s.value)).toEqual(['7', '14']);
  });

  it('redacta bien los signos y las mayúsculas', () => {
    expect(explainFormula('=-(A1+B1)').sentence).toBe('El opuesto de (el valor de la celda A1 más el valor de la celda B1).');
    expect(explainFormula('=SI(A1>5;SUMA(B1:B3)*2;0)').sentence.startsWith('(La suma del rango B1 a B3 por 2) si se cumple')).toBe(true);
    // Lo acumulado parte del paso anterior: A1/7 y después A1/7/2, nunca A1/2.
    const cadena = explainFormula('=A1/7/2');
    expect(cadena.steps.map(s => s.expr)).toEqual(['A1/7', 'A1/7/2']);
    expect(cadena.steps[1]?.action).toBe('Divide el resultado anterior entre 2');
    expect(cadena.sentence).toBe('El valor de la celda A1 dividido entre 7 y dividido entre 2.');
    expect(explainFormula('=A1+B1-C1').sentence).toBe('El valor de la celda A1 más el valor de la celda B1 menos el valor de la celda C1.');
  });

  it('lee las condiciones como condiciones y enlaza bien las preposiciones', () => {
    expect(explainFormula('=SI(ESERROR(A1);0;A1)').sentence).toBe('El número 0 si el valor de la celda A1 da un error; si no, el valor de la celda A1.');
    expect(explainFormula('=SI(Y(A1>0;B1<5);"ok";"no")').sentence).toBe('El texto «ok» si se cumplen a la vez: el valor de la celda A1 es mayor que 0 y el valor de la celda B1 es menor que 5; si no, el texto «no».');
    expect(explainFormula('=Y(A1>0;B1<5)').sentence).toBe('VERDADERO solo si se cumplen todas las condiciones: el valor de la celda A1 es mayor que 0 y el valor de la celda B1 es menor que 5.');
    expect(explainFormula('=SI(A2="Ana";1;0)').sentence).toBe('El número 1 si se cumple que el valor de la celda A2 es igual al texto «Ana»; si no, el número 0.');
    expect(explainFormula('=NO(A1>0)').sentence).toBe('Lo contrario de (el valor de la celda A1 es mayor que 0).');
    expect(explainFormula('=INDICE(B2:B8;COINCIDIR(410;A2:A8;0))').sentence).toBe('Lo que hay en el rango B2 a B8, en la fila número la posición del número 410 en el rango A2 a A8.');
    expect(explainFormula('=SUMAR.SI(A2:A8;">200";B2:B8)').sentence).toBe('La suma del rango B2 a B8 donde el rango A2 a A8 cumple la condición «>200».');
    expect(explainFormula('=ELEGIR(2;"a";"b";"c")').sentence).toBe('El 2-ésimo de esta lista: «a», «b» y «c».');
    expect(explainFormula('=DESREF(A1;1;1;3;2)').sentence).toBe('El rango que está a 1 fila y 1 columna del valor de la celda A1, de 3 filas por 2 columnas.');
    // Un error de sintaxis no rompe nada y explica dónde está.
    expect(explainFormula('=SUMA(A:A;').error).toMatch(/Falta/);
  });

  it('explica las funciones con sus argumentos', () => {
    expect(explainFormula('=SI(C2>=70;"Aprobado";"Reprobado")').sentence).toBe('El texto «Aprobado» si se cumple que el valor de la celda C2 es mayor o igual que 70; si no, el texto «Reprobado».');
    expect(explainFormula('=BUSCARV(A2;E2:F6;2;FALSO)').sentence).toBe('BUSCARV: busca el valor de la celda A2 en la primera columna del rango E2 a F6 y devuelve lo que hay en la columna número 2 (coincidencia exacta).');
    expect(explainFormula('=REDONDEAR(B2/3;2)').sentence).toBe('(El valor de la celda B2 dividido entre 3) redondeado a 2 decimales.');
    expect(explainFormula('=PROMEDIO(B2:B13)*1.16').sentence).toBe('El promedio del rango B2 a B13 por 1.16.');
    expect(explainFormula('=PAGO(0.05;12;1000)').sentence).toBe('El pago periódico de un préstamo con tasa 0.05, 12 pagos y monto 1000.');
  });

  it('rechaza lo que no es una fórmula válida y avisa de nombres desconocidos', () => {
    expect(explainFormula('').ok).toBe(false);
    const broken = explainFormula('=SUM(A1;');
    expect(broken.ok).toBe(false);
    expect(broken.error).toMatch(/Falta/);
    expect(explainFormula('=FOO(1)+2').notes.some(n => n.includes('#¿NOMBRE?'))).toBe(true);
  });

  it('avisa si la función está escrita en el otro idioma o falta el «=»', () => {
    const en = explainFormula('=SUM(A1:A3)', { profile: profileFor('es') });
    expect(en.notes.some(n => n.includes('usa «SUMA»'))).toBe(true);
    expect(explainFormula('=SUMA(A1:A3)', { profile: profileFor('en') }).notes.some(n => n.includes('usa «SUM»'))).toBe(true);
    expect(explainFormula('A1+1', { profile: profileFor('es') }).notes.some(n => n.includes('No empieza con «=»'))).toBe(true);
    // Los nombres de función siguen el idioma del Excel del alumno.
    expect(explainFormula('=VLOOKUP(A2;E2:F6;2;FALSO)', { profile: profileFor('en') }).sentence.startsWith('VLOOKUP:')).toBe(true);
  });

  it('detecta la referencia circular si la fórmula va en la columna que suma', () => {
    const e = explainFormula('=SUM(A:A)', { profile: profileFor('es'), at: { row: 3, col: 1 } });
    expect(e.notes.some(n => n.includes('A3') && n.includes('referencia circular'))).toBe(true);
  });
});
