import { describe, expect, it } from 'vitest';
import { makeEvalEnv, recalcBook } from '../src/engine/evaluator/evaluator';
import { canonicalName, functionCatalog, invokeFunction, resolveFunction } from '../src/engine/evaluator/functions';
import { matrix, type CellValue } from '../src/engine/model/types';
import { normalizeFormula, shiftFormula, validateFormula } from '../src/engine/evaluator/parser';
import { writeCell } from '../src/engine/model/ops';
import { AHORA, errCode, f, libro, v } from './ayudas';

describe('analizador de fórmulas', () => {
  it('acepta ; y , como separadores y nombres en español o inglés', () => {
    expect(validateFormula('=SUMA(A1;A2)')).toBeNull();
    expect(validateFormula('=sum(a1,a2)')).toBeNull();
    expect(validateFormula('=BUSCARV(A2;$E$2:$F$6;2;0)')).toBeNull();
    expect(validateFormula('=CONTAR.SI.CONJUNTO(A1:A9;">2";B1:B9;"x")')).toBeNull();
    expect(validateFormula('="texto con ""comillas"" "&A1')).toBeNull();
  });

  it('rechaza fórmulas mal formadas con un mensaje en español', () => {
    expect(validateFormula('=SUMA(A1;')).toMatch(/Falta/);
    expect(validateFormula('=A1 *')).toBeTruthy();
    expect(validateFormula('=A1 B2')).toBeTruthy();
    expect(validateFormula('')).toBeTruthy();
    expect(validateFormula('=A1 => B1')).toBeTruthy();
  });

  it('desplaza referencias relativas y respeta las absolutas al copiar', () => {
    expect(shiftFormula('=B2*$C$1+$B2:C3', 2, 1)).toBe('=C4*$C$1+$B4:D5');
    expect(shiftFormula('=SUMA(A1:A3)', 3, 0)).toBe('=SUMA(A4:A6)');
    expect(shiftFormula('=A1', -1, 0)).toBe('=#¡REF!');
    expect(shiftFormula('="A1"&B1', 1, 1)).toBe('="A1"&C2');
  });

  it('normaliza fórmulas para compararlas', () => {
    expect(normalizeFormula('=vlookup(A2, $e$2:$f$6, 2, 0)', canonicalName)).toBe(normalizeFormula('=BUSCARV(A2;$E$2:$F$6;2;0)', canonicalName));
    expect(normalizeFormula('= si ( A1 > 2 ; "sí" ; "no" )', canonicalName)).toBe('=IF(A1>2;"sí";"no")');
  });

  it('no confunde nombres de función con referencias', () => {
    expect(resolveFunction('LOG10')).toBeNull();
    expect(resolveFunction('BUSCARX')?.id).toBe('XLOOKUP');
    expect(resolveFunction('sumar.si.conjunto')?.id).toBe('SUMIFS');
    expect(functionCatalog().length).toBeGreaterThanOrEqual(100);
  });
});

describe('evaluador', () => {
  it('suma un rango ignorando texto y vacíos', () => {
    const b = libro([[1, 2], [3, 'x'], [null, 5]]);
    expect(f(b, 'D1', '=SUMA(A1:B3)')).toBe(11);
    expect(f(b, 'D2', '=PROMEDIO(A1:B3)')).toBeCloseTo(2.75);
    expect(f(b, 'D3', '=MAX(A1:B3)')).toBe(5);
    expect(f(b, 'D4', '=MIN(A1:B3)')).toBe(1);
    expect(f(b, 'D5', '=CONTAR(A1:B3)')).toBe(4);
    expect(f(b, 'D6', '=CONTARA(A1:B3)')).toBe(5);
    expect(f(b, 'D7', '=PROMEDIO(J9:J12)')).toMatchObject({ code: '#¡DIV/0!' });
  });

  it('respeta la precedencia de Excel', () => {
    const b = libro([]);
    expect(f(b, 'A1', '=2+3*4')).toBe(14);
    expect(f(b, 'A2', '=(2+3)*4')).toBe(20);
    expect(f(b, 'A3', '=-2^2')).toBe(4);
    expect(f(b, 'A4', '=2^3^2')).toBe(64);
    expect(f(b, 'A5', '=50%+0.25')).toBe(0.75);
    expect(f(b, 'A6', '="Total: "&2*3')).toBe('Total: 6');
    expect(f(b, 'A7', '=1/0')).toMatchObject({ code: '#¡DIV/0!' });
    expect(f(b, 'A8', '="a"+1')).toMatchObject({ code: '#¡VALOR!' });
    expect(f(b, 'A9', '="3"+1')).toBe(4);
    expect(f(b, 'A10', '=FUNCIONRARA(1)')).toMatchObject({ code: '#¿NOMBRE?' });
    expect(f(b, 'A11', '=#N/D')).toMatchObject({ code: '#N/D' });
    expect(f(b, 'A12', '=#¡DIV/0!')).toMatchObject({ code: '#¡DIV/0!' });
    expect(f(b, 'A13', '=SI.ERROR(#N/D*2;"capturado")')).toBe('capturado');
  });

  it('compara con celdas vacías y entre tipos como Excel', () => {
    const b = libro([['texto', null]]);
    expect(f(b, 'C1', '=B1=0')).toBe(true);
    expect(f(b, 'C2', '=B1=""')).toBe(true);
    expect(f(b, 'C3', '=A1="TEXTO"')).toBe(true);
    expect(f(b, 'C4', '=A1>5')).toBe(true);
    expect(f(b, 'C5', '=VERDADERO>A1')).toBe(true);
  });

  it('evalúa SI con sus variantes', () => {
    const b = libro([[5, 12]]);
    expect(f(b, 'C1', '=SI(A1>3;"alto";"bajo")')).toBe('alto');
    expect(f(b, 'C2', '=SI(A1>10;"alto";"bajo")')).toBe('bajo');
    expect(f(b, 'C3', '=SI(A1>10;"alto")')).toBe(false);
    expect(f(b, 'C4', '=SI.CONJUNTO(A1>10;"a";B1>10;"b";VERDADERO;"c")')).toBe('b');
    expect(f(b, 'C5', '=SI.CONJUNTO(A1>10;"a";B1>100;"b")')).toMatchObject({ code: '#N/D' });
    expect(f(b, 'C6', '=Y(A1>1;B1>10)')).toBe(true);
    expect(f(b, 'C7', '=O(A1>10;B1>100)')).toBe(false);
    expect(f(b, 'C8', '=NO(A1>10)')).toBe(true);
    expect(f(b, 'C9', '=IF(A1>3,"y","n")')).toBe('y');
  });

  it('evalúa criterios de CONTAR.SI, SUMAR.SI y sus versiones CONJUNTO', () => {
    const b = libro([
      ['Ana', 'garcía', 100],
      ['Luis', 'pérez', 250],
      ['Andrea', 'garcía', 300],
      ['Ana', 'García', 50],
      [null, null, null],
    ]);
    expect(f(b, 'E1', '=CONTAR.SI(A1:A5;"ana")')).toBe(2);
    expect(f(b, 'E2', '=CONTAR.SI(B1:B5;"gar*")')).toBe(3);
    expect(f(b, 'E3', '=CONTAR.SI(C1:C5;">100")')).toBe(2);
    expect(f(b, 'E4', '=CONTAR.SI(A1:A5;"<>Ana")')).toBe(2);
    expect(f(b, 'E5', '=CONTAR.SI(A1:A5;"<>")')).toBe(4);
    expect(f(b, 'E6', '=CONTAR.BLANCO(A1:A5)')).toBe(1);
    expect(f(b, 'E7', '=SUMAR.SI(B1:B5;"garcía";C1:C5)')).toBe(450);
    expect(f(b, 'E8', '=SUMAR.SI(C1:C5;">=100")')).toBe(650);
    expect(f(b, 'E9', '=SUMAR.SI.CONJUNTO(C1:C5;A1:A5;"ana";C1:C5;">60")')).toBe(100);
    expect(f(b, 'E10', '=CONTAR.SI.CONJUNTO(B1:B5;"garcía";C1:C5;">100")')).toBe(1);
    expect(f(b, 'E11', '=PROMEDIO.SI(B1:B5;"pérez";C1:C5)')).toBe(250);
    expect(f(b, 'E12', '=MAX.SI.CONJUNTO(C1:C5;B1:B5;"garcía")')).toBe(300);
    expect(f(b, 'E13', '=SUMIFS(C1:C5,B1:B5,"g*")')).toBe(450);
  });

  it('BUSCARV exacta y aproximada', () => {
    const b = libro([
      ['CLI-104', null, null, null, 'CLI-101', 'Laura'],
      ['CLI-101', null, null, null, 'CLI-102', 'Diego'],
      ['CLI-103', null, null, null, 'CLI-103', 'Ana'],
      ['CLI-999', null, null, null, 'CLI-104', 'Carlos'],
      [1, null, null, null, 0, 'cero'],
      [45, null, null, null, 40, 'cuarenta'],
      [null, null, null, null, 100, 'cien'],
    ]);
    expect(f(b, 'B1', '=BUSCARV(A1;$E$1:$F$5;2;0)')).toBe('Carlos');
    expect(f(b, 'B2', '=VLOOKUP(A2,E1:F5,2,FALSE)')).toBe('Laura');
    expect(errCode(f(b, 'B4', '=BUSCARV(A4;$E$1:$F$5;2;0)'))).toBe('#N/D');
    expect(errCode(f(b, 'B5', '=BUSCARV(A5;$E$1:$F$5;3;0)'))).toBe('#¡REF!');
    expect(f(b, 'C5', '=BUSCARV(A5;$E$5:$F$7;2)')).toBe('cero');
    expect(f(b, 'C6', '=BUSCARV(A6;$E$5:$F$7;2)')).toBe('cuarenta');
  });

  it('BUSCARX, INDICE y COINCIDIR', () => {
    const b = libro([
      ['Laura', 101, 'CDMX'],
      ['Diego', 102, 'Guadalajara'],
      ['Ana', 103, 'Monterrey'],
    ]);
    expect(f(b, 'E1', '=BUSCARX(102;B1:B3;A1:A3)')).toBe('Diego');
    expect(f(b, 'E2', '=BUSCARX(999;B1:B3;A1:A3;"sin dato")')).toBe('sin dato');
    expect(errCode(f(b, 'E3', '=XLOOKUP(999,B1:B3,A1:A3)'))).toBe('#N/D');
    expect(f(b, 'E4', '=COINCIDIR("ana";A1:A3;0)')).toBe(3);
    expect(f(b, 'E5', '=INDICE(C1:C3;2)')).toBe('Guadalajara');
    expect(f(b, 'E6', '=INDICE(A1:C3;3;2)')).toBe(103);
    expect(f(b, 'E7', '=INDICE(A1:C3;COINCIDIR("Diego";A1:A3;0);3)')).toBe('Guadalajara');
    expect(f(b, 'E8', '=ELEGIR(2;"a";"b";"c")')).toBe('b');
    expect(f(b, 'E9', '=FILA(C7)')).toBe(7);
    expect(f(b, 'E10', '=COLUMNA(C7)')).toBe(3);
    expect(f(b, 'E11', '=FILAS(A1:C3)')).toBe(3);
    expect(f(b, 'E12', '=COLUMNAS(A1:C3)')).toBe(3);
  });

  it('DESREF e INDIRECTO', () => {
    const b = libro([[1, 2, 3], [4, 5, 6], [7, 8, 9]]);
    expect(f(b, 'E1', '=SUMA(DESREF(A1;1;1;2;2))')).toBe(28);
    expect(f(b, 'E2', '=INDIRECTO("B"&2)')).toBe(5);
    expect(f(b, 'E3', '=SUMA(INDIRECTO("A1:C1"))')).toBe(6);
    expect(errCode(f(b, 'E4', '=INDIRECTO("X")'))).toBe('#¡REF!');
  });

  it('funciones de texto', () => {
    const b = libro([['  García   López, Ana  ']]);
    expect(f(b, 'C1', '=ESPACIOS(A1)')).toBe('García López, Ana');
    expect(f(b, 'C2', '=LARGO(ESPACIOS(A1))')).toBe(17);
    expect(f(b, 'C3', '=IZQUIERDA("Aprobar";4)')).toBe('Apro');
    expect(f(b, 'C4', '=DERECHA("Aprobar";4)')).toBe('obar');
    expect(f(b, 'C5', '=DERECHA("Aprobar";0)')).toBe('');
    expect(f(b, 'C6', '=EXTRAE("Aprobar";2;3)')).toBe('pro');
    expect(f(b, 'C7', '=ENCONTRAR(",";ESPACIOS(A1))')).toBe(13);
    expect(errCode(f(b, 'C8', '=ENCONTRAR("z";"abc")'))).toBe('#¡VALOR!');
    expect(f(b, 'C9', '=HALLAR("LÓP";"García López")')).toBe(8);
    expect(f(b, 'C10', '=MAYUSC("ana")&" "&MINUSC("GARCÍA")')).toBe('ANA garcía');
    expect(f(b, 'C11', '=NOMPROPIO("ana garcía")')).toBe('Ana García');
    expect(f(b, 'C12', '=SUSTITUIR("2026-04-15";"-";"/")')).toBe('2026/04/15');
    expect(f(b, 'C13', '=SUSTITUIR("a-b-c";"-";"+";2)')).toBe('a-b+c');
    expect(f(b, 'C14', '=REEMPLAZAR("abcdef";2;3;"X")')).toBe('aXef');
    expect(f(b, 'C15', '=UNIRCADENAS(", ";VERDADERO;"a";"";"b")')).toBe('a, b');
    expect(f(b, 'C16', '=CONCATENAR("x";1;VERDADERO)')).toBe('x1VERDADERO');
    expect(f(b, 'C17', '=TEXTO(1234.5;"#,##0.00")')).toBe('1,234.50');
    expect(f(b, 'C18', '=TEXTO(0.125;"0%")')).toBe('13%');
    expect(f(b, 'C19', '=VALOR("$1,234.50")')).toBe(1234.5);
    expect(f(b, 'C20', '=VALOR("12%")')).toBeCloseTo(0.12);
    expect(f(b, 'C21', '=IGUAL("Ana";"ana")')).toBe(false);
    expect(f(b, 'C22', '=REPETIR("ab";3)')).toBe('ababab');
    expect(f(b, 'C23', '=CARACTER(65)')).toBe('A');
    expect(f(b, 'C24', '=CODIGO("Beta")')).toBe(66);
  });

  it('funciones de fecha', () => {
    const b = libro([[{ v: '15/03/2025', format: 'date' }, { v: '15/04/2026', format: 'date' }]]);
    expect(f(b, 'C1', '=HOY()')).toBe(v(b, 'B1'));
    expect(f(b, 'C2', '=AÑO(A1)')).toBe(2025);
    expect(f(b, 'C3', '=MES(A1)')).toBe(3);
    expect(f(b, 'C4', '=DIA(A1)')).toBe(15);
    expect(f(b, 'C5', '=DIAS(HOY();A1)')).toBe(396);
    expect(f(b, 'C6', '=FECHA(2026;13;1)')).toBe((v(b, 'B1') as number) + 261);
    expect(f(b, 'C7', '=SIFECHA(A1;HOY();"Y")')).toBe(1);
    expect(f(b, 'C8', '=SIFECHA(A1;HOY();"M")')).toBe(13);
    expect(f(b, 'C9', '=DIA(FIN.MES(HOY();0))')).toBe(30);
    expect(f(b, 'C10', '=DIASEM(HOY();2)')).toBe(3);
    expect(f(b, 'C11', '=TEXTO(HOY();"dd/mm/yyyy")')).toBe('15/04/2026');
    expect(f(b, 'C12', '=TEXTO(HOY();"dddd d \\de mmmm")')).toBe('miércoles 15 de abril');
    expect((f(b, 'C13', '=NSHORA(10;30;0)') as number) * 24).toBeCloseTo(10.5);
    expect(f(b, 'C14', '=HORA(AHORA())')).toBe(10);
  });

  it('matemáticas', () => {
    const b = libro([[3.14159, -7, 2.5]]);
    expect(f(b, 'E1', '=REDONDEAR(A1;2)')).toBe(3.14);
    expect(f(b, 'E2', '=REDONDEAR(C1;0)')).toBe(3);
    expect(f(b, 'E3', '=REDONDEAR.MAS(3.1;1)')).toBe(3.1);
    expect(f(b, 'E4', '=REDONDEAR.MAS(A1;3)')).toBe(3.142);
    expect(f(b, 'E5', '=REDONDEAR.MENOS(A1;3)')).toBe(3.141);
    expect(f(b, 'E6', '=ABS(B1)')).toBe(7);
    expect(f(b, 'E7', '=RAIZ(16)')).toBe(4);
    expect(errCode(f(b, 'E8', '=RAIZ(-1)'))).toBe('#¡NUM!');
    expect(f(b, 'E9', '=RESIDUO(-1;3)')).toBe(2);
    expect(f(b, 'E10', '=ENTERO(-2.5)')).toBe(-3);
    expect(f(b, 'E11', '=POTENCIA(2;10)')).toBe(1024);
    expect(f(b, 'E12', '=SUMAPRODUCTO(A1:C1;A1:C1)')).toBeCloseTo(3.14159 ** 2 + 49 + 6.25);
    expect(f(b, 'E13', '=PAGO(0.05/12;24;-10000)')).toBeCloseTo(438.71, 1);
  });

  it('detecta errores y SI.ERROR los sustituye', () => {
    const b = libro([[10, 0], ['a', 2]]);
    expect(f(b, 'D1', '=SI.ERROR(A1/B1;"división entre cero")')).toBe('división entre cero');
    expect(f(b, 'D2', '=SI.ERROR(VALOR("abc");-1)')).toBe(-1);
    expect(f(b, 'D3', '=SI.ERROR(A1+1;"no")')).toBe(11);
    expect(f(b, 'D4', '=ESERROR(A1/B1)')).toBe(true);
    expect(f(b, 'D5', '=ESERROR(VALOR("abc"))')).toBe(true);
    expect(f(b, 'D6', '=ESNOD(ND())')).toBe(true);
    expect(f(b, 'D7', '=ESERR(ND())')).toBe(false);
    expect(f(b, 'D8', '=SI.ND(ND();"sin dato")')).toBe('sin dato');
    expect(f(b, 'D9', '=SI.ERROR(BUSCARV(99;A1:B2;2;0);"no existe")')).toBe('no existe');
    expect(f(b, 'D10', '=ESNUMERO(A1)')).toBe(true);
    expect(f(b, 'D11', '=ESTEXTO(A2)')).toBe(true);
    expect(f(b, 'D12', '=ESBLANCO(J1)')).toBe(true);
  });

  it('marca las referencias circulares', () => {
    const b = libro([]);
    writeCell(b, undefined, 'A1', '=B1+1');
    writeCell(b, undefined, 'B1', '=A1+1');
    writeCell(b, undefined, 'C1', '=C1');
    writeCell(b, undefined, 'D1', '=A1+5');
    const avisos = recalcBook(b, AHORA);
    expect(v(b, 'A1')).toBe(0);
    expect(v(b, 'B1')).toBe(0);
    expect(v(b, 'D1')).toBe(5);
    expect(b.sheets[0].cells.get('A1')!.circular).toBe(true);
    expect(b.sheets[0].cells.get('B1')!.circular).toBe(true);
    expect(b.sheets[0].cells.get('C1')!.circular).toBe(true);
    expect(avisos.length).toBe(3);
  });

  it('derrama las matrices dinámicas y avisa si están bloqueadas', () => {
    const b = libro([[3, 'c'], [1, 'a'], [2, 'b']]);
    expect(f(b, 'D1', '=ORDENAR(A1:B3)')).toBe(1);
    expect(v(b, 'E1')).toBe('a');
    expect(v(b, 'D3')).toBe(3);
    expect(b.sheets[0].cells.get('E3')!.spilledFrom).toBe('D1');
    expect(f(b, 'G1', '=ORDENAR(A1:A3;1;-1)')).toBe(3);
    expect(v(b, 'G3')).toBe(1);
    expect(f(b, 'J1', '=FILTRAR(A1:B3;A1:A3>1)')).toBe(3);
    expect(v(b, 'J2')).toBe(2);
    expect(v(b, 'J3')).toBeNull();
    expect(f(b, 'M1', '=UNICOS(A1:A3)')).toBe(3);
    expect(f(b, 'M5', '=SECUENCIA(2;2)')).toBe(1);
    expect(v(b, 'N6')).toBe(4);
    expect(f(b, 'P1', '=TRANSPONER(A1:A3)')).toBe(3);
    expect(v(b, 'R1')).toBe(2);
    expect(f(b, 'A6', '=ORDENAR.POR(A1:A3;B1:B3)')).toBe(1);
    expect(v(b, 'A8')).toBe(3);
    writeCell(b, undefined, 'F2', 'obstáculo');
    expect(errCode(f(b, 'F1', '=ORDENAR(A1:A3)'))).toBe('#¡DESBORDAMIENTO!');
    expect(errCode(f(b, 'F5', '=FILTRAR(A1:A3;A1:A3>99)'))).toBe('#¡CALC!');
    expect(f(b, 'F8', '=FILTRAR(A1:A3;A1:A3>99;"nada")')).toBe('nada');
    expect(() => writeCell(b, undefined, 'E2', 'x')).toThrow(/matriz/);
  });
});

describe('invokeFunction', () => {
  it('pasa los argumentos como presentes (BUSCARV y COINCIDIR los exigen) y devuelve errores como en la hoja', () => {
    const env = makeEvalEnv(libro([]).sheets[0], { row: 1, col: 1 }, AHORA);
    const tabla = matrix([['clave1', 10], ['clave2', 20]]);
    expect(invokeFunction('VLOOKUP', env, ['clave2', tabla, 2, false])).toBe(20);
    expect(invokeFunction('MATCH', env, ['clave1', matrix([['clave1'], ['clave2']]), 0])).toBe(1);
    expect(invokeFunction('MID', env, ['hola', 2, 3])).toBe('ola');
    expect(invokeFunction('IF', env, [false, 'a', 'b'])).toBe('b');
    expect(invokeFunction('SUM', env, [tabla])).toBe(30);
    expect(errCode(invokeFunction('VLOOKUP', env, ['x', tabla, 2, false]) as CellValue)).toBe('#N/D');
  });
});
