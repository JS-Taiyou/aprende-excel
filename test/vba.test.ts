/** Pruebas del intérprete de VBA paso a paso (test/vba.test.ts). */
import { describe, expect, it } from 'vitest';
import { recalcBook } from '../src/engine/evaluator/evaluator';
import { createBook, type CellInit, type SheetInit } from '../src/engine/model/sheet';
import { utcToSerial } from '../src/engine/model/sheet';
import type { Book } from '../src/engine/model/types';
import { AHORA } from './ayudas';
import { compileVba, MacroRunner, runMacroSync } from '../src/engine/vba';
import type { StepEvent } from '../src/engine/vba';

/** Libro con una hoja de nombre y filas dados. */
function libro(nombre: string, filas: (CellInit | null)[][]): Book {
  const b = createBook([{ name: nombre, rows: filas }]);
  recalcBook(b, AHORA);
  return b;
}

function hojaExtra(b: Book, init: SheetInit): void {
  b.sheets.push(createBook([init]).sheets[0]);
}

function run(book: Book, code: string, proc = 'Main') {
  return runMacroSync(book, code, proc, { now: AHORA });
}

function cellValue(b: Book, addr: string, sheet = 0) {
  return b.sheets[sheet].cells.get(addr)?.value ?? null;
}

function fillOf(b: Book, addr: string, sheet = 0): string | undefined {
  return b.sheets[sheet].cells.get(addr)?.format.fill;
}

function formatOf(b: Book, addr: string, sheet = 0): string | undefined {
  return b.sheets[sheet].cells.get(addr)?.format.number;
}

/** Recolecta los números de línea de una ejecución completa paso a paso. */
function lineSequence(book: Book, code: string, proc: string): { events: StepEvent[]; lines: number[]; runner: MacroRunner } {
  const runner = new MacroRunner(book, code, { now: AHORA });
  runner.start(proc);
  const events: StepEvent[] = [];
  for (;;) {
    const ev = runner.next();
    events.push(ev);
    if (ev.kind === 'done' || ev.kind === 'error') break;
  }
  return { events, lines: events.filter(e => e.kind === 'line').map(e => (e as { kind: 'line'; line: number }).line), runner };
}

// ───────────── escritura de valores y fórmulas ─────────────

describe('escritura con Range/Cells', () => {
  it('escribe valores y fórmulas en celdas', () => {
    const b = libro('Hoja1', [[null]]);
    const r = run(b, `Sub Main()
  Range("A1").Value = 5
  Range("B1").Formula = "=A1*2"
  Cells(3, 1).Value = "texto"
  Range("C1") = "hola"
  Cells(2, "B").Value = 7
End Sub`);
    expect(r.ok).toBe(true);
    expect(cellValue(b, 'A1')).toBe(5);
    expect(cellValue(b, 'B1')).toBe(10);
    expect(cellValue(b, 'A3')).toBe('texto');
    expect(cellValue(b, 'C1')).toBe('hola');
    expect(cellValue(b, 'B2')).toBe(7);
  });

  it('una fórmula no válida da error 1004 en español', () => {
    const b = libro('Hoja1', [[null]]);
    const r = run(b, `Sub Main()
  Range("A1").Formula = "=SUMA("
End Sub`);
    expect(r.ok).toBe(false);
    expect(r.line).toBe(2);
    expect(r.error).toContain("Error '1004' en tiempo de ejecución: Error definido por la aplicación o el objeto");
    expect(b.actions.at(-1)).toMatchObject({ type: 'macro', completed: false });
  });

  it('.Text devuelve lo que muestra la celda con su formato', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Sub Main()
  Range("A1").Value = 5
  Range("A1").NumberFormat = "0.00"
  If Range("A1").Text = "5.00" Then
    Range("B1").Value = "ok"
  End If
End Sub`);
    expect(cellValue(b, 'B1')).toBe('ok');
  });
});

// ───────────── variables y tipos ─────────────

describe('variables, tipos y Option Explicit', () => {
  it('coerciona al tipo declarado como VBA', () => {
    const b = libro('Hoja1', [[null]]);
    const r = run(b, `Option Explicit

Sub Main()
  Dim n As Long
  Dim s As String
  Dim v As Variant
  n = 3.7
  s = "año"
  v = 5
  Range("A1").Value = n
  Range("A2").Value = s
  Range("A3").Value = v + 1
End Sub`);
    expect(r.ok).toBe(true);
    expect(cellValue(b, 'A1')).toBe(4);
    expect(cellValue(b, 'A2')).toBe('año');
    expect(cellValue(b, 'A3')).toBe(6);
  });

  it('Option Explicit rechaza variables sin declarar', () => {
    const c = `Option Explicit

Sub Main()
  x = 1
End Sub`;
    const c1 = compileVba(c);
    expect(c1.ok).toBe(false);
    expect(c1.error).toContain('Error de compilación:');
    expect(c1.error).toContain('Variable no definida');
    expect(c1.line).toBe(4);
    expect(c1.procedures).toEqual([]);
  });
});

// ───────────── bucles ─────────────

describe('bucles For, For Each, Do y While', () => {
  it('For…Next suma una columna con Cells(Rows.Count,1).End(xlUp).Row', () => {
    const b = libro('Hoja1', [[1], [2], [3], [4]]);
    const r = run(b, `Sub Main()
  Dim ultima As Long
  Dim i As Long
  Dim total As Double
  ultima = Cells(Rows.Count, 1).End(xlUp).Row
  total = 0
  For i = 1 To ultima
    total = total + Cells(i, 1).Value
  Next i
  Range("B1").Value = total
End Sub`);
    expect(r.ok).toBe(true);
    expect(cellValue(b, 'B1')).toBe(10);
  });

  it('For con Step negativo cuenta las iteraciones correctas', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Sub Main()
  Dim i As Long
  Dim n As Long
  n = 0
  For i = 5 To 1 Step -2
    n = n + 1
  Next i
  Range("A1").Value = n
End Sub`);
    expect(cellValue(b, 'A1')).toBe(3);
  });

  it('For Each recorre las celdas de un rango', () => {
    const b = libro('Hoja1', [[1], [2], [3]]);
    const r = run(b, `Sub Main()
  Dim c As Range
  Dim total As Long
  total = 0
  For Each c In Range("A1:A3")
    total = total + c.Value
  Next c
  Range("B1").Value = total
End Sub`);
    expect(r.ok).toBe(true);
    expect(cellValue(b, 'B1')).toBe(6);
  });

  it('For Each recorre los elementos de una matriz', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Sub Main()
  Dim datos As Variant
  Dim x As Variant
  Dim t As Long
  datos = Array(5, 10, 15)
  t = 0
  For Each x In datos
    t = t + x
  Next x
  Range("A1").Value = t
End Sub`);
    expect(cellValue(b, 'A1')).toBe(30);
  });

  it('Do While se detiene en la celda vacía', () => {
    const b = libro('Hoja1', [[10], [20], [30], [null]]);
    run(b, `Sub Main()
  Dim i As Long
  i = 1
  Do While Cells(i, 1).Value <> Empty
    Range("B1").Value = Range("B1").Value + Cells(i, 1).Value
    i = i + 1
  Loop
End Sub`);
    expect(cellValue(b, 'B1')).toBe(60);
  });

  it('Do…Loop While ejecuta el cuerpo al menos una vez', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Sub Main()
  Dim i As Long
  i = 10
  Do
    i = i + 1
  Loop While i < 3
  Range("A1").Value = i
End Sub`);
    expect(cellValue(b, 'A1')).toBe(11);
  });

  it('While…Wend acumula hasta la condición', () => {
    const b = libro('Hoja1', [[5], [6], [7], [null]]);
    run(b, `Sub Main()
  Dim i As Long
  Dim t As Long
  i = 1
  While Cells(i, 1).Value <> Empty
    t = t + Cells(i, 1).Value
    i = i + 1
  Wend
  Range("B1").Value = t
End Sub`);
    expect(cellValue(b, 'B1')).toBe(18);
  });

  it('Exit For/Do y Exit Sub funcionan', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Sub Main()
  Dim i As Long
  For i = 1 To 10
    If i = 3 Then Exit For
  Next i
  Range("A1").Value = i
  Do
    Exit Do
  Loop
  Range("A3").Value = "salido"
  Exit Sub
  Range("A2").Value = "no"
End Sub`);
    expect(cellValue(b, 'A1')).toBe(3);
    expect(cellValue(b, 'A2')).toBeNull();
    expect(cellValue(b, 'A3')).toBe('salido');
  });
});

// ───────────── formato y objetos de rango ─────────────

describe('formato: Interior, Font, NumberFormat y alineación', () => {
  it('If + Interior.Color con RGB colorea las filas', () => {
    const b = libro('Hoja1', [[1], [5], [3]]);
    const r = run(b, `Sub Main()
  Dim i As Long
  For i = 1 To 3
    If Cells(i, 1).Value > 4 Then
      Cells(i, 1).Interior.Color = RGB(255, 199, 206)
    Else
      Cells(i, 1).Interior.Color = RGB(198, 239, 206)
    End If
  Next i
End Sub`);
    expect(r.ok).toBe(true);
    expect(fillOf(b, 'A1')).toBe('#C6EFCE');
    expect(fillOf(b, 'A2')).toBe('#FFC7CE');
    expect(fillOf(b, 'A3')).toBe('#C6EFCE');
  });

  it('Interior.ColorIndex usa la paleta clásica y se lee como Long', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Sub Main()
  Range("A1").Interior.ColorIndex = 6
  Range("B1").Value = Range("A1").Interior.Color
  Range("A2").Interior.ColorIndex = 3
  Range("B2").Value = Range("A2").Interior.Color
End Sub`);
    expect(cellValue(b, 'B1')).toBe(65535); // FFFF00
    expect(cellValue(b, 'B2')).toBe(255); // FF0000
  });

  it('With…End With aplica valor, negrita, formato y alineación', () => {
    const b = libro('Hoja1', [[null, null], [null, null]]);
    run(b, `Sub Main()
  With Range("A1:B2")
    .Value = 7
    .Font.Bold = True
    .NumberFormat = "0.00"
    .HorizontalAlignment = xlCenter
  End With
End Sub`);
    expect(cellValue(b, 'A1')).toBe(7);
    expect(cellValue(b, 'B2')).toBe(7);
    expect(b.sheets[0].cells.get('A1')?.format.bold).toBe(true);
    expect(formatOf(b, 'B2')).toBe('decimal');
    expect(b.sheets[0].cells.get('A1')?.format.align).toBe('center');
  });

  it('NumberFormat acepta formatos comunes y devuelve el canónico', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Sub Main()
  Range("A1").NumberFormat = "#,##0.00"
  Range("A2").NumberFormat = "0%"
  Range("A3").NumberFormat = "dd/mm/yyyy"
  Range("A4").NumberFormat = "[$$-es-MX]#,##0.00"
  Range("A5").NumberFormat = "General"
  If Range("A1").NumberFormat = "0.00" Then Range("B1").Value = "ok1"
  If Range("A2").NumberFormat = "0%" Then Range("B2").Value = "ok2"
  If Range("A3").NumberFormat = "dd/mm/yyyy" Then Range("B3").Value = "ok3"
  If Range("A4").NumberFormat = "$#,##0.00" Then Range("B4").Value = "ok4"
  If Range("A5").NumberFormat = "General" Then Range("B5").Value = "ok5"
End Sub`);
    expect(formatOf(b, 'A1')).toBe('decimal');
    expect(formatOf(b, 'A2')).toBe('percent');
    expect(formatOf(b, 'A3')).toBe('date');
    expect(formatOf(b, 'A4')).toBe('currency');
    expect(['general', undefined]).toContain(formatOf(b, 'A5'));
    expect(cellValue(b, 'B1')).toBe('ok1');
    expect(cellValue(b, 'B2')).toBe('ok2');
    expect(cellValue(b, 'B3')).toBe('ok3');
    expect(cellValue(b, 'B4')).toBe('ok4');
    expect(cellValue(b, 'B5')).toBe('ok5');
  });

  it('Offset y Resize calculan rangos relativos', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Sub Main()
  Range("B2").Value = "x"
  Range("B2").Offset(1, 1).Value = "y"
  Range("B2").Offset(2, 0).Resize(2, 2).Value = 9
End Sub`);
    expect(cellValue(b, 'C3')).toBe('y');
    expect(cellValue(b, 'B4')).toBe(9);
    expect(cellValue(b, 'C5')).toBe(9);
  });

  it('asigna y lee matrices de dos dimensiones con .Value', () => {
    const b = libro('Hoja1', [[null, null], [null, null]]);
    run(b, `Sub Main()
  Dim datos As Variant
  Range("A1:B2").Value = Array(1, 2, 3, 4)
  datos = Range("A1:B2").Value
  Range("D1").Value = datos(1, 2) + datos(2, 1)
End Sub`);
    expect(cellValue(b, 'A1')).toBe(1);
    expect(cellValue(b, 'B1')).toBe(2);
    expect(cellValue(b, 'A2')).toBe(3);
    expect(cellValue(b, 'B2')).toBe(4);
    expect(cellValue(b, 'D1')).toBe(5);
  });

  it('Range con dos argumentos, Range(Cells,Cells) y columnas completas', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Sub Main()
  Range("A1", "B2").Value = "x"
  Range(Cells(1, 3), Cells(3, 4)).Value = 8
  Range("E1").Value = Range("A:A").Count > 0
End Sub`);
    expect(cellValue(b, 'B2')).toBe('x');
    expect(cellValue(b, 'C1')).toBe(8);
    expect(cellValue(b, 'D3')).toBe(8);
    expect(cellValue(b, 'E1')).toBe(true);
  });

  it('ColumnWidth se guarda y Borders se acepta sin efecto', () => {
    const b = libro('Hoja1', [[null]]);
    const r = run(b, `Sub Main()
  Range("A1").ColumnWidth = 25
  Range("B1").Value = Range("A1").ColumnWidth
  Range("A1").Borders(xlEdgeBottom).Weight = 2
End Sub`);
    expect(r.ok).toBe(true);
    expect(cellValue(b, 'B1')).toBe(25);
  });
});

// ───────────── hojas ─────────────

describe('hojas: Worksheets, ActiveSheet, ThisWorkbook, Selection', () => {
  it('lee de otra hoja, agrega una hoja y copia datos', () => {
    const b = libro('Hoja1', [[null]]);
    hojaExtra(b, { name: 'Datos', rows: [['Ana', 10], ['Luis', 20]] });
    const r = run(b, `Sub Main()
  Dim ws As Worksheet
  Set ws = Worksheets("Datos")
  Range("A1").Value = ws.Range("A1").Value
  Range("A2").Value = ws.Range("B2").Value
  Worksheets.Add After:=Worksheets("Hoja1")
  Worksheets(2).Name = "Resumen"
  Worksheets("Resumen").Range("A1").Value = "ok"
  ThisWorkbook.Worksheets("Datos").Range("C1").Value = "hecho"
End Sub`);
    expect(r.ok).toBe(true);
    expect(cellValue(b, 'A1')).toBe('Ana');
    expect(cellValue(b, 'A2')).toBe(20);
    expect(b.sheets.map(s => s.name)).toEqual(['Hoja1', 'Resumen', 'Datos']);
    expect(cellValue(b, 'A1', 1)).toBe('ok');
    expect(cellValue(b, 'C1', 2)).toBe('hecho');
  });

  it('Worksheets.Add sin argumentos va antes de la activa y cuenta las hojas', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Sub Main()
  Worksheets.Add
  Range("A1").Value = Worksheets.Count
End Sub`);
    expect(cellValue(b, 'A1')).toBe(2);
  });

  it('ActiveSheet, ActiveCell y Selection reflejan .Select', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Sub Main()
  Range("A1").Value = ActiveSheet.Name
  Range("A2").Value = ActiveCell.Address
  Range("B1:B2").Select
  Range("A3").Value = Selection.Address
  Range("A4").Value = ActiveCell.Address
End Sub`);
    expect(cellValue(b, 'A1')).toBe('Hoja1');
    expect(cellValue(b, 'A2')).toBe('$A$1');
    expect(cellValue(b, 'A3')).toBe('$B$1:$B$2');
    expect(cellValue(b, 'A4')).toBe('$B$1');
  });
});

// ───────────── ordenar, copiar, cortar, eliminar, insertar ─────────────

describe('Sort, Copy, Cut, Delete e Insert', () => {
  it('.Sort ordena ascendente y descendente con encabezados', () => {
    const b = libro('Hoja1', [['Producto', 'Importe'], ['b', 2], ['a', 1], ['c', 3]]);
    run(b, `Sub Main()
  Range("A1:B4").Sort Key1:=Range("B2"), Order1:=xlAscending, Header:=xlYes
End Sub`);
    expect([cellValue(b, 'A2'), cellValue(b, 'A3'), cellValue(b, 'A4')]).toEqual(['a', 'b', 'c']);
    expect(b.actions.some(a => a.type === 'sort')).toBe(true);
  });

  it('.Sort descendente por nombre (posicional)', () => {
    const b = libro('Hoja1', [['Producto', 'Importe'], ['b', 2], ['a', 1], ['c', 3]]);
    run(b, `Sub Main()
  Range("A1:B4").Sort Range("A2"), xlDescending, xlYes
End Sub`);
    expect([cellValue(b, 'A2'), cellValue(b, 'A3'), cellValue(b, 'A4')]).toEqual(['c', 'b', 'a']);
  });

  it('.Copy con Destination copia con desplazamiento de fórmulas', () => {
    const b = libro('Hoja1', [[1], [2], [3], [4]]);
    run(b, `Sub Main()
  Range("B1").Formula = "=A1*10"
  Range("B2").Formula = "=A2*10"
  Range("B3").Formula = "=A3*10"
  Range("B4").Formula = "=A4*10"
  Range("A1:B4").Copy Destination:=Range("D1")
End Sub`);
    expect(cellValue(b, 'D1')).toBe(1);
    expect(cellValue(b, 'E1')).toBe(10);
    expect(cellValue(b, 'E2')).toBe(20); // =A2*10 desplazada a =D2*10
    expect(cellValue(b, 'E4')).toBe(40);
  });

  it('.Cut mueve el rango a Destination', () => {
    const b = libro('Hoja1', [[1], [2], [3]]);
    run(b, `Sub Main()
  Range("A1:A2").Cut Destination:=Range("C1")
End Sub`);
    expect(cellValue(b, 'C1')).toBe(1);
    expect(cellValue(b, 'C2')).toBe(2);
    expect(cellValue(b, 'A1')).toBeNull();
    expect(cellValue(b, 'A2')).toBeNull();
    expect(cellValue(b, 'A3')).toBe(3);
  });

  it('.Delete xlUp cierra el hueco y EntireRow.Insert desplaza filas', () => {
    const b = libro('Hoja1', [[1], [2], [3], [4]]);
    const r = run(b, `Sub Main()
  Range("A2:A2").Delete xlUp
  Range("B1").Value = Range("A1").Value & Range("A2").Value
  Range("A2").EntireRow.Insert
  Range("B2").Value = Range("A2").Value & "|" & Range("A3").Value
End Sub`);
    expect(r.ok).toBe(true);
    // Tras borrar A2: A = 1, 3, 4 (el texto «13» se guarda como número, como al teclear).
    expect(cellValue(b, 'B1')).toBe(13);
    // Insert dejó la fila 2 vacía y movió el 3 a la fila 3.
    expect(cellValue(b, 'A2')).toBeNull();
    expect(cellValue(b, 'A3')).toBe(3);
    expect(cellValue(b, 'B2')).toBe('|3');
  });
});

// ───────────── funciones de hoja ─────────────

describe('WorksheetFunction y funciones de hoja por nombre', () => {
  it('Sum, CountIf, Average y Suma sin objeto', () => {
    const b = libro('Hoja1', [[10, 'x'], [20, 'y'], [30, 'z']]);
    const r = run(b, `Sub Main()
  Range("D1").Value = WorksheetFunction.Sum(Range("A1:A3"))
  Range("D2").Value = WorksheetFunction.CountIf(Range("A1:A3"), ">15")
  Range("D3").Value = Application.WorksheetFunction.Average(Range("A1:A3"))
  Range("D4").Value = Sum(Range("A1:A3"))
  Range("D5").Value = Suma(Range("A1:A3"))
End Sub`);
    expect(r.ok).toBe(true);
    expect(cellValue(b, 'D1')).toBe(60);
    expect(cellValue(b, 'D2')).toBe(2);
    expect(cellValue(b, 'D3')).toBe(20);
    expect(cellValue(b, 'D4')).toBe(60);
    expect(cellValue(b, 'D5')).toBe(60);
  });

  it('VLookup exacto funciona y el fallo da error 1004 en español', () => {
    const b = libro('Hoja1', [[2, 'dos'], [1, 'uno']]);
    const ok = run(b, `Sub Main()
  Range("C1").Value = WorksheetFunction.VLookup(1, Range("A1:B2"), 2, False)
End Sub`);
    expect(ok.ok).toBe(true);
    expect(cellValue(b, 'C1')).toBe('uno');

    const bad = run(b, `Sub Main()
  Range("C2").Value = WorksheetFunction.VLookup(99, Range("A1:B2"), 2, False)
End Sub`);
    expect(bad.ok).toBe(false);
    expect(bad.error).toContain("Error '1004' en tiempo de ejecución");
    expect(bad.error).toContain('No se puede obtener la propiedad VLookup de la clase WorksheetFunction');
  });
});

// ───────────── MsgBox, InputBox y Debug.Print ─────────────

describe('MsgBox, InputBox y Debug.Print', () => {
  it('MsgBox vbYesNo con respuesta «no» toma la rama Else', () => {
    const b = libro('Hoja1', [[null]]);
    const respuestas: string[] = [];
    const r = runMacroSync(b, `Sub Main()
  Dim r As Long
  r = MsgBox("¿Continuar?", vbYesNo + vbQuestion)
  If r = vbYes Then
    Range("A1").Value = "sí"
  Else
    Range("A1").Value = "no"
  End If
End Sub`, 'Main', {
      now: AHORA,
      onMsgBox: (text, buttons) => {
        respuestas.push(`${text}|${buttons}`);
        return 'no';
      },
    });
    expect(r.ok).toBe(true);
    expect(respuestas).toEqual(['¿Continuar?|yesNo']);
    expect(cellValue(b, 'A1')).toBe('no');
  });

  it('InputBox devuelve el texto tecleado o "" al cancelar', () => {
    const b1 = libro('Hoja1', [[null]]);
    runMacroSync(b1, `Sub Main()
  Dim nombre As String
  nombre = InputBox("Tu nombre", "Datos", "Ana")
  Range("A1").Value = nombre
End Sub`, 'Main', {
      now: AHORA,
      onInputBox: () => 'Luis',
    });
    expect(cellValue(b1, 'A1')).toBe('Luis');

    const b2 = libro('Hoja1', [[null]]);
    runMacroSync(b2, `Sub Main()
  Dim nombre As String
  nombre = InputBox("Tu nombre")
  Range("A1").Value = nombre & "."
End Sub`, 'Main', {
      now: AHORA,
      onInputBox: () => null,
    });
    expect(cellValue(b2, 'A1')).toBe('.');
  });

  it('Debug.Print emite los textos por onOutput', () => {
    const salida: string[] = [];
    runMacroSync(libro('Hoja1', [[null]]), `Sub Main()
  Debug.Print "Total"; 42
  Debug.Print "a", "b"
End Sub`, 'Main', { now: AHORA, onOutput: t => salida.push(t) });
    expect(salida).toEqual(['Total42\n', 'a b\n']);
  });

  it('el protocolo paso a paso entrega el evento msgbox y acepta respond()', () => {
    const b = libro('Hoja1', [[null]]);
    const runner = new MacroRunner(b, `Sub Main()
  Dim r As Long
  r = MsgBox("¿Guardar?", vbYesNoCancel, "Mi título")
  Range("A1").Value = r
End Sub`, { now: AHORA });
    runner.start('Main');
    expect(runner.state()).toBe('ready');
    let ev = runner.next();
    expect(runner.state()).toBe('running');
    while (ev.kind !== 'msgbox' && ev.kind !== 'done' && ev.kind !== 'error') ev = runner.next();
    expect(ev.kind).toBe('msgbox');
    if (ev.kind === 'msgbox') {
      expect(ev.text).toBe('¿Guardar?');
      expect(ev.title).toBe('Mi título');
      expect(ev.buttons).toBe('yesNoCancel');
      ev.respond('cancel');
    }
    let last = runner.next();
    while (last.kind !== 'done' && last.kind !== 'error') last = runner.next();
    expect(last.kind).toBe('done');
    expect(cellValue(b, 'A1')).toBe(2); // vbCancel
    expect(runner.state()).toBe('done');
  });
});

// ───────────── errores en tiempo de ejecución ─────────────

describe('errores en tiempo de ejecución', () => {
  it('On Error Resume Next captura la división por cero y Err informa', () => {
    const b = libro('Hoja1', [[null]]);
    const r = run(b, `Sub Main()
  On Error Resume Next
  Dim x As Variant
  x = 1 / 0
  Range("A1").Value = Err.Number
  Range("A2").Value = Err.Description
  On Error GoTo 0
End Sub`);
    expect(r.ok).toBe(true);
    expect(cellValue(b, 'A1')).toBe(11);
    expect(cellValue(b, 'A2')).toBe('División por cero');
  });

  it('On Error GoTo etiqueta + Resume Next continúa tras la línea fallida', () => {
    const b = libro('Hoja1', [[null]]);
    const r = run(b, `Sub Main()
  On Error GoTo Manejador
  Dim v As Variant
  v = "a" * 2
  Range("A1").Value = "sin error"
  Exit Sub
Manejador:
  Range("B1").Value = Err.Number
  Resume Next
End Sub`);
    expect(r.ok).toBe(true);
    expect(cellValue(b, 'B1')).toBe(13);
    expect(cellValue(b, 'A1')).toBe('sin error');
  });

  it('error 13 no capturado con acción completed:false', () => {
    const b = libro('Hoja1', [[null]]);
    const r = run(b, `Sub Main()
  Dim x As Long
  x = "abc"
End Sub`);
    expect(r.ok).toBe(false);
    expect(r.error).toContain("Error '13' en tiempo de ejecución: No coinciden los tipos");
    expect(r.line).toBe(3);
    expect(b.actions.at(-1)).toMatchObject({ type: 'macro', completed: false, error: r.error });
  });

  it('error 91 al usar un objeto Nothing', () => {
    const b = libro('Hoja1', [[null]]);
    const r = run(b, `Sub Main()
  Dim r As Range
  Range("A1").Value = r.Row
End Sub`);
    expect(r.ok).toBe(false);
    expect(r.error).toBe("Error '91' en tiempo de ejecución: Variable de objeto o bloque With no establecido");
  });

  it('error 9 con subíndice fuera del intervalo', () => {
    const b = libro('Hoja1', [[null]]);
    const r = run(b, `Sub Main()
  Dim a(1 To 2) As Long
  a(5) = 1
End Sub`);
    expect(r.ok).toBe(false);
    expect(r.error).toContain("Error '9' en tiempo de ejecución: Subíndice fuera del intervalo");
  });
});

// ───────────── errores de compilación ─────────────

describe('errores de compilación', () => {
  it('If sin End If se detecta con línea', () => {
    const c = compileVba(`Sub Main()
  If 1 > 0 Then
    Range("A1").Value = 1
End Sub`);
    expect(c.ok).toBe(false);
    expect(c.error).toContain('Error de compilación:');
    expect(c.error).toContain('End If');
    expect(c.line).toBe(2);
  });

  it('sintaxis desconocida da error de compilación, nunca un crash', () => {
    const c = compileVba(`Sub Main()
  x = = 2
End Sub`);
    expect(c.ok).toBe(false);
    expect(c.error).toContain('Error de compilación:');
    expect(c.line).toBe(2);
  });

  it('llamada a un procedimiento inexistente da error 35', () => {
    const c = compileVba(`Sub Main()
  NoExiste 1
End Sub`);
    expect(c.ok).toBe(false);
    expect(c.error).toContain('Sub o Function no definida');
    expect(c.line).toBe(2);
  });

  it('GoSub y Select Case se rechazan con mensajes claros', () => {
    expect(compileVba('Sub M()\n  GoSub 10\nEnd Sub').error).toContain('GoSub');
    expect(compileVba('Sub M()\n  Select Case 1\n  End Select\nEnd Sub').error).toContain('Select Case');
  });

  it('compileVba lista los procedimientos en orden', () => {
    const c = compileVba('Sub Primera()\nEnd Sub\n\nFunction Segunda(x)\n  Segunda = x\nEnd Function');
    expect(c.ok).toBe(true);
    expect(c.procedures).toEqual(['Primera', 'Segunda']);
  });
});

// ───────────── operadores ─────────────

describe('operadores y coerciones', () => {
  it('aritmética, concatenación y comparaciones de VBA', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Sub Main()
  Range("A1").Value = 2 ^ 3 + 1
  Range("A2").Value = 7 \\ 2
  Range("A3").Value = 7 Mod 3
  Range("A4").Value = "5" * 2
  Range("A5").Value = "a" & 1 & True
  Range("A6").Value = Empty + 5
  Range("A7").Value = -2 ^ 2
  Range("A8").Value = 3 > 2 And 1 < 2
  Range("A9").Value = "b" > "a"
  Range("A10").Value = 10 / 4
End Sub`);
    expect(cellValue(b, 'A1')).toBe(9);
    expect(cellValue(b, 'A2')).toBe(3);
    expect(cellValue(b, 'A3')).toBe(1);
    expect(cellValue(b, 'A4')).toBe(10);
    expect(cellValue(b, 'A5')).toBe('a1Verdadero');
    expect(cellValue(b, 'A6')).toBe(5);
    expect(cellValue(b, 'A7')).toBe(-4);
    expect(cellValue(b, 'A8')).toBe(true);
    expect(cellValue(b, 'A9')).toBe(true);
    expect(cellValue(b, 'A10')).toBe(2.5);
  });

  it('"texto" + número no numérico da error 13', () => {
    const b = libro('Hoja1', [[null]]);
    const r = run(b, `Sub Main()
  Dim x As Variant
  x = "abc" + 1
End Sub`);
    expect(r.ok).toBe(false);
    expect(r.error).toContain("Error '13'");
  });

  it('Empty e IsNull con propagación de Null', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Sub Main()
  Dim v As Variant
  Range("A1").Value = IsEmpty(v)
  v = Null
  Range("A2").Value = IsNull(v)
  Range("A3").Value = v & "x"
  Range("A4").Value = IsNothing(Nothing)
  Range("A5").Value = IsNumeric("12.5")
  Range("A6").Value = IsNumeric("abc")
  Range("A7").Value = IIf(2 > 1, "sí", "no")
  Range("A8").Value = RGB(255, 0, 0)
End Sub`);
    expect(cellValue(b, 'A1')).toBe(true);
    expect(cellValue(b, 'A2')).toBe(true);
    expect(cellValue(b, 'A3')).toBe('x');
    expect(cellValue(b, 'A4')).toBe(true);
    expect(cellValue(b, 'A5')).toBe(true);
    expect(cellValue(b, 'A6')).toBe(false);
    expect(cellValue(b, 'A7')).toBe('sí');
    expect(cellValue(b, 'A8')).toBe(255);
  });

  it('Like con *, ?, # y [a-z], sensible por defecto', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Option Compare Text

Sub Main()
  Range("A1").Value = "Ana Pérez" Like "Ana*"
  Range("A2").Value = "abc123" Like "abc###"
  Range("A3").Value = "hola" Like "H?la"
  Range("A4").Value = "m" Like "[a-z]"
  Range("A5").Value = "M" Like "[!a-z]"
End Sub`);
    expect(cellValue(b, 'A1')).toBe(true);
    expect(cellValue(b, 'A2')).toBe(true);
    expect(cellValue(b, 'A3')).toBe(true); // Option Compare Text
    expect(cellValue(b, 'A4')).toBe(true);
    expect(cellValue(b, 'A5')).toBe(false);
  });
});

// ───────────── procedimientos ─────────────

describe('Sub/Function con parámetros', () => {
  it('Function devuelve su valor y se puede llamar en expresiones', () => {
    const b = libro('Hoja1', [[null]]);
    const c = `Function Duplica(ByVal x As Long) As Long
  Duplica = x * 2
End Function

Sub Main()
  Range("A1").Value = Duplica(21)
  Range("A2").Value = Duplica(1 + 2) + 1
End Sub`;
    const comp = compileVba(c);
    expect(comp.procedures).toEqual(['Duplica', 'Main']);
    const r = run(b, c, 'Main');
    expect(r.ok).toBe(true);
    expect(cellValue(b, 'A1')).toBe(42);
    expect(cellValue(b, 'A2')).toBe(7);
  });

  it('argumentos opcionales con valor predeterminado', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Function Saluda(Optional nombre As String = "mundo") As String
  Saluda = "Hola, " & nombre
End Function

Sub Main()
  Range("A1").Value = Saluda()
  Range("A2").Value = Saluda("Ana")
End Sub`, 'Main');
    expect(cellValue(b, 'A1')).toBe('Hola, mundo');
    expect(cellValue(b, 'A2')).toBe('Hola, Ana');
  });

  it('ByRef intercambia los valores de las variables', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Sub Intercambia(ByRef a As Long, ByRef b As Long)
  Dim t As Long
  t = a
  a = b
  b = t
End Sub

Sub Main()
  Dim x As Long
  Dim y As Long
  x = 1
  y = 2
  Intercambia x, y
  Range("A1").Value = x & y
End Sub`, 'Main');
    expect(cellValue(b, 'A1')).toBe(21); // «21» se guarda como número, como al teclear
  });

  it('continuación de línea, comentarios, Rem y separador «:»', () => {
    const b = libro('Hoja1', [[null]]);
    const r = run(b, `Sub Main() ' comentario de cabecera
  Dim s As _
    String
  s = "a": s = s & "b": Rem nada que ver
  Range("A1").Value = s ' ab
End Sub`);
    expect(r.ok).toBe(true);
    expect(cellValue(b, 'A1')).toBe('ab');
  });
});

// ───────────── matrices y ReDim ─────────────

describe('matrices fijas, dinámicas y ReDim Preserve', () => {
  it('ReDim Preserve conserva los datos', () => {
    const b = libro('Hoja1', [[null]]);
    const r = run(b, `Sub Main()
  Dim a() As Long
  ReDim a(1 To 2)
  a(1) = 1
  a(2) = 2
  ReDim Preserve a(1 To 3)
  a(3) = 3
  Range("A1").Value = a(1) + a(2) + a(3)
  Range("A2").Value = LBound(a) & "," & UBound(a)
End Sub`);
    expect(r.ok).toBe(true);
    expect(cellValue(b, 'A1')).toBe(6);
    expect(cellValue(b, 'A2')).toBe('1,3');
  });

  it('matriz fija de dos dimensiones', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Sub Main()
  Dim m(1 To 2, 1 To 3) As Long
  m(2, 3) = 7
  Range("A1").Value = m(2, 3)
  Range("A2").Value = UBound(m, 2)
End Sub`);
    expect(cellValue(b, 'A1')).toBe(7);
    expect(cellValue(b, 'A2')).toBe(3);
  });
});

// ───────────── funciones de texto y fecha ─────────────

describe('funciones integradas de texto y fecha', () => {
  it('Mid, InStr, Replace, Split, Join y case', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Sub Main()
  Dim s As String
  s = "Hola Mundo"
  Range("A1").Value = Mid(s, 6, 5)
  Range("A2").Value = InStr(s, "Mundo")
  Range("A3").Value = Replace(s, "o", "0")
  Dim partes As Variant
  partes = Split("a,b,c", ",")
  Range("A4").Value = partes(1) & "-" & UBound(partes)
  Range("A5").Value = Join(partes, "+")
  Range("A6").Value = UCase("año") & "/" & LCase("ÑO")
  Range("A7").Value = Trim("  hola  ")
  Range("A8").Value = Len("señor")
  Range("A9").Value = Left("Excel", 2) & Right("Excel", 2)
  Range("A10").Value = StrConv("ana luz", vbProperCase)
End Sub`);
    expect(cellValue(b, 'A1')).toBe('Mundo');
    expect(cellValue(b, 'A2')).toBe(6);
    expect(cellValue(b, 'A3')).toBe('H0la Mund0');
    expect(cellValue(b, 'A4')).toBe('b-2');
    expect(cellValue(b, 'A5')).toBe('a+b+c');
    expect(cellValue(b, 'A6')).toBe('AÑO/ño');
    expect(cellValue(b, 'A7')).toBe('hola');
    expect(cellValue(b, 'A8')).toBe(5);
    expect(cellValue(b, 'A9')).toBe('Exel');
    expect(cellValue(b, 'A10')).toBe('Ana Luz');
  });

  it('conversiones y numéricas: Val, Chr, Asc, CInt, Format, Int, Fix, Abs, Round, Sqr', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Sub Main()
  Range("A1").Value = Val("12.5abc")
  Range("A2").Value = Chr(65) & Asc("A")
  Range("A3").Value = CInt(2.5) & "/" & CLng(3.5)
  If Format(1234.5, "#,##0.00") = "1,234.50" Then Range("A4").Value = "ok"
  Range("A5").Value = Format(0.25, "0%")
  Range("A6").Value = Int(-2.5) & "/" & Fix(-2.5)
  Range("A7").Value = Abs(-7) & "/" & Round(2.345, 2)
  Range("A8").Value = Sqr(81) & "/" & Sgn(-3)
  If CStr(True) = "Verdadero" Then Range("A9").Value = "ok"
  Range("A10").Value = CDbl("2.5") * 2
End Sub`);
    expect(cellValue(b, 'A1')).toBe(12.5);
    expect(cellValue(b, 'A2')).toBe('A65');
    expect(cellValue(b, 'A3')).toBe('2/4');
    expect(cellValue(b, 'A4')).toBe('ok');
    expect(cellValue(b, 'A5')).toBe('25%');
    expect(cellValue(b, 'A6')).toBe('-3/-2');
    expect(cellValue(b, 'A7')).toBe('7/2.35');
    expect(cellValue(b, 'A8')).toBe('9/-1');
    expect(cellValue(b, 'A9')).toBe('ok');
    expect(cellValue(b, 'A10')).toBe(5);
  });

  it('fechas: DateSerial, Year, Month, Day, Weekday, DateAdd y DateDiff', () => {
    const b = libro('Hoja1', [[null]]);
    const r = run(b, `Sub Main()
  Dim d As Date
  d = DateSerial(2026, 3, 15)
  If Year(d) & "/" & Month(d) & "/" & Day(d) = "2026/3/15" Then Range("A1").Value = "ok"
  Range("A2").Value = Weekday(d)
  Dim masUno As Date
  masUno = DateAdd("m", 1, d)
  Range("A3").Value = masUno
  Range("A4").Value = DateDiff("d", d, DateSerial(2026, 3, 20))
  Range("A5").Value = DateDiff("yyyy", d, DateSerial(2028, 1, 1))
  Range("A6").Value = DateSerial(2026, 13, 1)
End Sub`);
    expect(r.ok).toBe(true);
    expect(cellValue(b, 'A1')).toBe('ok');
    expect(cellValue(b, 'A2')).toBe(1); // domingo, tipo 1
    expect(cellValue(b, 'A3')).toBe(utcToSerial(2026, 4, 15));
    expect(formatOf(b, 'A3')).toBe('date');
    expect(cellValue(b, 'A4')).toBe(5);
    expect(cellValue(b, 'A5')).toBe(2);
    expect(cellValue(b, 'A6')).toBe(utcToSerial(2027, 1, 1)); // los meses ruedan como en VBA
  });

  it('Date y Now usan options.now y String añade el espacio inicial', () => {
    const b = libro('Hoja1', [[null]]);
    run(b, `Sub Main()
  Range("A1").Value = Year(Date)
  If Str(5) = " 5" Then Range("A2").Value = "ok"
End Sub`, 'Main');
    expect(cellValue(b, 'A1')).toBe(2026);
    expect(cellValue(b, 'A2')).toBe('ok');
  });
});

// ───────────── protocolo de pasos ─────────────

describe('protocolo paso a paso de MacroRunner', () => {
  const CODIGO = `Sub Bucle()
  Dim i As Long
  For i = 1 To 2
    Range("A1").Value = i
  Next i
End Sub`;

  it('emite los números de línea en orden, incluidos For/Next repetidos', () => {
    const b = libro('Hoja1', [[null]]);
    const { events, lines } = lineSequence(b, CODIGO, 'Bucle');
    expect(lines).toEqual([2, 3, 4, 5, 3, 4, 5, 3]);
    expect(events.at(-1)).toEqual({ kind: 'done' });
    expect(cellValue(b, 'A1')).toBe(2);
  });

  it('la acción de macro se registra una vez al terminar con éxito', () => {
    const b = libro('Hoja1', [[null]]);
    lineSequence(b, CODIGO, 'Bucle');
    const macros = b.actions.filter(a => a.type === 'macro');
    expect(macros).toEqual([{ type: 'macro', name: 'Bucle', completed: true }]);
  });

  it('dirty se activa al cambiar la hoja y se puede limpiar; no recalcula por dentro', () => {
    const b = libro('Hoja1', [[null]]);
    const runner = new MacroRunner(b, CODIGO, { now: AHORA });
    runner.start('Bucle');
    expect(runner.dirty).toBe(false);
    runner.next(); // línea 2 (Dim): no escribe
    runner.next(); // línea 3 (For)
    runner.next(); // línea 4 (antes de escribir)
    expect(runner.dirty).toBe(false);
    runner.next(); // línea 5 (Next): la instrucción anterior ya escribió A1
    expect(runner.dirty).toBe(true);
    // La fórmula escrita por la macro no está recalculada: quien llama debe hacerlo al ver dirty.
    const b2 = libro('Hoja1', [[null]]);
    const r2 = new MacroRunner(b2, `Sub Bucle()\n  Range("A1").Formula = "=1+1"\nEnd Sub`, { now: AHORA });
    r2.start('Bucle');
    for (;;) {
      const ev = r2.next();
      if (ev.kind === 'done' || ev.kind === 'error') break;
    }
    expect(r2.dirty).toBe(true);
    expect(b2.sheets[0].cells.get('A1')?.value).toBeNull(); // pendiente del recálculo externo
    recalcBook(b2, AHORA);
    expect(b2.sheets[0].cells.get('A1')?.value).toBe(2);
  });

  it('variables() muestra las variables locales con su formato', () => {
    const b = libro('Hoja1', [[null]]);
    const runner = new MacroRunner(b, `Sub Vars()
  Dim i As Long
  Dim s As String
  Dim r As Range
  Dim vacia As Variant
  i = 1
  s = "hola"
  Set r = Range("B2:D3")
  Range("A1").Value = i
End Sub`, { now: AHORA });
    runner.start('Vars');
    let ev = runner.next();
    while (!(ev.kind === 'line' && ev.line === 9) && ev.kind !== 'done' && ev.kind !== 'error') {
      ev = runner.next();
    }
    const vars = runner.variables();
    const porNombre = new Map(vars.map(v => [v.name, v]));
    expect(porNombre.get('i')).toMatchObject({ name: 'i', value: '1', type: 'Long' });
    expect(porNombre.get('s')).toMatchObject({ name: 's', value: '"hola"', type: 'String' });
    expect(porNombre.get('r')).toMatchObject({ name: 'r', value: 'Range("B2:D3")', type: 'Range' });
    expect(porNombre.get('vacia')).toMatchObject({ name: 'vacia', value: 'Vacio', type: 'Variant' });
    void ev;
  });

  it('stop() aborta sin registrar la acción y next() devuelve done', () => {
    const b = libro('Hoja1', [[null]]);
    const runner = new MacroRunner(b, CODIGO, { now: AHORA });
    runner.start('Bucle');
    runner.next();
    runner.next();
    runner.stop();
    expect(runner.state()).toBe('stopped');
    expect(runner.next()).toEqual({ kind: 'done' });
    expect(runner.next()).toEqual({ kind: 'done' });
    expect(b.actions.filter(a => a.type === 'macro')).toEqual([]);
  });

  it('start() lanza si el módulo no compila o el procedimiento no existe', () => {
    const runner = new MacroRunner(libro('Hoja1', [[null]]), 'Sub Mal()\n  If 1 Then\nEnd Sub', {});
    const c = runner.compile();
    expect(c.ok).toBe(false);
    expect(() => runner.start('Mal')).toThrow(/Error de compilación/);
    const runner2 = new MacroRunner(libro('Hoja1', [[null]]), 'Sub Bien()\nEnd Sub', {});
    expect(() => runner2.start('Otro')).toThrow(/no existe/);
  });

  it('los errores en tiempo de ejecución emiten el evento error con línea', () => {
    const b = libro('Hoja1', [[null]]);
    const runner = new MacroRunner(b, `Sub Falla()
  Dim x As Long
  x = "abc"
End Sub`, { now: AHORA });
    runner.start('Falla');
    const eventos: StepEvent[] = [];
    for (;;) {
      const ev = runner.next();
      eventos.push(ev);
      if (ev.kind === 'done' || ev.kind === 'error') break;
    }
    const ultimo = eventos.at(-1);
    expect(ultimo).toMatchObject({ kind: 'error', line: 3 });
    if (ultimo?.kind === 'error') expect(ultimo.message).toContain("Error '13'");
    expect(b.actions.at(-1)).toMatchObject({ type: 'macro', name: 'Falla', completed: false });
    expect(runner.state()).toBe('error');
    expect(runner.next()).toEqual({ kind: 'done' });
  });

  it('los eventos salen siempre en orden: línea antes de la instrucción y salida después', () => {
    const salida: string[] = [];
    const b = libro('Hoja1', [[null]]);
    const runner = new MacroRunner(b, `Sub ConSalida()
  Debug.Print "uno"
  Range("A1").Value = 1
End Sub`, { now: AHORA });
    runner.start('ConSalida');
    const orden: string[] = [];
    for (;;) {
      const ev = runner.next();
      if (ev.kind === 'line') orden.push(`L${ev.line}`);
      else if (ev.kind === 'output') orden.push(`O:${ev.text.trim()}`);
      else {
        orden.push(ev.kind);
        break;
      }
      void salida;
    }
    expect(orden).toEqual(['L2', 'O:uno', 'L3', 'done']);
  });
});

// ───────────── casos de uso completos ─────────────

describe('casos de uso completos', () => {
  it('recorre una tabla, colorea vencidos y calcula totales con formato', () => {
    const b = libro('Hoja1', [
      ['Cliente', 'Importe'],
      ['Ana', 100],
      ['Luis', 250],
      ['Marta', 40],
    ]);
    const r = run(b, `Option Explicit

Sub Resumen()
  Dim ultima As Long
  Dim i As Long
  Dim total As Double
  ultima = Cells(Rows.Count, 2).End(xlUp).Row
  total = 0
  For i = 2 To ultima
    If Cells(i, 2).Value > 150 Then
      Cells(i, 1).Interior.Color = RGB(255, 199, 206)
      Cells(i, 2).Font.Bold = True
    End If
    total = total + Cells(i, 2).Value
  Next i
  Cells(ultima + 1, 2).Value = total
  Cells(ultima + 1, 2).NumberFormat = "$#,##0.00"
  With Range(Cells(1, 1), Cells(1, 2))
    .Font.Bold = True
    .HorizontalAlignment = xlCenter
  End With
  Range("D1").Value = "Total filas: " & (ultima - 1)
End Sub`, 'Resumen');
    expect(r.ok).toBe(true);
    expect(fillOf(b, 'A3')).toBe('#FFC7CE');
    expect(b.sheets[0].cells.get('B3')?.format.bold).toBe(true);
    expect(cellValue(b, 'B5')).toBe(390);
    expect(formatOf(b, 'B5')).toBe('currency');
    expect(cellValue(b, 'D1')).toBe('Total filas: 3');
    expect(b.actions.at(-1)).toMatchObject({ type: 'macro', completed: true });
  });

  it('Function recursiva clásica', () => {
    const b = libro('Hoja1', [[null]]);
    const r = run(b, `Function Factorial(ByVal n As Long) As Double
  If n <= 1 Then
    Factorial = 1
  Else
    Factorial = n * Factorial(n - 1)
  End If
End Function

Sub Main()
  Range("A1").Value = Factorial(6)
End Sub`, 'Main');
    expect(r.ok).toBe(true);
    expect(cellValue(b, 'A1')).toBe(720);
  });
});
