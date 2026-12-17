# Esquema de lecciones

Cada lección es un archivo JSON dentro de `content/lessons/`. `npm run db:seed` lo valida (con el
esquema de `shared/lesson.ts`) y lo carga en Postgres, donde se indexa para la búsqueda en lenguaje
natural. Cómo escribir una lección que enseñe: [guia-contenido.md](guia-contenido.md).

Reglas generales:

* Una lección por archivo, con el mismo nombre que su `id` (p. ej. `ordenar-varios-criterios.json`).
* Todo el texto visible para el usuario va en español neutro. Los identificadores y claves van en inglés.
* `npx tsx scripts/verify-lessons.ts` valida la estructura y comprueba que **cada reto se puede
  resolver**: aplica `solution` sobre la hoja inicial y exige que todas las `checks` pasen
  (`npm test` repite la comprobación para todo el catálogo, macros incluidas).
* Se pueden añadir lecciones sin tocar el código: archivos JSON en `content/lessons/` y volver a
  sembrar la base de datos.

## Forma completa

```jsonc
{
  "id": "ordenar-varios-criterios",
  "title": "Ordenar por varios criterios",
  "summary": "Ordena una tabla primero por categoría y, dentro de cada categoría, por importe.",
  "level": "basico" | "intermedio" | "avanzado",
  "category": "fundamentos" | "ordenar" | "formulas" | "texto-fechas" | "graficas" | "macros",
  "duration": 8,                        // minutos estimados
  "order": 5,                           // posición dentro de su categoría
  "tags": ["ordenar", "varios criterios", "sort"],
  "concepts": ["ordenar", "ordenar-multicriterio", "ordenar-desc"],
  "prerequisites": ["ordenar-basico"],
  "steps": [
    {
      "title": "El problema",
      "text": "Markdown ligero: **negrita**, `código`, listas con «- ».",
      "code": "=BUSCARV(A2;$E$2:$F$6;2;0)",
      "language": "formula" | "vba" | "text",
      "tip": "Texto destacado tipo «Consejo» o «Error común»."
    }
  ],
  "exercise": {
    "scenario": "Situación didáctica en una o dos frases.",
    "instructions": ["Selecciona el rango A1:E21", "Datos → Ordenar", "…"],
    "sheets": [
      {
        "name": "Ventas",
        "widths": { "A": 26, "B": 14 },
        "columnFormats": { "C": "currency" },
        "rows": [ ["Producto", "Categoría", "Importe"], ["Monitor", "Cómputo", 29691] ]
      }
    ],
    "vba": { "initialCode": "Sub Colorear()\n\nEnd Sub", "entryPoint": "Colorear" },
    "checks": [ { "type": "sorted", "description": "…", "detail": { } } ],
    "hints": ["Pista 1", "Pista 2"],
    "solution": "Texto breve que explica la solución (se muestra tras pedirlo)."
  },
  "solution": [ { "op": "sort", "range": "A1:E21", "headers": true,
                  "levels": [ { "column": "B", "direction": "asc" } ] } ]
}
```

* `title` ≤ 80 caracteres. `summary` = 1–2 frases (aparece en los resultados de búsqueda).
* `concepts` son identificadores del vocabulario controlado de `api/search/intent/lexicon.ts`
  (`npx tsx scripts/lexicon.ts` los lista; la siembra rechaza conceptos desconocidos: evita erratas).
* `steps` = 2–8 pasos (3–5 recomendado). Los tres primeros campos (`title`, `text`, `code`) son la teoría didáctica.
* `exercise` es opcional; sin él la lección es solo lectura. Con él, el reto se comprueba solo.
* `solution` (raíz) **no se muestra en la interfaz**; es lo que usan los tests y el botón
  «Aplicar solución».

## Celdas de una hoja

`rows` es una matriz fila × columna. Cada celda puede ser:

| Valor JSON                            | Significado                                                          |
| ------------------------------------- | -------------------------------------------------------------------- |
| `123`, `12.5`                         | Número                                                               |
| `"texto"`                             | Texto                                                                |
| `"=SUMA(A1:A3)"`                      | Fórmula (todo lo que empieza por `=`)                                |
| `true` / `false`                      | Lógico                                                               |
| `null`                                | Celda vacía (se salta)                                               |
| `{ … }`                               | Objeto con valor y/o formato, véase abajo                            |

Una cadena de solo espacios (`"   "`) se conserva como texto, igual que en Excel: la celda **no** está vacía
(`ESBLANCO` es falso, `CONTARA` la cuenta y el filtro «No vacías» la deja pasar). Sirve para enseñar a
limpiar datos con `ESPACIOS`.

Objeto de celda:

```jsonc
{ "v": 1499.5,        // valor; también acepta texto o lógico
  "format": "currency",   // "general" | "integer" | "decimal" | "currency" | "percent" | "date"
  "bold": true, "italic": true,
  "fill": "#FFC7CE",  // color de relleno, #RRGGBB
  "color": "#9C0006", // color de fuente
  "align": "left" }   // "left" | "center" | "right"
```

* Fechas: `{ "v": "15/03/2025", "format": "date" }` (formato `dd/mm/aaaa`).
* Un objeto sin `v` crea una celda **solo con formato**.
* `columnFormats` aplica un formato numérico a toda la columna en las filas de datos (desde la fila 2).
* La cuadrícula tiene 40 filas × 12 columnas (A–L) por hoja (los botones y atajos del simulador se
  describen en el README). Se pueden ampliar con
  `"gridRows": 60, "gridCols": 15` a nivel de hoja (máximo 200 × 30).

## Comprobaciones (`checks`)

Todas comparten `type` y `description` (lo que se le muestra al alumno cuando falla). El orden
de `checks` debe seguir al de `instructions`.

### `cells` — valores y fórmulas

```jsonc
{ "type": "cells", "description": "B2:B6 debe usar BUSCARV con la tabla bloqueada con $",
  "detail": { "cells": [ {
      "ref": "B2:B6",                 // celda o rango
      "value": ["Laura Mendoza", "…"],  // escalar, o lista (una por celda, por filas). null = vacía
      "tolerance": 0.01,              // solo números; por defecto 1e-6
      "formula": true,                // todas deben contener fórmula
      "template": "=BUSCARV(A2;$E$2:$F$6;2;0)", // fórmula exacta de la 1.ª celda; el resto se compara desplazada
      "uses": ["BUSCARV"],            // funciones que debe llamar (nombre ES o EN)
      "notUses": ["SI"],
      "contains": ["\\$E\\$2:\\$F\\$6"],  // regex (insensible a mayúsculas) sobre el texto de la fórmula
      "notContains": []
  } ] } }
```

Comparación de `value`: los números con `tolerance`; el texto sin distinguir mayúsculas, acentos ni
espacios de los extremos. `template` exige la misma fórmula normalizada (mayúsculas, sin espacios,
`;` como separador) y en las siguientes celdas la plantilla desplazada en modo relativo, igual que
al arrastrar el controlador de relleno.

### `sorted` — el rango está ordenado según niveles

```jsonc
{ "type": "sorted", "description": "Ordenado por Categoría (A→Z) y luego por Importe (mayor a menor)",
  "detail": {
    "rango": "A1:E21", "headers": true,
    "levels": [ { "column": "B", "direction": "asc" }, { "column": "E", "direction": "desc" } ],
    "integrity": true } }
```

* `column` es la letra **absoluta** de la hoja (no relativa al rango) y debe estar dentro del rango.
* `direction`: `asc` | `desc`. Orden de Excel: números < texto < FALSO < VERDADERO < errores; vacías al final.
* Ordenar por lista: `{ "column": "C", "direction": "asc", "by": "list", "order": ["Pequeño","Mediano","Grande"] }`.
* Ordenar por color de celda: `{ "column": "C", "direction": "asc", "by": "cellColor", "order": ["#FFC7CE"] }`
  (las celdas con esos rellenos van primero, en ese orden; el resto después).
* Orientación de izquierda a derecha: `"orientation": "leftToRight"` y los niveles usan `"row": 2` en vez de `column`.
* `integrity` (por defecto `true`): las filas de datos deben ser **las mismas filas de la hoja inicial**,
  solo en otro orden. Detecta el error clásico de ordenar una sola columna y desalinear los datos.

### `order` — una columna tiene exactamente esta secuencia

```jsonc
{ "type": "order", "description": "…",
  "detail": { "range": "A2:E21", "column": "A", "sequence": ["P03", "P01", "P07"] } }
```

### `format` — formato de un rango

```jsonc
{ "type": "format", "description": "B2:B5 en negrita",
  "detail": { "range": "B2:B5", "bold": true, "fill": "#FFC7CE", "format": "currency",
              "italic": true, "align": "center", "color": "#9C0006" } }
```

`fill` admite `"any"` (algún relleno) y `"none"` (sin relleno). Todas las propiedades son opcionales.

### `action` — el alumno usó una herramienta

```jsonc
{ "type": "action", "description": "Usa el botón Ordenar con toda la tabla seleccionada",
  "detail": { "action": "sort", "rangeCovers": "A1:E21" } }
{ "type": "action", "description": "Ejecuta la macro", "detail": { "action": "macro" } }
{ "type": "action", "description": "Usa Datos → Quitar duplicados",
  "detail": { "action": "removeDuplicates", "rangeCovers": "A1:C19" } }
```

* `action`: `sort` (cuadro Ordenar u orden rápido), `macro` (una macro terminó sin error en tiempo de ejecución),
  `removeDuplicates` (cuadro Datos → Quitar duplicados).
* `rangeCovers` (en `sort` y `removeDuplicates`): alguna operación abarcó al menos ese rango.

### `chart` — hay un gráfico con los datos esperados

```jsonc
{ "type": "chart", "description": "Gráfico de columnas agrupadas con 12 meses y dos series",
  "detail": { "type": "column", "rangeCovers": "A1:C13", "series": 2, "categories": 12 } }
```

* `type`: `column` (columnas agrupadas) | `bar` (barras horizontales) | `line` | `pie` (circular) | `combo`
  (columnas + línea con eje secundario). Si se omite, vale cualquier tipo.
* `rangeCovers`: el rango de datos del gráfico debe abarcar al menos ese rango.
* `series` / `categories`: número de series y de categorías que lee el gráfico (cada columna es una serie y
  cada fila una categoría, o al revés con «Series por filas»). Sirve para exigir, por ejemplo, dos años y 12 meses.
* `seriesInRows`: `false` (cada columna es una serie) o `true`.
* Las pistas las genera el motor (qué falta, cuántas series tiene el gráfico, qué rango toma).

### `filtered` — autofiltro activo con los criterios y las filas visibles esperadas

```jsonc
{ "type": "filtered", "description": "Solo se ve quien tiene más de 10 asistencias",
  "detail": { "rangeCovers": "A1:D16", "filters": [ { "column": "D", "op": "gt", "value": 10 } ],
              "visible": [1, 3, 4, 7] } }
```

* `rangeCovers`: el autofiltro debe abarcar al menos ese rango (encabezados incluidos).
* `filters`: criterios que deben estar aplicados; `column` es la letra absoluta, `op` uno de
  `eq`, `ne`, `gt`, `lt`, `gte`, `lte`, `begins`, `ends`, `contains`, `notContains`, `blanks`, `nonBlanks`,
  y `value` el texto o número comparado (opcional). La condición debe aparecer entre las del alumno.
* `visible`: valores (de la primera columna del rango, o de `keyColumn`) que deben ser exactamente las filas
  que siguen visibles, sin importar el orden. También hay `visibleCount` si solo importa cuántas.
* Ojo: para el filtro, una celda con solo espacios **no** está vacía (igual que en Excel). Para exigir
  «correo con contenido real» usa la función FILTRAR con `ESPACIOS(…)<>""` y compruébalo con `cells`.

### `code` — el código VBA contiene (o no) estas palabras

```jsonc
{ "type": "code", "description": "La macro debe usar un bucle For…Next",
  "detail": { "contains": ["For", "Next"], "notContains": [] } }
```

Palabras completas, sin distinguir mayúsculas, ignorando comentarios y cadenas.

### `select` — selección actual

```jsonc
{ "type": "select", "description": "Selecciona B2:D5", "detail": { "range": "B2:D5" } }
```

### `validator` — validador con nombre registrado en el frontend

```jsonc
{ "type": "validator", "description": "…", "detail": { "name": "sinDuplicados", "params": { } } }
```

Los nombres disponibles están en `src/engine/retos/validators.ts`.

## Solución (`solution`): lista de operaciones

```jsonc
[ { "op": "select", "range": "B2:D5" },
  { "op": "write", "cell": "E2", "value": "=C2*D2" },
  { "op": "copy", "from": "A1:D5", "to": "F1" },               // copia valores, fórmulas y formato; cut: true para cortar
  { "op": "fill", "from": "E2", "to": "E13" },                 // como arrastrar el controlador de relleno
  { "op": "format", "range": "B2:B5", "bold": true, "fill": "#FFC7CE", "format": "percent" },
  { "op": "clear", "range": "D2:D13", "what": "contents" },   // contents (por defecto) | formats | all
  { "op": "sort", "range": "A1:E21", "headers": true, "orientation": "topToBottom",
    "levels": [ { "column": "B", "direction": "asc" }, { "column": "E", "direction": "desc" } ] },
  { "op": "chart", "range": "A1:C13", "type": "column" },    // type: column | bar | line | pie | combo;
                                                               // seriesInRows y hasHeaders opcionales (false | true),
                                                               // anchor = celda de la esquina (por defecto, a la derecha de los datos)
  { "op": "filter", "range": "A1:D16" },                      // activa el autofiltro de la tabla
  { "op": "filter", "range": "A1:D16", "column": "D",         // criterio de una columna (hasta dos condiciones, Y u O)
    "conditions": [ { "op": "gt", "value": 10 } ], "conjunction": "and" },
  { "op": "filter", "range": "A1:D16", "column": "D", "values": ["Ventas", "Sistemas"] },  // lista de valores marcados
  { "op": "filter", "range": "A1:D16", "clear": true },       // quita los criterios (de todas las columnas o de `column`)
  { "op": "removeDuplicates", "range": "A1:C19", "headers": true, "columns": ["A"] },  // columns = las que definen el duplicado (opcional)
  { "op": "vba", "code": "Sub Colorear()\n…\nEnd Sub" },        // sustituye el código del editor
  { "op": "runMacro", "name": "Colorear" } ]                   // ejecuta hasta el final
```

Todas las operaciones aceptan `"sheet": "Nombre"` (por defecto, la primera hoja).

## Gráficos, autofiltro y duplicados en el simulador

* **Insertar → Insertar gráfico**: se elige el tipo (columna agrupada, barra, línea, circular, columna y línea),
  si las series van por columnas o por filas y si la primera fila y columna son encabezados; el rango se puede
  corregir y hay vista previa. El gráfico aparece a la derecha de los datos; se mueve arrastrando su título,
  se le cambia el tipo o se elimina desde su barra. En «columna y línea» la **última** serie va al eje secundario.
* **Datos → Filtro**: pone las flechas de autofiltro en los encabezados de la tabla detectada. Cada flecha abre
  la lista de valores (con búsqueda y «Seleccionar todo») y el filtro personalizado (dos condiciones con Y/O).
  Las filas que no cumplen se ocultan (no se borran); la barra de estado muestra «N de M registros encontrados».
  Varias columnas pueden filtrar a la vez (se suman como Y). Una celda con solo espacios **no** cuenta como vacía.
* **Datos → Quitar duplicados**: casillas de las columnas que definen el duplicado y aviso de cuántas filas se quitarán.

## Macros: subconjunto de VBA interpretado

El editor ejecuta un subconjunto de VBA suficiente para las lecciones:

* `Sub`/`Function`, `Dim`/`Const`/`Static`, `Option Explicit`, tipos `Long`, `Integer`, `Double`,
  `String`, `Boolean`, `Variant`, `Date`, `Object`, matrices `Dim a(n)`.
* Control: `If…Then…ElseIf…Else…End If`, `For…To…Step…Next`, `For Each…In…Next`,
  `Do While/Until…Loop`, `Do…Loop While/Until`, `While…Wend`, `With…End With`, `Exit For/Do/Sub/Function`,
  `On Error Resume Next` / `On Error GoTo 0`.
* Objetos: `Range`, `Cells`, `Worksheets`, `ActiveSheet`, `Selection`, `ActiveCell`, `ThisWorkbook`,
  `Application.WorksheetFunction` y funciones de hoja por su nombre inglés (`Sum`, `CountIf`…).
* Miembros: `.Value`, `.Formula`, `.Text`, `.Row`, `.Column`, `.Count`, `.Address`, `.Offset`, `.Resize`,
  `.Cells`, `.Rows`, `.Columns`, `.End(xlUp… )`, `.CurrentRegion`, `.Interior.Color`,
  `.Interior.ColorIndex`, `.Font.Bold/Color/Italic`, `.NumberFormat`, `.HorizontalAlignment`,
  `.Clear`, `.ClearContents`, `.ClearFormats`, `.Select`, `.Copy`, `.Cut`, `.Delete`, `.Sort`, `.AutoFit`.
* Funciones: `MsgBox`, `InputBox`, `RGB`, `IIf`, `Array`, `UBound`, `LBound`, `IsEmpty`, `IsNull`,
  `IsNumeric`, `Len`, `Left`, `Right`, `Mid`, `InStr`, `Trim`, `UCase`, `LCase`, `Replace`, `Split`,
  `Join`, `Chr`, `Asc`, `Str`, `Val`, `CInt`, `CLng`, `CDbl`, `CStr`, `CBool`, `Format`, `Int`, `Fix`,
  `Abs`, `Round`, `Sqr`, `Rnd`, `Year`, `Month`, `Day`, `Date`, `Now`, `DateAdd`, `Debug.Print`,
  constantes `vbCrLf`, `vbYesNo`, `vbYes`, `vbNo`, `xlUp`, `xlDown`, `xlToLeft`, `xlToRight`, `xlYes`,
  `xlNo`, `xlAscending`, `xlDescending` y `xlCenter`.

Las macros se ejecutan paso a paso sobre la hoja: cada instrucción se resalta y la hoja se actualiza,
así el alumno ve qué hace cada línea. Los colores de `Interior.Color` son el Long de VBA
(`R + G*256 + B*65536`), que el validador compara con el `fill` `#RRGGBB` de la celda.
