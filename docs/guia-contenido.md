# Guía para escribir lecciones

Cada lección es un archivo JSON en `content/lessons/`, con el mismo nombre que su `id`
(p. ej. `ordenar-varios-criterios.json`). El esquema completo y el significado de cada
comprobación están en [esquema-lecciones.md](esquema-lecciones.md); esta guía explica cómo se
escribe una lección **que enseñe** y que pase las pruebas automáticas.

## Herramientas

| Comando | Qué hace |
| --- | --- |
| `npx tsx scripts/verify-lessons.ts <prefijo>` | Valida el JSON y los conceptos, comprueba que el reto **no** esté resuelto al abrirlo y que `solution` lo resuelva. Ejecuta las macros de la solución de corrido (respondiendo «Aceptar» a sus cuadros de diálogo). Debe imprimir `✓`. |
| `npx tsx scripts/functions.ts` | Las 100 funciones que entiende el motor (nombre en español / inglés y firma). Solo usa funciones de esta lista. |
| `npx tsx scripts/lexicon.ts` | Vocabulario de conceptos (`id`, etiqueta, categoría). `concepts` solo admite estos ids. |
| `npm test` | Prueba de solubilidad de todo el catálogo + motor. |
| `npm run db:seed` | Carga las lecciones en la base de datos (valida de nuevo). |

## Reglas de contenido

* **Español neutro** (México/Latinoamérica), con «tú». Tono cercano y directo; se explica el
  *porqué*, no solo los clics.
* **Fórmulas siempre en Excel en español**: nombres de función en español, `;` como separador,
  `VERDADERO`/`FALSO`, errores como `#N/D`. La interfaz las traduce sola al inglés cuando el
  alumno activa «Excel en inglés».
* `summary` (1–2 frases) es lo que usa el buscador: escríbela en lenguaje natural, con las
  palabras que usaría alguien que busca la solución («quitar espacios de más», «ordenar por
  dos columnas»).
* `tags` en minúsculas: sinónimos en español y términos en inglés que alguien podría teclear
  (`sort`, `vlookup`).
* `steps` (3–5): cada paso con `title`, `text` y, si aplica, `code` (`language`:
  `formula` | `vba` | `text`) y `tip`. Un arco que funciona:
  1. **El problema**: cuándo hace falta y qué sale si no se sabe.
  2. **Cómo se hace**: procedimiento numerado, con los datos del reto.
  3. **Cómo funciona por dentro** o variantes.
  4. **Error común** (en `tip` el consejo que lo evita).
* **Dialecto de texto** (markdown ligero): párrafos, pasos numerados `1. `, viñetas `- `,
  `**negrita**` para términos de la interfaz de Excel (se traducen al cambiar el idioma de
  Excel), `código en línea` para fórmulas, funciones y direcciones (se traducen BUSCARV ⇄
  VLOOKUP), «comillas angulares» para textos de botones y opciones, `A → B` para rutas de menú.
* `exercise`: `scenario` (situación de trabajo realista), `instructions` (3–6 pasos, **en el
  mismo orden que las comprobaciones**), `sheets`, `checks`, `hints` (3 pistas, de vaga a casi
  la respuesta) y `solution` (1–3 frases que explican la solución, se muestran cuando el alumno
  las pide).
* `solution` (raíz) es la lista de operaciones que resuelve el reto **usando solo lo que
  enseña la lección** (si la lección es del cuadro Ordenar, usa `sort`; si es de fórmulas,
  `write` + `fill`). No se muestra en la interfaz: la usan las pruebas y el botón
  «Aplicar solución».
* `prerequisites`: ids de lecciones que existen (o de las que ya están planeadas). Deben quedar
  **antes** que la lección en el recorrido: en una categoría anterior de `CATEGORY_ORDER` o con un
  `order` menor dentro de la misma. No uses una función o herramienta que solo se explica después.
* `order` y `level`: dentro de cada categoría, agrupa `basico`, luego `intermedio` y al final
  `avanzado`; una lección básica no debe aparecer después de una avanzada. El recorrido de
  categorías es fundamentos → fórmulas → texto/fechas → ordenar/filtrar → gráficas → macros.

## Datos del reto

* Tablas realistas de 8–25 filas con encabezados en la fila 1 (una tiendita, una escuela, un
  almacén, un consultorio…). Los números deben dar resultados con sentido.
* Fechas: `{ "v": "15/03/2025", "format": "date" }`. Dinero y porcentajes: `columnFormats`.
* **Rellenos**: usa solo colores de la paleta del simulador, en minúsculas o mayúsculas
  indistinto: `#FFFF00` (amarillo), `#92D050` (verde), `#00B0F0` (azul), `#FFC000` (naranja),
  `#FF0000` (rojo), `#BFBFBF` (gris), `#0070C0` (azul oscuro), `#7030A0` (morado).
* Formatos numéricos disponibles: `general`, `integer`, `decimal`, `currency`, `percent`, `date`.
* Evita que el alumno tenga que teclear acentos o caracteres raros en celdas; si hace falta,
  dilo en la instrucción.

## Comprobaciones

* 3–5 comprobaciones, una por objetivo; primero las del resultado y al final las del método
  (p. ej. `action` para «usó el cuadro Ordenar con toda la tabla», o `cells` con `uses` /
  `contains` para «la fórmula usa `$`»).
* `description` se le muestra al alumno como una lista de tareas: redáctala como
  «C2:C13 tiene el total con una fórmula que usa SUMA».
* Las fórmulas se comparan por nombre canónico de función (BUSCARV y VLOOKUP son la misma), sin
  distinguir mayúsculas ni espacios. `contains` / `template` son expresiones regulares sobre el
  texto de la fórmula: escapa `$` como `\\$`.
* `sorted` lleva `integrity` activado: las filas deben ser las mismas, solo en otro orden.
  Detecta el error de ordenar una sola columna.
* Los validadores con nombre están en `src/engine/retos/validators.ts`
  (`ordenCompleta`, `sinDuplicados`) y se usan con
  `{ "type": "validator", "detail": { "name": "ordenCompleta", "params": { "range": "A1:E21" } } }`.
* Un reto con varios pasos de selección solo puede comprobar la **selección final**.

## Niveles

* `basico`: se resuelve con una herramienta o una fórmula sencilla.
* `intermedio`: combina dos ideas (varios criterios, fórmula + relleno, lista personalizada).
* `avanzado`: fórmulas de matriz, macros con bucles y condiciones, varias hojas.

## Retos con gráficos, filtros y duplicados

* **Gráficos** (categoría `graficas`): el alumno selecciona la tabla con encabezados y usa **Insertar** →
  **Insertar gráfico**. Comprueba con `chart` (tipo, rango, series y categorías esperados) y añade un `cells`
  de integridad: la gráfica lee los datos, no los cambia. Explica cómo Excel lee el rango (categorías en la
  primera columna, una serie por columna con su color) y qué hacer en Excel real (Insertar → Gráficos → …).
* **Autofiltro** (categoría `ordenar`): **Datos** → **Filtro**, flecha de la columna, «Filtro personalizado».
  Comprueba con `filtered` (criterios y filas visibles) más un `cells` de integridad: filtrar oculta, no borra.
  Varios criterios a la vez = un `filters` por columna.
* **Quitar duplicados**: **Datos** → **Quitar duplicados** marcando las columnas que definen el duplicado.
  Comprueba el resultado con `cells` (las filas que quedan y que debajo no hay nada) y el método con `action`.
* Los datos del reto deben hacer **visible** el error que enseñas: correos con solo espacios para el filtro
  «No vacías», apellidos que empiezan con la misma letra pero no cumplen el otro criterio, un cliente capturado
  con otro nombre para que solo la columna de correo detecte el duplicado.
