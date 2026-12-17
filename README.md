# Aprende Excel

Lecciones interactivas de Excel **en español** con **búsqueda en lenguaje natural**. Escribe lo que
quieres hacer («ordenar por varios criterios», «quitar espacios de más», «macro para colorear
filas») y la app te lleva a la lección, donde lees la teoría y lo practicas en una **hoja de Excel
simulada** con un reto que se comprueba solo.

## Qué incluye

- **Buscador híbrido** en Postgres: un intérprete de la consulta (75 conceptos de Excel, léxico con
  erratas, nombres de función en español e inglés) + búsqueda por texto (tsvector), por parecido
  (trigramas) y, si activas pgvector, por significado (embeddings). Explica por qué coincide cada
  resultado y admite cuando todavía no hay lección de un tema.
- **52 lecciones** con reto práctico: 9 de fundamentos, 14 de ordenar y filtrar (incluidos autofiltro,
  varios criterios, quitar duplicados y FILTRAR), 10 de fórmulas, 7 de texto y fechas, 4 de gráficas y 8 de
  macros. Cada reto se comprueba en vivo y tiene pistas progresivas.
- **Simulador de Excel** en el navegador: hoja con selección y controlador de relleno, barra de
  fórmulas, cinta (Inicio, Insertar, Datos, Fórmulas), cuadro **Ordenar** con niveles, colores y listas
  personalizadas, **gráficos** (columnas agrupadas, barras, líneas, circulares y columnas + línea con eje
  secundario) que se dibujan desde un rango y se pueden mover, **autofiltro** por columna con lista de valores
  y filtro personalizado, **quitar duplicados**, cuadro **Insertar función**, autocompletado de funciones y
  más de 100 funciones (BUSCARV, BUSCARX, SI, INDICE + COINCIDIR, ORDENAR, FILTRAR…).
- **Interruptor de idioma de Excel (español / inglés)**: las lecciones se escriben una sola vez y
  la app traduce fórmulas, nombres de función, separadores, errores y términos de la interfaz según
  el Excel que uses (`BUSCARV(A2;B:C;2;FALSO)` ⇄ `VLOOKUP(A2,B:C,2,FALSE)`).
- **Macros con depurador**: intérprete de VBA que ejecuta la macro de corrido o **paso a paso**,
  actualizando la hoja después de cada línea, con panel de variables, ventana Inmediato y
  MsgBox/InputBox.
- **Explicador de fórmulas** (<http://localhost:5173/#/explicar>): pega cualquier fórmula y la app la
  colorea (cada función con su color, cada referencia con el suyo, cada parte de primer nivel con su
  fondo), la cuenta en palabras con los mismos colores, dice si es válida y muestra cómo la calcula
  Excel paso a paso con los valores de una hoja de ejemplo que puedes editar. Desde el simulador se
  abre con el botón de la barra de fórmulas y explica la fórmula con los datos del reto.
- **Progreso** por navegador (lecciones completadas, favoritos, última lección) guardado en Postgres.

## Inicio rápido (desarrollo local)

Requisitos: Node 22 o superior, PostgreSQL 14 o superior con permiso para crear las extensiones
`pg_trgm` y `unaccent` (las crea la primera migración), y `pgvector` si quieres búsqueda semántica
(opcional).

```bash
npm install

# Cadena de conexión en .dev.vars (no se sube al repositorio)
echo 'DATABASE_URL=postgres://usuario:contraseña@127.0.0.1:5432/aprende_excel' > .dev.vars

npm run db:setup   # crea la base si no existe y aplica las migraciones
npm run db:seed    # valida y carga content/lessons en Postgres
npm run dev        # API en http://127.0.0.1:8787 y web en http://localhost:5173
```

Abre <http://localhost:5173>. Con Bun usa `bun install` y `bun run <script>` de la misma forma.

Para probar desde otro dispositivo de la red local, abre `http://<IP-de-tu-PC>:5173`: la web y el API
escuchan en `0.0.0.0`, y `/api` sigue pasando por el proxy de Vite. Si Windows bloquea la conexión,
permite **Node.js** en el firewall para redes privadas.

## Scripts

| Comando | Qué hace |
| --- | --- |
| `npm run dev` | API (Node) + web con recarga automática |
| `npm run build` / `npm run preview` | Compila la web y el Worker / sirve el resultado |
| `npm run typecheck` | `tsc` estricto sobre todo el proyecto |
| `npm test` | Motor, buscador, intérprete VBA, explicador de fórmulas y solubilidad de cada lección |
| `npm run verify [prefijo]` | Comprueba lecciones rápido (esquema, reto sin resolver de inicio, solución que lo resuelve) |
| `npm run db:setup` / `db:seed` / `db:generate` / `db:studio` | Migraciones, carga de contenido, generación de migraciones, visor de Drizzle |
| `npm run lexicon` / `npm run functions` | Lista los conceptos válidos / las funciones que entiende el motor |
| `npm run deploy` | Publica en Cloudflare Workers (ver «Despliegue») |

## Arquitectura

```
navegador ── React 19 + shadcn/ui (src/)
                 │  /api/*
                 ▼
             Hono (api/app.ts)  ── mismo código en los dos entornos
               ├── api/entries/node.ts     desarrollo (Node, @hono/node-server)
               └── api/entries/workers.ts  producción (Cloudflare Workers)
                 │
                 ▼
             Postgres (Neon en producción, directo o vía Hyperdrive)
               lessons · concepts · lesson_progress · user_state · lesson_embeddings
```

- El API es agnóstico de la plataforma; solo cambia el punto de entrada.
- **Drizzle ORM** con migraciones SQL en `drizzle/` (`drizzle-kit`). `lesson_embeddings` se crea
  solo si la base tiene `pgvector` (migración condicional).
- En desarrollo, Vite sirve la web y reenvía `/api` al API de Node.

### Búsqueda (`/api/search?q=`)

1. **Intención** (`api/search/intent/`): normaliza y lematiza en español, detecta conceptos del
   léxico (con frases, parentesco y sinónimos), reconoce nombres de función en cualquier idioma y
   corrige erratas («buscarg» → BUSCARV).
2. **Recuperación** en Postgres, una consulta por capa: texto (`tsvector` con pesos: título >
   etiquetas > resumen > cuerpo), trigramas (`pg_trgm word_similarity`) y vectores
   (`@cf/baai/bge-m3` con Workers AI, si está disponible).
3. **Fusión** por Reciprocal Rank Fusion + impulso por conceptos. Los resultados con pocas palabras
   de la consulta se descartan, y si se entendió el tema pero no hay lección, la respuesta lo dice
   en `note` en vez de devolver ruido.

La búsqueda semántica se activa sola si el Worker tiene el binding `AI` y la base tiene
`lesson_embeddings`; para calcular los vectores: `POST /api/admin/reindex` con la cabecera
`Authorization: Bearer <ADMIN_SECRET>`.

### Motor de Excel (`src/engine/`)

- `model/`: hoja, celdas, formatos y operaciones (escribir, rellenar series, copiar, ordenar, borrar,
  quitar duplicados), autofiltro (`filter.ts`) y gráficos (`charts.ts`). Registra las acciones del alumno.
- `evaluator/`: analizador y evaluador de fórmulas con los dos idiomas, `;` o `,`, matrices
  dinámicas con derrame (ORDENAR, FILTRAR, UNICOS… y cualquier función escalar aplicada a un rango,
  como `IZQUIERDA(C2:C16;1)`) y detección de referencias circulares.
- `retos/`: sesión de un reto (deshacer/rehacer), comprobaciones y validadores, y reproducción de
  soluciones (lo usan las pruebas y el botón «Aplicar solución»).
- `vba/`: intérprete de VBA paso a paso (`MacroRunner`) y síncrono (`runMacroSync`).
- `explain.ts`: el explicador de fórmulas. A partir de la misma fórmula ya analizada produce la frase
  en español (respeta la jerarquía de operadores y pone paréntesis donde Excel los necesita), el color
  de cada función y de cada referencia, las partes de primer nivel y los pasos del cálculo con sus
  valores.
- `profile.ts`: el **perfil de aplicación**. Hoy hay uno, Excel, con dos idiomas. Google Sheets
  sería otro perfil (otras funciones, otros errores): se añade a `profileFor` y a los términos de
  la interfaz sin tocar las lecciones.

## Contenido

Cada lección es un archivo JSON en `content/lessons/`. Lee la
[guía para escribir lecciones](docs/guia-contenido.md) y el
[esquema completo](docs/esquema-lecciones.md). Después de añadir o cambiar una:

```bash
npm run verify            # o: npm run verify -- ordenar-
npm test
npm run db:seed
```

## Despliegue (Cloudflare Workers + Neon)

La publicación usa **Hyperdrive** para conectar el Worker con Neon: evita compartir sockets TCP entre
solicitudes y gestiona el pooling. El API local de Node puede seguir usando la URL de Neon directamente.
El dominio de producción es **aprendeexcel.jorjoso.dev**, dentro de la misma zona de Cloudflare que alapar.

1. Crea la base en Neon y guarda su cadena en `.dev.vars` como `DATABASE_URL`.
2. Aplica migraciones y carga contenido: `npm run db:setup && npm run db:seed`.
3. En GitHub, configura estos secretos del repositorio:
   - `CLOUDFLARE_API_TOKEN` y `CLOUDFLARE_ACCOUNT_ID` (para `cf deploy`).
   - `DATABASE_URL` (para la siembra y como respaldo directo; usa la cadena **pooled** de Neon).
   - `DATABASE_URL_UNPOOLED` (recomendado para migraciones; si falta, se usa la anterior).
   - `ADMIN_SECRET` (opcional, solo si vas a calcular embeddings con `/api/admin/reindex`).
4. Cada `push` a `main` ejecuta typecheck, verificación de lecciones, pruebas y build; si todo pasa,
   aplica migraciones/siembra y despliega. También puedes lanzarlo con **Run workflow**.

`cloudflare.config.ts` declara el dominio personalizado, Hyperdrive y los bindings secretos. La zona
`jorjoso.dev` debe estar en la misma cuenta de Cloudflare. Después de cada despliegue, el workflow
publica los secretos con `wrangler secret put`, sin escribirlos en el repositorio.

Para publicar manualmente: `npx cf auth login`, `npm run deploy` y, si cambiaron los secretos,
`printf '%s' "$DATABASE_URL" | npx wrangler secret put DATABASE_URL --name aprende-excel`.
El script compila y ejecuta `cf deploy --prebuilt`. `wrangler.jsonc` complementa la configuración para
Hyperdrive y comandos de Wrangler; la compilación y el despliegue usan `cloudflare.config.ts` y `cf`.

## Limitaciones conocidas

- Sin `pgvector` (el caso del Postgres local de desarrollo) no hay capa semántica; texto y
  trigramas bastan para el catálogo actual.
- El simulador no es Excel: no cambia ancho de columnas, no inserta filas ni columnas, no tiene autocorrección,
  sus gráficos son una versión simplificada (cinco tipos, colores fijos por serie, en «columna y línea» la última
  serie es la que va al eje secundario) y su VBA es un subconjunto (sin `Select Case`, clases ni formularios).
  El autofiltro no reordena ni copia lo visible: solo oculta filas (para extraerlas está FILTRAR).
- El editor de VBA ejecuta la macro sobre la hoja del reto; no hay acceso a otros libros.
- El explicador entiende las funciones del motor (más de 100) y redacta la frase en español; con Excel
  en inglés traduce los nombres de función y avisa si escribiste una en el otro idioma. No explica macros.
- La traducción al inglés de la interfaz cubre los términos del diccionario de `profile.ts`; el
  texto explicativo de las lecciones siempre está en español.
- El progreso se identifica con un id anónimo guardado en el navegador (sin cuentas).

## Estructura

```
api/            API Hono, esquema Drizzle y buscador
content/        lecciones (JSON)
docs/           esquema de lecciones y guía de contenido
drizzle/        migraciones SQL
scripts/        siembra, verificación y utilidades
shared/         esquemas zod y tipos compartidos
src/engine/     motor de hoja, evaluador, retos, VBA y perfil de idioma
src/components/ interfaz (portada, lección, simulador, diálogos, editor VBA, explicador de fórmulas)
test/           pruebas con vitest
```
