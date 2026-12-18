# Aprende Excel

**Español** | [English](README.en.md)

> Aprende Excel haciendo: lecciones en español, ejercicios que se corrigen solos y una hoja de cálculo que funciona en el navegador.

[![CI/CD](https://github.com/JS-Taiyou/aprende-excel/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/JS-Taiyou/aprende-excel/actions/workflows/ci.yml)
![52 lecciones](https://img.shields.io/badge/52-lecciones-brightgreen)
![338 pruebas](https://img.shields.io/badge/338-pruebas-blue)

**[Abrir la aplicación](https://aprendeexcel.jorjoso.dev)**

## Qué es

Aprende Excel es una aplicación full-stack para practicar Excel en español. El buscador entiende consultas como «ordenar por varios criterios», «quitar espacios de más» o «macro para colorear filas». Cada lección combina una explicación breve con un reto dentro de una hoja simulada: no hace falta tener Excel instalado ni crear una cuenta.

Está pensada para las tareas que aparecen en un trabajo de oficina: ordenar y filtrar datos, cruzar tablas, limpiar texto, trabajar con fechas, crear gráficas y automatizar acciones con macros.

## Qué incluye

- **52 lecciones con ejercicios comprobables**: 9 de fundamentos, 14 de ordenar y filtrar, 10 de fórmulas, 7 de texto y fechas, 4 de gráficas y 8 de macros. Los retos se comprueban en vivo y ofrecen pistas progresivas.
- **Simulador de hoja de cálculo**: selección, controlador de relleno, barra de fórmulas, cinta de opciones, formato, ordenación por niveles, autofiltros, gráficos y eliminación de duplicados.
- **Más de 100 funciones**, entre ellas BUSCARV, BUSCARX, SI, INDICE + COINCIDIR, ORDENAR y FILTRAR. El evaluador entiende referencias, matrices dinámicas, derrames y referencias circulares.
- **Excel en español o inglés**: cambia nombres de función, separadores, errores y términos de la interfaz sin duplicar las lecciones. Por ejemplo, `BUSCARV(A2;B:C;2;FALSO)` se convierte en `VLOOKUP(A2,B:C,2,FALSE)`.
- **Editor y depurador de VBA**: ejecuta macros de corrido o paso a paso, con panel de variables, ventana Inmediato, MsgBox e InputBox.
- **Explicador de fórmulas**: colorea funciones y referencias, describe la fórmula en palabras y muestra el cálculo paso a paso con datos editables.
- **Progreso por navegador**: lecciones completadas, favoritas y última lección guardados en Postgres mediante un identificador anónimo.

## Stack técnico

| Capa | Tecnología |
| --- | --- |
| Frontend | React 19, TypeScript, Tailwind CSS 4, shadcn/ui y Radix UI |
| Build y pruebas | Vite 8, Vitest, TypeScript estricto |
| API | Hono, con el mismo código para Node y Cloudflare Workers |
| Datos | PostgreSQL, Drizzle ORM y Neon en producción |
| Búsqueda | Intérprete de intención, `tsvector`, `pg_trgm` y Reciprocal Rank Fusion |
| Infraestructura | Cloudflare Workers, Hyperdrive y despliegue automático con GitHub Actions |

## Detalles de ingeniería

- **Motor de Excel escrito en TypeScript**: incluye modelo de hoja, operaciones de edición, analizador y evaluador de fórmulas, gráficos, retos con deshacer/rehacer y un intérprete de VBA. No depende de Excel ni de un servicio externo para practicar.
- **Contenido ejecutable**: cada lección es un JSON con datos, reto, pistas y solución. Las pruebas comprueban que la hoja inicial no esté resuelta y que la solución sí complete el ejercicio. Así, un cambio de contenido puede fallar en CI antes de llegar a producción.
- **Búsqueda híbrida**: un léxico de 75 conceptos reconoce intenciones, nombres de función en dos idiomas y erratas. Postgres aporta búsqueda por texto y similitud con trigramas; Reciprocal Rank Fusion combina las capas y la respuesta explica por qué coincide cada resultado.
- **Dos runtimes sin duplicar el API**: Hono comparte rutas y lógica entre Node y Workers. En producción, Hyperdrive mantiene el pool de Neon y cada petición abre su propio `pg.Client`, evitando sockets compartidos entre solicitudes.
- **CI/CD con despliegue real**: cada pull request ejecuta typecheck, verificación de contenido, pruebas y build. Un push a `main` también aplica migraciones, carga el catálogo y despliega el Worker y el dominio personalizado.

## Arquitectura

```text
navegador ── React 19 + shadcn/ui (src/)
                 │  /api/*
                 ▼
             Hono (api/app.ts)
               ├── api/entries/node.ts     desarrollo (Node)
               └── api/entries/workers.ts  producción (Cloudflare Workers)
                 │
                 ▼
        Postgres local / Neon + Hyperdrive
        lessons · concepts · lesson_progress · user_state
```

### Búsqueda (`/api/search?q=`)

1. **Intención** (`api/search/intent/`): normaliza y lematiza español, detecta conceptos, reconoce funciones en español o inglés y corrige erratas como «buscarg».
2. **Recuperación**: consulta texto con `tsvector` y similitud con `pg_trgm`.
3. **Fusión**: combina los rankings y prioriza los conceptos entendidos. Si el tema está claro pero todavía no existe una lección, lo indica en `note` en vez de devolver resultados irrelevantes.


### Motor de Excel (`src/engine/`)

- `model/`: hoja, celdas, formatos, edición, series, ordenación, autofiltros y gráficos.
- `evaluator/`: parser y evaluador bilingüe, separadores `;` o `,`, matrices dinámicas y referencias circulares.
- `retos/`: sesiones, validadores, historial y reproducción de soluciones.
- `vba/`: intérprete de VBA síncrono y paso a paso.
- `explain.ts`: explicación, coloreado y cálculo de fórmulas.
- `profile.ts`: perfil de aplicación e idioma; un perfil futuro de Google Sheets no obligaría a reescribir las lecciones.

## Ejecutar en local

Requisitos: Node 22 o superior y PostgreSQL 14 o superior, con permiso para crear `pg_trgm` y `unaccent`. Solo necesitas `pgvector` si quieres experimentar con la capa semántica descrita más abajo; no es necesario para usar la app.

```bash
git clone https://github.com/JS-Taiyou/aprende-excel.git
cd aprende-excel
npm install

# Sustituye usuario y contraseña por los de tu Postgres local.
echo 'DATABASE_URL=postgres://usuario:TU_PASSWORD@127.0.0.1:5432/aprende_excel' > .dev.vars

npm run db:setup   # crea la base si no existe y aplica migraciones
npm run db:seed    # valida y carga content/lessons
npm run dev        # API en :8787 y web en :5173
```

Abre <http://localhost:5173>. `.dev.vars` está ignorado por git. Con Bun, usa `bun install` y `bun run <script>`.

Para probar desde otro dispositivo de la red local, abre `http://<IP-de-tu-PC>:5173`. La web y el API escuchan en `0.0.0.0`; si Windows bloquea la conexión, permite Node.js en el firewall para redes privadas.

## Comandos

| Comando | Qué hace |
| --- | --- |
| `npm run dev` | API de Node y web con recarga automática |
| `npm run build` / `npm run preview` | Compila web y Worker / sirve el resultado |
| `npm run typecheck` | TypeScript estricto sobre todo el proyecto |
| `npm test` | Ejecuta la suite completa de Vitest |
| `npm run verify [prefijo]` | Comprueba esquema y solubilidad de las lecciones |
| `npm run db:setup` / `db:seed` | Aplica migraciones / carga el catálogo |
| `npm run db:generate` / `db:studio` | Genera migraciones / abre Drizzle Studio |
| `npm run lexicon` / `npm run functions` | Lista conceptos / funciones del motor |
| `npm run deploy` | Compila y publica en Cloudflare Workers |

## Pruebas y calidad

```bash
npm run typecheck
npm run verify
npm test
```

La suite tiene **338 pruebas** para el motor, evaluador, buscador, intérprete de intención, VBA, explicador de fórmulas, referencias, API y solubilidad de las lecciones. No necesita una base de datos para la mayoría de los casos. La verificación de contenido comprueba las **52 lecciones** de forma independiente.

## Escribir lecciones

Cada lección vive en `content/lessons/`. La [guía de contenido](docs/guia-contenido.md) explica el formato y el [esquema de lecciones](docs/esquema-lecciones.md) documenta todos los campos.

Después de añadir o editar una lección:

```bash
npm run verify            # o npm run verify -- ordenar-
npm test
npm run db:seed
```

## Despliegue

La aplicación está publicada en **https://aprendeexcel.jorjoso.dev**. Cloudflare Workers se conecta a Neon mediante Hyperdrive; el API local de Node puede usar una URL directa de Postgres.

Cada push a `main` ejecuta las comprobaciones, aplica migraciones y siembra, despliega y publica los secretos del Worker. El workflow también se puede lanzar manualmente con **Run workflow**.

Secretos necesarios en GitHub:

- `CLOUDFLARE_API_TOKEN` y `CLOUDFLARE_ACCOUNT_ID`.
- `DATABASE_URL`, con la cadena pooled de Neon.
- `DATABASE_URL_UNPOOLED`, recomendada para migraciones.
- `ADMIN_SECRET`, opcional; solo para la futura reindexación de embeddings.

`cloudflare.config.ts` declara el dominio, Hyperdrive y los bindings. Tras el despliegue, CI publica los secretos con `wrangler secret put`; nunca los escribe en el repositorio. Para un despliegue manual: `npx cf auth login` y `npm run deploy`.

## Limitaciones conocidas

- El simulador no pretende reemplazar Excel: no cambia el ancho de columnas, no inserta filas o columnas y no tiene autocorrección.
- Los gráficos son una versión simplificada de cinco tipos. El autofiltro solo oculta filas; no reordena ni copia lo visible.
- VBA es un subconjunto sin `Select Case`, clases, formularios ni acceso a otros libros.
- El explicador entiende las funciones del motor, pero no explica macros.
- Las lecciones y explicaciones están en español. El selector de idioma traduce fórmulas y términos de Excel, no el contenido de las lecciones.
- El progreso usa un identificador anónimo del navegador. No hay cuentas ni sincronización entre dispositivos.

## Capacidades preparadas, no activas

El código incluye una capa opcional de embeddings con pgvector y Workers AI (`@cf/baai/bge-m3`). Neon ya tiene la extensión y la tabla `lesson_embeddings`, y el Worker tiene el binding `AI`, pero **no se han generado embeddings**. Esta capa no interviene en los resultados actuales ni se presenta como una función usable de producción.

Queda como trabajo futuro ejecutar `/api/admin/reindex` y evaluar si la búsqueda semántica mejora los resultados antes de darla por disponible.

## Próximos pasos

- [x] Simulador, retos, buscador y explicador de fórmulas.
- [x] Despliegue con CI/CD y dominio personalizado.
- [ ] Ampliar el catálogo con más casos de trabajo de oficina.
- [ ] Cuentas opcionales para sincronizar el progreso entre dispositivos.
- [ ] Generar embeddings y medir si la búsqueda semántica mejora los resultados.
- [ ] Más compatibilidad de VBA y nuevos perfiles de hoja de cálculo.

## Estructura

```text
api/            API Hono, esquema Drizzle y buscador
content/        lecciones en JSON
docs/           esquema de lecciones y guía de contenido
drizzle/        migraciones SQL
scripts/        siembra, verificación y utilidades
shared/         esquemas Zod y tipos compartidos
src/engine/     motor de hoja, evaluador, retos, VBA y perfiles de idioma
src/components/ interfaz, simulador, editor VBA y explicador
test/           pruebas con Vitest
```
