# Aprende Excel

[Español](README.md) | **English**

> Learn Excel by doing: lessons in Spanish, self-grading exercises, and a spreadsheet that runs in the browser.

[![CI/CD](https://github.com/JS-Taiyou/aprende-excel/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/JS-Taiyou/aprende-excel/actions/workflows/ci.yml)
![52 lessons](https://img.shields.io/badge/52-lessons-brightgreen)
![338 tests](https://img.shields.io/badge/338-tests-blue)

**[Open the app](https://aprendeexcel.jorjoso.dev)**

## What it is

Aprende Excel is a full-stack application for practicing Excel in Spanish. The search understands queries like "sort by multiple criteria", "remove extra spaces", or "macro to color rows". Each lesson combines a short explanation with a challenge inside a simulated spreadsheet: no Excel installation or account required.

It is designed for the tasks that come up in office work: sorting and filtering data, joining tables, cleaning text, working with dates, creating charts, and automating actions with macros.

## What it includes

- **52 lessons with verifiable exercises**: 9 on fundamentals, 14 on sorting and filtering, 10 on formulas, 7 on text and dates, 4 on charts, and 8 on macros. Challenges are checked live and provide progressive hints.
- **Spreadsheet simulator**: selection, fill handle, formula bar, ribbon, formatting, multi-level sorting, autofilters, charts, and duplicate removal.
- **More than 100 functions**, including VLOOKUP, XLOOKUP, IF, INDEX + MATCH, SORT, and FILTER. The evaluator understands references, dynamic arrays, spills, and circular references.
- **Excel in Spanish or English**: switch function names, separators, errors, and interface terms without duplicating lessons. For example, `BUSCARV(A2;B:C;2;FALSO)` becomes `VLOOKUP(A2,B:C,2,FALSE)`.
- **VBA editor and debugger**: run macros continuously or step by step, with a variables panel, Immediate window, MsgBox, and InputBox.
- **Formula explainer**: colors functions and references, describes the formula in words, and shows the calculation step by step with editable data.
- **Browser progress**: completed lessons, favorites, and last lesson are saved to Postgres through an anonymous identifier.

## Tech stack

| Layer | Technology |
| --- | --- |
| Frontend | React 19, TypeScript, Tailwind CSS 4, shadcn/ui, and Radix UI |
| Build and tests | Vite 8, Vitest, strict TypeScript |
| API | Hono, with the same code for Node and Cloudflare Workers |
| Data | PostgreSQL, Drizzle ORM, and Neon in production |
| Search | Intent interpreter, `tsvector`, `pg_trgm`, and Reciprocal Rank Fusion |
| Infrastructure | Cloudflare Workers, Hyperdrive, and automated deployment with GitHub Actions |

## Engineering details

- **Excel engine written in TypeScript**: includes a sheet model, editing operations, a formula parser and evaluator, charts, challenges with undo/redo, and a VBA interpreter. It does not depend on Excel or an external service to practice.
- **Executable content**: each lesson is a JSON with data, challenge, hints, and solution. Tests verify that the initial sheet is not already solved and that the solution does complete the exercise. This way, a content change can fail in CI before reaching production.
- **Hybrid search**: a lexicon of 75 concepts recognizes intents, function names in two languages, and typos. Postgres provides text search and trigram similarity; Reciprocal Rank Fusion combines the layers, and the response explains why each result matches.
- **Two runtimes without duplicating the API**: Hono shares routes and logic between Node and Workers. In production, Hyperdrive keeps the Neon pool and each request opens its own `pg.Client`, avoiding shared sockets between requests.
- **CI/CD with real deployment**: every pull request runs typecheck, content verification, tests, and build. A push to `main` also applies migrations, loads the catalog, and deploys the Worker and custom domain.

## Architecture

```text
browser ── React 19 + shadcn/ui (src/)
                 │  /api/*
                 ▼
             Hono (api/app.ts)
               ├── api/entries/node.ts     development (Node)
               └── api/entries/workers.ts  production (Cloudflare Workers)
                 │
                 ▼
        Postgres local / Neon + Hyperdrive
        lessons · concepts · lesson_progress · user_state
```

### Search (`/api/search?q=`)

1. **Intent** (`api/search/intent/`): normalizes and lemmatizes Spanish, detects concepts, recognizes functions in Spanish or English, and corrects typos like "buscarg".
2. **Retrieval**: queries text with `tsvector` and similarity with `pg_trgm`.
3. **Fusion**: combines the rankings and prioritizes understood concepts. If the topic is clear but no lesson exists yet, it reports it in `note` instead of returning irrelevant results.


### Excel engine (`src/engine/`)

- `model/`: sheet, cells, formats, editing, series, sorting, autofilters, and charts.
- `evaluator/`: bilingual parser and evaluator, `;` or `,` separators, dynamic arrays, and circular references.
- `retos/`: sessions, validators, history, and solution playback.
- `vba/`: synchronous and step-by-step VBA interpreter.
- `explain.ts`: explanation, coloring, and calculation of formulas.
- `profile.ts`: application and language profile; a future Google Sheets profile would not require rewriting the lessons.

## Run locally

Requirements: Node 22 or higher and PostgreSQL 14 or higher, with permission to create `pg_trgm` and `unaccent`. You only need `pgvector` to experiment with the semantic layer described below; it is not required to use the app.

```bash
git clone https://github.com/JS-Taiyou/aprende-excel.git
cd aprende-excel
npm install

# Replace user and password with your local Postgres credentials.
echo 'DATABASE_URL=postgres://user:YOUR_PASSWORD@127.0.0.1:5432/aprende_excel' > .dev.vars

npm run db:setup   # creates the database if it does not exist and applies migrations
npm run db:seed    # validates and loads content/lessons
npm run dev        # API on :8787 and web on :5173
```

Open <http://localhost:5173>. `.dev.vars` is ignored by git. With Bun, use `bun install` and `bun run <script>`.

To test from another device on the local network, open `http://<your-PC-IP>:5173`. The web and API listen on `0.0.0.0`; if Windows blocks the connection, allow Node.js in the firewall for private networks.

## Commands

| Command | What it does |
| --- | --- |
| `npm run dev` | Node API and web with hot reload |
| `npm run build` / `npm run preview` | Build web and Worker / serve the result |
| `npm run typecheck` | Strict TypeScript across the whole project |
| `npm test` | Run the full Vitest suite |
| `npm run verify [prefix]` | Check lesson schema and solvability |
| `npm run db:setup` / `db:seed` | Apply migrations / load the catalog |
| `npm run db:generate` / `db:studio` | Generate migrations / open Drizzle Studio |
| `npm run lexicon` / `npm run functions` | List engine concepts / functions |
| `npm run deploy` | Build and publish to Cloudflare Workers |

## Tests and quality

```bash
npm run typecheck
npm run verify
npm test
```

The suite has **338 tests** for the engine, evaluator, search, intent interpreter, VBA, formula explainer, references, API, and lesson solvability. It does not need a database for most cases. Content verification checks the **52 lessons** independently.

## Writing lessons

Each lesson lives in `content/lessons/`. The [content guide](docs/guia-contenido.md) explains the format and the [lesson schema](docs/esquema-lecciones.md) documents all fields.

After adding or editing a lesson:

```bash
npm run verify            # or npm run verify -- ordenar-
npm test
npm run db:seed
```

## Deployment

The application is published at **https://aprendeexcel.jorjoso.dev**. Cloudflare Workers connects to Neon through Hyperdrive; the local Node API can use a direct Postgres URL.

Every push to `main` runs checks, applies migrations and seeding, deploys, and publishes Worker secrets. The workflow can also be triggered manually with **Run workflow**.

Required secrets in GitHub:

- `CLOUDFLARE_API_TOKEN` and `CLOUDFLARE_ACCOUNT_ID`.
- `DATABASE_URL`, using the pooled Neon string.
- `DATABASE_URL_UNPOOLED`, recommended for migrations.
- `ADMIN_SECRET`, optional; only needed for future embedding reindexing.

`cloudflare.config.ts` declares the domain, Hyperdrive, and bindings. After deployment, CI publishes secrets with `wrangler secret put`; they are never written to the repository. For manual deployment: `npx cf auth login` and `npm run deploy`.

## Known limitations

- The simulator is not meant to replace Excel: it does not change column widths, insert rows or columns, or have autocorrect.
- Charts are a simplified version of five types. The autofilter only hides rows; it does not reorder or copy visible cells.
- VBA is a subset without `Select Case`, classes, forms, or access to other workbooks.
- The explainer understands the engine's functions but does not explain macros.
- Lessons and explanations are in Spanish. The language selector translates formulas and Excel terms, not lesson content.
- Progress uses an anonymous browser identifier. There are no accounts or cross-device sync.

## Prepared but inactive capabilities

The code includes an optional embedding layer using pgvector and Workers AI (`@cf/baai/bge-m3`). Neon already has the extension and the `lesson_embeddings` table, and the Worker has the `AI` binding, but **no embeddings have been generated**. This layer does not affect current results and is not presented as a usable production feature.

Future work is to run `/api/admin/reindex` and evaluate whether semantic search improves results before calling it available.

## Next steps

- [x] Simulator, challenges, search, and formula explainer.
- [x] Deployment with CI/CD and custom domain.
- [ ] Expand the catalog with more office-work scenarios.
- [ ] Optional accounts to sync progress across devices.
- [ ] Generate embeddings and measure whether semantic search improves results.
- [ ] More VBA compatibility and new spreadsheet profiles.

## Structure

```text
api/            Hono API, Drizzle schema, and search
content/        lessons in JSON
docs/           lesson schema and content guide
drizzle/        SQL migrations
scripts/        seeding, verification, and utilities
shared/         Zod schemas and shared types
src/engine/     sheet engine, evaluator, challenges, VBA, and language profiles
src/components/ UI, simulator, VBA editor, and explainer
test/           Vitest tests
```