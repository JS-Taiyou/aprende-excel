/**
 * API de Aprende Excel (Hono). Es agnóstica de la plataforma: la sirven igual
 * `api/entries/node.ts` (desarrollo) y `api/entries/workers.ts` (Cloudflare Workers).
 *
 * Rutas (todas bajo /api):
 *   GET  /health                 estado de la base de datos y de la búsqueda semántica
 *   GET  /meta                   niveles, categorías y vocabulario de conceptos
 *   GET  /lessons                catálogo ordenado + progreso
 *   GET  /lessons/:id            lección completa
 *   GET  /search?q=              búsqueda en lenguaje natural (híbrida)
 *   GET  /progress               progreso del alumno (cabecera x-user-id)
 *   PUT  /progress               guarda el progreso
 *   POST /admin/reindex          calcula embeddings (Bearer ADMIN_SECRET)
 */
import { Hono } from 'hono';
import { asc, sql } from 'drizzle-orm';
import { z } from 'zod';
import { CATEGORY_DESCRIPTION, CATEGORY_LABEL, CATEGORY_ORDER, LEVEL_LABEL, LEVEL_ORDER, categorySchema, levelSchema, type Category, type Level, type Lesson, type LessonSummary } from '../shared/lesson';
import { hasVectorSupport, type Db } from './db/client';
import { lessonProgress, lessons, userState } from './db/schema';
import { cosineLabel, type Embedder } from './embeddings/index';
import { allConcepts, conceptById, interpretQuery, isAncestor } from './search/intent/index';
import { fuse, SOURCE_LABEL, type Fused, type SourceHits } from './search/fuse';
import { foldText, lessonEmbeddingText } from './search/text';
import { lexicalHits, nearestTitle, sanitizeTokens, semanticHits, trigramHits, type Hit } from './search/retrieve';

export interface AppDeps {
  db: Db;
  embedder: Embedder;
  adminSecret?: string;
  /** Incluir mensajes de error internos en las respuestas 500 (solo desarrollo). */
  exposeErrors?: boolean;
}

export interface AppEnv {
  Variables: { userId: string };
}

export interface Progress {
  completed: string[];
  favorites: string[];
  lastLesson: string | null;
  /** Idioma del Excel que usa el alumno. */
  excelLang: 'es' | 'en';
}

type LessonRow = typeof lessons.$inferSelect;
type SummaryRow = Pick<LessonRow, 'id' | 'title' | 'summary' | 'level' | 'category' | 'duration' | 'order' | 'concepts' | 'prerequisites'> & { hasExercise: boolean };

const MAX_RESULTS = 40;

const summaryColumns = {
  id: lessons.id,
  title: lessons.title,
  summary: lessons.summary,
  level: lessons.level,
  category: lessons.category,
  duration: lessons.duration,
  order: lessons.order,
  concepts: lessons.concepts,
  prerequisites: lessons.prerequisites,
  hasExercise: sql<boolean>`(${lessons.exercise} IS NOT NULL)`,
};

const progressSchema = z.object({
  completed: z.array(z.string()).max(2000),
  favorites: z.array(z.string()).max(2000),
  lastLesson: z.string().nullable().optional(),
  excelLang: z.enum(['es', 'en']).optional(),
});

function toSummary(row: SummaryRow): LessonSummary {
  return { ...row, level: row.level as Level, category: row.category as Category };
}

function toLesson(row: LessonRow): Lesson {
  const lesson: Lesson = {
    id: row.id,
    title: row.title,
    summary: row.summary,
    level: row.level as Level,
    category: row.category as Category,
    duration: row.duration,
    order: row.order,
    tags: row.tags,
    concepts: row.concepts,
    prerequisites: row.prerequisites,
    steps: row.steps,
  };
  if (row.exercise) lesson.exercise = row.exercise;
  if (row.solution) lesson.solution = row.solution;
  return lesson;
}

async function loadSummaries(db: Db): Promise<LessonSummary[]> {
  // Orden natural del catálogo: por categoría (en su orden), luego `order` y título.
  const categoryRank = sql`array_position(array[${sql.join(CATEGORY_ORDER.map(id => sql`${id}`), sql`, `)}]::text[], ${lessons.category})`;
  const rows = (await db.select(summaryColumns).from(lessons).orderBy(asc(categoryRank), asc(lessons.order), asc(lessons.title))) as unknown as SummaryRow[];
  return rows.map(toSummary);
}

async function loadProgress(db: Db, userId: string): Promise<Progress> {
  const rows = await db
    .select({ lessonId: lessonProgress.lessonId, completedAt: lessonProgress.completedAt, favorite: lessonProgress.favorite })
    .from(lessonProgress)
    .where(sql`${lessonProgress.userId} = ${userId}`);
  const state = await db.select({ lastLesson: userState.lastLesson, excelLang: userState.excelLang }).from(userState).where(sql`${userState.userId} = ${userId}`).limit(1);
  return {
    completed: rows.filter(r => r.completedAt).map(r => r.lessonId),
    favorites: rows.filter(r => r.favorite).map(r => r.lessonId),
    lastLesson: state[0]?.lastLesson ?? null,
    excelLang: state[0]?.excelLang === 'en' ? 'en' : 'es',
  };
}

function listParam(raw: string | undefined): string[] | undefined {
  if (!raw) return undefined;
  const items = raw
    .split(',')
    .map(s => s.trim())
    .filter(Boolean);
  return items.length ? items : undefined;
}

function isRelated(a: string, b: string): boolean {
  if (a === b) return true;
  if (isAncestor(a, b) || isAncestor(b, a)) return true;
  return !!conceptById(a)?.related.includes(b) || !!conceptById(b)?.related.includes(a);
}

/** Sugerencia cuando la consulta no dio resultados: repetirla corregida o abrir la lección más parecida. */
export type SearchSuggestion = { kind: 'query'; query: string; text: string } | { kind: 'lesson'; lessonId: string; text: string };

export interface SearchMatch {
  kind: 'concept' | 'semantic' | 'lexical' | 'trigram';
  label: string;
  detail: string;
}

/** Con consultas de tres o más palabras, un resultado de texto debe contener al menos la mitad. */
const MIN_COVERAGE = 0.5;

function enoughWords(hit: Hit, tokenCount: number): boolean {
  return tokenCount < 3 || hit.exact === true || (hit.coverage ?? 1) >= MIN_COVERAGE;
}

/**
 * Por qué coincide una lección: primero los conceptos que el alumno escribió y la
 * lección cubre, después como mucho dos temas vecinos y las capas de texto.
 */
function matchesOf(fused: Fused, detected: ReadonlySet<string>): SearchMatch[] {
  const matches: SearchMatch[] = [];
  const primary = fused.concepts.filter(c => c.exact && detected.has(c.id)).slice(0, 3);
  const secondary = fused.concepts.filter(c => !primary.includes(c)).slice(0, 2);
  for (const concept of [...primary, ...secondary]) {
    matches.push({ kind: 'concept', label: conceptById(concept.id)?.label ?? concept.id, detail: concept.exact ? 'concepto principal' : 'tema relacionado' });
  }
  if (fused.sources.semantic) matches.push({ kind: 'semantic', label: SOURCE_LABEL.semantic, detail: `${cosineLabel(fused.sources.semantic.score)} de similitud` });
  const lexical = fused.sources.lexical;
  if (lexical) {
    const detail = lexical.exact ? 'contiene todas tus palabras' : lexical.rank === 1 ? 'mejor resultado de texto' : `resultado de texto n.º ${lexical.rank}`;
    matches.push({ kind: 'lexical', label: SOURCE_LABEL.lexical, detail });
  }
  // Los trigramas solo aportan algo cuando el texto no encontró todas las palabras (erratas, nombres de función).
  const complete = lexical && (lexical.exact || (lexical.coverage ?? 0) >= 1);
  if (fused.sources.trigram && !complete) {
    const { score, coverage } = fused.sources.trigram;
    const detail = (coverage ?? 1) < 1 ? `parecido parcial (${Math.round(score * 100)}%)` : `${Math.round(score * 100)}% de parecido`;
    matches.push({ kind: 'trigram', label: SOURCE_LABEL.trigram, detail });
  }
  return matches;
}

/** Lista de etiquetas en minúscula para «no tengo una lección de …»: «colores en VBA», «a, b ni c». */
function joinLabels(labels: string[]): string {
  const lower = (label: string) => (label === label.toUpperCase() ? label : label.charAt(0).toLowerCase() + label.slice(1));
  const list = labels.slice(0, 3).map(lower);
  if (list.length <= 2) return list.join(' ni ');
  return `${list.slice(0, -1).join(', ')} ni ${list[list.length - 1]}`;
}

export function createApp(deps: AppDeps) {
  const { db, embedder } = deps;
  const app = new Hono<AppEnv>();

  app.use('/api/*', async (c, next) => {
    const raw = c.req.header('x-user-id') ?? '';
    c.set('userId', /^[A-Za-z0-9_-]{6,80}$/.test(raw) ? raw : 'anonimo');
    await next();
  });

  app.get('/api/health', async c => {
    let database = false;
    try {
      await db.execute(sql`SELECT 1`);
      database = true;
    } catch {
      database = false;
    }
    const vector = embedder.ready && (await hasVectorSupport(db));
    return c.json({ ok: database, database, semantic: vector, semanticReason: embedder.reason ?? null, model: embedder.model });
  });

  app.get('/api/meta', async c => {
    const [rows, all] = await Promise.all([db.select({ category: lessons.category, level: lessons.level, n: sql<number>`count(*)::int` }).from(lessons).groupBy(lessons.category, lessons.level), db.select({ concepts: lessons.concepts }).from(lessons)]);
    const sum = (pick: (r: typeof rows[number]) => string, id: string) => rows.filter(r => pick(r) === id).reduce((s, r) => s + r.n, 0);
    const conceptCount = new Map<string, number>();
    for (const row of all) for (const id of row.concepts) conceptCount.set(id, (conceptCount.get(id) ?? 0) + 1);
    return c.json({
      levels: LEVEL_ORDER.map(id => ({ id, label: LEVEL_LABEL[id], count: sum(r => r.level, id) })),
      categories: CATEGORY_ORDER.map(id => ({ id, label: CATEGORY_LABEL[id], description: CATEGORY_DESCRIPTION[id], count: sum(r => r.category, id) })),
      concepts: allConcepts().map(concept => ({ ...concept, count: conceptCount.get(concept.id) ?? 0 })),
      engine: { semantic: embedder.ready, model: embedder.model, reason: embedder.reason ?? null },
    });
  });

  app.get('/api/lessons', async c => {
    const [list, progress] = await Promise.all([loadSummaries(db), loadProgress(db, c.get('userId'))]);
    return c.json({ lessons: list, progress });
  });

  app.get('/api/lessons/:id', async c => {
    const rows = await db.select().from(lessons).where(sql`${lessons.id} = ${c.req.param('id')}`).limit(1);
    return rows[0] ? c.json({ lesson: toLesson(rows[0]) }) : c.json({ error: 'Lección no encontrada.' }, 404);
  });

  app.get('/api/search', async c => {
    const started = Date.now();
    const query = (c.req.query('q') ?? '').trim().slice(0, 200);
    const levels = listParam(c.req.query('levels'))?.filter(s => levelSchema.safeParse(s).success);
    const categories = listParam(c.req.query('categories'))?.filter(s => categorySchema.safeParse(s).success);
    const [summaries, progress] = await Promise.all([loadSummaries(db), loadProgress(db, c.get('userId'))]);
    const byId = new Map(summaries.map(s => [s.id, s]));
    const completed = new Set(progress.completed);
    const favorites = new Set(progress.favorites);
    const engine = { semantic: embedder.ready ? 'ok' : 'off', reason: embedder.reason ?? null };
    const inFilters = (s: LessonSummary) => (!levels || levels.includes(s.level)) && (!categories || categories.includes(s.category));

    if (!query) {
      const list = summaries.filter(inFilters);
      return c.json({
        results: list.map(s => ({ ...s, score: 0, matches: [], completed: completed.has(s.id), favorite: favorites.has(s.id) })),
        interpreted: [],
        functions: [],
        fuzzy: [],
        correctedQuery: '',
        note: null,
        suggestion: null,
        engine,
        tookMs: Date.now() - started,
      });
    }

    const intent = interpretQuery(query);
    const tokens = intent.tokens.length ? intent.tokens : foldText(query).split(' ');
    const opts = { tokens, levels, categories };
    const semanticAvailable = embedder.ready && (await hasVectorSupport(db));
    let semanticReason = engine.reason;
    const semantic: Promise<Hit[]> = semanticAvailable
      ? embedder
          .embed([query])
          .then(vectors => semanticHits(db, { ...opts, vector: vectors[0], model: embedder.model }))
          .catch((error: unknown) => {
            semanticReason = `Búsqueda semántica no disponible: ${error instanceof Error ? error.message : String(error)}`;
            return [] as Hit[];
          })
      : Promise.resolve([]);
    const [lexicalAll, trigramAll, semanticList] = await Promise.all([lexicalHits(db, opts), trigramHits(db, opts), semantic]);
    // Un resultado de texto con pocas palabras de la consulta es ruido: no ayuda a decidir.
    const tokenCount = sanitizeTokens(tokens).length;
    const enough = (hit: Hit) => enoughWords(hit, tokenCount);
    const lexical = lexicalAll.filter(enough);
    const trigram = trigramAll.filter(enough);

    const lessonConcepts = new Map(summaries.filter(inFilters).map(s => [s.id, s.concepts]));
    const hits: SourceHits = { lexical, trigram };
    if (semanticList.length) hits.semantic = semanticList;
    const fused = fuse(hits, intent.boosts, lessonConcepts, isRelated).slice(0, MAX_RESULTS);

    const detected = new Set(intent.concepts.map(match => match.id));
    const results = fused.flatMap(f => {
      const s = byId.get(f.id);
      return s ? [{ ...s, score: Math.round(f.score * 10000) / 10000, matches: matchesOf(f, detected), completed: completed.has(s.id), favorite: favorites.has(s.id) }] : [];
    });

    // El intérprete entendió el tema pero aún no hay lección que lo cubra (directamente, no solo por parentesco).
    let note: string | null = null;
    const covered = fused.some(f => f.concepts.some(c => c.exact && detected.has(c.id)));
    if (detected.size && !covered) {
      const topic = joinLabels(intent.concepts.map(match => match.label));
      note = results.length ? `Todavía no tengo una lección de ${topic}. Estas son las más parecidas por texto.` : `Todavía no tengo una lección de ${topic}.`;
    }

    let suggestion: SearchSuggestion | null = null;
    if (!results.length) {
      if (intent.fuzzy.length) {
        suggestion = { kind: 'query', query: intent.correctedQuery, text: `Quizás quisiste decir «${intent.fuzzy[0].to}».` };
      } else {
        const nearest = await nearestTitle(db, foldText(query)).catch(() => null);
        if (nearest && nearest.score >= 0.3) suggestion = { kind: 'lesson', lessonId: nearest.id, text: `Quizás te interese «${nearest.title}».` };
      }
    }
    return c.json({
      results,
      interpreted: intent.concepts.map(match => ({ id: match.id, label: match.label })),
      functions: intent.functions,
      fuzzy: intent.fuzzy,
      correctedQuery: intent.correctedQuery,
      note,
      suggestion,
      engine: { semantic: semanticList.length ? 'ok' : 'off', reason: semanticList.length ? null : semanticReason },
      tookMs: Date.now() - started,
    });
  });

  app.get('/api/progress', async c => c.json({ progress: await loadProgress(db, c.get('userId')) }));

  app.put('/api/progress', async c => {
    const parsed = progressSchema.safeParse(await c.req.json().catch(() => null));
    if (!parsed.success) return c.json({ error: 'Progreso no válido.', issues: parsed.error.issues }, 400);
    const userId = c.get('userId');
    const { completed, favorites, lastLesson, excelLang } = parsed.data;
    await db.transaction(async tx => {
      const keep = [...new Set([...completed, ...favorites])];
      await tx.delete(lessonProgress).where(sql`${lessonProgress.userId} = ${userId} AND NOT (${lessonProgress.lessonId} = ANY(string_to_array(${keep.join(' ')}, ' ')))`);
      const rows = keep.map(lessonId => ({ userId, lessonId, completedAt: completed.includes(lessonId) ? new Date() : null, favorite: favorites.includes(lessonId) }));
      if (rows.length) {
        await tx
          .insert(lessonProgress)
          .values(rows)
          .onConflictDoUpdate({
            target: [lessonProgress.userId, lessonProgress.lessonId],
            set: { completedAt: sql`coalesce(${lessonProgress.completedAt}, EXCLUDED.completed_at)`, favorite: sql`EXCLUDED.favorite`, updatedAt: sql`now()` },
          });
      }
      // Estado del alumno: última lección e idioma de Excel (solo los campos que vienen).
      const statePatch = { ...(lastLesson !== undefined ? { lastLesson } : {}), ...(excelLang !== undefined ? { excelLang } : {}) };
      if (Object.keys(statePatch).length) {
        await tx
          .insert(userState)
          .values({ userId, ...statePatch, updatedAt: new Date() })
          .onConflictDoUpdate({ target: userState.userId, set: { ...statePatch, updatedAt: sql`now()` } });
      }
    });
    return c.json({ progress: await loadProgress(db, userId) });
  });

  app.post('/api/admin/reindex', async c => {
    if (!deps.adminSecret || c.req.header('authorization') !== `Bearer ${deps.adminSecret}`) return c.json({ error: 'No autorizado.' }, 401);
    if (!embedder.ready) return c.json({ error: embedder.reason ?? 'Embeddings no configurados.' }, 503);
    if (!(await hasVectorSupport(db))) return c.json({ error: 'pgvector no está disponible en esta base de datos.' }, 503);
    const body = (await c.req.json().catch(() => ({}))) as { force?: boolean };
    const all = await db.select().from(lessons);
    const existing = body.force ? new Set<string>() : new Set(((await db.execute(sql`SELECT lesson_id FROM lesson_embeddings WHERE model = ${embedder.model}`)) as Array<{ lesson_id: string }>).map(r => r.lesson_id));
    let indexed = 0;
    for (const row of all) {
      if (existing.has(row.id)) continue;
      const [vector] = await embedder.embed([lessonEmbeddingText(toLesson(row))]);
      await db.execute(sql`INSERT INTO lesson_embeddings (lesson_id, model, embedding) VALUES (${row.id}, ${embedder.model}, ${`[${vector.join(',')}]`}::vector) ON CONFLICT (lesson_id, model) DO UPDATE SET embedding = EXCLUDED.embedding, created_at = now()`);
      indexed++;
    }
    return c.json({ indexed, skipped: all.length - indexed, model: embedder.model });
  });

  app.onError((error, c) => {
    console.error(error);
    return c.json({ error: 'Error interno del servidor.', detail: deps.exposeErrors && error instanceof Error ? error.message : undefined }, 500);
  });

  return app;
}

