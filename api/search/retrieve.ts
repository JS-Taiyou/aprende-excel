/**
 * Recuperación de candidatos desde Postgres, una consulta por capa:
 *  - léxica: tsvector con pesos (título > etiquetas > resumen > cuerpo);
 *  - trigramas: pg_trgm `word_similarity` sobre título + resumen + etiquetas,
 *    tolera erratas y nombres de función (buscarv, countif) que el lematizador no conoce;
 *  - semántica: pgvector (solo si la tabla de embeddings existe).
 */
import { sql, type SQL } from 'drizzle-orm';
import type { Db } from '../db/client';

export interface Hit {
  id: string;
  /** 1 = mejor. */
  rank: number;
  score: number;
  /** Léxica: la lección contiene todos los términos de la consulta. */
  exact?: boolean;
  /** Fracción de los términos de la consulta que aparecen en la lección. */
  coverage?: number;
}

export interface RetrieveOptions {
  tokens: string[];
  levels?: string[];
  categories?: string[];
  limit?: number;
}

const MAX_TOKENS = 12;

/** Deja solo letras, dígitos y # (para que no rompan websearch_to_tsquery). */
export function sanitizeTokens(tokens: string[]): string[] {
  return tokens
    .map(t => t.replace(/[^\p{L}\p{N}#]/gu, ''))
    .filter(t => t.length >= 2)
    .slice(0, MAX_TOKENS);
}

/**
 * Lista de textos como parámetro. El driver de Postgres expande las matrices de
 * JavaScript en «($1, $2…)», que no se puede convertir a text[], así que se pasa
 * como un solo texto separado por espacios y se divide en la consulta.
 */
function textList(items: string[]): SQL {
  return sql`string_to_array(${items.join(' ')}, ' ')`;
}

function filters(levels?: string[], categories?: string[]): SQL {
  const parts: SQL[] = [];
  if (levels?.length) parts.push(sql`l.level = ANY(${textList(levels)})`);
  if (categories?.length) parts.push(sql`l.category = ANY(${textList(categories)})`);
  return parts.length ? sql`AND ${sql.join(parts, sql` AND `)}` : sql``;
}

/** Coincidencias léxicas, con la fracción de términos que aparece en cada lección. */
export async function lexicalHits(db: Db, opts: RetrieveOptions): Promise<Hit[]> {
  const tokens = sanitizeTokens(opts.tokens);
  if (!tokens.length) return [];
  const orQuery = tokens.join(' OR ');
  const andQuery = tokens.join(' ');
  const rows = (await db.execute(sql`
    SELECT l.id,
           (l.search_vector @@ q_and) AS exact,
           ts_rank_cd(l.search_vector, q_or, 32) AS score,
           (SELECT count(*) FROM unnest(${textList(tokens)}) AS t
             WHERE l.search_vector @@ websearch_to_tsquery('public.spanish_unaccent', t))::int AS matched
    FROM lessons l,
         websearch_to_tsquery('public.spanish_unaccent', ${orQuery}) AS q_or,
         websearch_to_tsquery('public.spanish_unaccent', ${andQuery}) AS q_and
    WHERE l.search_vector @@ q_or ${filters(opts.levels, opts.categories)}
    ORDER BY exact DESC, score DESC
    LIMIT ${opts.limit ?? 30}`)) as Array<{ id: string; exact: boolean; score: number | string; matched: number | string }>;
  return rows.map((row, i) => ({ id: row.id, rank: i + 1, score: Number(row.score), exact: row.exact, coverage: Number(row.matched) / tokens.length }));
}

/**
 * Términos parecidos (erratas, nombres de función). La puntuación es la mayor
 * similitud de palabra; `coverage` cuenta cuántos términos se parecen a alguno del texto.
 */
export async function trigramHits(db: Db, opts: RetrieveOptions & { threshold?: number }): Promise<Hit[]> {
  const tokens = sanitizeTokens(opts.tokens);
  if (!tokens.length) return [];
  const threshold = opts.threshold ?? 0.45;
  const rows = (await db.execute(sql`
    SELECT l.id,
           MAX(s.sim) AS score,
           (COUNT(*) FILTER (WHERE s.sim >= ${threshold}))::int AS matched
    FROM lessons l
    CROSS JOIN LATERAL unnest(${textList(tokens)}) AS w
    CROSS JOIN LATERAL (SELECT word_similarity(w, l.search_text) AS sim) AS s
    WHERE true ${filters(opts.levels, opts.categories)}
    GROUP BY l.id
    HAVING MAX(s.sim) >= ${threshold}
    ORDER BY score DESC
    LIMIT ${opts.limit ?? 30}`)) as Array<{ id: string; score: number | string; matched: number | string }>;
  return rows.map((row, i) => ({ id: row.id, rank: i + 1, score: Number(row.score), coverage: Number(row.matched) / tokens.length }));
}

/** Vecinos semánticos. `score` es la similitud coseno (1 - distancia). */
export async function semanticHits(db: Db, opts: RetrieveOptions & { vector: number[]; model: string }): Promise<Hit[]> {
  const literal = `[${opts.vector.join(',')}]`;
  const rows = (await db.execute(sql`
    SELECT e.lesson_id AS id, 1 - (e.embedding <=> ${literal}::vector) AS score
    FROM lesson_embeddings e
    JOIN lessons l ON l.id = e.lesson_id
    WHERE e.model = ${opts.model} ${filters(opts.levels, opts.categories)}
    ORDER BY e.embedding <=> ${literal}::vector
    LIMIT ${opts.limit ?? 30}`)) as Array<{ id: string; score: number | string }>;
  return rows.map((row, i) => ({ id: row.id, rank: i + 1, score: Number(row.score) }));
}

/** La lección más parecida a una consulta sin resultados, con su similitud (para sugerir «quizás te interese»). */
export async function nearestTitle(db: Db, query: string): Promise<{ id: string; title: string; score: number } | null> {
  const rows = (await db.execute(sql`
    SELECT l.id, l.title, word_similarity(${query}, l.search_text) AS score FROM lessons l
    ORDER BY score DESC
    LIMIT 1`)) as Array<{ id: string; title: string; score: number | string }>;
  return rows[0] ? { id: rows[0].id, title: rows[0].title, score: Number(rows[0].score) } : null;
}
