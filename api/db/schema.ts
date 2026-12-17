/**
 * Esquema de la base de datos (Drizzle). Fuente de verdad del SQL: carpeta `drizzle/`.
 *
 * `lessons.search_vector` es un tsvector que mantiene un disparador, con la
 * configuración `spanish_unaccent` (español + sin acentos) y pesos: A título,
 * B etiquetas, C resumen, D cuerpo. `lessons.search_text` es corto (título + etiquetas) y sin
 * acentos, para el índice de trigramas.
 *
 * Los embeddings viven en `lesson_embeddings` (api/db/schema-vector.ts): esa tabla se
 * define aparte porque su migración es opcional y depende de la extensión pgvector.
 */
import { sql } from 'drizzle-orm';
import { boolean, customType, index, integer, jsonb, pgTable, primaryKey, text, timestamp } from 'drizzle-orm/pg-core';
import type { Exercise, SolutionOp, Step } from '../../shared/lesson';

const tsvector = customType<{ data: string }>({
  dataType() {
    return 'tsvector';
  },
});

export const lessons = pgTable(
  'lessons',
  {
    id: text('id').primaryKey(),
    title: text('title').notNull(),
    summary: text('summary').notNull(),
    level: text('level').notNull(),
    category: text('category').notNull(),
    duration: integer('duration').notNull().default(5),
    order: integer('order').notNull().default(0),
    tags: text('tags').array().notNull().default([]),
    concepts: text('concepts').array().notNull().default([]),
    prerequisites: text('prerequisites').array().notNull().default([]),
    steps: jsonb('steps').$type<Step[]>().notNull().default([]),
    exercise: jsonb('exercise').$type<Exercise | null>(),
    solution: jsonb('solution').$type<SolutionOp[] | null>(),
    /** Texto plano de los pasos y del reto: solo para el índice de texto. */
    bodyText: text('body_text').notNull().default(''),
    /** Título + etiquetas + nombres de función, en minúsculas y sin acentos. */
    searchText: text('search_text').notNull().default(''),
    /**
     * Lo mantiene un disparador de la base de datos (ver migración 0000): pesos
     * A título, B etiquetas, C resumen, D cuerpo, con la configuración spanish_unaccent.
     */
    searchVector: tsvector('search_vector').notNull().default(sql`''::tsvector`),
    updatedAt: timestamp('updated_at', { withTimezone: true }).notNull().defaultNow(),
  },
  (t) => [
    index('lessons_category_idx').on(t.category, t.order),
    index('lessons_search_gin').using('gin', t.searchVector),
    index('lessons_search_text_gin').using('gin', t.searchText.op('gin_trgm_ops')),
    index('lessons_concepts_gin').using('gin', t.concepts),
  ],
);

export const concepts = pgTable('concepts', {
  id: text('id').primaryKey(),
  label: text('label').notNull(),
  parent: text('parent'),
  category: text('category').notNull(),
  related: text('related').array().notNull().default([]),
});

/** Formas de escribir un concepto (sinónimos, nombres de función en ES/EN, códigos de error). */
export const conceptTerms = pgTable(
  'concept_terms',
  {
    conceptId: text('concept_id').notNull(),
    term: text('term').notNull(),
  },
  (t) => [primaryKey({ columns: [t.conceptId, t.term] }), index('concept_terms_term_idx').on(t.term)],
);

/** Progreso por alumno. `userId` es un identificador anónimo que genera el navegador. */
export const lessonProgress = pgTable(
  'lesson_progress',
  {
    userId: text('user_id').notNull(),
    lessonId: text('lesson_id').notNull(),
    completedAt: timestamp('completed_at', { withTimezone: true }),
    favorite: boolean('favorite').notNull().default(false),
    updatedAt: timestamp('updated_at', { withTimezone: true }).notNull().defaultNow(),
  },
  (t) => [primaryKey({ columns: [t.userId, t.lessonId] })],
);

export const userState = pgTable('user_state', {
  userId: text('user_id').primaryKey(),
  lastLesson: text('last_lesson'),
  /** Idioma del Excel del alumno: 'es' o 'en'. */
  excelLang: text('excel_lang'),
  updatedAt: timestamp('updated_at', { withTimezone: true }).notNull().defaultNow(),
});
