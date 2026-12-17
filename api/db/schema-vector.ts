/**
 * Tabla de embeddings. Se define aparte de `schema.ts` a propósito: no entra en
 * `drizzle-kit generate` porque su migración es opcional (la crea `0001_vector_opcional`
 * solo si la extensión pgvector está instalada). En local puede no existir.
 */
import { customType, index, pgTable, primaryKey, text, timestamp } from 'drizzle-orm/pg-core';

/** Tipo `vector` sin dimensiones fijas: admite varios modelos de embeddings. */
export const vectorColumn = customType<{ data: string }>({
  dataType() {
    return 'vector';
  },
});

export const lessonEmbeddings = pgTable(
  'lesson_embeddings',
  {
    lessonId: text('lesson_id').notNull(),
    model: text('model').notNull(),
    embedding: vectorColumn('embedding').notNull(),
    createdAt: timestamp('created_at', { withTimezone: true }).notNull().defaultNow(),
  },
  (t) => [
    primaryKey({ columns: [t.lessonId, t.model] }),
    index('lesson_embeddings_model_idx').on(t.model),
  ],
);

export type LessonEmbedding = typeof lessonEmbeddings.$inferSelect;
