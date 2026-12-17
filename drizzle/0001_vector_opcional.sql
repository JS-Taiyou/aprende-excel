-- Migración opcional: crea la tabla de embeddings solo si pgvector está instalado.
-- En desarrollo local puede no estarlo; la búsqueda funciona entonces sin la capa semántica.
DO $$
BEGIN
  IF EXISTS (SELECT 1 FROM pg_available_extensions WHERE name = 'vector') THEN
    CREATE EXTENSION IF NOT EXISTS vector;
    CREATE TABLE IF NOT EXISTS "lesson_embeddings" (
      "lesson_id" text NOT NULL,
      "model" text NOT NULL,
      -- @cf/baai/bge-m3 devuelve 1024 dimensiones; pgvector las exige para índices HNSW.
      "embedding" vector(1024) NOT NULL,
      "created_at" timestamp with time zone DEFAULT now() NOT NULL,
      CONSTRAINT "lesson_embeddings_lesson_id_model_pk" PRIMARY KEY("lesson_id","model")
    );
    CREATE INDEX IF NOT EXISTS "lesson_embeddings_model_idx" ON "lesson_embeddings" USING btree ("model");
    CREATE INDEX IF NOT EXISTS "lesson_embeddings_hnsw_idx" ON "lesson_embeddings" USING hnsw ("embedding" vector_cosine_ops);
  END IF;
END $$;
