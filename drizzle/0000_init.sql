-- Extensiones y configuración de búsqueda en español sin acentos.
CREATE EXTENSION IF NOT EXISTS pg_trgm;
--> statement-breakpoint
CREATE EXTENSION IF NOT EXISTS unaccent;
--> statement-breakpoint
DROP TEXT SEARCH CONFIGURATION IF EXISTS public.spanish_unaccent;
--> statement-breakpoint
CREATE TEXT SEARCH CONFIGURATION public.spanish_unaccent (COPY = pg_catalog.spanish);
--> statement-breakpoint
-- Primero quita acentos (unaccent) y luego aplica el lematizador de español.
ALTER TEXT SEARCH CONFIGURATION public.spanish_unaccent
  ALTER MAPPING FOR asciihword, asciiword, hword, hword_asciipart, hword_part, word
  WITH unaccent, spanish_stem;
--> statement-breakpoint
CREATE TABLE "concept_terms" (
	"concept_id" text NOT NULL,
	"term" text NOT NULL,
	CONSTRAINT "concept_terms_concept_id_term_pk" PRIMARY KEY("concept_id","term")
);
--> statement-breakpoint
CREATE TABLE "concepts" (
	"id" text PRIMARY KEY NOT NULL,
	"label" text NOT NULL,
	"parent" text,
	"category" text NOT NULL,
	"related" text[] DEFAULT '{}' NOT NULL
);
--> statement-breakpoint
CREATE TABLE "lesson_progress" (
	"user_id" text NOT NULL,
	"lesson_id" text NOT NULL,
	"completed_at" timestamp with time zone,
	"favorite" boolean DEFAULT false NOT NULL,
	"updated_at" timestamp with time zone DEFAULT now() NOT NULL,
	CONSTRAINT "lesson_progress_user_id_lesson_id_pk" PRIMARY KEY("user_id","lesson_id")
);
--> statement-breakpoint
CREATE TABLE "lessons" (
	"id" text PRIMARY KEY NOT NULL,
	"title" text NOT NULL,
	"summary" text NOT NULL,
	"level" text NOT NULL,
	"category" text NOT NULL,
	"duration" integer DEFAULT 5 NOT NULL,
	"order" integer DEFAULT 0 NOT NULL,
	"tags" text[] DEFAULT '{}' NOT NULL,
	"concepts" text[] DEFAULT '{}' NOT NULL,
	"prerequisites" text[] DEFAULT '{}' NOT NULL,
	"steps" jsonb DEFAULT '[]'::jsonb NOT NULL,
	"exercise" jsonb,
	"solution" jsonb,
	"body_text" text DEFAULT '' NOT NULL,
	"search_text" text DEFAULT '' NOT NULL,
	"search_vector" "tsvector" DEFAULT ''::tsvector NOT NULL,
	"updated_at" timestamp with time zone DEFAULT now() NOT NULL
);
--> statement-breakpoint
CREATE TABLE "user_state" (
	"user_id" text PRIMARY KEY NOT NULL,
	"last_lesson" text,
	"updated_at" timestamp with time zone DEFAULT now() NOT NULL
);
--> statement-breakpoint
CREATE INDEX "concept_terms_term_idx" ON "concept_terms" USING btree ("term");--> statement-breakpoint
CREATE INDEX "lessons_category_idx" ON "lessons" USING btree ("category","order");--> statement-breakpoint
CREATE INDEX "lessons_search_gin" ON "lessons" USING gin ("search_vector");--> statement-breakpoint
CREATE INDEX "lessons_search_text_gin" ON "lessons" USING gin ("search_text" gin_trgm_ops);--> statement-breakpoint
CREATE INDEX "lessons_concepts_gin" ON "lessons" USING gin ("concepts");
--> statement-breakpoint
-- El vector de búsqueda lo calcula un disparador (array_to_string no es inmutable,
-- así que no puede usarse en una columna generada).
CREATE OR REPLACE FUNCTION lessons_search_vector_update() RETURNS trigger
LANGUAGE plpgsql AS $$
BEGIN
  NEW.search_vector :=
    setweight(to_tsvector('public.spanish_unaccent', coalesce(NEW.title, '')), 'A') ||
    setweight(to_tsvector('public.spanish_unaccent', coalesce(array_to_string(NEW.tags, ' '), '')), 'B') ||
    setweight(to_tsvector('public.spanish_unaccent', coalesce(NEW.summary, '')), 'C') ||
    setweight(to_tsvector('public.spanish_unaccent', coalesce(NEW.body_text, '')), 'D');
  RETURN NEW;
END $$;
--> statement-breakpoint
CREATE TRIGGER lessons_search_vector_trigger
  BEFORE INSERT OR UPDATE OF title, tags, summary, body_text ON "lessons"
  FOR EACH ROW EXECUTE FUNCTION lessons_search_vector_update();
