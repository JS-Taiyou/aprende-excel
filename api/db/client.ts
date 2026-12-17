/**
 * Conexión con Postgres a través de Drizzle. Un cliente por proceso (Node) o por
 * aislado (Worker); en producción la URL viene de `DATABASE_URL` o del binding Hyperdrive.
 */
import { sql } from 'drizzle-orm';
import { drizzle, type PostgresJsDatabase } from 'drizzle-orm/postgres-js';
import postgres from 'postgres';
import * as schema from './schema';

export type Db = PostgresJsDatabase<typeof schema>;

let current: { url: string; db: Db; client: postgres.Sql } | null = null;

export function getDb(url: string): Db {
  if (current && current.url === url) return current.db;
  const client = postgres(url, { max: 10, prepare: false, connect_timeout: 10, idle_timeout: 20 });
  const db = drizzle(client, { schema });
  current = { url, db, client };
  return db;
}

/** Cierra la conexión (scripts y pruebas). */
export async function closeDb(): Promise<void> {
  if (!current) return;
  const client = current.client;
  current = null;
  await client.end({ timeout: 5 });
}

/** ¿Está pgvector disponible y creada la tabla de embeddings? El resultado se cachea un minuto. */
let vectorState: { at: number; ok: boolean } | null = null;

export async function hasVectorSupport(db: Db): Promise<boolean> {
  if (vectorState && Date.now() - vectorState.at < 60_000) return vectorState.ok;
  const rows = (await db
    .execute(sql`SELECT (EXISTS (SELECT 1 FROM pg_extension WHERE extname = 'vector'))
                 AND (EXISTS (SELECT 1 FROM information_schema.columns WHERE table_schema = 'public' AND table_name = 'lesson_embeddings' AND column_name = 'embedding')) AS ok`)
    .catch(() => [{ ok: false }])) as unknown as Array<{ ok: boolean }>;
  vectorState = { at: Date.now(), ok: !!rows[0]?.ok };
  return vectorState.ok;
}
