/**
 * Punto de entrada de Cloudflare Workers. Hyperdrive mantiene el pool real de Neon; el Worker abre
 * un `pg.Client` nuevo por solicitud porque ningún socket puede cruzar el ciclo de una petición.
 */
import pg from 'pg';
import type { SQLWrapper } from 'drizzle-orm';
import { drizzle, type NodePgDatabase } from 'drizzle-orm/node-postgres';
import { createApp } from '../app';
import type { Db } from '../db/client';
import * as schema from '../db/schema';
import { createEmbedder } from '../embeddings/index';

export interface Env {
  HYPERDRIVE?: { connectionString: string };
  /** Alternativa a Hyperdrive (solo para pruebas). */
  DATABASE_URL?: string;
  AI?: unknown;
  CF_ACCOUNT_ID?: string;
  CF_API_TOKEN?: string;
  ADMIN_SECRET?: string;
}

/** Subconjunto del contexto de ejecución de Workers que usa Hono. */
export interface ExecutionContextLike {
  waitUntil(promise: Promise<unknown>): void;
  passThroughOnException(): void;
  props?: unknown;
}

/** La API compartida espera filas como postgres-js; node-postgres las devuelve en result.rows. */
function withArrayResults(nodeDb: NodePgDatabase<typeof schema>): Db {
  const execute = nodeDb.execute.bind(nodeDb);
  return new Proxy(nodeDb, {
    get(target, property, receiver) {
      if (property === 'execute') {
        return async (query: SQLWrapper) => {
          const result = await execute(query);
          return Array.isArray(result) ? result : result.rows;
        };
      }
      return Reflect.get(target, property, receiver);
    },
  }) as unknown as Db;
}

export default {
  async fetch(request: Request, env: Env, ctx: ExecutionContextLike): Promise<Response> {
    const connectionString = env.HYPERDRIVE?.connectionString ?? env.DATABASE_URL;
    if (!connectionString) {
      return new Response('Falta DATABASE_URL o el binding HYPERDRIVE (base de datos).', { status: 500 });
    }

    // No usar Pool ni cachear el cliente: Hyperdrive hace que abrir uno por request sea barato,
    // y todas las consultas de esta petición (incluidas las de Promise.all) quedan en el mismo contexto.
    const client = new pg.Client({ connectionString });
    try {
      await client.connect();
      const db = withArrayResults(drizzle(client, { schema }));
      const app = createApp({
        db,
        embedder: createEmbedder({ ai: env.AI, accountId: env.CF_ACCOUNT_ID, apiToken: env.CF_API_TOKEN }),
        adminSecret: env.ADMIN_SECRET,
      });
      return await app.fetch(request, undefined, ctx as unknown as Parameters<ReturnType<typeof createApp>['fetch']>[2]);
    } catch (error) {
      console.error('[worker-db] Error de base de datos al atender la solicitud', error);
      return new Response('No se pudo conectar con la base de datos.', { status: 500 });
    } finally {
      await client.end().catch(() => {});
    }
  },
};
