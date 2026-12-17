/**
 * Punto de entrada de Cloudflare Workers. En producción la base de datos llega por
 * `DATABASE_URL` (Neon directo) o, si se configura después, por el binding HYPERDRIVE.
 */
import { createApp, type AppDeps } from '../app';
import { getDb } from '../db/client';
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

let cached: { key: string; deps: AppDeps; app: ReturnType<typeof createApp> } | null = null;

function appFor(env: Env): ReturnType<typeof createApp> {
  const url = env.HYPERDRIVE?.connectionString ?? env.DATABASE_URL ?? '';
  if (cached && cached.key === url) return cached.app;
  const deps: AppDeps = {
    db: getDb(url),
    embedder: createEmbedder({ ai: env.AI, accountId: env.CF_ACCOUNT_ID, apiToken: env.CF_API_TOKEN }),
    adminSecret: env.ADMIN_SECRET,
  };
  cached = { key: url, deps, app: createApp(deps) };
  return cached.app;
}

/** Subconjunto del contexto de ejecución de Workers que usa Hono. */
export interface ExecutionContextLike {
  waitUntil(promise: Promise<unknown>): void;
  passThroughOnException(): void;
  props?: unknown;
}

export default {
  fetch(request: Request, env: Env, ctx: ExecutionContextLike): Response | Promise<Response> {
    if (!env.HYPERDRIVE?.connectionString && !env.DATABASE_URL) {
      return new Response('Falta DATABASE_URL o el binding HYPERDRIVE (base de datos).', { status: 500 });
    }
    return appFor(env).fetch(request, undefined, ctx as unknown as Parameters<ReturnType<typeof createApp>['fetch']>[2]);
  },
};
