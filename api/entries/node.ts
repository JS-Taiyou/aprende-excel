/**
 * API en local (Node): `npm run dev:api`. Usa la DATABASE_URL de .dev.vars y, si están
 * definidos, CF_ACCOUNT_ID y CF_API_TOKEN para los embeddings por la API REST.
 */
import { serve } from '@hono/node-server';
import { createApp } from '../app';
import { getDb } from '../db/client';
import { createEmbedder } from '../embeddings/index';

try {
  process.loadEnvFile('.dev.vars');
} catch {
  /* sin .dev.vars */
}

const url = process.env.DATABASE_URL;
if (!url) {
  console.error('Falta DATABASE_URL. Crea .dev.vars con DATABASE_URL=postgres://usuario:password@127.0.0.1:5432/aprende_excel');
  process.exit(1);
}

const port = Number(process.env.PORT ?? 8787);
const app = createApp({
  db: getDb(url),
  embedder: createEmbedder({ accountId: process.env.CF_ACCOUNT_ID, apiToken: process.env.CF_API_TOKEN }),
  adminSecret: process.env.ADMIN_SECRET,
  exposeErrors: true,
});

serve({ fetch: app.fetch, port, hostname: '127.0.0.1' }, info => {
  console.log(`API de Aprende Excel en http://127.0.0.1:${info.port}`);
});
