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

const server = serve({ fetch: app.fetch, port, hostname: '0.0.0.0' }, info => {
  console.log(`API de Aprende Excel escuchando en el puerto ${info.port} (local y red local)`);
});

// Node 24+ en Windows: `destroySoon()` hace end() y destroy() en cuanto termina el write. Para una
// respuesta con `Connection: close` (lo que envía el proxy de Vite, que abre una conexión por petición)
// el destroy inmediato descarta la respuesta aún en el búfer del kernel y el cliente recibe un RST
// (read ECONNRESET → 502 en el navegador, aunque el API esté funcionando). Cerramos solo con end()
// y dejamos que el FIN salga solo: medición local, 26 fallos de 150 → 0.
if (typeof server.on === 'function') {
  server.on('connection', (socket: { writable: boolean; end: () => void; destroy: () => void; destroySoon: () => void }) => {
    socket.destroySoon = function (this: typeof socket) {
      if (this.writable) this.end();
      else this.destroy();
    };
  });
}
