import { fileURLToPath, URL } from 'node:url';
import http from 'node:http';
import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import tailwindcss from '@tailwindcss/vite';
import { cloudflare } from '@cloudflare/vite-plugin';

// En desarrollo, Vite sirve la web y reenvía /api al API de Node. Al compilar, el plugin de
// Cloudflare empaqueta la web y el Worker juntos.

/**
 * El proxy abre por defecto una conexión nueva por petición (`Connection: close`). En Windows con
 * Node 24+ el servidor cierra ese tipo de conexión destruyendo el socket en cuanto termina la
 * escritura, y el cliente recibe ECONNRESET aunque el API esté funcionando (502 intermitentes:
 * 1 de 40 en secuencia, 7 de 40 con concurrencia). Con un agente keep-alive las conexiones se
 * reutilizan y no hay cierre por petición: 0 fallos en 900 peticiones.
 */
const apiAgent = new http.Agent({ keepAlive: true, maxSockets: 64 });

export default defineConfig(({ command }) => ({
  plugins: [react(), tailwindcss(), ...(command === 'build' ? [cloudflare()] : [])],
  resolve: {
    alias: { '@': fileURLToPath(new URL('./src', import.meta.url)) },
  },
  server: {
    // Permite abrir la app desde otros dispositivos de la red local (web y /api por el mismo origen).
    host: '0.0.0.0',
    port: 5173,
    proxy: { '/api': { target: 'http://127.0.0.1:8787', agent: apiAgent } },
  },
}));
