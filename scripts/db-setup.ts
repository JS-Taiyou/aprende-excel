/**
 * Prepara la base de datos de desarrollo: la crea si no existe y aplica las
 * migraciones de `drizzle/`. Uso: `npm run db:setup` (o `bun scripts/db-setup.ts`).
 */
import { migrate } from 'drizzle-orm/postgres-js/migrator';
import postgres from 'postgres';
import { drizzle } from 'drizzle-orm/postgres-js';
import { requireDatabaseUrl } from './env';

const url = requireDatabaseUrl();
const parsed = new URL(url);
const dbName = parsed.pathname.replace(/^\//, '') || 'aprende_excel';
if (!/^[a-z_][a-z0-9_]*$/.test(dbName)) throw new Error(`Nombre de base de datos no válido: ${dbName}`);

const adminUrl = new URL(parsed);
adminUrl.pathname = '/postgres';

async function main() {
  const admin = postgres(adminUrl.toString(), { max: 1, onnotice: () => undefined });
  const exists = await admin`SELECT 1 FROM pg_database WHERE datname = ${dbName}`;
  if (!exists.length) {
    await admin.unsafe(`CREATE DATABASE "${dbName}"`);
    console.log(`Base de datos creada: ${dbName}`);
  } else {
    console.log(`La base de datos ${dbName} ya existe`);
  }
  await admin.end({ timeout: 5 });

  const client = postgres(url, { max: 1, onnotice: () => undefined });
  const db = drizzle(client);
  await migrate(db, { migrationsFolder: './drizzle' });
  console.log('Migraciones aplicadas.');

  const extensions = await client`SELECT extname FROM pg_extension WHERE extname IN ('pg_trgm', 'unaccent', 'vector') ORDER BY 1`;
  const tables = await client`SELECT table_name FROM information_schema.tables WHERE table_schema = 'public' ORDER BY 1`;
  console.log(`Extensiones: ${extensions.map(e => e.extname).join(', ') || '(ninguna)'}`);
  console.log(`Tablas: ${tables.map(t => t.table_name).join(', ')}`);
  if (!extensions.some(e => e.extname === 'vector')) {
    console.log('Aviso: pgvector no está instalado en este servidor. La búsqueda funcionará sin la capa semántica.');
  }
  await client.end({ timeout: 5 });
}

main().catch(error => {
  console.error(error instanceof Error ? error.message : error);
  process.exit(1);
});
