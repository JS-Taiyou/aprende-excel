import { defineConfig } from 'drizzle-kit';

// Toma DATABASE_URL del entorno o de .dev.vars (desarrollo local).
try {
  process.loadEnvFile('.dev.vars');
} catch {
  /* sin .dev.vars: se usa la variable de entorno */
}

export default defineConfig({
  dialect: 'postgresql',
  // `schema.ts` es lo que gestiona drizzle-kit. La tabla de embeddings vive en
  // `schema-vector.ts` y se crea con la migración opcional de pgvector.
  schema: './api/db/schema.ts',
  out: './drizzle',
  dbCredentials: {
    url: process.env.DATABASE_URL ?? '',
  },
  strict: true,
  verbose: true,
});
