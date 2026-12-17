import { existsSync } from 'node:fs';

/** Carga `.dev.vars` en variables de entorno (desarrollo local), sin sobrescribir las que ya existen. */
export function loadDevVars(): void {
  if (!existsSync('.dev.vars')) return;
  const before = { ...process.env };
  process.loadEnvFile('.dev.vars');
  for (const key of Object.keys(before)) {
    const previous = before[key];
    if (previous !== undefined && process.env[key] !== previous) process.env[key] = previous;
  }
}

export function requireDatabaseUrl(): string {
  loadDevVars();
  const url = process.env.DATABASE_URL;
  if (!url) {
    console.error('Falta DATABASE_URL. Crea .dev.vars con DATABASE_URL=postgres://usuario:password@127.0.0.1:5432/aprende_excel');
    process.exit(1);
  }
  return url;
}
