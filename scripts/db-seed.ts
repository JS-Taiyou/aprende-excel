/**
 * Carga el contenido en la base de datos: las lecciones de `content/lessons/*.json`
 * y el vocabulario de conceptos (sinónimos) del módulo de intención.
 * Uso: `npm run db:seed` (o `bun scripts/db-seed.ts`). Se puede repetir: actualiza.
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { sql } from 'drizzle-orm';
import { inArray, notInArray } from 'drizzle-orm';
import { allConcepts, conceptById, conceptTerms } from '../api/search/intent/index';
import { closeDb, getDb } from '../api/db/client';
import { conceptTerms as conceptTermsTable, concepts, lessons } from '../api/db/schema';
import { lessonBodyText, lessonSearchText } from '../api/search/text';
import { CATEGORY_ORDER, lessonSchema, type Lesson } from '../shared/lesson';
import { requireDatabaseUrl } from './env';

// Ruta relativa al proyecto, no al directorio desde el que se invoca el script (funciona en CI y despliegue).
const DIR = fileURLToPath(new URL('../content/lessons', import.meta.url));

function loadLessons(): Lesson[] {
  const out: Lesson[] = [];
  const errors: string[] = [];
  for (const file of readdirSync(DIR).filter(f => f.endsWith('.json')).sort()) {
    let raw: unknown;
    try {
      raw = JSON.parse(readFileSync(join(DIR, file), 'utf8'));
    } catch (e) {
      errors.push(`${file}: JSON no válido (${e instanceof Error ? e.message : String(e)})`);
      continue;
    }
    const parsed = lessonSchema.safeParse(raw);
    if (!parsed.success) {
      errors.push(`${file}: ${parsed.error.issues.map(i => `${i.path.join('.') || '(raíz)'}: ${i.message}`).join('; ')}`);
      continue;
    }
    const lesson = parsed.data;
    if (lesson.id !== file.replace(/\.json$/, '')) errors.push(`${file}: el id «${lesson.id}» no coincide con el nombre del archivo`);
    const unknown = lesson.concepts.filter(c => !conceptById(c));
    if (unknown.length) errors.push(`${file}: conceptos desconocidos: ${unknown.join(', ')}`);
    if (lesson.exercise && lesson.solution && !lesson.solution.length) errors.push(`${file}: «solution» está vacío`);
    out.push(lesson);
  }
  const ids = new Set<string>();
  for (const lesson of out) {
    if (ids.has(lesson.id)) errors.push(`id duplicado: ${lesson.id}`);
    ids.add(lesson.id);
  }
  // Las prerrequisitas pueden referir a lecciones que todavía no se han escrito: solo avisan.
  for (const lesson of out) for (const pre of lesson.prerequisites ?? []) if (!ids.has(pre)) console.warn(`Aviso: ${lesson.id} indica como prerrequisito «${pre}», que todavía no existe.`);
  if (errors.length) {
    console.error('Contenido no válido:\n' + errors.map(e => `  - ${e}`).join('\n'));
    process.exit(1);
  }
  return out;
}

async function main() {
  const db = getDb(requireDatabaseUrl());
  const list = loadLessons();
  const categoryRank = (category: string) => {
    const i = CATEGORY_ORDER.indexOf(category as never);
    return i < 0 ? 99 : i;
  };
  list.sort((a, b) => categoryRank(a.category) - categoryRank(b.category) || a.order - b.order || a.title.localeCompare(b.title, 'es'));

  const vocab = allConcepts();
  await db.transaction(async tx => {
    for (const lesson of list) {
      const row = {
        id: lesson.id,
        title: lesson.title,
        summary: lesson.summary,
        level: lesson.level,
        category: lesson.category,
        duration: lesson.duration,
        order: lesson.order,
        tags: lesson.tags,
        concepts: lesson.concepts,
        prerequisites: lesson.prerequisites ?? [],
        steps: lesson.steps,
        exercise: lesson.exercise ?? null,
        solution: lesson.solution ?? null,
        bodyText: lessonBodyText(lesson),
        searchText: lessonSearchText(lesson),
      };
      await tx.insert(lessons).values(row).onConflictDoUpdate({ target: lessons.id, set: { ...row, updatedAt: sql`now()` } });
    }
    const stale = await tx.select({ id: lessons.id }).from(lessons).where(notInArray(lessons.id, list.map(l => l.id)));
    if (stale.length) {
      await tx.delete(lessons).where(inArray(lessons.id, stale.map(s => s.id)));
      console.log(`Eliminadas ${stale.length} lección(es) que ya no están en content/lessons: ${stale.map(s => s.id).join(', ')}`);
    }

    await tx.delete(conceptTermsTable);
    await tx.delete(concepts);
    if (vocab.length) {
      await tx.insert(concepts).values(vocab.map(c => ({ id: c.id, label: c.label, parent: c.parent, category: c.category, related: c.related })));
      const terms = vocab.flatMap(c => conceptTerms(c.id).map(term => ({ conceptId: c.id, term })));
      const unique = new Map<string, { conceptId: string; term: string }>(terms.map(t => [`${t.conceptId}\u0000${t.term}`, t]));
      await tx.insert(conceptTermsTable).values([...unique.values()]);
    }
  });

  const count = await db.select({ category: lessons.category, n: sql<number>`count(*)::int` }).from(lessons).groupBy(lessons.category);
  console.log(`Lecciones cargadas: ${list.length}`);
  for (const row of count) console.log(`  ${row.category}: ${row.n}`);
  console.log(`Conceptos: ${vocab.length}`);
  const orphan = await db.execute(sql`SELECT l.id FROM lessons l WHERE NOT EXISTS (SELECT 1 FROM concepts c WHERE c.id = ANY(l.concepts)) LIMIT 5`) as Array<{ id: string }>;
  if (orphan.length) console.log(`Aviso: lecciones con conceptos que no están en el vocabulario: ${orphan.map(o => o.id).join(', ')}`);
  const embeddingTable = await db.execute(sql`SELECT 1 FROM information_schema.tables WHERE table_name = 'lesson_embeddings'`) as unknown as Array<unknown>;
  if (list.some(l => l.exercise) && !embeddingTable.length) {
    console.log('Nota: sin tabla de embeddings (pgvector no instalado). La búsqueda semántica quedará desactivada.');
  }
  await closeDb();
}

main().catch(error => {
  console.error(error instanceof Error ? error.message : error);
  process.exit(1);
});
