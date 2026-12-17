/**
 * Comprueba rápidamente las lecciones de content/lessons: valida el JSON y los
 * conceptos, que el reto NO esté resuelto al abrirlo y que su `solution` lo resuelva
 * (con las macros ejecutadas de corrido, respondiendo «Aceptar» a sus cuadros de diálogo).
 *
 * Uso: npx tsx scripts/verify-lessons.ts [prefijo-de-id …]
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { lessonSchema, type Lesson } from '../shared/lesson';
import { conceptById } from '../api/search/intent/index';
import { ExerciseSession } from '../src/engine/retos/session';
import { applySolution } from '../src/engine/retos/solutions';

const DIR = fileURLToPath(new URL('../content/lessons', import.meta.url));
const prefixes = process.argv.slice(2);

const files = readdirSync(DIR)
  .filter(f => f.endsWith('.json'))
  .filter(f => !prefixes.length || prefixes.some(p => f.startsWith(p)))
  .sort();

let failed = 0;
for (const file of files) {
  const id = file.replace(/\.json$/, '');
  const problems: string[] = [];
  let lesson: Lesson;
  try {
    lesson = lessonSchema.parse(JSON.parse(readFileSync(join(DIR, file), 'utf8')));
  } catch (error) {
    failed++;
    console.log(`✗ ${id}: JSON inválido\n   ${(error as Error).message.split('\n').slice(0, 12).join('\n   ')}`);
    continue;
  }
  if (lesson.id !== id) problems.push(`el id «${lesson.id}» no coincide con el archivo`);
  for (const concept of lesson.concepts) if (!conceptById(concept)) problems.push(`concepto desconocido: ${concept}`);
  for (const tag of lesson.tags) {
    if (/[A-ZÁÉÍÓÚÑ]/.test(tag)) problems.push(`etiqueta con mayúsculas (se indexan en minúscula): ${tag}`);
  }
  if (lesson.exercise) {
    const session = new ExerciseSession(lesson.exercise);
    if (session.check().every(r => r.ok)) problems.push('el reto ya está resuelto al abrirlo');
    if (!lesson.solution?.length) problems.push('falta «solution»');
    else {
      try {
        applySolution(session, lesson.solution);
        for (const result of session.check().filter(r => !r.ok)) problems.push(`la solución no cumple: ${result.description}${result.hint ? ` → ${result.hint}` : ''}`);
      } catch (error) {
        problems.push((error as Error).message);
      }
    }
  }
  if (problems.length) {
    failed++;
    console.log(`✗ ${id}`);
    for (const problem of problems) console.log(`   - ${problem}`);
  } else {
    console.log(`✓ ${id}${lesson.exercise ? `  (${lesson.exercise.checks.length} comprobaciones)` : '  (solo lectura)'}`);
  }
}
console.log(`\n${files.length - failed}/${files.length} lecciones correctas`);
process.exit(failed ? 1 : 0);
