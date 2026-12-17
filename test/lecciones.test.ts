/**
 * Prueba de solubilidad: cada lección de content/lessons debe tener un reto que
 * NO esté resuelto al abrirlo y que SÍ se resuelva aplicando su `solution`.
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import { lessonSchema, type Lesson } from '../shared/lesson';
import { applySolution } from '../src/engine/retos/solutions';
import { ExerciseSession } from '../src/engine/retos/session';
import { validators } from '../src/engine/retos/validators';

const DIR = fileURLToPath(new URL('../content/lessons', import.meta.url));
const files = readdirSync(DIR)
  .filter(f => f.endsWith('.json'))
  .sort();
const lessons: Lesson[] = files.map(file => lessonSchema.parse(JSON.parse(readFileSync(join(DIR, file), 'utf8'))));

describe('catálogo de lecciones', () => {
  it('carga y valida todos los archivos', () => {
    expect(lessons.length).toBeGreaterThan(0);
    for (const lesson of lessons) {
      expect(lesson.id, `el id debe coincidir con el archivo (${lesson.id})`).toMatch(/^[a-z0-9-]+$/);
      if (lesson.exercise) {
        for (const check of lesson.exercise.checks) {
          if (check.type === 'validator') {
            const name = (check.detail as { name?: string }).name ?? '';
            expect(validators[name], `validador «${name}» usado en ${lesson.id}`).toBeDefined();
          }
        }
      }
    }
  });

  for (const file of files) {
    const lesson = lessons.find(l => l.id === file.replace(/\.json$/, ''))!;
    describe(lesson.id, () => {
      it('el nombre del archivo es el id', () => {
        expect(file).toBe(`${lesson.id}.json`);
      });
      if (!lesson.exercise) {
        it('es solo lectura (sin reto)', () => {
          expect(lesson.steps.length).toBeGreaterThanOrEqual(2);
        });
        return;
      }
      it('el reto no está resuelto de entrada', () => {
        const session = new ExerciseSession(lesson.exercise!);
        expect(session.check().every(r => r.ok)).toBe(false);
      });
      it('la solución resuelve el reto', () => {
        const session = new ExerciseSession(lesson.exercise!);
        expect(Array.isArray(lesson.solution) && lesson.solution.length, 'falta «solution»').toBeTruthy();
        applySolution(session, lesson.solution ?? []);
        const failed = session.check().filter(r => !r.ok);
        expect(failed.map(r => `${r.description} → ${r.hint ?? ''}`)).toEqual([]);
      });
    });
  }
});
