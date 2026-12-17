/**
 * Utilidades de texto para indexar lecciones (sin acentos, minúsculas) y los
 * textos que se indexan o se convierten en embeddings.
 */
import type { Lesson } from '../../shared/lesson';

/** Minúsculas, sin diacríticos (á→a, ñ→n) y con espacios simples. */
export function foldText(text: string): string {
  return text
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

/** Cuerpo indexable: teoría + reto + encabezados de las hojas. */
export function lessonBodyText(lesson: Lesson): string {
  const parts: string[] = [];
  for (const step of lesson.steps) parts.push(step.title, step.text.replace(/[`*_#>]/g, ' '), step.code ?? '', step.tip ?? '');
  const ex = lesson.exercise;
  if (ex) {
    parts.push(ex.scenario, ...ex.instructions, ...(ex.hints ?? []), ex.solution ?? '');
    for (const sheet of ex.sheets) {
      const first = sheet.rows?.[0] ?? [];
      parts.push(...first.filter((c): c is string => typeof c === 'string' && !c.startsWith('=')));
    }
  }
  return parts.filter(Boolean).join('\n');
}

/** Texto corto para trigramas: título + resumen + etiquetas (que incluyen los nombres de función). */
export function lessonSearchText(lesson: Lesson): string {
  return foldText([lesson.title, lesson.summary, ...lesson.tags].join(' '));
}

/** Texto que se convierte en embedding: lo esencial de la lección, sin datos de hoja. */
export function lessonEmbeddingText(lesson: Lesson): string {
  const parts = [lesson.title, lesson.summary, lesson.tags.join(', ')];
  for (const step of lesson.steps) parts.push(`${step.title}: ${step.text.replace(/[`*_#>]/g, ' ')}`);
  if (lesson.exercise) parts.push(lesson.exercise.scenario);
  return parts.join('\n').slice(0, 4000);
}
