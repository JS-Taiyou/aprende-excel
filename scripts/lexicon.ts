/**
 * Imprime el vocabulario de conceptos (id, etiqueta, categoría) para escribir
 * lecciones: `npm run lexicon` o `npx tsx scripts/lexicon.ts`.
 */
import { allConcepts } from '../api/search/intent/index';

const byCategory = new Map<string, string[]>();
for (const concept of allConcepts()) {
  const line = `${concept.id.padEnd(30)} ${concept.label}${concept.parent ? `  (dentro de ${concept.parent})` : ''}${concept.related.length ? `  relacionado: ${concept.related.join(', ')}` : ''}`;
  byCategory.set(concept.category, [...(byCategory.get(concept.category) ?? []), line]);
}
for (const [category, lines] of byCategory) {
  console.log(`\n# ${category}`);
  for (const line of lines) console.log(line);
}
