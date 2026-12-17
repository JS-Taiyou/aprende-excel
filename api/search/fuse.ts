/**
 * Fusión de las capas de búsqueda (Reciprocal Rank Fusion) + impulso por conceptos.
 * Funciones puras: se prueban sin base de datos.
 */
import type { Hit } from './retrieve';

export interface SourceHits {
  semantic?: Hit[];
  lexical?: Hit[];
  trigram?: Hit[];
}

export interface ConceptBoost {
  concept: string;
  weight: number;
}

export type SourceKind = 'semantic' | 'lexical' | 'trigram';

export interface Fused {
  id: string;
  score: number;
  conceptScore: number;
  /** Por qué coincide: capas con su posición y puntuación. */
  sources: Partial<Record<SourceKind, Hit>>;
  /** Conceptos detectados en la consulta que esta lección cubre. */
  concepts: Array<{ id: string; weight: number; exact: boolean }>;
}

export const RRF_K = 60;
const SOURCE_WEIGHT: Record<SourceKind, number> = { semantic: 1.0, lexical: 1.0, trigram: 0.6 };
/** Peso del impulso por conceptos respecto al RRF (ajustado para que gane una lección relevante que no salga primera en todas las capas). */
export const CONCEPT_WEIGHT = 0.0045;
/** Coincidencia por parentesco (padre/hijo) o relación entre conceptos. */
export const RELATED_AFFINITY = 0.55;
/** Peso mínimo de un resultado de texto que contiene pocas palabras de la consulta. */
export const COVERAGE_FLOOR = 0.4;

/**
 * Afinidad entre un concepto detectado y los conceptos de una lección:
 * 1 si la lección lo tiene, RELATED_AFFINITY si tiene un pariente o relacionado, 0 si no.
 */
export function affinity(concept: string, lessonConcepts: string[], isRelated: (a: string, b: string) => boolean): number {
  if (lessonConcepts.includes(concept)) return 1;
  return lessonConcepts.some(own => isRelated(concept, own)) ? RELATED_AFFINITY : 0;
}

export function fuse(hits: SourceHits, boosts: ConceptBoost[], lessonConcepts: Map<string, string[]>, isRelated: (a: string, b: string) => boolean): Fused[] {
  const acc = new Map<string, Fused>();
  const get = (id: string): Fused => {
    let f = acc.get(id);
    if (!f) {
      f = { id, score: 0, conceptScore: 0, sources: {}, concepts: [] };
      acc.set(id, f);
    }
    return f;
  };
  const lists: Array<[SourceKind, Hit[] | undefined]> = [
    ['semantic', hits.semantic],
    ['lexical', hits.lexical],
    ['trigram', hits.trigram],
  ];
  for (const [kind, list] of lists) {
    for (const hit of list ?? []) {
      const f = get(hit.id);
      // Una lección que contiene la mitad de las palabras pesa menos que una que las contiene todas.
      const coverage = kind === 'lexical' ? COVERAGE_FLOOR + (1 - COVERAGE_FLOOR) * (hit.coverage ?? 1) : 1;
      f.score += (SOURCE_WEIGHT[kind] * coverage) / (RRF_K + hit.rank);
      f.sources[kind] = hit;
    }
  }
  if (boosts.length) {
    for (const [id, own] of lessonConcepts) {
      let total = 0;
      const matched: Fused['concepts'] = [];
      for (const boost of boosts) {
        const a = affinity(boost.concept, own, isRelated);
        if (a > 0) {
          total += a * boost.weight;
          matched.push({ id: boost.concept, weight: boost.weight, exact: a === 1 });
        }
      }
      if (total > 0) {
        const f = get(id);
        f.conceptScore = total;
        f.concepts = matched;
      }
    }
  }
  const out = [...acc.values()];
  for (const f of out) f.score += CONCEPT_WEIGHT * f.conceptScore;
  out.sort((a, b) => b.score - a.score || a.id.localeCompare(b.id));
  return out;
}

export const SOURCE_LABEL: Record<SourceKind, string> = {
  semantic: 'Significado parecido',
  lexical: 'Contiene tus palabras',
  trigram: 'Escritura parecida',
};
