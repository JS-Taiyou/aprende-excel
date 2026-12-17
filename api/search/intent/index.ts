/**
 * Interprete de consultas en lenguaje natural para el buscador: puerto a
 * TypeScript de la parte de «query understanding» de un prototipo en Go
 * (normalize, stemmer, lexicon y fuzzy) que sirvió de referencia; sus tablas de casos
 * viven en `test/intent.test.ts`. El ranking vive ahora en
 * Postgres (tsvector, pg_trgm, pgvector); este módulo solo interpreta: qué
 * conceptos de Excel significa la consulta, qué funciones nombra, qué erratas
 * corrige y qué lecciones conviene potenciar.
 *
 * API pública:
 *   - allConcepts / conceptById / isAncestor / conceptTerms (vocabulario);
 *   - interpretQuery (todo lo que se entiende de una consulta);
 *   - normalize / tokenize / stem / pipelineTokens, expuestos para el script
 *     de siembra y para las pruebas (la misma canalización del lado Postgres).
 */
import { buildBoosts, collectFunctions, detectConcepts, type Detected } from './detect';
import { fuzzyLookup, isKnownStem } from './fuzzy';
import {
  conceptDefById,
  conceptDefs,
  relatedOfMap,
  type CategoryId,
} from './lexicon';
import {
  isDigitCh,
  isLetterCh,
  isStopWord,
  normalize,
  pipelineTokens,
  tokenize,
  applyPrePass,
} from './normalize';
import { stem } from './stemmer';

export type { CategoryId };

export { normalize, tokenize, stem, pipelineTokens };

/** Concepto del vocabulario controlado (para «explorar por tema»). */
export interface ConceptInfo {
  id: string;
  label: string;
  parent: string | null;
  related: string[];
  category: CategoryId;
}

/** Concepto reconocido en la consulta. */
export interface ConceptMatch {
  id: string;
  label: string;
  weight: number;
  /** Forma superficial que lo disparó, tal cual está en el léxico. */
  surface: string;
  /** true si salió de una frase de varias palabras (peso ×1.5). */
  phrase: boolean;
}

/** Errata corregida: el token escrito y el término conocido más cercano. */
export interface FuzzySuggestion {
  from: string;
  to: string;
}

/** Todo lo que se entiende de una consulta. */
export interface QueryIntent {
  /** Conceptos reconocidos, deduplicados por id, de mayor peso a menor. */
  concepts: ConceptMatch[];
  /** Funciones reconocidas, en forma de mostrar («BUSCARV», «#N/D»). */
  functions: string[];
  /** Erratas corregidas, p. ej. { from: 'buscarg', to: 'BUSCARV' }. */
  fuzzy: FuzzySuggestion[];
  /** Tokens normalizados y sin acentos, sin palabras vacías (búsqueda léxica/trigramas). */
  tokens: string[];
  /** Consulta original con las correcciones de erratas aplicadas. */
  correctedQuery: string;
  /** Afinidad con lecciones: 1.0 el concepto exacto, 0.55 padre/hijo/relacionado. */
  boosts: Array<{ concept: string; weight: number }>;
}

/** Vocabulario controlado completo, en el orden del léxico de Go. */
export function allConcepts(): ConceptInfo[] {
  return conceptDefs.map((c) => ({
    id: c.id,
    label: c.label,
    parent: c.parent === '' ? null : c.parent,
    related: [...(relatedOfMap.get(c.id) ?? [])],
    category: c.category,
  }));
}

/** Concepto por id, o null si no pertenece al vocabulario. */
export function conceptById(id: string): ConceptInfo | null {
  const c = conceptDefById.get(id);
  if (!c) return null;
  return {
    id: c.id,
    label: c.label,
    parent: c.parent === '' ? null : c.parent,
    related: [...(relatedOfMap.get(c.id) ?? [])],
    category: c.category,
  };
}

/** true cuando `concept` es ancestro de `other` (o el mismo). */
export function isAncestor(concept: string, other: string): boolean {
  let cur: string | null = other;
  const seen = new Set<string>();
  while (cur !== null && !seen.has(cur)) {
    if (cur === concept) return true;
    seen.add(cur);
    cur = conceptDefById.get(cur)?.parent ?? null;
  }
  return false;
}

/**
 * Formas superficiales de un concepto (para llenar la tabla de Postgres en la
 * siembra): minúsculas y sin acentos, tal como están escritas en el léxico.
 */
export function conceptTerms(conceptId: string): string[] {
  const c = conceptDefById.get(conceptId);
  if (!c) return [];
  return c.forms.map((f) => normalize(f));
}

/**
 * Reconstruye la consulta original sustituyendo solo los tokens con errata por
 * su corrección; el resto se conserva tal cual (mayúsculas y acentos incluidos).
 * Recorre la cadena original con el mismo criterio de tokens que `tokenize`
 * (runas de letras y, separadas, de dígitos), porque los `from` de fuzzy son
 * tokens normalizados.
 */
function buildCorrectedQuery(raw: string, corrections: Map<string, string>): string {
  let out = '';
  let i = 0;
  while (i < raw.length) {
    const cp = raw.codePointAt(i) as number;
    const ch = String.fromCodePoint(cp);
    const firstIsDigit = isDigitCh(ch);
    if (firstIsDigit || isLetterCh(ch)) {
      // Runa completa de un mismo tipo (letras o dígitos), como en tokenize.
      let j = i;
      let run = '';
      while (j < raw.length) {
        const c2 = String.fromCodePoint(raw.codePointAt(j) as number);
        const digit2 = isDigitCh(c2);
        const letter2 = isLetterCh(c2);
        if ((firstIsDigit && digit2) || (!firstIsDigit && letter2)) {
          run += c2;
          j += c2.length;
        } else {
          break;
        }
      }
      const norm = normalize(run);
      const replacement = norm.includes(' ') ? undefined : corrections.get(norm);
      out += replacement !== undefined ? replacement : run;
      i = j;
    } else {
      out += ch;
      i += ch.length;
    }
  }
  return out;
}

/** Interpreta una consulta en lenguaje natural. */
export function interpretQuery(query: string): QueryIntent {
  const normalized = normalize(query);
  const full = tokenize(applyPrePass(normalized));
  if (full.length === 0) {
    return { concepts: [], functions: [], fuzzy: [], tokens: [], correctedQuery: query, boosts: [] };
  }
  const stems = full.map((t) => stem(t));
  const detected: Detected[] = detectConcepts(stems, full, normalized);
  const functions = collectFunctions(full);

  // Tolerancia a erratas: tokens largos con raíz desconocida.
  const fuzzy: FuzzySuggestion[] = [];
  const seenRaw = new Set<string>();
  for (const tok of full) {
    if (isStopWord(tok) || seenRaw.has(tok)) continue;
    seenRaw.add(tok);
    if (isKnownStem(stem(tok))) continue;
    const hit = fuzzyLookup(tok);
    if (hit) fuzzy.push({ from: tok, to: hit.display });
  }

  const corrections = new Map(fuzzy.map((f) => [f.from, f.to]));
  const tokens = full.filter((t) => !isStopWord(t));

  return {
    concepts: detected.map((d) => ({
      id: d.id,
      label: labelOf(d.id),
      weight: d.weight,
      surface: d.display,
      phrase: d.phrase,
    })),
    functions,
    fuzzy,
    tokens,
    correctedQuery: fuzzy.length > 0 ? buildCorrectedQuery(query, corrections) : query,
    boosts: buildBoosts(detected),
  };
}

/** Etiqueta en español de un concepto (su id si no estuviera en el léxico). */
function labelOf(id: string): string {
  return conceptDefById.get(id)?.label ?? id;
}
