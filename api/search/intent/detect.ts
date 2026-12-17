/**
 * Detección de conceptos: puerto fiel de la maquinaria de `lexicon.go` y de
 * `relatedness`/`sortDetected` en Go. Reconoce conceptos en el flujo de tokens
 * derivados de la consulta: primero frases largas (greedy, de más larga a más
 * corta, con peso ×1.5) y después palabras sueltas, con una regla especial
 * para el «si» a secas.
 */
import {
  childrenOfMap,
  conceptDefById,
  conceptDefs,
  functionDisplay,
  lowWeightForms,
  relatedOfMap,
  type ConceptDef,
} from './lexicon';
import { pipelineTokens } from './normalize';
import { stem } from './stemmer';

// ---------------------------------------------------------------- índice

/** Forma superficial ya procesada y lista para casar. */
interface Surface {
  conceptID: string;
  display: string;
  /** Forma normalizada tal cual (para casar exacto). */
  raw: string;
  weight: number;
  /** Tokens derivados de la forma. */
  tokens: string[];
}

/** Frases de varias palabras: claves de tokens derivados unidos por espacios. */
const surfacesByPhrase = new Map<string, Surface[]>();

/** Formas de una sola palabra, por token derivado. */
const surfacesByToken = new Map<string, Surface[]>();

/** Frase superficial más larga del léxico. */
let maxPhraseTokens = 0;

function pushIndexed(key: string, s: Surface, phrase: boolean): void {
  const map = phrase ? surfacesByPhrase : surfacesByToken;
  const list = map.get(key);
  if (list) list.push(s);
  else map.set(key, [s]);
}

// Índice de formas superficiales: cada forma pasa por la misma canalización
// (normalizar + pre-paso + tokenizar + derivar) que las consultas, así que las
// inflexiones coinciden solas.
for (const c of conceptDefs) {
  for (const form of c.forms) {
    let w = 1.0;
    const lw = lowWeightForms[form.toLowerCase()];
    if (lw !== undefined) w = lw;
    const rawToks = pipelineTokens(form);
    const toks = rawToks.map(stem);
    if (toks.length === 0) continue;
    const s: Surface = {
      conceptID: c.id,
      display: form,
      raw: rawToks.join(' '),
      weight: w,
      tokens: toks,
    };
    const phrase = toks.length > 1;
    pushIndexed(toks.join(' '), s, phrase);
    if (phrase && toks.length > maxPhraseTokens) maxPhraseTokens = toks.length;
  }
}

// ---------------------------------------------------------------- detección

export interface Detected {
  id: string;
  weight: number;
  /** Forma superficial que lo disparó. */
  display: string;
  /** true si salió de una frase de varias palabras (peso ×1.5). */
  phrase: boolean;
}

/** Contextos donde «si» a secas se refiere a la función: «si(», «función si»… */
const siContextRe = new RegExp(
  'si\\s*\\(' +
    '|funcion\\s+si|formula\\s+si|si\\s+anidado|si\\s+conjunto|sentencia\\s+si' +
    '|funcion\\s+if|si\\s+condicional',
);

/** Mira la consulta normalizada para decidir si el «si» es la función SI. */
export function siFunctionContext(normalizedQuery: string): boolean {
  return siContextRe.test(normalizedQuery);
}

/**
 * Reconoce conceptos en el flujo de tokens derivados (`stems`) y sus tokens
 * crudos (`full`, mismo orden y longitud). `normalizedQuery` sirve para
 * desambiguar el «si» español de la función SI.
 */
export function detectConcepts(
  stems: string[],
  full: string[],
  normalizedQuery: string,
): Detected[] {
  const best = new Map<string, Detected>();
  const add = (id: string, w: number, display: string, phrase: boolean): void => {
    const d = best.get(id);
    if (d) {
      if (w > d.weight) {
        d.weight = w;
        d.display = display;
        d.phrase = phrase;
      }
      return;
    }
    best.set(id, { id, weight: w, display, phrase });
  };

  // Frases (greedy, de más larga a más corta).
  for (let i = 0; i < stems.length; ) {
    let matched = false;
    for (let n = maxPhraseTokens; n >= 2; n--) {
      if (i + n > stems.length) continue;
      const key = stems.slice(i, i + n).join(' ');
      const forms = surfacesByPhrase.get(key);
      if (forms) {
        for (const f of forms) add(f.conceptID, f.weight * 1.5, f.display, true);
        i += n;
        matched = true;
        break;
      }
    }
    if (!matched) i++;
  }

  // Palabras sueltas: la palabra sigue detectando aunque ya esté dentro de una
  // frase («ordenar por varios criterios» también activa ordenar). Para evitar
  // colisiones del stemmer («varios»/«variables» comparten raíz), una palabra
  // sola casa si es exactamente la forma superficial o si su raíz tiene al
  // menos 4 letras.
  for (let i = 0; i < stems.length; i++) {
    const st = stems[i];
    const forms = surfacesByToken.get(st);
    if (!forms) continue;
    const raw = i < full.length ? full[i] : '';
    for (const f of forms) {
      if (st.length < 4 && f.raw !== raw) continue;
      add(f.conceptID, f.weight, f.display, false);
    }
  }

  // El SI a secas solo importa si huele a función.
  if (siFunctionContext(normalizedQuery)) {
    add('si', 1.0, 'función SI', false);
  }

  const out = Array.from(best.values());
  // Peso descendente; a igualdad, id ascendente (igual que sortDetected).
  out.sort((a, b) => {
    if (a.weight !== b.weight) return b.weight - a.weight;
    return a.id < b.id ? -1 : a.id > b.id ? 1 : 0;
  });
  return out;
}

// ---------------------------------------------------------------- boosts

/** Pesos de afinidad, los mismos números que la relatedness de Go. */
export const EXACT_BOOST = 1.0;
export const RELATED_BOOST = 0.55;

/**
 * Mapa de afinidad para las lecciones: por cada concepto detectado, el propio
 * id pesa 1.0 y su padre, sus hijos y sus relacionados pesan 0.55 (igual que
 * `relatedness` vista desde la lección). Sin duplicados: se queda el peso
 * mayor. Ordenado por peso descendente y luego por id.
 */
export function buildBoosts(
  detected: Detected[],
): Array<{ concept: string; weight: number }> {
  const best = new Map<string, number>();
  const consider = (id: string, weight: number): void => {
    const prev = best.get(id);
    if (prev === undefined || weight > prev) best.set(id, weight);
  };
  for (const d of detected) {
    consider(d.id, EXACT_BOOST);
    const def: ConceptDef | undefined = conceptDefById.get(d.id);
    if (def && def.parent !== '') consider(def.parent, RELATED_BOOST);
    const children = childrenOfMap.get(d.id);
    if (children) for (const child of children) consider(child, RELATED_BOOST);
    const rel = relatedOfMap.get(d.id);
    if (rel) for (const r of rel) consider(r, RELATED_BOOST);
  }
  return Array.from(best, ([concept, weight]) => ({ concept, weight })).sort((a, b) => {
    if (a.weight !== b.weight) return b.weight - a.weight;
    return a.concept < b.concept ? -1 : 1;
  });
}

/**
 * Nombres canónicos de función reconocidos en el flujo de tokens ya
 * normalizado (post pre-paso), con su forma de mostrar (BUSCARV, #N/D…).
 */
export function collectFunctions(full: string[]): string[] {
  const out: string[] = [];
  const seen = new Set<string>();
  for (const tok of full) {
    const disp = functionDisplay[tok];
    if (disp !== undefined && !seen.has(disp)) {
      seen.add(disp);
      out.push(disp);
    }
  }
  return out;
}
