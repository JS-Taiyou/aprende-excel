/**
 * Tolerancia a erratas: puerto fiel de `reference/go-search/fuzzy.go`.
 * Distancia de Damerau-Levenshtein (con transposiciones de adyacentes) contra
 * el vocabulario conocido, con umbral según la longitud del token.
 */
import { conceptDefs, functionDisplay } from './lexicon';
import { normalize, tokenize } from './normalize';
import { stem } from './stemmer';

/** Distancia de Damerau-Levenshtein entre dos cadenas cortas. */
export function editDistance(a: string, b: string): number {
  const ra = Array.from(a);
  const rb = Array.from(b);
  const la = ra.length;
  const lb = rb.length;
  if (la === 0) return lb;
  if (lb === 0) return la;
  let prev2 = new Array<number>(lb + 1).fill(0); // fila i-2
  let prev = new Array<number>(lb + 1).fill(0); // fila i-1
  let cur = new Array<number>(lb + 1).fill(0); // fila i
  for (let j = 0; j <= lb; j++) prev[j] = j;
  for (let i = 1; i <= la; i++) {
    cur[0] = i;
    for (let j = 1; j <= lb; j++) {
      const cost = ra[i - 1] === rb[j - 1] ? 0 : 1;
      let m = Math.min(cur[j - 1] + 1, prev[j] + 1, prev[j - 1] + cost);
      if (i > 1 && j > 1 && ra[i - 1] === rb[j - 2] && ra[i - 2] === rb[j - 1]) {
        const t = prev2[j - 2] + 1;
        if (t < m) m = t;
      }
      cur[j] = m;
    }
    const tmp = prev2;
    prev2 = prev;
    prev = cur;
    cur = tmp;
  }
  return prev[lb];
}

/** Distancia máxima aceptada para un token según su longitud. */
export function fuzzyThreshold(n: number): number {
  if (n >= 8) return 2;
  if (n >= 5) return 1;
  return 0;
}

interface FuzzyCandidate {
  /** Forma que se muestra («BUSCARV», «fórmulas»). */
  display: string;
  /** Forma normalizada para comparar. */
  raw: string;
  /** Raíz para casar a nivel de raíz. */
  stem: string;
  /** Los nombres de función ganan los desempates. */
  isFunc: boolean;
}

// raw → display para sugerir, y raíces para saber si un token ya es conocido.
const knownTerms = new Map<string, string>();
const knownStems = new Set<string>();
const knownList: FuzzyCandidate[] = [];

function addTerm(display: string, isFunc: boolean): void {
  const raw = normalize(display);
  if (raw === '') return;
  if (!knownTerms.has(raw) || isFunc) knownTerms.set(raw, display);
  for (const tok of tokenize(raw)) knownStems.add(stem(tok));
}

// Se alimenta una sola vez, igual que el init() de Go: etiquetas y formas del
// léxico, y después los nombres de función (que se quedan con el display).
for (const c of conceptDefs) {
  addTerm(c.label, false);
  for (const f of c.forms) addTerm(f, false);
}
for (const disp of Object.values(functionDisplay)) {
  addTerm(disp, true);
}

for (const [raw, disp] of knownTerms) {
  knownList.push({
    display: disp,
    raw,
    stem: stem(raw),
    isFunc: functionDisplay[raw] !== undefined,
  });
}
knownList.sort((a, b) => (a.raw < b.raw ? -1 : a.raw > b.raw ? 1 : 0));

/** ¿La raíz ya pertenece al vocabulario? */
export function isKnownStem(stemmed: string): boolean {
  return knownStems.has(stemmed);
}

/** Rompe empates: primero los nombres de función, luego los términos más largos. */
function betterCandidate(c: FuzzyCandidate, current: string): boolean {
  if (current === '') return true;
  const cIsFunc = functionDisplay[normalize(c.display)] !== undefined;
  const curIsFunc = functionDisplay[normalize(current)] !== undefined;
  if (cIsFunc !== curIsFunc) return cIsFunc;
  return c.raw.length > normalize(current).length;
}

export interface FuzzyHit {
  display: string;
  dist: number;
}

/**
 * Busca el término conocido más cercano a un token desconocido. Acepta la
 * misma raíz tras una edición o una distancia de Damerau-Levenshtein dentro
 * del umbral según longitud. Devuelve null si nada casa.
 */
export function fuzzyLookup(token: string): FuzzyHit | null {
  if (token.length < 4) return null;
  const threshold = fuzzyThreshold(token.length);
  if (threshold === 0) return null;
  let bestDist = threshold + 1;
  let bestDisp = '';
  const st = stem(token);
  for (const c of knownList) {
    if (c.raw === token) return { display: c.display, dist: 0 };
    let d = editDistance(token, c.raw);
    // El casar por raíz exige raíces de 4+ letras: las de 3 colisionan
    // demasiado («voladores»→vol frente a «dolar»→dol).
    if (st.length >= 4 && c.stem.length >= 4) {
      const ds = editDistance(st, c.stem);
      if (ds < d) d = ds;
    }
    if (d < bestDist || (d === bestDist && betterCandidate(c, bestDisp))) {
      bestDist = d;
      bestDisp = c.display;
    }
  }
  if (bestDist <= threshold) return { display: bestDisp, dist: bestDist };
  return null;
}
