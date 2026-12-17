/**
 * Stemmer ligero de español: puerto fiel de `reference/go-search/stemmer.go`.
 * Espera palabras ya normalizadas (minúsculas, sin acentos), como todas las
 * que pasan por la canalización de este paquete.
 */

/** Sufijos frecuentes del español, de más largo a más corto. */
const suffixes = [
  // sustantivos derivados
  'amientos', 'imiento',
  'adora',
  'encia', 'ancia', 'acion', 'ucion',
  'mente', 'able', 'ible', 'idad',
  'ismo', 'ista', 'eria', 'anza',
  // gerundios y participios
  'ando', 'iendo',
  'ado', 'ada', 'ido', 'ida',
  // agentivos y adjetivos
  'ador', 'oso', 'osa', 'ivo', 'iva',
  // infinitivos
  'ar', 'er', 'ir',
] as const;

function isVowelLower(c: string): boolean {
  return c === 'a' || c === 'e' || c === 'i' || c === 'o' || c === 'u';
}

/**
 * Deriva una palabra en español ya normalizada. Quita el plural, luego sufijos
 * frecuentes por la tabla de más largo a más corto (hasta dos pasadas) y por
 * último las vocales finales mientras la raíz siga teniendo al menos 4 letras.
 * Nunca devuelve una raíz de menos de 3 letras.
 */
export function stem(word: string): string {
  if (word.length < 4) return word;
  let w = word;

  // 1. Plural.
  if (w.endsWith('ces') && w.length > 4) {
    w = w.slice(0, w.length - 3) + 'z';
  } else if (w.endsWith('es') && w.length - 2 >= 3) {
    w = w.slice(0, w.length - 2);
  } else if (w.endsWith('s') && w.length - 1 >= 3) {
    w = w.slice(0, w.length - 1);
  }

  // 2. Tabla de sufijos. La segunda pasada solo admite sufijos de 3+ letras
  // para no recortar verbos de raíces ya cortas («numeracion»→«numer», no «num»).
  for (let pass = 0; pass < 2; pass++) {
    const min = pass === 0 ? 0 : 3;
    let matched = false;
    for (const suf of suffixes) {
      if (suf.length >= min && w.endsWith(suf) && w.length - suf.length >= 3) {
        w = w.slice(0, w.length - suf.length);
        matched = true;
        break;
      }
    }
    if (!matched) break;
  }

  // 3. Vocales finales, mientras la raíz conserve al menos 4 letras.
  while (w.length >= 4 && isVowelLower(w.charAt(w.length - 1))) {
    w = w.slice(0, w.length - 1);
  }
  return w;
}
