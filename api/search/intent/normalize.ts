/**
 * Normalización y tokenización: puerto fiel de un prototipo en Go que sirvió de referencia (ya eliminado).
 * La misma canalización se aplica a las consultas y a las formas superficiales
 * del léxico, así que basta con ser consistente.
 */

/**
 * Reduce a su letra base los caracteres acentuados y especiales más comunes en
 * español y lenguas vecinas (puerto de `accentMap`).
 */
const accentPairs: Array<[string, string]> = [
  ['à', 'a'], ['á', 'a'], ['â', 'a'], ['ã', 'a'], ['ä', 'a'], ['å', 'a'], ['æ', 'ae'],
  ['ç', 'c'],
  ['è', 'e'], ['é', 'e'], ['ê', 'e'], ['ë', 'e'],
  ['ì', 'i'], ['í', 'i'], ['î', 'i'], ['ï', 'i'], ['ı', 'i'],
  ['ñ', 'n'],
  ['ò', 'o'], ['ó', 'o'], ['ô', 'o'], ['õ', 'o'], ['ö', 'o'], ['ø', 'o'], ['œ', 'oe'],
  ['ù', 'u'], ['ú', 'u'], ['û', 'u'], ['ü', 'u'],
  ['ý', 'y'], ['ÿ', 'y'],
  ['ß', 'ss'],
  ['ā', 'a'], ['ă', 'a'], ['ą', 'a'],
  ['ć', 'c'], ['ĉ', 'c'], ['ċ', 'c'], ['č', 'c'],
  ['ď', 'd'], ['đ', 'd'],
  ['ĕ', 'e'], ['ė', 'e'], ['ę', 'e'], ['ě', 'e'],
  ['ĝ', 'g'], ['ğ', 'g'], ['ġ', 'g'], ['ģ', 'g'],
  ['ĥ', 'h'], ['ħ', 'h'],
  ['ĩ', 'i'], ['ī', 'i'], ['ĭ', 'i'], ['į', 'i'],
  ['ĵ', 'j'],
  ['ķ', 'k'],
  ['ĺ', 'l'], ['ļ', 'l'], ['ľ', 'l'], ['ł', 'l'],
  ['ń', 'n'], ['ņ', 'n'], ['ň', 'n'], ['ŋ', 'n'],
  ['ō', 'o'], ['ŏ', 'o'], ['ő', 'o'],
  ['ŕ', 'r'], ['ŗ', 'r'], ['ř', 'r'],
  ['ś', 's'], ['ŝ', 's'], ['ş', 's'], ['š', 's'],
  ['ţ', 't'], ['ť', 't'], ['ŧ', 't'],
  ['ũ', 'u'], ['ū', 'u'], ['ŭ', 'u'], ['ů', 'u'], ['ű', 'u'], ['ų', 'u'],
  ['ŵ', 'w'],
  ['ź', 'z'], ['ż', 'z'], ['ž', 'z'],
  ['€', 'euros'],
];

const accentMap = new Map(accentPairs);

/** ¿Es letra Unicode (categorías L*)? Equivalente a unicode.IsLetter de Go. */
export function isLetterCh(ch: string): boolean {
  return /\p{L}/u.test(ch);
}

/** ¿Es dígito decimal (categoría Nd)? Equivalente a unicode.IsDigit de Go. */
export function isDigitCh(ch: string): boolean {
  return /\p{Nd}/u.test(ch);
}

/** Minúsculas y sin acentos (é→e, ñ→n). Primera fase de todas las canalizaciones. */
export function normalize(s: string): string {
  const lower = s.toLowerCase();
  let out = '';
  for (const ch of lower) {
    const repl = accentMap.get(ch);
    out += repl !== undefined ? repl : ch;
  }
  return out;
}

/**
 * Parte un texto ya normalizado en tokens: secuencias de letras y, separadas,
 * secuencias de dígitos. «espacios2» produce «espacios» y «2».
 */
export function tokenize(normalized: string): string[] {
  const toks: string[] = [];
  let cur = '';
  let digitRun = false;
  const flush = (): void => {
    if (cur !== '') {
      toks.push(cur);
      cur = '';
    }
  };
  for (const ch of normalized) {
    if (isDigitCh(ch)) {
      if (cur !== '' && !digitRun) flush();
      cur += ch;
      digitRun = true;
    } else if (isLetterCh(ch)) {
      if (cur !== '' && digitRun) flush();
      cur += ch;
      digitRun = false;
    } else {
      flush();
      digitRun = false;
    }
  }
  flush();
  return toks;
}

/**
 * Patrones del pre-paso de nombres de función y códigos de error: convierten
 * variantes escritas (con puntos, espacios o códigos de error) en un único
 * token canónico antes de tokenizar. El orden importa: las variantes largas
 * van primero.
 */
const prePassSpec: Array<[pattern: string, canonical: string]> = [
  ['#\\s*n\\s*/\\s*d', 'errnd'],
  ['#\\s*div\\s*/\\s*0', 'errdivcero'],
  ['#\\s*[¿¡]?\\s*nombre\\s*\\?*', 'errnombre'],
  ['#\\s*[¿¡]?\\s*valor\\s*!*', 'errvalor'],
  ['#\\s*ref\\s*!*', 'errref'],
  ['sumar[.\\s]*si[.\\s]*conjunto', 'sumarsiconjunto'],
  ['contar[.\\s]*si[.\\s]*conjunto', 'contarsiconjunto'],
  ['sumar[.\\s]*si\\b', 'sumarsi'],
  ['contar[.\\s]*si\\b', 'contarsi'],
  ['si[.\\s]*error\\b', 'sierror'],
  ['\\bcountifs\\b', 'contarsiconjunto'],
  ['\\bcountif\\b', 'contarsi'],
  ['\\bsumifs\\b', 'sumarsiconjunto'],
  ['\\bsumif\\b', 'sumarsi'],
  ['\\biferror\\b', 'sierror'],
  ['\\bvlookup\\b', 'buscarv'],
  ['\\bbuscar\\s*v\\b', 'buscarv'],
  ['\\bxlookup\\b', 'buscarx'],
  ['\\bbuscar\\s*x\\b', 'buscarx'],
  ['\\bindex\\b', 'indice'],
  ['\\bmatch\\b', 'coincidir'],
  ['\\bcounta\\b', 'contara'],
  ['\\bcount\\b', 'contar'],
  ['\\btrim\\b', 'espacios'],
  ['\\bleft\\b', 'izquierda'],
  ['\\bright\\b', 'derecha'],
  ['\\bmid\\b', 'extrae'],
  ['\\bconcatenate\\b', 'concatenar'],
  ['\\bconcat\\b', 'concatenar'],
  ['\\btextjoin\\b', 'unircadenas'],
  ['\\btoday\\b', 'hoy'],
  ['\\bnow\\b', 'ahora'],
  ['\\bupper\\b', 'mayusc'],
  ['\\blower\\b', 'minusc'],
  ['\\bproper\\b', 'nompropio'],
  ['\\bround\\b', 'redondear'],
  ['\\bfilter\\b', 'filtrar'],
  ['\\bunique\\b', 'unicos'],
  ['\\bsortby\\b', 'ordenarpor'],
  ['\\baverage\\b', 'promedio'],
];

const prePassPatterns = prePassSpec.map(([pattern, canonical]) => ({
  re: new RegExp(pattern, 'g'),
  canonical,
}));

/** Canonicaliza nombres de función («sumar.si», «countifs») y códigos de error. */
export function applyPrePass(normalized: string): string {
  let s = normalized;
  for (const p of prePassPatterns) {
    // Los canónicos nunca contienen «$», así que el reemplazo directo es seguro.
    s = s.replace(p.re, ` ${p.canonical} `);
  }
  return s;
}

/** Canalización completa de tokens: normalizar, pre-paso y tokenizar. */
export function pipelineTokens(text: string): string[] {
  return tokenize(applyPrePass(normalize(text)));
}

/**
 * Palabras que, solas, no aportan nada a la búsqueda. Solo se excluyen del
 * bolso de términos: la detección de conceptos usa el flujo completo, así que
 * las frases con «de», «por», «a»… siguen funcionando.
 */
const stopWordSet = new Set([
  'a', 'al', 'como', 'con', 'de', 'del', 'do', 'el', 'en', 'es', 'for',
  'hacer', 'how', 'in', 'is', 'la', 'las', 'lo', 'los', 'mas', 'me', 'mi',
  'necesito', 'o', 'of', 'para', 'por', 'pero', 'puedo', 'que', 'quiero',
  'se', 'si', 'son', 'su', 'te', 'the', 'tengo', 'to', 'tu', 'un', 'una',
  'ya', 'yo',
]);

/** ¿Es palabra vacía un token (sin derivar)? */
export function isStopWord(tok: string): boolean {
  return stopWordSet.has(tok);
}
