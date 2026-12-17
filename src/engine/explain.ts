/**
 * Explicador de fórmulas. A partir del árbol que produce el analizador obtiene:
 *   - los tokens para colorear la fórmula (cada referencia y cada función con su color),
 *   - las partes de primer nivel, separadas por el operador de menor jerarquía,
 *   - una frase que dice qué calcula, respetando el orden de operaciones y troceada
 *     para que cada trozo lleve el color de su función o de su referencia,
 *   - los pasos en el orden en que Excel los resuelve, con su valor si hay hoja.
 * No conoce la interfaz: solo lee el AST y, si se le pasa una hoja, evalúa con el evaluador.
 */
import { isMatrix, resolveFunction } from './evaluator/functions';
import { evaluateText } from './evaluator/evaluator';
import { parseFormula, tokenize, type CellRefTok, type Node, type Tok } from './evaluator/parser';
import { colToLetters } from './model/refs';
import { formatNumber } from './model/sheet';
import { isErr, type CellValue, type Matrix, type Sheet } from './model/types';
import { getProfile, type AppProfile } from './profile';

export type TokenKind = 'function' | 'reference' | 'number' | 'text' | 'boolean' | 'error' | 'operator' | 'paren' | 'separator' | 'unknown' | 'space';

export interface HighlightToken {
  text: string;
  kind: TokenKind;
  /** Color de la referencia (índice en REF_COLORS); -1 si no es una referencia. */
  color: number;
  /** Llamada a la que pertenece el token (nombre de función y sus paréntesis); -1 si no. */
  call: number;
  /** Parte de primer nivel a la que pertenece el token; -1 si no. */
  part: number;
}

export interface ExplainedRef {
  /** Como está escrita en la fórmula (p. ej. «C10:C15»). */
  formula: string;
  /** Como se nombra en la explicación («C10 a C15», «columna A»). */
  label: string;
  color: number;
}

/** Trozo de la explicación: `call` y `ref` son índices de `calls` y `refs`, o -1. */
export interface ExplainSpan {
  text: string;
  call: number;
  ref: number;
}

export interface FormulaPart {
  text: string;
  start: number;
  end: number;
  color: number;
  description: string;
}

export interface ExplainStep {
  /** Subexpresión que queda calculada al terminar el paso. */
  expr: string;
  action: string;
  value?: string;
  error?: boolean;
  /** Si el paso calcula una llamada a una función, cuál (para colorearlo igual). */
  call?: number;
}

export interface ExplainedValue {
  display: string;
  error: boolean;
  matrix?: { height: number; width: number };
}

export interface FormulaExplanation {
  ok: boolean;
  error: string | null;
  tokens: HighlightToken[];
  refs: ExplainedRef[];
  /** Funciones en el orden en que aparecen; el índice es el id de llamada de tokens, trozos y pasos. */
  calls: Array<{ name: string; color: number }>;
  parts: FormulaPart[];
  /** La explicación completa, en texto plano. */
  sentence: string;
  /** La misma explicación, troceada para colorear cada trozo como su función o su referencia. */
  spans: ExplainSpan[];
  steps: ExplainStep[];
  result: ExplainedValue | null;
  notes: string[];
}

export interface ExplainContext {
  profile?: AppProfile;
  /** Hoja contra la que se calculan los valores; sin ella solo se explica. */
  sheet?: Sheet;
  /** Celda donde iría la fórmula (para FILA(), referencias circulares…). */
  at?: { row: number; col: number };
  now?: Date;
}

/** Colores de las referencias, como Excel al editar una fórmula. */
export const REF_COLORS = ['#0f6cbd', '#c0392b', '#107c41', '#7030a0', '#c92a8a', '#b06f1b', '#0c8599', '#5f6b7a'];
/** Colores de las funciones: en la fórmula y en el subrayado de la explicación. */
export const CALL_COLORS = ['#d9480f', '#0b7285', '#9c36b5', '#c2255c', '#5c940d', '#e67700', '#3b5bdb', '#0ca678'];

interface Said {
  /** Puede llevar marcas invisibles (ver `mark`) que delimitan qué trozo describe cada función o referencia. */
  text: string;
  /** true si la frase es una unidad sin operaciones («el número 7», «la suma de B2:B13»). */
  atomic: boolean;
  /** Jerarquía de la cadena de operadores que contiene (1 comparación … 5 potencia); 0 si es atómica. */
  level: number;
}

interface Ctx {
  profile: AppProfile;
  refs: Map<string, number>;
  notes: string[];
  /** true solo mientras se describe la fórmula completa: entonces el texto lleva marcas de color. */
  mark: boolean;
  /** Contador de llamadas (en el orden en que aparecen) y el id de cada nodo de llamada. */
  calls: number;
  callIds: Map<Node, number>;
  callNames: string[];
  /** true mientras se describe una condición (no un valor): cambia cómo se cuentan SI, Y, O, NO y ES… */
  condition?: boolean;
}

/** Argumentos que son condiciones (no valores): el primero de SI, los pares de SI.CONJUNTO, todos los de Y, O y NO. */
function isConditionArg(id: string, index: number): boolean {
  if (id === 'IF') return index === 0;
  if (id === 'IFS') return index % 2 === 0;
  return id === 'AND' || id === 'OR' || id === 'NOT';
}

/** Funciones que comprueban algo y, como condición, se leen sin «se cumple que». */
const LOGICAL_CHECKS = new Set(['AND', 'OR', 'NOT', 'ISERROR', 'ISERR', 'ISNA', 'ISBLANK', 'ISNUMBER', 'ISTEXT', 'ISLOGICAL']);

const COMPARE_OPS = ['=', '<>', '>', '<', '>=', '<='];
const OP_WORD: Record<string, string> = {
  '+': 'más',
  '-': 'menos',
  '*': 'por',
  '/': 'dividido entre',
  '^': 'elevado a',
  '&': 'unido con',
  '=': 'es igual a',
  '<>': 'es distinto de',
  '>': 'es mayor que',
  '<': 'es menor que',
  '>=': 'es mayor o igual que',
  '<=': 'es menor o igual que',
};
/** Formas que concuerdan con el sujeto de la frase: «la suma … dividida entre», «el valor … dividido entre». */
const OP_AGREED: Record<string, [string, string]> = { '/': ['dividido entre', 'dividida entre'], '^': ['elevado a', 'elevada a'], '&': ['unido con', 'unida con'] };

/** Marcas invisibles: \u0001 + tipo (c función, r referencia) + id + \u0003 abren; \u0004 cierra. */
const MARK_START = /\u0001([cr])(\d+)\u0003/y;
const MARK_ANY = /\u0001[cr]\d+\u0003|\u0004/g;

function mark(kind: 'c' | 'r', id: number, text: string): string {
  return `\u0001${kind}${id}\u0003${text}\u0004`;
}

/** Texto sin marcas. */
function plain(text: string): string {
  return text.replace(MARK_ANY, '');
}

/** Divide el texto marcado en trozos; en los anidados manda el más interior de cada tipo. */
function splitMarked(text: string): ExplainSpan[] {
  const spans: ExplainSpan[] = [];
  const stack: Array<{ kind: 'c' | 'r'; id: number }> = [];
  let current = '';
  const flush = () => {
    if (!current) return;
    spans.push({ text: current, call: stack.findLast(item => item.kind === 'c')?.id ?? -1, ref: stack.findLast(item => item.kind === 'r')?.id ?? -1 });
    current = '';
  };
  let i = 0;
  while (i < text.length) {
    if (text[i] === '\u0001') {
      MARK_START.lastIndex = i;
      const m = MARK_START.exec(text);
      if (m) {
        flush();
        stack.push({ kind: m[1] as 'c' | 'r', id: Number(m[2]) });
        i += m[0].length;
        continue;
      }
    }
    if (text[i] === '\u0004') {
      flush();
      stack.pop();
      i++;
      continue;
    }
    current += text[i];
    i++;
  }
  flush();
  return spans;
}

/** Mayúscula inicial, saltando paréntesis, comillas de apertura y espacios. */
function capitalizeSpans(spans: ExplainSpan[]): ExplainSpan[] {
  let done = false;
  return spans.map((span) => {
    if (done) return span;
    const at = span.text.search(/\p{L}/u);
    // Un trozo solo de signos (por ejemplo «(») deja la mayúscula para el siguiente.
    if (at < 0) return span;
    done = true;
    return { ...span, text: span.text.slice(0, at) + span.text.charAt(at).toUpperCase() + span.text.slice(at + 1) };
  });
}

/** Jerarquía del operador: Excel resuelve primero la más alta. */
function levelOf(op: string): number {
  if (COMPARE_OPS.includes(op)) return 1;
  if (op === '&') return 2;
  if (op === '+' || op === '-') return 3;
  if (op === '*' || op === '/') return 4;
  return 5;
}

function opWord(op: string, gender: 'f' | 'm'): string {
  const agreed = OP_AGREED[op];
  return agreed ? agreed[gender === 'f' ? 1 : 0] : (OP_WORD[op] ?? op);
}

function addr(ref: CellRefTok): string {
  return (ref.absCol ? '$' : '') + colToLetters(ref.col) + (ref.absRow ? '$' : '') + ref.row;
}

function isLeaf(node: Node): boolean {
  return node.k !== 'binary' && node.k !== 'call' && node.k !== 'unary' && node.k !== 'postfix';
}

/** Texto de una subexpresión, tal como se escribiría en la fórmula. */
function source(node: Node, sep: string, profile: AppProfile): string {
  const side = (child: Node): string => (child.k === 'binary' ? `(${source(child, sep, profile)})` : source(child, sep, profile));
  switch (node.k) {
    case 'num':
      return String(node.v);
    case 'str':
      return `"${node.v.replace(/"/g, '""')}"`;
    case 'bool':
      return profile.boolean(node.v);
    case 'err':
      return profile.error(node.v.code);
    case 'unknown':
      return node.name;
    case 'empty':
      return '';
    case 'ref':
      return addr(node.ref);
    case 'range':
      // Una columna entera se escribe como en Excel (A:A), no como A$1:A$1048576.
      if (node.wholeCols) return `${node.a.absCol ? '$' : ''}${colToLetters(node.a.col)}:${node.b.absCol ? '$' : ''}${colToLetters(node.b.col)}`;
      return `${addr(node.a)}:${addr(node.b)}`;
    case 'unary':
      return `${node.op}${side(node.a)}`;
    case 'postfix':
      return `${side(node.a)}%`;
    case 'binary':
      return `${side(node.a)}${node.op}${side(node.b)}`;
    case 'call':
      return `${node.name}(${node.args.map(arg => source(arg, sep, profile)).join(sep)})`;
  }
}

/** Recorre la cadena de operadores de la misma jerarquía: a+b-c es ((a+b)-c). */
function flatten(node: Extract<Node, { k: 'binary' }>): { first: Node; rest: Array<{ op: string; operand: Node }> } {
  const rest: Array<{ op: string; operand: Node }> = [];
  let current: Node = node;
  const level = levelOf(node.op);
  while (current.k === 'binary' && levelOf(current.op) === level) {
    rest.unshift({ op: current.op, operand: current.b });
    current = current.a;
  }
  return { first: current, rest };
}

/** «de» + frase, con contracción: «de el rango» → «del rango». */
function de(phrase: string): string {
  const m = /^(\u0001[cr]\d+\u0003)?(el |los |las )/.exec(phrase);
  if (!m) return `de ${phrase}`;
  return `${m[1] ?? ''}${m[2] === 'el ' ? 'del ' : `de ${m[2]}`}${phrase.slice(m[0].length)}`;
}

/** Enlace + frase con contracción: «igual a» + «el texto» → «igual al texto»; «distinto de el número» → «del número». */
function attach(link: string, phrase: string): string {
  const m = /^(\u0001[cr]\d+\u0003)?(el |los |las )/.exec(phrase);
  const last = link.split(' ').pop() ?? '';
  if (m && last === 'a' && m[2] === 'el ') return `${link.slice(0, -1)}al ${m[1] ?? ''}${phrase.slice(m[0].length)}`;
  if (m && last === 'de' && m[2] === 'el ') return `${link.slice(0, -2)}del ${m[1] ?? ''}${phrase.slice(m[0].length)}`;
  return `${link} ${phrase}`;
}

function numText(value: number): string {
  return String(value);
}

function note(ctx: Ctx, text: string): void {
  if (!ctx.notes.includes(text)) ctx.notes.push(text);
}

/** Marca el nombre de una referencia en la explicación con el color que tiene en la fórmula. */
function refMark(ctx: Ctx, formula: string, label: string): string {
  if (!ctx.mark) return label;
  const color = ctx.refs.get(formula.toUpperCase()) ?? 0;
  return mark('r', color, label);
}

function describe(node: Node, ctx: Ctx): Said {
  const { profile } = ctx;
  const atomic = (text: string): Said => ({ text, atomic: true, level: 0 });
  switch (node.k) {
    case 'num':
      return atomic(`el número ${numText(node.v)}`);
    case 'str':
      return atomic(`el texto «${node.v}»`);
    case 'bool':
      return atomic(`el valor ${profile.boolean(node.v)}`);
    case 'err':
      return atomic(`el error ${profile.error(node.v.code)}`);
    case 'unknown':
      note(ctx, `Excel no reconoce «${node.name}»: el resultado será ${profile.error('#¿NOMBRE?')}. Revisa si está mal escrito.`);
      return atomic(`«${node.name}» (Excel no lo reconoce)`);
    case 'empty':
      return atomic('nada');
    case 'ref': {
      const a = addr(node.ref);
      return atomic(`el valor de la celda ${refMark(ctx, a, a)}`);
    }
    case 'range': {
      const from = addr(node.a);
      const to = addr(node.b);
      if (node.wholeCols) {
        const label = node.a.col === node.b.col ? `columna ${colToLetters(node.a.col)}` : `columnas ${colToLetters(node.a.col)} a ${colToLetters(node.b.col)}`;
        return atomic(`${node.a.col === node.b.col ? 'toda la' : 'las'} ${refMark(ctx, `${from}:${to}`, label)}`);
      }
      if (from === to) return atomic(`el valor de la celda ${refMark(ctx, from, from)}`);
      return atomic(`el rango ${refMark(ctx, `${from}:${to}`, `${from} a ${to}`)}`);
    }
    case 'unary': {
      const inner = describe(node.a, ctx);
      if (node.op === '+') return inner;
      return { text: `el opuesto ${de(inner.atomic ? inner.text : `(${inner.text})`)}`, atomic: inner.atomic, level: inner.atomic ? 0 : 5 };
    }
    case 'postfix': {
      const inner = describe(node.a, ctx);
      return { text: `${inner.atomic ? inner.text : `(${inner.text})`} dividido entre 100`, atomic: false, level: 5 };
    }
    case 'binary': {
      const { first, rest } = flatten(node);
      const level = levelOf(node.op);
      const head = describe(first, ctx);
      // Una cadena de menor jerarquía solo puede aparecer dentro de otra mayor si va entre paréntesis: se muestran.
      const gender = /^(la|las|una|toda) /.test(plain(head.text)) ? 'f' : 'm';
      const parenthesized = head.level > 0 && head.level < level;
      const items = [parenthesized ? `(${head.text})` : head.text];
      // La coma separa los trozos cuando el primero ya trae operaciones dentro.
      const comma = head.level > 0 && !parenthesized;
      rest.forEach(({ op, operand }, index) => {
        const said = describe(operand, ctx);
        if (said.level > 0 && level >= 3 && level <= 4 && said.level > level) {
          note(ctx, 'Excel multiplica y divide antes de sumar o restar. Si quieres otro orden, usa paréntesis.');
        }
        // Un número suelto se lee sin artículo: «dividida entre 7», no «entre el número 7».
        const text = operand.k === 'num' ? numText(operand.v) : said.level > 0 && said.level !== level ? `(${said.text})` : said.text;
        // En una cadena de multiplicaciones y divisiones, «y» suena mejor que la coma.
        const glue = level === 4 && index > 0 ? ' y ' : comma ? ', ' : ' ';
        items.push(`${glue}${attach(opWord(op, gender), text)}`);
      });
      return { text: items.join(''), atomic: false, level };
    }
    case 'call':
      return describeCall(node, ctx);
  }
}

function describeCall(node: Extract<Node, { k: 'call' }>, ctx: Ctx): Said {
  const { profile } = ctx;
  // Cada función tiene un id (por orden de aparición) que comparten sus tokens, su trozo de la frase y su paso.
  const call = ctx.mark ? ctx.calls++ : -1;
  if (ctx.mark) ctx.callIds.set(node, call);
  const done = (text: string): Said => ({ text: ctx.mark ? mark('c', call, text) : text, atomic: true, level: 0 });

  const def = resolveFunction(node.name);
  // En la leyenda va el nombre tal como lo escribió el alumno, que es el que ve coloreado.
  if (ctx.mark) ctx.callNames.push(node.name);
  if (!def) {
    note(ctx, `Excel no reconoce la función «${node.name}»: el resultado será ${profile.error('#¿NOMBRE?')}.`);
    return done(`la función «${node.name}» (Excel no la reconoce)`);
  }
  // Aviso si la función está escrita en el idioma contrario al del Excel del alumno.
  const typed = node.name.toUpperCase();
  const inEnglish = def.en.some(name => name.toUpperCase() === typed);
  const inSpanish = def.es.some(name => name.toUpperCase() === typed);
  if (profile.lang === 'es' ? inEnglish && !inSpanish : inSpanish && !inEnglish) {
    note(ctx, `Escribiste «${typed}», pero tu ${profile.label.toLowerCase()} usa «${profile.functionName(def)}». Aquí se aceptan las dos; Excel solo entiende el idioma instalado.`);
  }

  // Dentro de una condición (el primer argumento de SI, o los argumentos de Y, O y NO) las funciones
  // lógicas se cuentan como condiciones («A1 da un error») y no como valores («VERDADERO si A1 da un error»).
  const args = node.args.map((child, index) => {
    const previous = ctx.condition;
    if (isConditionArg(def.id, index)) ctx.condition = true;
    const said = describe(child, ctx);
    ctx.condition = previous;
    return said;
  });
  const present = node.args.map((arg, index) => (arg.k === 'empty' ? -1 : index)).filter(index => index >= 0);
  const raw = (index: number): string => args[index]?.text ?? 'nada';
  /** Argumento con paréntesis si contiene operaciones, para que no cambie el sentido de la frase. */
  const arg = (index: number): string => {
    const said = args[index];
    if (!said) return 'nada';
    return said.level > 0 ? `(${said.text})` : said.text;
  };
  /** Como valor, una comprobación se cuenta «VERDADERO si …»; como condición, solo la frase. */
  const truth = (text: string): string => (ctx.condition ? text : `${profile.boolean(true)} si ${text}`);
  const has = (index: number): boolean => index < node.args.length && node.args[index].k !== 'empty';
  /** Cantidad: si es un número literal se escribe tal cual («2 decimales», no «el número 2 decimales»). */
  const amount = (index: number): string => (node.args[index]?.k === 'num' ? numText(node.args[index].v) : arg(index));
  /** Valor dentro de una lista: números y textos van sin artículo. */
  const bare = (index: number): string => {
    const a = node.args[index];
    if (!a || a.k === 'empty') return 'nada';
    if (a.k === 'num') return numText(a.v);
    if (a.k === 'str') return `«${a.v}»`;
    // Una comparación (A1 > 0) va suelta: como condición ya es una frase completa.
    return args[index]?.level === 1 ? args[index].text : arg(index);
  };
  /** Condición de CONTAR.SI y similares: el texto entre comillas («>200»), sin «el texto». */
  const cond = (index: number): string => {
    const a = node.args[index];
    return a?.k === 'str' ? `«${a.v}»` : arg(index);
  };
  /** «en» + argumento: «en el rango B2 a B8», «en toda la columna A». */
  const inside = (index: number): string => arg(index).replace(/^(\u0001[cr]\d+\u0003)?/, '$1en ');
  /** Cuenta con concordancia: «2 filas», «1 columna»; si no es un número fijo, «las filas que indique B1». */
  const tally = (index: number, _singular: string, plural: string): string => {
    const a = node.args[index];
    if (a?.k === 'num') return `${numText(a.v)} ${a.v === 1 ? plural.replace(/s$/, '') : plural}`;
    return `las ${plural} que indique ${arg(index)}`;
  };
  const list = (conjunction = 'y', from = 0): string => {
    const items = present.filter(index => index >= from).map(index => bare(index));
    if (items.length <= 1) return items.join('');
    return `${items.slice(0, -1).join(', ')} ${conjunction} ${items[items.length - 1]}`;
  };
  /** «la suma de …»: con un argumento se une con contracción («del rango»); con varios, «de estos valores: …». */
  const of = (what: string, tail = ''): string => (present.length <= 1 ? `${what} ${de(list())}${tail}` : `${what} de estos valores${tail}: ${list()}`);
  const conditions = (from: number): string => {
    const out: string[] = [];
    for (let i = from; i + 1 < node.args.length; i += 2) out.push(`${arg(i)} cumple ${cond(i + 1)}`);
    return out.join(', ');
  };
  const literalBool = (index: number): boolean | null => {
    const a = node.args[index];
    if (!a) return null;
    if (a.k === 'bool') return a.v;
    if (a.k === 'num') return a.v !== 0;
    return null;
  };

  switch (def.id) {
    case 'SUM':
      return done(of('la suma'));
    case 'AVERAGE':
      return done(of('el promedio'));
    case 'MAX':
      return done(of('el mayor'));
    case 'MIN':
      return done(of('el menor'));
    case 'COUNT':
      return done(of('cuántos', ' son números'));
    case 'COUNTA':
      return done(of('cuántas', ' tienen contenido'));
    case 'COUNTBLANK':
      return done(`cuántas celdas vacías hay en ${arg(0)}`);
    case 'ABS':
      return done(`el valor absoluto ${de(arg(0))}`);
    case 'SQRT':
      return done(`la raíz cuadrada ${de(arg(0))}`);
    case 'POWER':
      return done(`${arg(0)} elevado a ${arg(1)}`);
    case 'MOD':
      return done(`el resto de dividir ${arg(0)} entre ${arg(1)}`);
    case 'INT':
      return done(`${arg(0)} redondeado hacia abajo al entero anterior`);
    case 'TRUNC':
      return done(has(1) ? `${arg(0)} recortado a ${amount(1)} decimales` : `${arg(0)} sin decimales`);
    case 'ROUND':
      return done(has(1) ? `${arg(0)} redondeado a ${amount(1)} decimales` : `${arg(0)} redondeado a entero`);
    case 'ROUNDUP':
      return done(`${arg(0)} redondeado hacia arriba a ${amount(1)} decimales`);
    case 'ROUNDDOWN':
      return done(`${arg(0)} redondeado hacia abajo a ${amount(1)} decimales`);
    case 'SIGN':
      return done(`el signo ${de(arg(0))} (−1, 0 o 1)`);
    case 'PI':
      return done('el número pi (3,14159…)');
    case 'SUMPRODUCT':
      return done(has(1) ? `la suma de multiplicar cada elemento ${de(arg(0))} por el elemento correspondiente ${de(arg(1))}` : `la suma ${de(arg(0))}`);
    case 'PMT':
      return done(`el pago periódico de un préstamo con tasa ${amount(0)}, ${amount(1)} pagos y monto ${amount(2)}`);
    case 'IF': {
      // Si la condición ya es una comprobación (Y, O, NO, ES.ERROR…), su frase sigue sola a «si».
      const first = node.args[0];
      const direct = first?.k === 'call' && LOGICAL_CHECKS.has(resolveFunction(first.name)?.id ?? '');
      return done(has(2) ? `${arg(1)} si ${direct ? '' : 'se cumple que '}${raw(0)}; si no, ${arg(2)}` : `${arg(1)} si ${direct ? '' : 'se cumple que '}${raw(0)}; si no, ${profile.boolean(false)}`);
    }
    case 'IFS': {
      const pairs: string[] = [];
      for (let i = 0; i + 1 < node.args.length; i += 2) pairs.push(`si ${raw(i)}, ${arg(i + 1)}`);
      return done(`la condición que se cumpla primero decide el resultado: ${pairs.join('; ')}`);
    }
    case 'AND':
      return done(ctx.condition ? `se cumplen a la vez: ${list('y')}` : `${profile.boolean(true)} solo si se cumplen todas las condiciones: ${list('y')}`);
    case 'OR':
      return done(ctx.condition ? `se cumple al menos una: ${list('o')}` : `${profile.boolean(true)} si se cumple al menos una condición: ${list('o')}`);
    case 'NOT':
      return done(ctx.condition ? `es falso que ${raw(0)}` : `lo contrario ${de(arg(0))}`);
    case 'TRUE':
      return done(`el valor lógico ${profile.boolean(true)}`);
    case 'FALSE':
      return done(`el valor lógico ${profile.boolean(false)}`);
    case 'IFERROR':
      return done(`${arg(0)}, salvo que sea un error, en cuyo caso ${arg(1)}`);
    case 'IFNA':
      return done(`${arg(0)}, salvo que dé ${profile.error('#N/D')}, en cuyo caso ${arg(1)}`);
    case 'NA':
      return done(`el error ${profile.error('#N/D')}`);
    case 'ISERROR':
      return done(truth(`${arg(0)} da un error`));
    case 'ISERR':
      return done(truth(`${arg(0)} da un error distinto de ${profile.error('#N/D')}`));
    case 'ISNA':
      return done(truth(`${arg(0)} da ${profile.error('#N/D')}`));
    case 'ISBLANK': {
      // De una celda suelta se dice «la celda A1 está vacía», no «el valor de la celda A1».
      const first = node.args[0];
      return done(truth(first?.k === 'ref' ? `la celda ${refMark(ctx, addr(first.ref), addr(first.ref))} está vacía` : `${arg(0)} está vacía`));
    }
    case 'ISNUMBER':
      return done(truth(`${arg(0)} es un número`));
    case 'ISTEXT':
      return done(truth(`${arg(0)} es texto`));
    case 'ISLOGICAL':
      return done(truth(`${arg(0)} es ${profile.boolean(true)} o ${profile.boolean(false)}`));
    case 'COUNTIF':
      return done(`cuántas celdas ${de(arg(0))} cumplen la condición ${cond(1)}`);
    case 'SUMIF':
      return done(has(2) ? `la suma ${de(arg(2))} donde ${arg(0)} cumple la condición ${cond(1)}` : `la suma de las celdas ${de(arg(0))} que cumplen la condición ${cond(1)}`);
    case 'AVERAGEIF':
      return done(has(2) ? `el promedio ${de(arg(2))} donde ${arg(0)} cumple la condición ${cond(1)}` : `el promedio de las celdas ${de(arg(0))} que cumplen la condición ${cond(1)}`);
    case 'COUNTIFS':
      return done(`cuántas filas cumplen todas las condiciones: ${conditions(0)}`);
    case 'SUMIFS':
      return done(`la suma ${de(arg(0))} en las filas que cumplen todas las condiciones: ${conditions(1)}`);
    case 'AVERAGEIFS':
      return done(`el promedio ${de(arg(0))} en las filas que cumplen todas las condiciones: ${conditions(1)}`);
    case 'MAXIFS':
      return done(`el mayor ${de(arg(0))} entre las filas que cumplen todas las condiciones: ${conditions(1)}`);
    case 'MINIFS':
      return done(`el menor ${de(arg(0))} entre las filas que cumplen todas las condiciones: ${conditions(1)}`);
    case 'VLOOKUP':
    case 'HLOOKUP': {
      const name = profile.functionName(def);
      const where = def.id === 'VLOOKUP' ? 'primera columna' : 'primera fila';
      const which = def.id === 'VLOOKUP' ? 'columna' : 'fila';
      // El cuarto argumento: FALSO (o 0) exige coincidencia exacta; VERDADERO o vacío, aproximada.
      const approximate = literalBool(3) !== false;
      const mode = approximate ? ` (coincidencia aproximada: si no lo encuentra, se queda con el valor más cercano que no se pase)` : ' (coincidencia exacta)';
      return done(`${name}: busca ${arg(0)} en la ${where} ${de(arg(1))} y devuelve lo que hay en la ${which} número ${amount(2)}${mode}`);
    }
    case 'XLOOKUP': {
      const name = profile.functionName(def);
      return done(`${name}: busca ${arg(0)} dentro ${de(arg(1))} y devuelve el valor que está en la misma posición ${de(arg(2))}${has(3) ? `; si no lo encuentra, ${arg(3)}` : ''}`);
    }
    case 'INDEX':
      return done(has(2) ? `lo que hay ${inside(0)}, en la fila número ${amount(1)} y la columna número ${amount(2)}` : `lo que hay ${inside(0)}, en la fila número ${amount(1)}`);
    case 'MATCH':
      return done(`la posición ${de(arg(0))} en ${arg(1)}${literalBool(1) === false ? ' (coincidencia exacta)' : ''}`);
    case 'CHOOSE':
      return done(`el ${amount(0)}-ésimo de esta lista: ${list('y', 1)}`);
    case 'OFFSET': {
      const size = [has(3) ? tally(3, 'fila', 'filas') : '', has(4) ? tally(4, 'columna', 'columnas') : ''].filter(Boolean).join(' por ');
      return done(`el rango que está a ${tally(1, 'fila', 'filas')} y ${tally(2, 'columna', 'columnas')} ${de(arg(0))}${size ? `, de ${size}` : ''}`);
    }
    case 'INDIRECT':
      return done(`el rango cuya dirección es ${cond(0)}`);
    case 'ROW':
      return done(node.args.length ? `el número de fila ${de(arg(0))}` : 'el número de fila de la celda donde está la fórmula');
    case 'COLUMN':
      return done(node.args.length ? `el número de columna ${de(arg(0))}` : 'el número de columna de la celda donde está la fórmula');
    case 'ROWS':
      return done(`cuántas filas tiene ${arg(0)}`);
    case 'COLUMNS':
      return done(`cuántas columnas tiene ${arg(0)}`);
    case 'SORT': {
      const descending = literalBool(2) === true;
      return done(has(1) ? `${arg(0)} ordenado por la columna número ${amount(1)}, ${descending ? 'de mayor a menor' : 'de menor a mayor'}` : `${arg(0)} ordenado de menor a mayor por su primera columna`);
    }
    case 'SORTBY':
      return done(`${arg(0)} ordenado según ${de(arg(1))}`);
    case 'FILTER':
      return done(has(2) ? `solo las filas ${de(arg(0))} donde ${arg(1)}; si no hay ninguna, ${arg(2)}` : `solo las filas ${de(arg(0))} donde ${arg(1)}`);
    case 'UNIQUE':
      return done(`los valores únicos ${de(arg(0))}`);
    case 'SEQUENCE':
      return done(`una lista de ${amount(0)} números consecutivos`);
    case 'TRANSPOSE':
      return done(`${arg(0)} con las filas convertidas en columnas`);
    case 'LEFT':
      return done(has(1) ? `los primeros ${amount(1)} caracteres ${de(arg(0))}` : `el primer carácter ${de(arg(0))}`);
    case 'RIGHT':
      return done(has(1) ? `los últimos ${amount(1)} caracteres ${de(arg(0))}` : `el último carácter ${de(arg(0))}`);
    case 'MID':
      return done(`${amount(2)} caracteres ${de(arg(0))} empezando en la posición ${amount(1)}`);
    case 'LEN':
      return done(`cuántos caracteres tiene ${arg(0)}`);
    case 'UPPER':
      return done(`${arg(0)} en mayúsculas`);
    case 'LOWER':
      return done(`${arg(0)} en minúsculas`);
    case 'PROPER':
      return done(`${arg(0)} con mayúscula inicial en cada palabra`);
    case 'TRIM':
      return done(`${arg(0)} sin espacios de más`);
    case 'FIND':
      return done(`la posición ${de(arg(0))} en ${arg(1)}, distinguiendo mayúsculas`);
    case 'SEARCH':
      return done(`la posición ${de(arg(0))} en ${arg(1)}, sin distinguir mayúsculas`);
    case 'SUBSTITUTE':
      return done(`${arg(0)} cambiando ${arg(1)} por ${arg(2)}`);
    case 'REPLACE':
      return done(`${arg(0)} reemplazando ${amount(2)} caracteres desde la posición ${amount(1)} por ${arg(3)}`);
    case 'REPT':
      return done(`${arg(0)} repetido ${amount(1)} veces`);
    case 'VALUE':
      return done(`${arg(0)} convertido a número`);
    case 'TEXT':
      return done(`${arg(0)} convertido a texto con el formato ${cond(1)}`);
    case 'EXACT':
      return done(`${profile.boolean(true)} si ${arg(0)} y ${arg(1)} son exactamente iguales`);
    case 'CONCATENATE':
      return done(of('la unión'));
    case 'TEXTJOIN': {
      // UNIRCADENAS(delimitador; omitir_vacío; texto1; …): los textos empiezan en el tercer argumento.
      const items = present.filter(index => index >= 2).map(index => arg(index));
      const joined = items.length <= 1 ? items.join('') : `${items.slice(0, -1).join(', ')} y ${items[items.length - 1]}`;
      return done(`${joined} unidos con ${arg(0)} entre ellos${literalBool(1) === true ? ', saltando los vacíos' : ''}`);
    }
    case 'TODAY':
      return done('la fecha de hoy');
    case 'NOW':
      return done('la fecha y la hora actuales');
    case 'DATE':
      return done(`la fecha del día ${amount(2)} del mes ${amount(1)} del año ${amount(0)}`);
    case 'YEAR':
      return done(`el año ${de(arg(0))}`);
    case 'MONTH':
      return done(`el mes ${de(arg(0))}`);
    case 'DAY':
      return done(`el día ${de(arg(0))}`);
    case 'WEEKDAY':
      return done(`el día de la semana ${de(arg(0))}`);
    case 'WEEKNUM':
      return done(`el número de semana ${de(arg(0))}`);
    case 'DAYS':
      return done(`los días que van de ${arg(1)} a ${arg(0)}`);
    case 'EDATE':
      return done(`${arg(0)} avanzando ${amount(1)} meses`);
    case 'EOMONTH':
      return done(`el último día del mes que queda ${amount(1)} meses después de ${arg(0)}`);
    case 'DATEDIF':
      return done(`la diferencia entre ${arg(0)} y ${arg(1)} en ${arg(2)}`);
    case 'HOUR':
      return done(`la hora ${de(arg(0))}`);
    case 'MINUTE':
      return done(`el minuto ${de(arg(0))}`);
    case 'SECOND':
      return done(`el segundo ${de(arg(0))}`);
    case 'TIME':
      return done(`la hora ${amount(0)}:${amount(1)}:${amount(2)}`);
    case 'DATEVALUE':
      return done(`${arg(0)} convertido a fecha`);
    case 'CHAR':
      return done(`el carácter número ${amount(0)}`);
    case 'CODE':
      return done(`el código del primer carácter ${de(arg(0))}`);
    default: {
      // El resto del catálogo: la ayuda de la función y sobre qué se aplica.
      const help = capitalizeSpans([{ text: def.help, call: -1, ref: -1 }])[0].text.replace(/\.\s*$/, '');
      return present.length ? done(`${help}. Se aplica a: ${list()}`) : done(help);
    }
  }
}

const TOKEN_KIND: Record<Tok['t'], TokenKind> = {
  func: 'function',
  ref: 'reference',
  range: 'reference',
  num: 'number',
  str: 'text',
  ident: 'unknown',
  err: 'error',
  op: 'operator',
  lp: 'paren',
  rp: 'paren',
  sep: 'separator',
};

function explainValue(value: CellValue | Matrix, profile: AppProfile): ExplainedValue {
  if (isMatrix(value)) return { display: `matriz de ${value.height} × ${value.width}`, error: false, matrix: { height: value.height, width: value.width } };
  if (value === null || value === undefined) return { display: '(vacío)', error: false };
  if (isErr(value)) return { display: `${profile.error(value.code)} — ${value.message}`, error: true };
  if (typeof value === 'number') return { display: formatNumber(value, 'general'), error: false };
  if (typeof value === 'boolean') return { display: profile.boolean(value), error: false };
  return { display: String(value), error: false };
}

function evaluate(text: string, ctx: ExplainContext): ExplainedValue | undefined {
  if (!ctx.sheet) return undefined;
  return explainValue(evaluateText(ctx.sheet, text, ctx.at ?? { row: 1, col: 1 }, ctx.now ?? new Date()), ctx.profile ?? getProfile());
}

/** Pasos en el orden en que Excel resuelve la fórmula (de dentro hacia fuera, de izquierda a derecha). */
function buildSteps(node: Node, ctx: Ctx, input: ExplainContext, out: ExplainStep[]): void {
  const sep = ctx.profile.separator;
  const text = source(node, sep, ctx.profile);
  const verb: Record<string, string> = {
    '+': 'Le suma',
    '-': 'Le resta',
    '*': 'Multiplica el resultado anterior por',
    '/': 'Divide el resultado anterior entre',
    '^': 'Eleva el resultado anterior a',
    '&': 'Une el resultado anterior con',
    '=': 'Comprueba si el resultado anterior es igual a',
    '<>': 'Comprueba si el resultado anterior es distinto de',
    '>': 'Comprueba si el resultado anterior es mayor que',
    '<': 'Comprueba si el resultado anterior es menor que',
    '>=': 'Comprueba si el resultado anterior es mayor o igual que',
    '<=': 'Comprueba si el resultado anterior es menor o igual que',
  };
  const act = (op: string, d: string): string => (verb[op] ? attach(verb[op], d) : `${OP_WORD[op] ?? op} ${d}`);
  const push = (expr: string, action: string) => {
    const value = evaluate(`=${expr}`, input);
    const call = node.k === 'call' ? ctx.callIds.get(node) : undefined;
    out.push({ expr, action: capitalizeSpans([{ text: plain(action), call: -1, ref: -1 }])[0].text, ...(value ? { value: value.display, error: value.error } : {}), ...(call !== undefined ? { call } : {}) });
  };
  const operand = (child: Node): string => {
    const said = describe(child, ctx);
    return said.level > 0 ? `(${said.text})` : said.text;
  };
  // Tras «entre» o «por» no hace falta el artículo: «entre 7», no «entre el número 7».
  const bare = (child: Node): string => (child.k === 'num' ? numText(child.v) : child.k === 'bool' ? ctx.profile.boolean(child.v) : operand(child));
  const src = (child: Node): string => source(child, sep, ctx.profile);
  // Como operando derecho, una operación compuesta va entre paréntesis: sin ellos valdría otra cosa.
  const asRight = (child: Node): string => (child.k === 'binary' ? `(${src(child)})` : src(child));

  if (node.k === 'binary') {
    // A la izquierda solo hacen falta si su jerarquía es menor: (A1+B1)*2.
    const level = levelOf(node.op);
    const asLeft = (child: Node): string => (child.k === 'binary' && levelOf(child.op) < level ? `(${src(child)})` : src(child));
    const { first, rest } = flatten(node);
    // Si el primer operando es un valor suelto, la primera operación ya se cuenta entera.
    // y lo acumulado parte de ella: A1/7/2 se lee A1/7 y después A1/7/2.
    let left = src(first);
    if (isLeaf(first)) {
      const { op, operand } = rest[0];
      left = `${left}${op}${asRight(operand)}`;
      push(left, describe({ k: 'binary', op, a: first, b: operand }, ctx).text);
    } else {
      buildSteps(first, ctx, input, out);
      left = asLeft(first);
    }
    for (let i = isLeaf(first) ? 1 : 0; i < rest.length; i++) {
      const { op, operand: node } = rest[i];
      if (!isLeaf(node)) buildSteps(node, ctx, input, out);
      left = `${left}${op}${asRight(node)}`;
      push(left, act(op, bare(node)));
    }
    return;
  }
  if (node.k === 'call') {
    for (const arg of node.args) if (!isLeaf(arg)) buildSteps(arg, ctx, input, out);
    push(text, describe(node, ctx).text);
    return;
  }
  if (node.k === 'unary' || node.k === 'postfix') {
    if (!isLeaf(node.a)) buildSteps(node.a, ctx, input, out);
    push(text, node.k === 'unary' ? `Cambia el signo: ${describe(node, ctx).text}` : `Divide entre 100: ${describe(node, ctx).text}`);
    return;
  }
  push(text, `Es simplemente ${describe(node, ctx).text}`);
}

/** Partes de primer nivel: se corta por el operador de menor jerarquía que haya fuera de paréntesis. */
function splitParts(body: string, tokens: Tok[], ctx: Ctx): FormulaPart[] {
  const separators: Array<{ s: number; e: number; level: number }> = [];
  let depth = 0;
  tokens.forEach((tok, index) => {
    if (tok.t === 'lp') depth++;
    else if (tok.t === 'rp') depth--;
    else if (tok.t === 'op' && depth === 0 && tok.text in OP_WORD) {
      const previous = tokens[index - 1];
      const unary = tok.text === '-' && (!previous || previous.t === 'op' || previous.t === 'lp' || previous.t === 'sep');
      if (!unary) separators.push({ s: tok.s, e: tok.e, level: levelOf(tok.text) });
    }
  });
  if (!separators.length) return [];
  const level = Math.min(...separators.map(separator => separator.level));
  const cuts = separators.filter(separator => separator.level === level);
  const ranges: Array<{ start: number; end: number }> = [];
  let start = 0;
  for (const cut of cuts) {
    ranges.push({ start, end: cut.s });
    start = cut.e;
  }
  ranges.push({ start, end: body.length });
  return ranges.map((range, index) => {
    const text = body.slice(range.start, range.end).trim();
    const offset = body.indexOf(text, range.start);
    let description = '';
    try {
      description = capitalizeSpans([{ text: describe(parseFormula(text), ctx).text, call: -1, ref: -1 }])[0].text;
    } catch {
      description = '';
    }
    return { text, start: offset, end: offset + text.length, color: index, description };
  });
}

/** Nombre de función y paréntesis de cada llamada llevan el id de la llamada. */
function tagCalls(tokens: HighlightToken[], count: number): void {
  let call = 0;
  for (let i = 0; i < tokens.length && call < count; i++) {
    if (tokens[i].kind !== 'function') continue;
    const id = call++;
    tokens[i].call = id;
    let open = i + 1;
    while (open < tokens.length && tokens[open].kind === 'space') open++;
    if (tokens[open]?.kind !== 'paren' || tokens[open].text !== '(') continue;
    tokens[open].call = id;
    let depth = 0;
    for (let j = open; j < tokens.length; j++) {
      if (tokens[j].kind !== 'paren') continue;
      if (tokens[j].text === '(') depth++;
      else if (--depth === 0) {
        tokens[j].call = id;
        break;
      }
    }
  }
}

function refLabel(tok: Tok): string {
  if (tok.t === 'ref') return tok.text;
  const a = tok.a as CellRefTok;
  const b = tok.b as CellRefTok;
  if (tok.wholeCols) return a.col === b.col ? `columna ${colToLetters(a.col)}` : `columnas ${colToLetters(a.col)} a ${colToLetters(b.col)}`;
  const [from, to] = tok.text.split(':');
  return `${from} a ${to}`;
}

/** Explica una fórmula: la valida, la separa en partes y la cuenta en palabras. */
export function explainFormula(text: string, input: ExplainContext = {}): FormulaExplanation {
  const profile = input.profile ?? getProfile();
  const full = text.trim();
  const hasEquals = full.startsWith('=');
  const body = hasEquals ? full.slice(1) : full;
  const empty: FormulaExplanation = { ok: false, error: null, tokens: [], refs: [], calls: [], parts: [], sentence: '', spans: [], steps: [], result: null, notes: [] };
  if (!body) return { ...empty, error: 'Escribe una fórmula. Las de Excel empiezan con «=».' };

  let tokens: Tok[];
  try {
    tokens = tokenize(body);
  } catch (error) {
    return { ...empty, error: error instanceof Error ? error.message : 'La fórmula no es válida.' };
  }

  // Referencias: cada una con su color, por orden de aparición.
  const refs = new Map<string, number>();
  const refList: ExplainedRef[] = [];
  const highlighted: HighlightToken[] = [];
  /** Posición en el cuerpo de cada token de `highlighted` (-1 si no la tiene). */
  const offsets: number[] = [];
  const push = (token: HighlightToken, start: number): void => {
    highlighted.push(token);
    offsets.push(start);
  };
  if (hasEquals) push({ text: '=', kind: 'operator', color: -1, call: -1, part: -1 }, -1);
  let position = 0;
  for (const tok of tokens) {
    if (tok.s > position) push({ text: body.slice(position, tok.s), kind: 'space', color: -1, call: -1, part: -1 }, -1);
    let kind: TokenKind = TOKEN_KIND[tok.t];
    let color = -1;
    if (tok.t === 'ref' || tok.t === 'range') {
      const key = tok.text.toUpperCase();
      if (!refs.has(key)) {
        refs.set(key, refs.size % REF_COLORS.length);
        refList.push({ formula: tok.text, label: refLabel(tok), color: refs.get(key)! });
      }
      color = refs.get(key)!;
    } else if (tok.t === 'ident') {
      kind = /^(VERDADERO|FALSO|TRUE|FALSE)$/.test(tok.v as string) ? 'boolean' : 'unknown';
    }
    push({ text: tok.text, kind, color, call: -1, part: -1 }, tok.s);
    position = tok.e;
  }
  if (position < body.length) push({ text: body.slice(position), kind: 'space', color: -1, call: -1, part: -1 }, -1);

  const ctx: Ctx = { profile, refs, notes: [], mark: false, calls: 0, callIds: new Map(), callNames: [] };
  if (!hasEquals) note(ctx, 'No empieza con «=»: Excel la guardaría como texto. Debe ser «=…».');

  let root: Node;
  try {
    root = parseFormula(full);
  } catch (error) {
    return { ...empty, tokens: highlighted, refs: refList, error: error instanceof Error ? error.message : 'La fórmula no es válida.' };
  }

  // La fórmula completa se describe una vez con marcas de color: de ahí salen la frase troceada y el id de cada función.
  ctx.mark = true;
  const said = describe(root, ctx);
  ctx.mark = false;
  const spans = [...capitalizeSpans(splitMarked(said.text)), { text: '.', call: -1, ref: -1 }];
  const calls = ctx.callNames.map((name, index) => ({ name, color: index % CALL_COLORS.length }));
  tagCalls(highlighted, calls.length);

  // Columnas enteras: aviso de referencia circular si la fórmula va en esa misma columna.
  for (const tok of tokens) {
    if (tok.t !== 'range' || !tok.wholeCols) continue;
    const from = tok.a as CellRefTok;
    const to = tok.b as CellRefTok;
    const column = colToLetters(from.col);
    if (input.at && input.at.col >= Math.min(from.col, to.col) && input.at.col <= Math.max(from.col, to.col)) {
      note(ctx, `Esta fórmula va en ${addr({ row: input.at.row, col: input.at.col, absRow: false, absCol: false })}, que está dentro de «${tok.text}»: Excel la marcaría como referencia circular.`);
    } else {
      note(ctx, `«${tok.text}» es una columna entera. Si pones esta fórmula en la columna ${column}, Excel verá una referencia circular.`);
    }
  }

  const parts = splitParts(body, tokens, ctx);
  // Cada token se tiñe con la parte de primer nivel que lo contiene.
  highlighted.forEach((token, index) => {
    const start = offsets[index];
    token.part = parts.length > 1 && start >= 0 ? parts.findIndex(part => start >= part.start && start < part.end) : -1;
  });

  const steps: ExplainStep[] = [];
  buildSteps(root, ctx, { ...input, profile }, steps);
  const result = evaluate(`=${body}`, { ...input, profile }) ?? null;
  if (result?.matrix) note(ctx, 'Devuelve varios valores (una matriz): en Excel 365 se derraman hacia abajo y hacia la derecha desde la celda donde la escribas.');

  return {
    ok: true,
    error: null,
    tokens: highlighted,
    refs: refList,
    calls,
    parts: parts.length > 1 ? parts : [],
    sentence: spans.map(span => span.text).join(''),
    spans,
    steps,
    result,
    notes: ctx.notes,
  };
}
