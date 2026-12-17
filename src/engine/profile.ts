/**
 * Perfil de idioma de Excel: el mismo libro se escribe distinto según el idioma del
 * Excel de cada quien. Cambian los nombres de función (BUSCARV ⇄ VLOOKUP), el separador
 * de argumentos («;» ⇄ «,»), los lógicos (VERDADERO ⇄ TRUE) y los errores (#N/D ⇄ #N/A).
 *
 * El motor acepta siempre los dos idiomas al leer; este módulo decide cómo se
 * **muestra** y se **traduce** lo que aparece en las lecciones. Está pensado como un
 * perfil de aplicación: Google Sheets sería otro perfil (inglés, con sus errores).
 */
import { tokenize, type Tok } from './evaluator/parser';
import type { FnDef } from './evaluator/functions';

export type ExcelLang = 'es' | 'en';
export type ExcelProduct = 'excel';

export interface AppProfile {
  /** Identificador estable: 'excel-es' o 'excel-en'. */
  id: string;
  product: ExcelProduct;
  lang: ExcelLang;
  label: string;
  /** Nombre con el que el usuario ve la función. */
  functionName(def: FnDef): string;
  /** Separador de argumentos. */
  separator: string;
  boolean(value: boolean): string;
  error(codeES: string): string;
}

let current: AppProfile | null = null;
const listeners = new Set<() => void>();

/** Códigos de error en inglés, por código en español (el interno del motor). */
export const ERROR_EN: Record<string, string> = {
  '#¡DIV/0!': '#DIV/0!',
  '#¿NOMBRE?': '#NAME?',
  '#¡VALOR!': '#VALUE!',
  '#¡REF!': '#REF!',
  '#N/D': '#N/A',
  '#¡NUM!': '#NUM!',
  '#NULO!': '#NULL!',
  '#¡DESBORDAMIENTO!': '#SPILL!',
  '#¡CALC!': '#CALC!',
};

export const PROFILE_LABEL: Record<ExcelLang, string> = {
  es: 'Excel en español',
  en: 'Excel en inglés',
};

export function profileFor(lang: ExcelLang): AppProfile {
  const en = lang === 'en';
  return {
    id: `excel-${lang}`,
    product: 'excel',
    lang,
    label: PROFILE_LABEL[lang],
    functionName: def => (en ? def.en[0] : def.es[0]),
    separator: en ? ',' : ';',
    boolean: value => (en ? (value ? 'TRUE' : 'FALSE') : value ? 'VERDADERO' : 'FALSO'),
    error: codeES => (en ? (ERROR_EN[codeES] ?? codeES) : codeES),
  };
}

export function getProfile(): AppProfile {
  return (current ??= profileFor('es'));
}

export function getExcelLang(): ExcelLang {
  return getProfile().lang;
}

export function setExcelLang(lang: ExcelLang): void {
  if (getProfile().lang === lang) return;
  current = profileFor(lang);
  for (const listener of listeners) listener();
}

/** Suscripción para React (useSyncExternalStore). */
export function subscribeProfile(listener: () => void): () => void {
  listeners.add(listener);
  return () => {
    listeners.delete(listener);
  };
}

// ───────────── traducción de fórmulas ─────────────

const ERR_ES_BY_TEXT = new Map<string, string>();
for (const [es, en] of Object.entries(ERROR_EN)) {
  ERR_ES_BY_TEXT.set(es.toUpperCase(), es);
  ERR_ES_BY_TEXT.set(en.toUpperCase(), es);
}
const BOOL_ES: Record<string, boolean> = { VERDADERO: true, TRUE: true, FALSO: false, FALSE: false };

function tokenText(tok: Tok, target: AppProfile, defs: Map<string, FnDef>): string {
  switch (tok.t) {
    case 'func': {
      const def = defs.get(tok.text);
      return def ? target.functionName(def) : tok.text;
    }
    case 'sep':
      return target.separator;
    case 'ident': {
      const upper = tok.text.toUpperCase();
      return upper in BOOL_ES ? target.boolean(BOOL_ES[upper]) : tok.text;
    }
    case 'err': {
      const es = ERR_ES_BY_TEXT.get(tok.text.toUpperCase());
      return es ? target.error(es) : tok.text;
    }
    case 'str': {
      // Un error entre comillas también se muestra en el idioma del perfil ("#N/D" ⇄ "#N/A").
      const text = String(tok.v);
      const es = ERR_ES_BY_TEXT.get(text.toUpperCase());
      const shown = es ? target.error(es) : text;
      return `"${shown.replace(/"/g, '""')}"`;
    }
    default:
      return tok.text;
  }
}

/**
 * Traduce una fórmula al idioma del perfil: nombres de función, separadores,
 * VERDADERO/FALSO y códigos de error. Si no se puede analizar (por ejemplo una
 * firma con corchetes), traduce al menos lo que reconozca; si tampoco, la devuelve igual.
 * `canon` resuelve un nombre de función (en cualquier idioma) a su definición.
 */
export function translateFormula(text: string, target: AppProfile, canon: (name: string) => FnDef | null): string {
  const body = text.startsWith('=') ? text.slice(1) : text;
  try {
    const toks = tokenize(body);
    const defs = new Map<string, FnDef>();
    for (const tok of toks) {
      if (tok.t === 'func') {
        const def = canon(tok.text);
        if (def) defs.set(tok.text, def);
      }
    }
    let out = '';
    let pos = 0;
    for (const tok of toks) {
      out += body.slice(pos, tok.s);
      out += tokenText(tok, target, defs);
      pos = tok.e;
    }
    out += body.slice(pos);
    return (text.startsWith('=') ? '=' : '') + out;
  } catch {
    try {
      return (text.startsWith('=') ? '=' : '') + looseTranslate(body, target, canon);
    } catch {
      return text;
    }
  }
}

/** Traducción sin análisis: nombres de función conocidos antes de «(», separadores fuera de cadenas, lógicos y errores. */
function looseTranslate(text: string, target: AppProfile, canon: (name: string) => FnDef | null): string {
  const withNames = text.replace(/([\p{L}.]+)(?=\s*\()/gu, (whole: string, name: string) => {
    const def = canon(name);
    return def ? target.functionName(def) : whole;
  });
  let out = '';
  let inString = false;
  for (const ch of withNames) {
    if (ch === '"') inString = !inString;
    out += ch === ';' && !inString ? target.separator : ch;
  }
  return out.replace(/\b(VERDADERO|FALSO|TRUE|FALSE)\b|#[^\s(),;"^&=<>\[\]{}]+/gi, (word: string) => {
    const upper = word.toUpperCase();
    if (upper in BOOL_ES) return target.boolean(BOOL_ES[upper]);
    const es = ERR_ES_BY_TEXT.get(upper);
    return es ? target.error(es) : word;
  });
}

/** Código en línea de una lección: una función suelta, una fórmula, un error, un lógico o un término de la interfaz. */
export function localizeInline(code: string, profile: AppProfile, canon: (name: string) => FnDef | null): string {
  if (profile.lang === 'es') return code;
  const t = code.trim();
  if (looksLikeFunctionName(t)) {
    const def = canon(t);
    return def ? profile.functionName(def) : uiTerm(t, 'en');
  }
  return looksLikeFormula(t) ? translateFormula(t, profile, canon) : uiTerm(t, 'en');
}

/** ¿Parece una fórmula, un error o un valor lógico? */
export function looksLikeFormula(text: string): boolean {
  const t = text.trim();
  if (t.startsWith('#')) return ERR_ES_BY_TEXT.has(t.toUpperCase());
  if (/^(VERDADERO|FALSO|TRUE|FALSE)$/i.test(t)) return true;
  if (t.startsWith('=')) return true;
  return /^[\p{L}.]+\s*\(/u.test(t);
}

/** Nombre de función aislado, como `BUSCARV`. */
export function looksLikeFunctionName(text: string): boolean {
  return /^[\p{L}.]+$/u.test(text.trim());
}

// ───────────── términos de la interfaz de Excel ─────────────

/** Términos de la interfaz (pestañas, botones, cuadros de diálogo) en ambos idiomas. */
export const UI_TERMS: Array<[es: string, en: string]> = [
  ['Mis datos tienen encabezados', 'My data has headers'],
  ['De menor a mayor', 'Smallest to Largest'],
  ['De mayor a menor', 'Largest to Smallest'],
  ['Ordenar de A a Z', 'Sort A to Z'],
  ['Ordenar de Z a A', 'Sort Z to A'],
  ['De izquierda a derecha', 'Left to right'],
  ['De arriba a abajo', 'Top to bottom'],
  ['Controlador de relleno', 'Fill handle'],
  ['Diseño de página', 'Page Layout'],
  ['Quitar duplicados', 'Remove Duplicates'],
  ['Texto en columnas', 'Text to Columns'],
  ['Insertar función', 'Insert Function'],
  ['Barra de fórmulas', 'Formula bar'],
  ['Cuadro de nombre', 'Name box'],
  ['Formato de celdas', 'Format Cells'],
  ['Formato de número', 'Number format'],
  ['Formato condicional', 'Conditional Formatting'],
  ['Grabar macro', 'Record Macro'],
  ['Editor de VBA', 'VBA editor'],
  ['Referencia absoluta', 'Absolute reference'],
  ['Referencia relativa', 'Relative reference'],
  ['Agregar nivel', 'Add level'],
  ['Quitar nivel', 'Delete level'],
  ['Cifras decimales', 'Decimal places'],
  ['Separador de lista', 'List separator'],
  ['Rango de celdas', 'Cell range'],
  ['Celda activa', 'Active cell'],
  ['Hoja de cálculo', 'Worksheet'],
  ['Referencia circular', 'Circular reference'],
  ['Cinta de opciones', 'Ribbon'],
  ['Inicio', 'Home'],
  ['Insertar', 'Insert'],
  ['Datos', 'Data'],
  ['Fórmulas', 'Formulas'],
  ['Revisar', 'Review'],
  ['Vista', 'View'],
  ['Desarrollador', 'Developer'],
  ['Ayuda', 'Help'],
  ['Archivo', 'File'],
  ['Ordenar', 'Sort'],
  ['Filtrar', 'Filter'],
  ['Filtro', 'Filter'],
  ['Personalizada', 'Custom'],
  ['Lista personalizada', 'Custom list'],
  ['Opciones', 'Options'],
  ['Orientación', 'Orientation'],
  ['Ordenar por', 'Sort by'],
  ['Ordenar en', 'Sort on'],
  ['Orden', 'Order'],
  ['Valores', 'Cell values'],
  ['Color de celda', 'Cell color'],
  ['Fuente', 'Font'],
  ['Número', 'Number'],
  ['Alineación', 'Alignment'],
  ['Estilos', 'Styles'],
  ['Portapapeles', 'Clipboard'],
  ['Aceptar', 'OK'],
  ['Cancelar', 'Cancel'],
  ['Aplicar', 'Apply'],
  ['Restablecer', 'Reset'],
  ['Negrita', 'Bold'],
  ['Cursiva', 'Italic'],
  ['Copiar', 'Copy'],
  ['Cortar', 'Cut'],
  ['Pegar', 'Paste'],
  ['Borrar', 'Clear'],
  ['Combinar y centrar', 'Merge & Center'],
  ['Ajustar texto', 'Wrap text'],
  ['Rango', 'Range'],
  ['Celda', 'Cell'],
  ['Celdas', 'Cells'],
  ['Hoja', 'Sheet'],
  ['Libro', 'Workbook'],
  ['Columna', 'Column'],
  ['Fila', 'Row'],
  ['Pestaña', 'Tab'],
  ['Encabezado', 'Header'],
  ['Encabezados', 'Headers'],
  ['Deshacer', 'Undo'],
  ['Rehacer', 'Redo'],
  ['Paso a paso', 'Step Into'],
  ['Ejecutar', 'Run'],
  ['Detener', 'Stop'],
  ['Reiniciar hoja', 'Reset sheet'],
  ['Reiniciar', 'Reset'],
  ['Inmediato', 'Immediate'],
  ['Variables', 'Locals'],
  ['Salida', 'Output'],
  ['Listo', 'Ready'],
  ['Suma', 'Sum'],
  ['Promedio', 'Average'],
  ['Cuenta', 'Count'],
  ['Nivel', 'Level'],
  ['De A a Z', 'A to Z'],
  ['De Z a A', 'Z to A'],
  ['Alinear a la izquierda', 'Align Left'],
  ['Centrar', 'Center'],
  ['Alinear a la derecha', 'Align Right'],
  ['Moneda', 'Currency'],
  ['Porcentaje', 'Percentage'],
  ['Borrar contenido', 'Clear Contents'],
  ['Borrar formatos', 'Clear Formats'],
  ['Todas las funciones', 'All functions'],
  ['Buscar una función', 'Search for a function'],
  ['Editor de Visual Basic', 'Visual Basic editor'],
  ['Macros', 'Macros'],
  ['Módulo', 'Module'],
  ['Color de relleno', 'Fill Color'],
  ['Color de fuente', 'Font Color'],
  ['Subrayado', 'Underline'],
  ['Biblioteca de funciones', 'Function Library'],
  ['Autosuma', 'AutoSum'],
  ['Simulador', 'Simulator'],
  ['Libro1', 'Book1'],
  ['Ventas', 'Ventas'],
  ['de', 'of'],
  ['Editar', 'Edit'],
  ['Procedimiento', 'Procedure'],
  ['Velocidad', 'Speed'],
  ['Lento', 'Slow'],
  ['Normal', 'Normal'],
  ['Rápido', 'Fast'],
  ['tabla detectada', 'detected table'],
  ['Gráfico', 'Chart'],
  ['Gráficos', 'Charts'],
  ['Insertar gráfico', 'Insert Chart'],
  ['Insertar un gráfico', 'Insert a chart'],
  ['Tipo de gráfico', 'Chart type'],
  ['Columna agrupada', 'Clustered Column'],
  ['Columnas agrupadas', 'Clustered Columns'],
  ['Barra agrupada', 'Clustered Bar'],
  ['Barras', 'Bars'],
  ['Línea', 'Line'],
  ['Líneas', 'Lines'],
  ['Circular', 'Pie'],
  ['Columna y línea', 'Column & Line'],
  ['Series por', 'Series by'],
  ['Series por columnas', 'Series by columns'],
  ['Series por filas', 'Series by rows'],
  ['La primera fila y la primera columna son encabezados', 'First row and column are headers'],
  ['Rango de datos', 'Data range'],
  ['Eliminar gráfico', 'Delete chart'],
  ['Mover gráfico', 'Move chart'],
  ['Cambiar tipo de gráfico', 'Change chart type'],
  ['Eje secundario', 'Secondary axis'],
  ['Filtros de texto', 'Text Filters'],
  ['Filtros de número', 'Number Filters'],
  ['Filtro personalizado', 'Custom Filter'],
  ['Filtrar por valor', 'Filter by value'],
  ['Borrar filtro', 'Clear Filter'],
  ['Borrar filtro de la columna', 'Clear filter from column'],
  ['Borrar todos los filtros', 'Clear All Filters'],
  ['Seleccionar todo', 'Select All'],
  ['Buscar', 'Search'],
  ['(Vacías)', '(Blanks)'],
  ['Vacías', 'Blanks'],
  ['No vacías', 'Nonblanks'],
  ['Mayor que', 'Greater than'],
  ['Mayor o igual que', 'Greater than or equal to'],
  ['Menor que', 'Less than'],
  ['Menor o igual que', 'Less than or equal to'],
  ['Igual a', 'Equals'],
  ['Distinto de', 'Does not equal'],
  ['Empieza con', 'Begins with'],
  ['Termina en', 'Ends with'],
  ['Contiene', 'Contains'],
  ['No contiene', 'Does not contain'],
  ['es igual a', 'equals'],
  ['Y', 'And'],
  ['O', 'Or'],
  ['registros encontrados', 'records found'],
  ['Quitar duplicados', 'Remove Duplicates'],
  ['Columnas con duplicados', 'Columns with duplicates'],
  ['Quitar', 'Remove'],
  ['duplicados quitados', 'duplicates removed'],
  ['Mostrar filas donde', 'Show rows where'],
  ['Aplicar filtro', 'Apply filter'],
  ['Gráfica', 'Chart'],
  ['Ordenar y filtrar', 'Sort & Filter'],
  ['Filtrar por', 'Filter by'],
  ['serie', 'series'],
  ['series', 'series'],
  ['categoría', 'category'],
  ['categorías', 'categories'],
  ['Rango no válido', 'Invalid range'],
  ['Selecciona un rango con números', 'Select a range with numbers'],
  ['Valores de la columna', 'Column values'],
  ['No hay valores que coincidan.', 'No matching values.'],
  ['Marca al menos una columna para decidir qué cuenta como repetido.', 'Mark at least one column to decide what counts as a duplicate.'],
  ['Rango', 'Range'],
];

const UI_MAP_EN = new Map(UI_TERMS.map(([es, en]) => [es, en]));

/** Traduce un término de la interfaz si está en el diccionario (Hoja1 → Sheet1); si no, lo deja igual. */
export function uiTerm(text: string, lang: ExcelLang): string {
  if (lang === 'es') return text;
  const t = text.trim();
  const sheet = /^Hoja(\d+)$/.exec(t);
  if (sheet) return `Sheet${sheet[1]}`;
  return UI_MAP_EN.get(t) ?? text;
}

/** Traduce una ruta de menú tipo «Datos → Ordenar». */
export function uiPath(path: string, lang: ExcelLang): string {
  return path
    .split('→')
    .map(part => uiTerm(part.trim(), lang))
    .join(' → ');
}

/**
 * Localiza el texto de una lección al idioma del perfil. Solo toca lo que depende del
 * idioma de Excel: fórmulas, errores y nombres de función entre comillas invertidas,
 * y términos de la interfaz cuando van en **negrita**, entre «comillas» o en rutas
 * con «→». El resto de la explicación se escribe una sola vez en español.
 */
export function localizeText(text: string, profile: AppProfile, canon: (name: string) => FnDef | null): string {
  if (profile.lang === 'es') return text;
  const inline = (code: string): string => localizeInline(code, profile, canon);
  return text
    .replace(/`([^`\n]+)`/g, (_m, code: string) => `\`${inline(code)}\``)
    .replace(/\*\*([^*\n]+)\*\*/g, (whole, inner: string) => {
      const mapped = inner.includes('→') ? uiPath(inner, 'en') : uiTerm(inner, 'en');
      return mapped === inner.trim() ? whole : `**${mapped}**`;
    })
    .replace(/«([^»\n]+)»/g, (_m, inner: string) => `«${inner.includes('→') ? uiPath(inner, 'en') : uiTerm(inner, 'en')}»`)
    .replace(/([^«»*`\n]+→[^«»*`\n]+)/g, (chunk: string) => uiPath(chunk, 'en'));
}
