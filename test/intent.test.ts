/**
 * Pruebas del interprete de consultas (api/search/intent): puerto de las
 * tablas del prototipo en Go que sirvió de referencia (pre-paso, stemmer, detección
 * de conceptos, corrección de erratas) más los casos explícitos del enunciado.
 */
import { describe, expect, it } from 'vitest';
import {
  allConcepts,
  conceptById,
  conceptTerms,
  interpretQuery,
  isAncestor,
  normalize,
  pipelineTokens,
  stem,
  tokenize,
  type QueryIntent,
} from '../api/search/intent/index';

/** Ids de los conceptos detectados, en el orden del resultado. */
const idsOf = (r: QueryIntent): string[] => r.concepts.map((c) => c.id);

/** Concepto detectado por id (undefined si no salió). */
const conceptOf = (r: QueryIntent, id: string) => r.concepts.find((c) => c.id === id);

/** Mapa concepto → peso de afinidad. */
const boostMap = (r: QueryIntent): Map<string, number> =>
  new Map(r.boosts.map((b) => [b.concept, b.weight]));

// ---------------------------------------------------------------- normalizar

describe('normalización y tokens', () => {
  it('pasa a minúsculas y quita acentos', () => {
    const cases: Array<[string, string]> = [
      ['BÚSQUEDA', 'busqueda'],
      ['más', 'mas'],
      ['niño', 'nino'],
      ['¿Cómo se hace?', '¿como se hace?'], // «¿» se conserva aquí; lo quita el tokenizador
      ['SEGÚN', 'segun'],
    ];
    for (const [input, want] of cases) {
      expect(normalize(input)).toBe(want);
    }
  });

  it('separa letras y dígitos al tokenizar', () => {
    expect(tokenize('espacios2')).toEqual(['espacios', '2']);
    expect(tokenize('¿como se hace?')).toEqual(['como', 'se', 'hace']);
    expect(tokenize('que significa #n/d'.replace('#n/d', 'errnd'))).toEqual([
      'que',
      'significa',
      'errnd',
    ]);
  });
});

// ---------------------------------------------------------------- stemmer

describe('stemmer', () => {
  it('agrupa clases de equivalencia', () => {
    const classes = [
      ['ordenar', 'ordena', 'ordeno', 'ordenacion', 'ordenados', 'orden'],
      ['formula', 'formulas', 'formular', 'formulaciones'],
      ['celda', 'celdas'],
      ['filtrar', 'filtro', 'filtros', 'filtrado'],
      ['macro', 'macros'],
      ['clasificar', 'clasificacion', 'clasificados'],
      ['quitar', 'quito', 'quitando', 'quita'],
      ['espacio', 'espacios'],
      ['numero', 'numeros', 'numeracion'],
      ['fecha', 'fechas'],
      ['duplicado', 'duplicados', 'duplicar'],
    ];
    for (const [base, ...rest] of classes) {
      const baseStem = stem(base);
      expect(baseStem.length).toBeGreaterThanOrEqual(3);
      for (const w of rest) {
        expect(stem(w), `clase de ${base}: stem(${w})`).toBe(baseStem);
      }
    }
  });

  it('conserva raíces de al menos 3 letras', () => {
    for (const w of ['mes', 'meses', 'tres', 'dados', 'vio', 'idea', 'ideas', 'guia', 'guias', 'suma', 'sumar', 'dias', 'dos']) {
      expect(stem(w).length).toBeGreaterThanOrEqual(3);
    }
  });

  it('deriva «espacios2» como «espacio»', () => {
    expect(stem(tokenize(normalize('espacios2'))[0])).toBe(stem('espacio'));
  });
});

// ---------------------------------------------------------------- pre-paso

describe('pre-paso de funciones y códigos de error', () => {
  it('canonicaliza variantes escritas en un único token', () => {
    const cases: Array<[string, string]> = [
      ['Sumar.SI.CONJUNTO', 'sumarsiconjunto'],
      ['sumar si conjunto', 'sumarsiconjunto'],
      ['contar si', 'contarsi'],
      ['contar.si', 'contarsi'],
      ['countifs', 'contarsiconjunto'],
      ['sumar.si', 'sumarsi'],
      ['sumif', 'sumarsi'],
      ['#N/D', 'errnd'],
      ['#DIV/0!', 'errdivcero'],
      ['#¿NOMBRE?', 'errnombre'],
      ['#¡VALOR!', 'errvalor'],
      ['vlookup', 'buscarv'],
      ['BUSCAR V', 'buscarv'],
      ['si.error', 'sierror'],
      ['iferror', 'sierror'],
      ['si error', 'sierror'],
    ];
    for (const [query, canonical] of cases) {
      expect(pipelineTokens(query), `pipelineTokens(${query})`).toEqual([canonical]);
    }
  });
});

// ---------------------------------------------------------------- detección

describe('detección de conceptos', () => {
  it('reconoce frases del léxico (tabla de Go)', () => {
    const cases: Array<[string, string[]]> = [
      ['ordenando por dos columnas', ['ordenar', 'ordenar-multicriterio']],
      ['de mayor a menor', ['ordenar-desc']],
      ['mis datos tienen encabezados', ['ordenar-encabezados']],
      ['que significa #n/d', ['errores']],
      ['si error', ['si-error']],
      ['sumar si cumple dos condiciones', ['sumar-si', 'condiciones-multiples']],
    ];
    for (const [query, want] of cases) {
      const ids = idsOf(interpretQuery(query));
      for (const id of want) {
        expect(ids, `interpretQuery(${query})`).toContain(id);
      }
    }
  });

  it('el «si» a secas pesa poco y solo el contexto de función lo sube', () => {
    // «si» a secas: detectado con su peso bajo de palabra ambigua.
    const bare = interpretQuery('si');
    expect(bare.concepts).toHaveLength(1);
    expect(bare.concepts[0].id).toBe('si');
    expect(bare.concepts[0].weight).toBeLessThanOrEqual(0.5);

    // «funcion si» lo sube a peso completo.
    const viaFunction = conceptOf(interpretQuery('como funciona la funcion si'), 'si');
    expect(viaFunction?.weight).toBeGreaterThanOrEqual(1.0);

    // «si(» también.
    const viaParen = conceptOf(interpretQuery('si(a1>5;"ok";"no")'), 'si');
    expect(viaParen?.weight).toBeGreaterThanOrEqual(1.0);

    // Y un «si» dentro de una frase normal no es la función.
    const inPhrase = conceptOf(
      interpretQuery('macro para colorear filas si la venta es mayor a 1000'),
      'si',
    );
    expect(inPhrase?.weight).toBeLessThanOrEqual(0.5);
  });
});

// ---------------------------------------------------------------- consultas

describe('interpretQuery: ordenar', () => {
  it('detecta el concepto genérico', () => {
    const r = interpretQuery('ordenar');
    expect(idsOf(r)).toEqual(['ordenar']);
    expect(r.functions).toEqual([]);
    expect(r.fuzzy).toEqual([]);
    expect(r.tokens).toEqual(['ordenar']);
    expect(r.correctedQuery).toBe('ordenar');
    const boosts = boostMap(r);
    expect(boosts.get('ordenar')).toBe(1.0);
    expect(boosts.get('ordenar-asc')).toBe(0.55); // hijo
    expect(boosts.get('ordenar-formula')).toBe(0.55); // hijo y relacionado
  });

  it('detecta ordenar y multicriterio por la frase larga', () => {
    const r = interpretQuery('ordenar por varios criterios');
    expect(idsOf(r)).toEqual(['ordenar-multicriterio', 'ordenar']);
    expect(r.concepts[0].phrase).toBe(true);
    expect(r.concepts[0].weight).toBe(1.5);
    expect(r.concepts[0].surface).toBe('ordenar por varios criterios');
    expect(r.fuzzy).toEqual([]);
    expect(r.tokens).toEqual(['ordenar', 'varios', 'criterios']);
    const boosts = boostMap(r);
    expect(boosts.get('ordenar-multicriterio')).toBe(1.0);
    expect(boosts.get('ordenar')).toBe(1.0); // detectado y padre; se queda 1.0
    expect(boosts.get('ordenar-desc')).toBe(0.55);
    expect(boosts.get('ordenar-formula')).toBe(0.55);
  });

  it('mayúsculas da lo mismo («ORDENAR POR VARIOS CRITERIOS»)', () => {
    expect(idsOf(interpretQuery('ORDENAR POR VARIOS CRITERIOS'))).toEqual([
      'ordenar-multicriterio',
      'ordenar',
    ]);
  });

  it('«ÓrdenAr» normaliza igual y no toca la consulta original', () => {
    const r = interpretQuery('ÓrdenAr');
    expect(idsOf(r)).toEqual(['ordenar']);
    expect(r.tokens).toEqual(['ordenar']);
    expect(r.correctedQuery).toBe('ÓrdenAr');
  });

  it('«FÓRMULAS» sin acentos detecta el concepto fórmula', () => {
    const r = interpretQuery('FÓRMULAS');
    expect(idsOf(r)).toEqual(['formula']);
    expect(r.tokens).toEqual(['formulas']);
    const boosts = boostMap(r);
    expect(boosts.get('formula')).toBe(1.0);
    expect(boosts.get('operadores')).toBe(0.55); // hijo
  });

  it('«de mayor a menor las ventas» detecta orden descendente', () => {
    const r = interpretQuery('de mayor a menor las ventas');
    expect(idsOf(r)).toEqual(['ordenar-desc']);
    expect(r.concepts[0].surface).toBe('de mayor a menor');
    expect(r.functions).toEqual([]);
    expect(r.fuzzy).toEqual([]);
    expect(r.tokens).toEqual(['mayor', 'menor', 'ventas']);
    expect(r.correctedQuery).toBe('de mayor a menor las ventas');
    const boosts = boostMap(r);
    expect(boosts.get('ordenar-desc')).toBe(1.0);
    expect(boosts.get('ordenar')).toBe(0.55); // padre
  });

  it('«ordenar de la z a la a» detecta descendente', () => {
    const r = interpretQuery('ordenar de la z a la a');
    const ids = idsOf(r);
    expect(ids).toContain('ordenar-desc');
    expect(ids).toContain('ordenar');
    expect(boostMap(r).get('ordenar')).toBe(1.0);
  });

  it('«ordenar por apellido y luego por fecha» detecta multicriterio y fechas', () => {
    const r = interpretQuery('ordenar por apellido y luego por fecha');
    const ids = idsOf(r);
    expect(ids).toContain('ordenar-multicriterio');
    expect(ids).toContain('ordenar');
    expect(ids).toContain('funciones-fecha');
    expect(r.fuzzy).toEqual([]);
    expect(r.tokens).toEqual(['ordenar', 'apellido', 'y', 'luego', 'fecha']);
    const boosts = boostMap(r);
    expect(boosts.get('ordenar-multicriterio')).toBe(1.0);
    expect(boosts.get('ordenar')).toBe(1.0);
    expect(boosts.get('funciones-fecha')).toBe(1.0);
  });
});

describe('interpretQuery: buscar y erratas', () => {
  it('«buscarv» detecta el concepto, la función y las afinidades', () => {
    const r = interpretQuery('buscarv');
    expect(idsOf(r)).toEqual(['buscarv']);
    expect(r.functions).toEqual(['BUSCARV']);
    expect(r.fuzzy).toEqual([]);
    expect(r.tokens).toEqual(['buscarv']);
    const boosts = boostMap(r);
    expect(boosts.get('buscarv')).toBe(1.0);
    expect(boosts.get('buscar-datos')).toBe(0.55); // padre
    expect(boosts.get('buscarx')).toBe(0.55); // relacionado
    expect(boosts.get('indice-coincidir')).toBe(0.55);
    expect(boosts.get('errores')).toBe(0.55);
    expect(boosts.get('si-error')).toBe(0.55);
  });

  it('«vlookup» y «BUSCARV» llegan al mismo concepto', () => {
    for (const q of ['vlookup', 'BUSCARV']) {
      const r = interpretQuery(q);
      expect(idsOf(r), q).toEqual(['buscarv']);
      expect(r.functions, q).toEqual(['BUSCARV']);
    }
  });

  it('«buscarg» corrige hacia BUSCARV', () => {
    const r = interpretQuery('buscarg');
    expect(r.concepts).toEqual([]);
    expect(r.functions).toEqual([]);
    expect(r.fuzzy).toEqual([{ from: 'buscarg', to: 'BUSCARV' }]);
    expect(r.tokens).toEqual(['buscarg']);
    expect(r.correctedQuery).toBe('BUSCARV');
    expect(r.boosts).toEqual([]);
  });

  it('otras erratas conocidas', () => {
    const fromulas = interpretQuery('fromulas');
    expect(fromulas.fuzzy).toEqual([{ from: 'fromulas', to: 'formulas' }]);
    expect(fromulas.correctedQuery).toBe('formulas');

    const buskcarv = interpretQuery('buskcarv');
    expect(buskcarv.fuzzy).toEqual([{ from: 'buskcarv', to: 'BUSCARV' }]);

    // Corrige dentro de una consulta más larga conservando el resto.
    const longer = interpretQuery('como usar fromulas en excel');
    expect(longer.correctedQuery).toBe('como usar formulas en excel');
  });
});

describe('interpretQuery: fórmulas condicionales', () => {
  it('«contar si» canonicaliza la función', () => {
    const r = interpretQuery('contar si');
    expect(idsOf(r)).toEqual(['contar-si']);
    expect(r.concepts[0].surface).toBe('contar si');
    expect(r.functions).toEqual(['CONTAR.SI']);
    expect(r.tokens).toEqual(['contarsi']);
    const boosts = boostMap(r);
    expect(boosts.get('contar-si')).toBe(1.0);
    expect(boosts.get('formula')).toBe(0.55); // padre
    expect(boosts.get('sumar-si')).toBe(0.55); // relacionado
    expect(boosts.get('condiciones-multiples')).toBe(0.55);
  });

  it('«si error» detecta SI.ERROR', () => {
    const r = interpretQuery('si error');
    expect(idsOf(r)).toEqual(['si-error']);
    expect(r.concepts[0].surface).toBe('si.error');
    expect(r.functions).toEqual(['SI.ERROR']);
    const boosts = boostMap(r);
    expect(boosts.get('formula')).toBe(0.55);
    expect(boosts.get('errores')).toBe(0.55);
    expect(boosts.get('buscarv')).toBe(0.55);
  });

  it('«sumar si cumple dos condiciones» detecta las dos familias', () => {
    const r = interpretQuery('sumar si cumple dos condiciones');
    expect(idsOf(r)).toEqual(['condiciones-multiples', 'sumar-si']);
    expect(r.functions).toEqual(['SUMAR.SI']);
    expect(r.tokens).toEqual(['sumarsi', 'cumple', 'dos', 'condiciones']);
    const boosts = boostMap(r);
    expect(boosts.get('sumar-si')).toBe(1.0);
    expect(boosts.get('condiciones-multiples')).toBe(1.0);
    expect(boosts.get('contar-si')).toBe(0.55);
    expect(boosts.get('formula')).toBe(0.55);
  });

  it('«que hace indice coincidir» detecta la pareja y las funciones', () => {
    const r = interpretQuery('que hace indice coincidir');
    expect(idsOf(r)).toEqual(['indice-coincidir']);
    expect(r.functions).toEqual(['INDICE', 'COINCIDIR']);
    expect(r.tokens).toEqual(['hace', 'indice', 'coincidir']);
    const boosts = boostMap(r);
    expect(boosts.get('buscar-datos')).toBe(0.55);
    expect(boosts.get('buscarv')).toBe(0.55);
    expect(boosts.get('buscarx')).toBe(0.55);
  });

  it('«si anidado» activa si como padre a 1.0 (deduplicado)', () => {
    const r = interpretQuery('si anidado');
    const ids = idsOf(r);
    expect(ids).toContain('si-anidado');
    const boosts = boostMap(r);
    expect(boosts.get('si-anidado')).toBe(1.0);
    expect(boosts.get('si')).toBe(1.0); // detectado a 0.3 + padre a 0.55 → 1.0
    expect(boosts.get('formula')).toBe(0.55);
  });
});

describe('interpretQuery: texto, fechas y formato', () => {
  it('«como quitar espacios de mas» detecta funciones de texto', () => {
    const r = interpretQuery('como quitar espacios de mas');
    expect(idsOf(r)).toEqual(['funciones-texto']);
    expect(r.functions).toEqual(['ESPACIOS']); // «espacios» es nombre de función
    expect(r.fuzzy).toEqual([]);
    expect(r.tokens).toEqual(['quitar', 'espacios']); // sin palabras vacías
    expect(boostMap(r).get('funciones-texto')).toBe(1.0);
  });

  it('«cómo quito los espacios de más» con acentos llega igual', () => {
    const ids = idsOf(interpretQuery('cómo quito los espacios de más'));
    expect(ids).toContain('funciones-texto');
  });

  it('«porcentajes» detecta formato de números y relaciona formato de celdas', () => {
    const r = interpretQuery('porcentajes');
    expect(idsOf(r)).toEqual(['formato-numeros']);
    expect(r.tokens).toEqual(['porcentajes']);
    const boosts = boostMap(r);
    expect(boosts.get('formato-numeros')).toBe(1.0);
    expect(boosts.get('formato-celdas')).toBe(0.55); // relacionado
  });

  it('«como pongo negrita con macro» detecta formato y macros', () => {
    const r = interpretQuery('como pongo negrita con macro');
    // Empate a peso 1.0: se ordena por id ascendente.
    expect(idsOf(r)).toEqual(['formato-celdas', 'macro']);
    expect(r.fuzzy).toEqual([]);
    const boosts = boostMap(r);
    expect(boosts.get('formato-celdas')).toBe(1.0);
    expect(boosts.get('formato-numeros')).toBe(0.55);
    expect(boosts.get('macro')).toBe(1.0);
    expect(boosts.get('grabar-macro')).toBe(0.55); // hijo de macro
  });
});

describe('interpretQuery: macros y VBA', () => {
  it('«macro para colorear filas si la venta es mayor a 1000»', () => {
    const r = interpretQuery('macro para colorear filas si la venta es mayor a 1000');
    const ids = idsOf(r);
    expect(ids).toContain('macro');
    expect(ids).toContain('vba-color');
    // El «si» solo aparece como palabra ambigua de peso bajo: aquí no hay
    // contexto de función.
    const si = conceptOf(r, 'si');
    expect(si?.weight).toBeLessThanOrEqual(0.5);
    expect(r.functions).toEqual([]);
    expect(r.fuzzy).toEqual([]);
    expect(r.tokens).toEqual(['macro', 'colorear', 'filas', 'venta', 'mayor', '1000']);
    const boosts = boostMap(r);
    expect(boosts.get('macro')).toBe(1.0);
    expect(boosts.get('vba-color')).toBe(1.0);
    expect(boosts.get('vba-bucle-for')).toBe(0.55); // hijo de macro
  });

  it('«bucles en vba» detecta el bucle y macros con sus relacionados', () => {
    const r = interpretQuery('bucles en vba');
    const ids = idsOf(r);
    expect(ids).toContain('vba-bucle-for');
    expect(ids).toContain('macro');
    const boosts = boostMap(r);
    expect(boosts.get('vba-bucle-for')).toBe(1.0);
    expect(boosts.get('macro')).toBe(1.0);
    expect(boosts.get('vba-for-each')).toBe(0.55);
    expect(boosts.get('vba-do-while')).toBe(0.55);
  });
});

describe('interpretQuery: errores', () => {
  it('«que significa #N/D» detecta errores y el código', () => {
    const r = interpretQuery('que significa #N/D');
    expect(idsOf(r)).toEqual(['errores']);
    expect(r.functions).toEqual(['#N/D']);
    expect(r.tokens).toEqual(['significa', 'errnd']);
    const boosts = boostMap(r);
    expect(boosts.get('formula')).toBe(0.55);
    expect(boosts.get('si-error')).toBe(0.55);
    expect(boosts.get('buscarv')).toBe(0.55);
  });
});

describe('interpretQuery: herramientas de datos', () => {
  it('«filtrar» detecta el concepto y el nombre de función', () => {
    const r = interpretQuery('filtrar');
    expect(idsOf(r)).toEqual(['filtrar']);
    expect(r.functions).toEqual(['FILTRAR']);
    expect(boostMap(r).get('filtrar')).toBe(1.0);
  });

  it('«quitar duplicados» detecta por la frase', () => {
    const r = interpretQuery('quitar duplicados');
    expect(idsOf(r)).toEqual(['quitar-duplicados']);
    expect(r.concepts[0].phrase).toBe(true);
    expect(r.tokens).toEqual(['quitar', 'duplicados']);
    expect(boostMap(r).get('quitar-duplicados')).toBe(1.0);
  });
});

describe('interpretQuery: consultas vacías', () => {
  it('consulta vacía devuelve la intención vacía', () => {
    const r = interpretQuery('');
    expect(r.concepts).toEqual([]);
    expect(r.functions).toEqual([]);
    expect(r.fuzzy).toEqual([]);
    expect(r.tokens).toEqual([]);
    expect(r.correctedQuery).toBe('');
    expect(r.boosts).toEqual([]);
  });

  it('consulta sin tokens útiles se comporta como vacía', () => {
    const r = interpretQuery('???');
    expect(r.concepts).toEqual([]);
    expect(r.correctedQuery).toBe('???');
  });

  it('solo palabras vacías no detecta nada pero conserva el token de contenido', () => {
    const r = interpretQuery('como se hace');
    expect(r.concepts).toEqual([]);
    expect(r.functions).toEqual([]);
    expect(r.fuzzy).toEqual([]);
    expect(r.tokens).toEqual(['hace']);
    expect(r.correctedQuery).toBe('como se hace');
    expect(r.boosts).toEqual([]);
  });
});

// ---------------------------------------------------------------- vocabulario

describe('vocabulario controlado', () => {
  it('lista los 75 conceptos en el orden del léxico', () => {
    const all = allConcepts();
    expect(all).toHaveLength(75);
    expect(all[0].id).toBe('seleccion');
    expect(all.at(-1)?.id).toBe('vba-depurador');
    expect(all.find((c) => c.id === 'ordenar')?.label).toBe('Ordenar datos');
    expect(all.find((c) => c.id === 'ordenar')?.parent).toBeNull();
    expect(all.find((c) => c.id === 'ordenar-multicriterio')?.parent).toBe('ordenar');
  });

  it('reparte las categorías como el léxico', () => {
    const counts: Record<string, number> = {};
    for (const c of allConcepts()) counts[c.category] = (counts[c.category] ?? 0) + 1;
    expect(counts).toEqual({ fundamentos: 11, ordenar: 19, formulas: 18, 'texto-fechas': 4, graficas: 6, macros: 17 });
  });

  it('conceptById devuelve null para ids desconocidos y related simétricos', () => {
    expect(conceptById('no-existe')).toBeNull();
    const buscarv = conceptById('buscarv');
    expect(buscarv?.parent).toBe('buscar-datos');
    expect(buscarv?.related).toEqual(
      expect.arrayContaining(['buscarx', 'indice-coincidir', 'errores', 'si-error']),
    );
    const buscarx = conceptById('buscarx');
    expect(buscarx?.related).toContain('buscarv');
  });

  it('isAncestor respeta la jerarquía y la igualdad', () => {
    expect(isAncestor('ordenar', 'ordenar-desc')).toBe(true);
    expect(isAncestor('ordenar', 'ordenar')).toBe(true);
    expect(isAncestor('ordenar-desc', 'ordenar')).toBe(false);
    expect(isAncestor('formula', 'buscarv')).toBe(true); // dos niveles
    expect(isAncestor('si', 'si-anidado')).toBe(true);
    expect(isAncestor('macro', 'ordenar')).toBe(false);
  });

  it('conceptTerms da las formas normalizadas del léxico', () => {
    const buscarv = conceptTerms('buscarv');
    expect(buscarv).toContain('buscarv');
    expect(buscarv).toContain('vlookup');
    expect(buscarv).toContain('buscar vertical');
    const errores = conceptTerms('errores');
    expect(errores).toContain('#n/d');
    expect(errores).toContain('errnd');
    expect(conceptTerms('no-existe')).toEqual([]);
  });

  it('todas las formas del léxico están ya normalizadas', () => {
    for (const c of allConcepts()) {
      for (const term of conceptTerms(c.id)) {
        expect(term, `${c.id}: «${term}»`).toBe(normalize(term));
      }
    }
  });

  it('interpretQuery es determinista', () => {
    const q = 'macro para colorear filas si la venta es mayor a 1000';
    expect(interpretQuery(q)).toEqual(interpretQuery(q));
  });
});
