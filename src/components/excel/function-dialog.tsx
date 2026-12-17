/**
 * Cuadro de diálogo «Insertar función», espejo del de Excel en dos pasos dentro de
 * una sola ventana: el catálogo con búsqueda y categorías, y «Argumentos de función»
 * con un cuadro por argumento, la fórmula en vivo y su validación.
 */
import { useEffect, useMemo, useState, type ReactNode } from 'react';
import { ArrowLeftIcon, SearchIcon } from 'lucide-react';
import { Button } from '@/components/ui/button';
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from '@/components/ui/dialog';
import { Input } from '@/components/ui/input';
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from '@/components/ui/select';
import { functionCatalog, resolveFunction, type FnDef } from '@/engine/evaluator/functions';
import { validateFormula } from '@/engine/evaluator/parser';
import { parseRange } from '@/engine/model/refs';
import { parseDateSerial, parseNumberText } from '@/engine/model/sheet';
import { useProfile } from '@/lib/use-data';
import { useExcelT } from '@/lib/use-t';

export interface FunctionDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  /** Fórmula completa en el idioma de Excel activo, p. ej. «=BUSCARV(A2;F2:G20;2;FALSO)». */
  onInsert: (formula: string) => void;
  /** Contenido actual de la celda, para preseleccionar la función y los argumentos. */
  current?: string;
}

/** Argumento de una firma: «[rango_buscado]» es opcional; «…» marca más argumentos. */
interface EsquemaArg {
  name: string;
  optional: boolean;
}

/** Categorías del cuadro «Insertar función», por identificador canónico de función. */
const CATEGORIAS: Record<string, string[]> = {
  'Más usadas': ['SUM', 'AVERAGE', 'COUNT', 'COUNTA', 'MAX', 'MIN', 'ROUND', 'IF', 'IFERROR', 'VLOOKUP', 'XLOOKUP', 'TODAY'],
  Lógicas: ['IF', 'IFERROR', 'IFNA', 'IFS', 'AND', 'OR', 'NOT', 'TRUE', 'FALSE'],
  Búsqueda: ['VLOOKUP', 'HLOOKUP', 'XLOOKUP', 'INDEX', 'MATCH', 'CHOOSE', 'OFFSET', 'INDIRECT', 'ROW', 'COLUMN', 'ROWS', 'COLUMNS', 'SORT', 'SORTBY', 'FILTER', 'UNIQUE', 'SEQUENCE', 'TRANSPOSE'],
  Texto: ['CONCATENATE', 'TEXTJOIN', 'LEFT', 'RIGHT', 'MID', 'LEN', 'UPPER', 'LOWER', 'PROPER', 'TRIM', 'FIND', 'SEARCH', 'SUBSTITUTE', 'REPLACE', 'REPT', 'VALUE', 'TEXT', 'EXACT', 'CHAR', 'CODE'],
  'Fecha y hora': ['TODAY', 'NOW', 'DATE', 'YEAR', 'MONTH', 'DAY', 'WEEKDAY', 'WEEKNUM', 'DAYS', 'EDATE', 'EOMONTH', 'DATEDIF', 'HOUR', 'MINUTE', 'SECOND', 'TIME', 'DATEVALUE'],
  Matemáticas: ['ABS', 'SQRT', 'POWER', 'MOD', 'INT', 'TRUNC', 'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'PI', 'SIGN', 'SUMPRODUCT', 'PMT'],
  Estadísticas: ['AVERAGE', 'AVERAGEIF', 'AVERAGEIFS', 'COUNT', 'COUNTA', 'COUNTBLANK', 'COUNTIF', 'COUNTIFS', 'MAX', 'MAXIFS', 'MIN', 'MINIFS'],
  Información: ['ISBLANK', 'ISERR', 'ISERROR', 'ISLOGICAL', 'ISNA', 'ISNUMBER', 'ISTEXT', 'NA'],
};

/** Argumentos que esperan VERDADERO/FALSO: el cuadro sugiere los lógicos del idioma activo. */
const ARG_LOGICO_RE = /rango_buscado|omitir_vac|por_columna|una_vez/i;

/** Convierte la firma («BUSCARV(valor_buscado; matriz; [rango])») en la lista de argumentos. */
function firmaArgs(sig: string): EsquemaArg[] {
  const abierta = sig.indexOf('(');
  const cerrada = sig.lastIndexOf(')');
  if (abierta < 0 || cerrada <= abierta) return [];
  const partes = sig
    .slice(abierta + 1, cerrada)
    .split(';')
    .map(parte => parte.trim())
    .filter(parte => parte !== '');
  const out: EsquemaArg[] = [];
  for (const parte of partes) {
    if (parte === '…') {
      out.push({ name: '…', optional: true });
      continue;
    }
    const opcional = /^\[.+\]$/.test(parte);
    out.push({ name: opcional ? parte.slice(1, -1).trim() : parte, optional: opcional });
  }
  return out;
}

/**
 * Separa los argumentos de una llamada en los separadores de primer nivel,
 * respetando comillas y paréntesis (las funciones anidadas quedan enteras).
 */
function partirArgs(cuerpo: string): string[] {
  const partes: string[] = [];
  let actual = '';
  let profundidad = 0;
  let enTexto = false;
  for (let i = 0; i < cuerpo.length; i++) {
    const ch = cuerpo[i];
    if (enTexto) {
      actual += ch;
      if (ch === '"') {
        if (cuerpo[i + 1] === '"') {
          actual += '"';
          i++;
        } else enTexto = false;
      }
      continue;
    }
    if (ch === '"') {
      enTexto = true;
      actual += ch;
      continue;
    }
    if (ch === '(') profundidad++;
    else if (ch === ')') profundidad--;
    if ((ch === ';' || ch === ',') && profundidad === 0) {
      partes.push(actual.trim());
      actual = '';
      continue;
    }
    actual += ch;
  }
  const ultima = actual.trim();
  if (partes.length > 0 || ultima !== '') partes.push(ultima);
  return partes;
}

/** Reparte los argumentos ya escritos en los huecos del esquema; los que sobran van al último hueco. */
function prefijarArgs(esquema: EsquemaArg[], dados: string[], separador: string): string[] {
  const out = esquema.map(() => '');
  dados.slice(0, esquema.length).forEach((valor, i) => {
    out[i] = valor;
  });
  const sobrantes = dados.slice(esquema.length);
  if (sobrantes.length > 0 && esquema.length > 0) {
    const ultima = esquema.length - 1;
    out[ultima] = [out[ultima], ...sobrantes].filter(valor => valor !== '').join(separador);
  }
  return out;
}

/** Texto que ya es una referencia (con o sin nombre de hoja delante). */
function esReferencia(texto: string): boolean {
  const sinHoja = /^[\p{L}0-9_ ]+!/u.test(texto) ? texto.slice(texto.indexOf('!') + 1) : texto;
  return parseRange(sinHoja) !== null;
}

/**
 * Decide cómo entra el texto de un argumento en la fórmula: tal cual si ya es una
 * referencia, número, lógico, error, fecha o expresión válida; entre comillas si es
 * texto plano, como hace Excel al rellenar los cuadros de argumentos.
 */
function argumentoLiteral(bruto: string): string {
  const texto = bruto.trim();
  if (texto === '') return '';
  if (/^".*"$/s.test(texto)) return texto; // ya viene entre comillas
  if (texto.startsWith('=')) return texto; // otra fórmula
  if (texto.startsWith('#')) return texto; // código de error
  if (parseNumberText(texto) !== null) return texto; // número
  if (/^(verdadero|falso|true|false)$/i.test(texto)) return texto; // lógico
  const serie = parseDateSerial(texto);
  if (serie !== null) return String(serie); // fecha: Excel la inserta como número de serie
  if (esReferencia(texto)) return texto; // referencia o rango
  const palabraSuelta = /^[\p{L}.][\p{L}\p{N}_.]*$/u.test(texto);
  if (!palabraSuelta && validateFormula(texto) === null) return texto; // expresión válida (A1>1, SUMA(B1:B5)…)
  return `"${texto}"`; // texto plano
}

export function FunctionDialog(props: FunctionDialogProps): ReactNode {
  const { open, onOpenChange, onInsert, current } = props;
  const profile = useProfile();
  const t = useExcelT();

  const [step, setStep] = useState<1 | 2>(1);
  const [search, setSearch] = useState('');
  const [category, setCategory] = useState('todas');
  const [def, setDef] = useState<FnDef | null>(null);
  const [args, setArgs] = useState<string[]>([]);

  // Al abrir el diálogo se parte de cero; si la celda ya tiene una llamada a una
  // función conocida, se preselecciona y se rellenan sus argumentos tal cual están.
  useEffect(() => {
    if (!open) return;
    setSearch('');
    setCategory('todas');
    const texto = (current ?? '').trim();
    const m = /^=?\s*([\p{L}.][\p{L}\p{N}.]*)\s*\(([\s\S]*)\)\s*$/u.exec(texto);
    const candidato = m ? resolveFunction(m[1]) : null;
    if (m && candidato) {
      const esquema = firmaArgs(candidato.sig);
      setDef(candidato);
      setArgs(prefijarArgs(esquema, partirArgs(m[2]), profile.separator));
      setStep(2);
    } else {
      setDef(null);
      setArgs([]);
      setStep(1);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open, current]);

  const esquema = useMemo(() => (def ? firmaArgs(def.sig) : []), [def]);

  const elegir = (d: FnDef) => {
    setDef(d);
    setArgs(firmaArgs(d.sig).map(() => ''));
    setStep(2);
  };

  // Fórmula en vivo: cada argumento entra tal cual o entre comillas; los huecos
  // opcionales del final se descartan.
  const construir = (): string => {
    if (!def) return '';
    const partes = args.map(valor => argumentoLiteral(valor));
    let fin = partes.length;
    while (fin > 0 && partes[fin - 1] === '') fin--;
    return `=${profile.functionName(def)}(${partes.slice(0, fin).join(profile.separator)})`;
  };

  const formula = def ? construir() : '';
  const indiceFaltante = def ? esquema.findIndex((_, i) => i < def.min && (args[i] ?? '').trim() === '') : -1;
  const errorSintaxis = def && formula !== '' ? validateFormula(formula) : null;
  const mensajeError =
    indiceFaltante >= 0
      ? `Falta el argumento obligatorio «${esquema[indiceFaltante]?.name ?? ''}».`
      : errorSintaxis;
  const puedeAceptar = !!def && indiceFaltante < 0 && !errorSintaxis;

  const insertar = () => {
    if (!def || !puedeAceptar) return;
    onInsert(formula);
    onOpenChange(false);
  };

  // Catálogo filtrado por categoría y por nombre (en los dos idiomas) o ayuda.
  const busqueda = search.trim().toLowerCase();
  const idsCategoria = category === 'todas' ? null : CATEGORIAS[category];
  const funciones = functionCatalog().filter(d => {
    if (idsCategoria && !idsCategoria.includes(d.id)) return false;
    if (busqueda === '') return true;
    return [...d.es, ...d.en, d.help].some(s => s.toLowerCase().includes(busqueda));
  });

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="sm:max-w-md">
        {step === 1 || !def ? (
          <>
            <DialogHeader>
              <DialogTitle>{t('Insertar función')}</DialogTitle>
              <DialogDescription>Elige una función de la lista para pasar a sus argumentos.</DialogDescription>
            </DialogHeader>
            <div className="flex flex-col gap-3">
              <div className="relative">
                <SearchIcon className="pointer-events-none absolute top-2 left-2.5 size-4 text-muted-foreground" />
                <Input value={search} onChange={e => setSearch(e.target.value)} placeholder={t('Buscar una función')} className="pl-8" spellCheck={false} autoComplete="off" />
              </div>
              <Select value={category} onValueChange={setCategory}>
                <SelectTrigger size="sm" className="w-full">
                  <SelectValue />
                </SelectTrigger>
                <SelectContent position="popper" className="max-h-72">
                  <SelectItem value="todas">{t('Todas las funciones')}</SelectItem>
                  {Object.keys(CATEGORIAS).map(cat => (
                    <SelectItem key={cat} value={cat}>
                      {cat}
                    </SelectItem>
                  ))}
                </SelectContent>
              </Select>
              <div className="max-h-64 overflow-y-auto rounded-lg border">
                {funciones.length === 0 ? (
                  <p className="p-3 text-xs text-muted-foreground">Ninguna función coincide con la búsqueda.</p>
                ) : (
                  funciones.map(d => (
                    <button
                      key={d.id}
                      type="button"
                      onClick={() => elegir(d)}
                      className="flex w-full items-baseline gap-2 border-b border-border/60 px-2.5 py-1.5 text-left transition-colors last:border-b-0 hover:bg-accent focus-visible:bg-accent focus-visible:outline-none"
                    >
                      <span className="w-32 shrink-0 truncate font-mono text-xs font-semibold">{profile.functionName(d)}</span>
                      <span className="truncate text-xs text-muted-foreground">{d.help}</span>
                    </button>
                  ))
                )}
              </div>
            </div>
            <DialogFooter>
              <Button variant="outline" onClick={() => onOpenChange(false)}>
                {t('Cancelar')}
              </Button>
            </DialogFooter>
          </>
        ) : (
          <>
            <DialogHeader>
              <DialogTitle className="font-mono">{profile.functionName(def)}</DialogTitle>
              <DialogDescription>{def.help}</DialogDescription>
            </DialogHeader>
            <div className="flex flex-col gap-3">
              <div className="flex flex-col gap-1.5">
                {esquema.map((arg, i) => (
                  <div key={`${arg.name}-${i}`} className="grid grid-cols-[8.5rem_1fr] items-center gap-2">
                    <span
                      title={arg.name}
                      className={`truncate text-right font-mono text-xs ${arg.optional || i >= def.min ? 'text-muted-foreground' : 'font-semibold'}`}
                    >
                      {arg.name}
                    </span>
                    <Input
                      value={args[i] ?? ''}
                      onChange={e => setArgs(prev => prev.map((valor, ix) => (ix === i ? e.target.value : valor)))}
                      placeholder={ARG_LOGICO_RE.test(arg.name) ? `${profile.boolean(true)} / ${profile.boolean(false)}` : ''}
                      className="h-7 font-mono text-xs"
                      spellCheck={false}
                      autoComplete="off"
                    />
                  </div>
                ))}
              </div>

              {mensajeError && <p className="text-xs text-destructive">{mensajeError}</p>}

              <div className="rounded-lg border bg-muted/50 px-2.5 py-2">
                <span className="text-[10px] font-medium tracking-wide text-muted-foreground uppercase">Fórmula</span>
                <p className="break-all font-mono text-xs">{formula}</p>
              </div>
            </div>
            <DialogFooter>
              <Button variant="outline" onClick={() => onOpenChange(false)}>
                {t('Cancelar')}
              </Button>
              <Button variant="outline" onClick={() => setStep(1)}>
                <ArrowLeftIcon />
                Atrás
              </Button>
              <Button className="bg-[#107c41] text-white hover:bg-[#0b5d33]" disabled={!puedeAceptar} onClick={insertar}>
                {t('Aceptar')}
              </Button>
            </DialogFooter>
          </>
        )}
      </DialogContent>
    </Dialog>
  );
}
