/**
 * Cuadro de diálogo «Datos → Ordenar»: espejo del de Excel con la estética de la app.
 * Niveles de ordenación por valores, color de celda o lista personalizada, con
 * orientación de arriba a abajo o de izquierda a derecha y encabezados.
 * Se consume desde React con `useSyncExternalStore` sobre la sesión del reto.
 */
import { useEffect, useState, useSyncExternalStore, type ReactNode } from 'react';
import { ArrowDownIcon, ArrowUpIcon, PlusIcon, TriangleAlertIcon, XIcon } from 'lucide-react';
import { Button } from '@/components/ui/button';
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from '@/components/ui/dialog';
import { Input } from '@/components/ui/input';
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from '@/components/ui/select';
import { currentRegion, displayAt } from '@/engine/model/api';
import { a1, colToLetters, covers, lettersToCol, rangeAddress, type RangeRef } from '@/engine/model/refs';
import { getCell } from '@/engine/model/sheet';
import type { ExerciseSession } from '@/engine/retos/session';
import type { Orientation, Sheet, SortBy } from '@/engine/model/types';
import type { SortLevel } from '../../../shared/lesson';
import { useExcelT } from '@/lib/use-t';

export interface SortDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  session: ExerciseSession;
  /** Rango que se ordenará: la selección actual o la tabla detectada. */
  range: RangeRef;
}

/** Nivel tal y como lo edita el cuadro de diálogo, antes de convertirlo en `SortLevel`. */
interface NivelUI {
  /** Letra de la columna clave (orientación de arriba a abajo). */
  column?: string;
  /** Fila clave (orientación de izquierda a derecha). */
  row?: number;
  direction: 'asc' | 'desc';
  by: SortBy;
  /** Rellenos de la clave en el orden de prioridad elegido (solo «Color de celda»). */
  colors?: string[];
  /** Texto del cuadro de lista personalizada, todavía sin analizar. */
  listText?: string;
}

const MAX_NIVELES = 8;

function nivelInicial(range: RangeRef, orientation: Orientation): NivelUI {
  return orientation === 'topToBottom'
    ? { column: colToLetters(range.c1), direction: 'asc', by: 'value' }
    : { row: range.r1, direction: 'asc', by: 'value' };
}

/** ¿La primera fila parece de encabezados? Texto en todas sus celdas y algún número o fecha debajo. */
function pareceEncabezados(sheet: Sheet, range: RangeRef): boolean {
  if (range.r2 - range.r1 < 1) return false;
  for (let col = range.c1; col <= range.c2; col++) {
    const v = getCell(sheet, range.r1, col)?.value;
    if (typeof v !== 'string' || v === '') return false;
  }
  for (let col = range.c1; col <= range.c2; col++) {
    // Las fechas se guardan como números de serie, así que bastan los números.
    if (typeof getCell(sheet, range.r1 + 1, col)?.value === 'number') return true;
  }
  return false;
}

/** Lista personalizada: separa por comas y quita las comillas de cada valor. */
function listaDesdeTexto(texto: string): string[] {
  return texto
    .split(',')
    .map(parte => parte.trim().replace(/^"+/, '').replace(/"+$/, ''))
    .filter(parte => parte !== '');
}

export function SortDialog(props: SortDialogProps): ReactNode {
  const { open, onOpenChange, session, range } = props;
  const t = useExcelT();
  // Repinta el diálogo cuando la sesión cambia (selección, contenido, deshacer…).
  useSyncExternalStore(session.subscribe, session.getVersion, session.getVersion);
  const sheet = session.sheet;

  const [headers, setHeaders] = useState(false);
  const [orientation, setOrientation] = useState<Orientation>('topToBottom');
  const [levels, setLevels] = useState<NivelUI[]>([nivelInicial(range, 'topToBottom')]);
  const [sortError, setSortError] = useState<string | null>(null);

  // Al abrir el diálogo, o al cambiar el rango mientras está abierto (p. ej. tras
  // «Seleccionar toda la tabla»), se recomputan los valores por defecto.
  const rangeKey = rangeAddress(range);
  useEffect(() => {
    setHeaders(pareceEncabezados(session.sheet, range));
    setOrientation('topToBottom');
    setLevels([nivelInicial(range, 'topToBottom')]);
    setSortError(null);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open, rangeKey, session]);

  const primeraFilaDatos = headers ? range.r1 + 1 : range.r1;
  const primeraColumnaDatos = headers ? range.c1 + 1 : range.c1;

  // Opciones del selector «Ordenar por»: columnas con su texto de encabezado o su nombre.
  const opcionesColumna: { letters: string; label: string }[] = [];
  for (let col = range.c1; col <= range.c2; col++) {
    const letters = colToLetters(col);
    const texto = headers ? displayAt(sheet, a1(range.r1, col)) : '';
    opcionesColumna.push({ letters, label: texto !== '' ? texto : `${t('Columna')} ${letters}` });
  }
  const filas: number[] = [];
  for (let row = range.r1; row <= range.r2; row++) filas.push(row);

  /** Rellenos distintos de la columna (o fila) clave, en orden de aparición. */
  const rellenosDeClave = (level: NivelUI, ori: Orientation): string[] => {
    const out: string[] = [];
    if (ori === 'topToBottom') {
      const col = lettersToCol(level.column ?? colToLetters(range.c1));
      for (let row = primeraFilaDatos; row <= range.r2; row++) {
        const fill = getCell(sheet, row, col)?.format.fill?.toLowerCase();
        if (fill && !out.includes(fill)) out.push(fill);
      }
    } else {
      const row = level.row ?? range.r1;
      for (let col = primeraColumnaDatos; col <= range.c2; col++) {
        const fill = getCell(sheet, row, col)?.format.fill?.toLowerCase();
        if (fill && !out.includes(fill)) out.push(fill);
      }
    }
    return out;
  };

  /** ¿Todos los valores de la clave son texto? Decide «De A a Z» frente a «De menor a mayor». */
  const claveSoloTexto = (level: NivelUI, ori: Orientation): boolean => {
    let hayValor = false;
    if (ori === 'topToBottom') {
      const col = lettersToCol(level.column ?? colToLetters(range.c1));
      for (let row = primeraFilaDatos; row <= range.r2; row++) {
        const v = getCell(sheet, row, col)?.value ?? null;
        if (v === null || v === '') continue;
        hayValor = true;
        if (typeof v !== 'string') return false;
      }
    } else {
      const row = level.row ?? range.r1;
      for (let col = primeraColumnaDatos; col <= range.c2; col++) {
        const v = getCell(sheet, row, col)?.value ?? null;
        if (v === null || v === '') continue;
        hayValor = true;
        if (typeof v !== 'string') return false;
      }
    }
    return hayValor;
  };

  /** ¿La clave del nivel (columna o fila) está dentro del rango a ordenar? */
  const claveDentro = (level: NivelUI): boolean => {
    if (orientation === 'topToBottom') {
      const col = lettersToCol(level.column ?? '');
      return col >= range.c1 && col <= range.c2;
    }
    const row = level.row ?? range.r1;
    return row >= range.r1 && row <= range.r2;
  };

  // Aviso del error clásico: la selección no cubre toda la tabla (CurrentRegion).
  const region = currentRegion(sheet, range.r1, range.c1);
  const regionParcial = !covers(range, region);

  const nivelFuera = levels.some(level => !claveDentro(level));

  const actualizar = (i: number, patch: Partial<NivelUI>) => {
    setLevels(prev => prev.map((nivel, ix) => (ix === i ? { ...nivel, ...patch } : nivel)));
  };

  const cambiarClave = (i: number, value: string) => {
    const level = levels[i];
    if (orientation === 'topToBottom') {
      actualizar(i, level.by === 'cellColor' ? { column: value, colors: rellenosDeClave({ ...level, column: value }, orientation) } : { column: value });
    } else {
      const row = Number(value);
      actualizar(i, level.by === 'cellColor' ? { row, colors: rellenosDeClave({ ...level, row }, orientation) } : { row });
    }
  };

  const cambiarModo = (i: number, by: SortBy) => {
    const level = levels[i];
    actualizar(i, {
      by,
      // El comparador usa `rank` con colores y listas, así que ahí la dirección da igual.
      direction: by === 'value' ? level.direction : 'asc',
      colors: by === 'cellColor' ? rellenosDeClave(level, orientation) : undefined,
      listText: by === 'list' ? '' : undefined,
    });
  };

  const cambiarOrientacion = (next: Orientation) => {
    setOrientation(next);
    setLevels(prev =>
      prev.map(level => {
        const base: NivelUI =
          next === 'topToBottom'
            ? { ...level, column: colToLetters(range.c1), row: undefined }
            : { ...level, row: range.r1, column: undefined };
        return base.by === 'cellColor' ? { ...base, colors: rellenosDeClave(base, next) } : base;
      }),
    );
  };

  const moverNivel = (i: number, delta: number) => {
    setLevels(prev => {
      const j = i + delta;
      if (j < 0 || j >= prev.length) return prev;
      const next = [...prev];
      [next[i], next[j]] = [next[j], next[i]];
      return next;
    });
  };

  const moverColor = (i: number, ci: number, delta: number) => {
    const colors = [...(levels[i].colors ?? [])];
    const j = ci + delta;
    if (j < 0 || j >= colors.length) return;
    [colors[ci], colors[j]] = [colors[j], colors[ci]];
    actualizar(i, { colors });
  };

  const agregarNivel = () => {
    setLevels(prev => (prev.length >= MAX_NIVELES ? prev : [...prev, nivelInicial(range, orientation)]));
  };

  const quitarNivel = (i: number) => {
    setLevels(prev => (prev.length <= 1 ? prev : prev.filter((_, ix) => ix !== i)));
  };

  const nivelesSort: SortLevel[] = levels.map(level => {
    const nivel: SortLevel =
      orientation === 'topToBottom'
        ? { column: level.column ?? colToLetters(range.c1), direction: level.direction }
        : { row: level.row ?? range.r1, direction: level.direction };
    nivel.by = level.by;
    if (level.by === 'cellColor') nivel.order = level.colors ?? [];
    else if (level.by === 'list') nivel.order = listaDesdeTexto(level.listText ?? '');
    return nivel;
  });

  const aceptar = () => {
    setSortError(null);
    try {
      session.sort(range, { headers, orientation, levels: nivelesSort });
      onOpenChange(false);
    } catch (e) {
      setSortError(e instanceof Error ? e.message : String(e));
    }
  };

  const cabeceraNiveles = (
    <div className="grid grid-cols-[minmax(0,1fr)_minmax(0,1fr)_minmax(0,1.3fr)_auto] items-center gap-2 pb-1 text-xs font-medium text-muted-foreground">
      <span>{t('Ordenar por')}</span>
      <span>{t('Ordenar en')}</span>
      <span>{t('Orden')}</span>
      <span aria-hidden />
    </div>
  );

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="sm:max-w-xl">
        <DialogHeader>
          <DialogTitle>{t('Ordenar')}</DialogTitle>
          <DialogDescription>Rango a ordenar: {rangeAddress(range)}.</DialogDescription>
        </DialogHeader>

        <div className="flex flex-col gap-3">
          <label className="flex items-center gap-2 text-sm font-medium">
            <input type="checkbox" className="size-3.5 accent-[#107c41]" checked={headers} onChange={e => setHeaders(e.target.checked)} />
            {t('Mis datos tienen encabezados')}
          </label>

          <div className="flex flex-wrap items-center gap-x-4 gap-y-1.5 text-sm">
            <span className="font-medium">{t('Orientación')}</span>
            <label className="flex items-center gap-1.5">
              <input type="radio" name="ordenar-orientacion" className="accent-[#107c41]" checked={orientation === 'topToBottom'} onChange={() => cambiarOrientacion('topToBottom')} />
              {t('De arriba a abajo')}
            </label>
            <label className="flex items-center gap-1.5">
              <input type="radio" name="ordenar-orientacion" className="accent-[#107c41]" checked={orientation === 'leftToRight'} onChange={() => cambiarOrientacion('leftToRight')} />
              {t('De izquierda a derecha')}
            </label>
          </div>

          <div className="rounded-lg border p-2.5">
            <div className="max-h-80 overflow-y-auto pr-0.5">
              {cabeceraNiveles}
              {levels.map((level, i) => {
                const colores = level.colors ?? [];
                const soloTexto = claveSoloTexto(level, orientation);
                return (
                  <div key={i} className="mt-1.5 grid grid-cols-[minmax(0,1fr)_minmax(0,1fr)_minmax(0,1.3fr)_auto] items-start gap-2 border-t pt-1.5">
                    {/* Ordenar por */}
                    <Select
                      value={orientation === 'topToBottom' ? (level.column ?? colToLetters(range.c1)) : String(level.row ?? range.r1)}
                      onValueChange={value => cambiarClave(i, value)}
                    >
                      <SelectTrigger size="sm" className="w-full">
                        <SelectValue />
                      </SelectTrigger>
                      <SelectContent position="popper" className="max-h-56">
                        {orientation === 'topToBottom'
                          ? opcionesColumna.map(op => (
                              <SelectItem key={op.letters} value={op.letters}>
                                {op.label}
                              </SelectItem>
                            ))
                          : filas.map(row => (
                              <SelectItem key={row} value={String(row)}>
                                {`${t('Fila')} ${row}`}
                              </SelectItem>
                            ))}
                      </SelectContent>
                    </Select>

                    {/* Ordenar en */}
                    <Select value={level.by} onValueChange={value => cambiarModo(i, value as SortBy)}>
                      <SelectTrigger size="sm" className="w-full">
                        <SelectValue />
                      </SelectTrigger>
                      <SelectContent position="popper">
                        <SelectItem value="value">{t('Valores')}</SelectItem>
                        <SelectItem value="cellColor">{t('Color de celda')}</SelectItem>
                        <SelectItem value="list">{t('Lista personalizada')}</SelectItem>
                      </SelectContent>
                    </Select>

                    {/* Orden */}
                    {level.by === 'value' && (
                      <Select value={level.direction} onValueChange={value => actualizar(i, { direction: value === 'desc' ? 'desc' : 'asc' })}>
                        <SelectTrigger size="sm" className="w-full">
                          <SelectValue />
                        </SelectTrigger>
                        <SelectContent position="popper">
                          <SelectItem value="asc">{soloTexto ? t('De A a Z') : t('De menor a mayor')}</SelectItem>
                          <SelectItem value="desc">{soloTexto ? t('De Z a A') : t('De mayor a menor')}</SelectItem>
                        </SelectContent>
                      </Select>
                    )}
                    {level.by === 'cellColor' &&
                      (colores.length === 0 ? (
                        <span className="pt-1.5 text-xs text-muted-foreground">No hay rellenos que ordenar.</span>
                      ) : (
                        <div className="flex flex-col gap-1">
                          {colores.map((hex, ci) => (
                            <div key={hex} className="flex items-center gap-1.5">
                              <span className="size-4 shrink-0 rounded border border-border" style={{ backgroundColor: hex }} title={hex} />
                              <span className="truncate font-mono text-[10px] text-muted-foreground">{hex}</span>
                              <span className="ml-auto flex shrink-0 gap-0.5">
                                <Button variant="ghost" size="icon-xs" disabled={ci === 0} onClick={() => moverColor(i, ci, -1)} aria-label="Subir color">
                                  <ArrowUpIcon />
                                </Button>
                                <Button variant="ghost" size="icon-xs" disabled={ci === colores.length - 1} onClick={() => moverColor(i, ci, 1)} aria-label="Bajar color">
                                  <ArrowDownIcon />
                                </Button>
                              </span>
                            </div>
                          ))}
                        </div>
                      ))}
                    {level.by === 'list' && (
                      <Input
                        value={level.listText ?? ''}
                        onChange={e => actualizar(i, { listText: e.target.value })}
                        placeholder="Escribe los valores en orden, separados por comas"
                        className="h-7 text-xs"
                        spellCheck={false}
                        autoComplete="off"
                      />
                    )}

                    {/* Quitar nivel y mover el nivel */}
                    <div className="flex items-start gap-0.5">
                      <Button variant="ghost" size="icon-xs" disabled={i === 0} onClick={() => moverNivel(i, -1)} aria-label="Subir nivel">
                        <ArrowUpIcon />
                      </Button>
                      <Button variant="ghost" size="icon-xs" disabled={i === levels.length - 1} onClick={() => moverNivel(i, 1)} aria-label="Bajar nivel">
                        <ArrowDownIcon />
                      </Button>
                      <Button variant="ghost" size="icon-xs" disabled={levels.length === 1} onClick={() => quitarNivel(i)} aria-label={t('Quitar nivel')}>
                        <XIcon />
                      </Button>
                    </div>
                  </div>
                );
              })}
            </div>
            <div className="mt-2">
              <Button variant="outline" size="sm" onClick={agregarNivel} disabled={levels.length >= MAX_NIVELES}>
                <PlusIcon />
                {t('Agregar nivel')}
              </Button>
            </div>
          </div>

          {regionParcial && (
            <div className="flex items-start gap-2 rounded-lg border border-amber-300 bg-amber-50 p-2.5 text-xs text-amber-900 dark:border-amber-800 dark:bg-amber-950/40 dark:text-amber-200">
              <TriangleAlertIcon className="mt-0.5 size-3.5 shrink-0" />
              <div className="flex-1">
                <p>Seleccionaste solo parte de la tabla ({rangeAddress(range)}). Ordenarla así desalinea los datos.</p>
                <Button variant="outline" size="xs" className="mt-1.5" onClick={() => session.select(region, { row: region.r1, col: region.c1 })}>
                  Seleccionar toda la tabla
                </Button>
              </div>
            </div>
          )}

          {nivelFuera && <p className="text-xs text-destructive">Un nivel de ordenación está fuera del rango {rangeAddress(range)}.</p>}
          {sortError && <p className="text-xs text-destructive">{sortError}</p>}
        </div>

        <DialogFooter>
          <Button variant="outline" onClick={() => onOpenChange(false)}>
            {t('Cancelar')}
          </Button>
          <Button className="bg-[#107c41] text-white hover:bg-[#0b5d33]" disabled={nivelFuera} onClick={aceptar}>
            {t('Aceptar')}
          </Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
}
