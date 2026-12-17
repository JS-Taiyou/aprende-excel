/**
 * Cuadro «Datos → Quitar duplicados»: columnas que definen el duplicado y
 * aviso de cuántas filas se quitarán.
 */
import { useEffect, useMemo, useState, useSyncExternalStore, type ReactNode } from 'react';
import { TriangleAlertIcon } from 'lucide-react';
import { Button } from '@/components/ui/button';
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from '@/components/ui/dialog';
import { currentRegion, displayAt } from '../../engine/model/api';
import { a1, colToLetters, covers, rangeAddress, type RangeRef } from '../../engine/model/refs';
import { fold } from '../../engine/model/compare';
import { getCell } from '../../engine/model/sheet';
import type { CellValue, Sheet } from '../../engine/model/types';
import type { ExerciseSession } from '../../engine/retos/session';
import { useExcelT } from '@/lib/use-t';

export interface RemoveDuplicatesDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  session: ExerciseSession;
  /** Rango propuesto: la selección actual o la tabla detectada. */
  range: RangeRef;
}

/** ¿La primera fila parece de encabezados? Texto en todas sus celdas y algún valor no texto debajo. */
function looksLikeHeaders(sheet: Sheet, range: RangeRef): boolean {
  if (range.r2 <= range.r1) return false;
  for (let col = range.c1; col <= range.c2; col++) {
    const v = getCell(sheet, range.r1, col)?.value;
    if (typeof v !== 'string' || v === '') return false;
  }
  // Debajo hay números o lógicos → es una fila de encabezados…
  for (let col = range.c1; col <= range.c2; col++) {
    const v = getCell(sheet, range.r1 + 1, col)?.value;
    if (typeof v === 'number' || typeof v === 'boolean') return true;
  }
  // …y en una tabla de solo texto, si ninguno de esos valores vuelve a aparecer abajo.
  for (let col = range.c1; col <= range.c2; col++) {
    const head = fold(String(getCell(sheet, range.r1, col)?.value));
    for (let row = range.r1 + 1; row <= range.r2; row++) {
      const v = getCell(sheet, row, col)?.value;
      if (typeof v === 'string' && fold(v) === head) return false;
    }
  }
  return true;
}

export function RemoveDuplicatesDialog({ open, onOpenChange, session, range }: RemoveDuplicatesDialogProps): ReactNode {
  const t = useExcelT();
  const version = useSyncExternalStore(session.subscribe, session.getVersion, session.getVersion);
  const sheet = session.sheet;

  const [headers, setHeaders] = useState(false);
  const [selected, setSelected] = useState<Set<number>>(new Set());

  const rangeKey = rangeAddress(range);
  useEffect(() => {
    if (!open) return;
    setHeaders(looksLikeHeaders(sheet, range));
    const all = new Set<number>();
    for (let col = range.c1; col <= range.c2; col++) all.add(col);
    setSelected(all);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open, rangeKey, session]);

  // Todos los hooks van antes de cualquier `return` (React exige el mismo número de hooks siempre).
  const { duplicates, remaining } = useMemo(() => {
    const seen = new Set<string>();
    let duplicates = 0;
    const first = headers ? range.r1 + 1 : range.r1;
    const anyColumn = selected.size > 0;
    for (let row = first; row <= range.r2; row++) {
      const parts: (CellValue | string)[] = [];
      for (let col = range.c1; col <= range.c2; col++) {
        if (!anyColumn || selected.has(col)) {
          const value = getCell(sheet, row, col)?.value ?? null;
          parts.push(typeof value === 'string' ? fold(value) : value);
        }
      }
      const key = JSON.stringify(parts);
      if (seen.has(key)) duplicates++;
      else seen.add(key);
    }
    const total = Math.max(0, range.r2 - first + 1);
    return { duplicates, remaining: total - duplicates };
  }, [sheet, range, headers, selected, version]);

  if (!open) return null;

  const columns: { col: number; label: string }[] = [];
  for (let col = range.c1; col <= range.c2; col++) {
    const letter = colToLetters(col);
    const headerText = headers ? displayAt(sheet, a1(range.r1, col)) : '';
    columns.push({
      col,
      label: headerText !== '' ? `${t('Columna')} ${letter} · ${headerText}` : `${t('Columna')} ${letter}`,
    });
  }

  const allSelected = selected.size === columns.length;
  const noneSelected = selected.size === 0;

  const toggleSelectAll = () => {
    setSelected(allSelected ? new Set() : new Set(columns.map(c => c.col)));
  };

  const toggleColumn = (col: number) => {
    setSelected(prev => {
      const next = new Set(prev);
      if (next.has(col)) next.delete(col);
      else next.add(col);
      return next;
    });
  };

  const region = currentRegion(sheet, range.r1, range.c1);
  const regionParcial = !covers(range, region);

  const accept = () => {
    session.removeDuplicates(range, headers, [...selected].sort((a, b) => a - b));
    onOpenChange(false);
  };

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="sm:max-w-lg">
        <DialogHeader>
          <DialogTitle>{t('Quitar duplicados')}</DialogTitle>
          <DialogDescription>Rango: {rangeAddress(range)}</DialogDescription>
        </DialogHeader>

        <div className="flex flex-col gap-3">
          <label className="flex items-center gap-2 text-sm font-medium">
            <input
              type="checkbox"
              className="size-3.5 accent-brand"
              checked={headers}
              onChange={e => setHeaders(e.target.checked)}
            />
            {t('Mis datos tienen encabezados')}
          </label>

          <div className="rounded-lg border p-2.5">
            <div className="mb-2 text-xs font-medium text-muted-foreground">{t('Columnas con duplicados')}</div>
            <label className="flex items-center gap-2 border-b pb-2 text-xs font-medium">
              <input
                type="checkbox"
                className="size-3.5 accent-brand"
                checked={allSelected}
                onChange={toggleSelectAll}
              />
              {t('Seleccionar todo')}
            </label>
            <div className="mt-1 grid grid-cols-1 gap-1 sm:grid-cols-2">
              {columns.map(c => (
                <label key={c.col} className="flex items-center gap-2 py-0.5 text-xs">
                  <input
                    type="checkbox"
                    className="size-3.5 accent-brand"
                    checked={selected.has(c.col)}
                    onChange={() => toggleColumn(c.col)}
                  />
                  <span className="truncate">{c.label}</span>
                </label>
              ))}
            </div>
          </div>

          <p className="text-xs text-muted-foreground">
            {noneSelected ? (
              t('Marca al menos una columna para decidir qué cuenta como repetido.')
            ) : duplicates === 0 ? (
              'No hay filas repetidas con esas columnas'
            ) : (
              <>Se quitarán {duplicates} filas repetidas y quedarán {remaining}</>
            )}
          </p>

          {regionParcial && (
            <div className="flex items-start gap-2 rounded-lg border border-amber-300 bg-amber-50 p-2.5 text-xs text-amber-900 dark:border-amber-800 dark:bg-amber-950/40 dark:text-amber-200">
              <TriangleAlertIcon className="mt-0.5 size-3.5 shrink-0" />
              <div className="flex-1">
                <p>
                  Seleccionaste solo parte de la tabla ({rangeAddress(range)}). Quitar duplicados así puede dejar datos
                  desalineados.
                </p>
                <Button
                  variant="outline"
                  size="xs"
                  className="mt-1.5"
                  onClick={() => session.select(region, { row: region.r1, col: region.c1 })}
                >
                  Seleccionar toda la tabla
                </Button>
              </div>
            </div>
          )}
        </div>

        <DialogFooter>
          <Button variant="outline" size="sm" onClick={() => onOpenChange(false)}>
            {t('Cancelar')}
          </Button>
          <Button
            className="bg-brand text-white hover:bg-brand-dark"
            size="sm"
            disabled={duplicates === 0 || noneSelected}
            onClick={accept}
          >
            {t('Quitar duplicados')}
          </Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
}
