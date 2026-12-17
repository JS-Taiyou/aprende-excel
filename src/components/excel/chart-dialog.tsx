/**
 * Cuadro «Insertar → Gráfico»: tipo de gráfico, rango de datos, series por columnas
 * o por filas y encabezados. Al aceptar, inserta el gráfico en la hoja del reto.
 */
import { useEffect, useMemo, useRef, useState, useSyncExternalStore, type ReactNode } from 'react';
import { Button } from '@/components/ui/button';
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from '@/components/ui/dialog';
import { Input } from '@/components/ui/input';
import { cn } from '@/lib/utils';
import { useExcelT } from '@/lib/use-t';
import { parseRange, rangeAddress, type RangeRef } from '../../engine/model/refs';
import { getCell } from '../../engine/model/sheet';
import type { Sheet } from '../../engine/model/types';
import { chartData, CHART_TYPE_LABEL, defaultChartTitle, type ChartData, type ChartInput } from '../../engine/model/charts';
import type { ChartType } from '../../engine/model/types';
import type { ExerciseSession } from '../../engine/retos/session';
import { ChartSvg } from './chart-view';

export interface ChartDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  session: ExerciseSession;
  /** Rango propuesto: la selección actual o la tabla detectada. */
  range: RangeRef;
}

const CHART_TYPES: ChartType[] = ['column', 'bar', 'line', 'pie', 'combo'];

function firstRowIsAllText(sheet: Sheet, range: RangeRef): boolean {
  for (let col = range.c1; col <= range.c2; col++) {
    const value = getCell(sheet, range.r1, col)?.value;
    if (typeof value !== 'string' || value.trim() === '') return false;
  }
  return true;
}

function summaryText(data: ChartData, t: (es: string) => string): string {
  const s = data.series.length;
  const c = data.categories.length;
  const seriesNames = data.series.slice(0, 3).map(x => x.name);
  const catNames = data.categories.slice(0, 3);
  const seriesPart = `${s} ${t(s === 1 ? 'serie' : 'series')} (${seriesNames.join(', ')}${s > 3 ? ', …' : ''})`;
  const catPart = `${c} ${t(c === 1 ? 'categoría' : 'categorías')} (${catNames.join(', ')}${c > 3 ? ', …' : ''})`;
  return `${seriesPart} · ${catPart}`;
}

export function ChartDialog({ open, onOpenChange, session, range }: ChartDialogProps): ReactNode {
  const t = useExcelT();
  useSyncExternalStore(session.subscribe, session.getVersion, session.getVersion);

  const [type, setType] = useState<ChartType>('column');
  const [seriesInRows, setSeriesInRows] = useState(false);
  const [hasHeaders, setHasHeaders] = useState(true);
  const [rangeText, setRangeText] = useState(rangeAddress(range));
  const [rangeError, setRangeError] = useState<string | null>(null);

  const prevOpenRef = useRef(open);
  const prevRangeRef = useRef(rangeAddress(range));

  useEffect(() => {
    const rangeKey = rangeAddress(range);
    if ((open && !prevOpenRef.current) || (!open && rangeKey !== prevRangeRef.current)) {
      setType('column');
      setSeriesInRows(false);
      setHasHeaders(firstRowIsAllText(session.sheet, range));
      setRangeText(rangeKey);
      setRangeError(null);
    }
    prevOpenRef.current = open;
    prevRangeRef.current = rangeKey;
  }, [open, range, session.sheet]);

  useEffect(() => {
    const parsed = parseRange(rangeText, session.sheet.rowCount);
    const valid = !!parsed && parsed.r2 <= session.sheet.rowCount && parsed.c2 <= session.sheet.colCount;
    setRangeError(valid ? null : t('Rango no válido'));
  }, [rangeText, session.sheet.colCount, session.sheet.rowCount, t]);

  const parsedRange = useMemo(() => parseRange(rangeText, session.sheet.rowCount), [rangeText, session.sheet.rowCount]);
  const isValid = !!parsedRange && parsedRange.r2 <= session.sheet.rowCount && parsedRange.c2 <= session.sheet.colCount;

  const previewData = useMemo<ChartData>(() => {
    if (!isValid || !parsedRange) return { categories: [], series: [] };
    return chartData(session.sheet, {
      id: 'preview',
      type,
      range: parsedRange,
      seriesInRows,
      hasHeaders,
      anchor: { row: 1, col: 1 },
      width: 360,
      height: 220,
    });
  }, [hasHeaders, isValid, parsedRange, seriesInRows, session.sheet, type]);

  const insert = () => {
    if (!isValid || !parsedRange) return;
    const data = chartData(session.sheet, {
      id: 'preview',
      type,
      range: parsedRange,
      seriesInRows,
      hasHeaders,
      anchor: { row: 1, col: 1 },
      width: 0,
      height: 0,
    });
    const input: ChartInput = { type, range: parsedRange, seriesInRows, hasHeaders, title: defaultChartTitle(type, data.series.length) };
    session.addChart(input);
    onOpenChange(false);
  };

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-h-[90vh] overflow-y-auto sm:max-w-3xl">
        <DialogHeader>
          <DialogTitle>{t('Insertar gráfico')}</DialogTitle>
          <DialogDescription>
            {t('Rango de datos')}: {rangeAddress(range)}
          </DialogDescription>
        </DialogHeader>

        <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
          <div className="flex flex-col gap-3">
            <div className="grid grid-cols-3 gap-2">
              {CHART_TYPES.map(chartType => {
                const selected = type === chartType;
                return (
                  <button
                    key={chartType}
                    type="button"
                    onClick={() => setType(chartType)}
                    className={cn(
                      'flex flex-col items-center gap-1 rounded-md border p-2 text-xs transition-colors',
                      selected ? 'border-brand bg-brand-soft' : 'border-border hover:bg-muted/60',
                    )}
                  >
                    {chartGlyph(chartType, selected)}
                    <span className="text-center">{t(CHART_TYPE_LABEL[chartType])}</span>
                  </button>
                );
              })}
            </div>

            <div className="flex flex-col gap-2.5 rounded-lg border p-3">
              <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-sm">
                <span className="font-medium">{t('Series por')}</span>
                <label className="flex items-center gap-1.5">
                  <input
                    type="radio"
                    name="series-by"
                    className="accent-brand"
                    checked={!seriesInRows}
                    onChange={() => setSeriesInRows(false)}
                  />
                  {t('Series por columnas')}
                </label>
                <label className="flex items-center gap-1.5">
                  <input
                    type="radio"
                    name="series-by"
                    className="accent-brand"
                    checked={seriesInRows}
                    onChange={() => setSeriesInRows(true)}
                  />
                  {t('Series por filas')}
                </label>
              </div>

              <label className="flex items-center gap-2 text-sm">
                <input
                  type="checkbox"
                  className="size-3.5 accent-brand"
                  checked={hasHeaders}
                  onChange={event => setHasHeaders(event.target.checked)}
                />
                {t('La primera fila y la primera columna son encabezados')}
              </label>

              <label className="grid gap-1">
                <span className="text-sm font-medium">{t('Rango de datos')}</span>
                <Input
                  value={rangeText}
                  onChange={event => setRangeText(event.target.value)}
                  spellCheck={false}
                  autoComplete="off"
                  className="h-7 text-xs font-mono"
                />
                {rangeError && <span className="text-xs text-destructive">{rangeError}</span>}
              </label>

              {isValid && previewData.series.length > 0 && (
                <p className="text-xs text-muted-foreground">{summaryText(previewData, t)}</p>
              )}
            </div>
          </div>

          <div className="flex min-h-0 flex-col">
            <div className="overflow-hidden rounded-md border bg-white" style={{ width: 360, height: 220, maxWidth: '100%' }}>
              <ChartSvg data={previewData} type={type} width={360} height={220} />
            </div>
          </div>
        </div>

        <DialogFooter>
          <Button variant="outline" onClick={() => onOpenChange(false)}>
            {t('Cancelar')}
          </Button>
          <Button className="bg-brand text-white hover:bg-brand-dark" disabled={!isValid} onClick={insert}>
            {t('Insertar')}
          </Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
}

function chartGlyph(chartType: ChartType, selected: boolean): ReactNode {
  const color = selected ? '#107c41' : '#374151';
  switch (chartType) {
    case 'column':
      return (
        <svg width="28" height="28" viewBox="0 0 28 28">
          <rect x="4" y="12" width="5" height="12" fill={color} />
          <rect x="11.5" y="6" width="5" height="18" fill={color} />
          <rect x="19" y="10" width="5" height="14" fill={color} />
        </svg>
      );
    case 'bar':
      return (
        <svg width="28" height="28" viewBox="0 0 28 28">
          <rect x="4" y="5" width="14" height="5" fill={color} />
          <rect x="4" y="12.5" width="20" height="5" fill={color} />
          <rect x="4" y="20" width="10" height="5" fill={color} />
        </svg>
      );
    case 'line':
      return (
        <svg width="28" height="28" viewBox="0 0 28 28">
          <polyline fill="none" stroke={color} strokeWidth="2.5" points="3,22 10,12 17,16 25,5" />
          <circle cx="3" cy="22" r="2" fill={color} />
          <circle cx="10" cy="12" r="2" fill={color} />
          <circle cx="17" cy="16" r="2" fill={color} />
          <circle cx="25" cy="5" r="2" fill={color} />
        </svg>
      );
    case 'pie':
      return (
        <svg width="28" height="28" viewBox="0 0 28 28">
          <circle cx="14" cy="14" r="10" fill="none" stroke={color} strokeWidth="2" />
          <path d="M 14 14 L 14 4 A 10 10 0 0 1 23.5 9 Z" fill={color} />
        </svg>
      );
    case 'combo':
      return (
        <svg width="28" height="28" viewBox="0 0 28 28">
          <rect x="4" y="12" width="5" height="12" fill={color} />
          <rect x="11.5" y="6" width="5" height="18" fill={color} />
          <polyline fill="none" stroke={color} strokeWidth="2.5" points="3,22 14,8 25,12" />
        </svg>
      );
  }
}
