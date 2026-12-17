/**
 * Gráficos insertados en la hoja (capa sobre la cuadrícula) y renderizador SVG
 * compartido. Soporta columnas, barras, líneas, circular y columna+línea.
 */
import { useMemo, useState, useSyncExternalStore, type ReactNode } from 'react';
import { Trash2 } from 'lucide-react';
import { useExcelT } from '@/lib/use-t';
import { chartData, CHART_TYPE_LABEL, type ChartData } from '../../engine/model/charts';
import type { ChartDef, ChartType } from '../../engine/model/types';
import type { ExerciseSession } from '../../engine/retos/session';
import type { GridMetrics } from './grid';

export interface ChartLayerProps {
  session: ExerciseSession;
  /** Geometría actual de la cuadrícula (posiciones de columnas y filas, incluidas las ocultas). */
  metrics: GridMetrics;
}

const PALETTE = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47', '#264478'];
const CHART_TYPES: ChartType[] = ['column', 'bar', 'line', 'pie', 'combo'];

export function ChartLayer({ session, metrics }: ChartLayerProps): ReactNode {
  useSyncExternalStore(session.subscribe, session.getVersion, session.getVersion);
  const t = useExcelT();
  const sheet = session.sheet;
  const [drag, setDrag] = useState<{ id: string; dx: number; dy: number; startX: number; startY: number } | null>(null);

  return sheet.charts.map(chart => {
    const left = metrics.colX[chart.anchor.col];
    const top = metrics.rowY(chart.anchor.row);
    const transform = drag?.id === chart.id ? `translate(${drag.dx}px, ${drag.dy}px)` : undefined;

    return (
      <div
        key={chart.id}
        className="xl-chart"
        style={{ left, top, width: chart.width, height: chart.height, transform }}
      >
        <div
          className="xl-chart-title"
          title={t('Mover gráfico')}
          onPointerDown={event => handlePointerDown(chart, event, setDrag)}
          onPointerMove={event => handlePointerMove(chart, event, drag, setDrag)}
          onPointerUp={event => handlePointerUp(chart, event, drag, setDrag, session, metrics)}
        >
          <span className="truncate">{chart.title ?? t('Gráfico')}</span>
          <div className="xl-chart-actions">
            <select
              aria-label={t('Cambiar tipo de gráfico')}
              value={chart.type}
              onChange={event => session.updateChart(chart.id, { type: event.target.value as ChartType })}
              className="h-5 rounded border border-border bg-white px-1 text-[11px] outline-none"
            >
              {CHART_TYPES.map(ct => (
                <option key={ct} value={ct}>
                  {t(CHART_TYPE_LABEL[ct])}
                </option>
              ))}
            </select>
            <button
              type="button"
              className="xl-chart-btn"
              title={t('Eliminar gráfico')}
              aria-label={t('Eliminar gráfico')}
              onClick={() => session.removeChart(chart.id)}
            >
              <Trash2 className="size-3.5" />
            </button>
          </div>
        </div>
        <div className="xl-chart-body">
          <ChartSvg data={chartData(sheet, chart)} type={chart.type} width={chart.width} height={chart.height - 28} />
        </div>
      </div>
    );
  });
}

function handlePointerDown(
  chart: ChartDef,
  event: React.PointerEvent<HTMLDivElement>,
  setDrag: (state: { id: string; dx: number; dy: number; startX: number; startY: number } | null) => void,
) {
  if (event.target instanceof Element && event.target.closest('.xl-chart-actions')) return;
  event.preventDefault();
  event.currentTarget.setPointerCapture(event.pointerId);
  setDrag({ id: chart.id, dx: 0, dy: 0, startX: event.clientX, startY: event.clientY });
}

function handlePointerMove(
  chart: ChartDef,
  event: React.PointerEvent<HTMLDivElement>,
  drag: { id: string; dx: number; dy: number; startX: number; startY: number } | null,
  setDrag: (state: { id: string; dx: number; dy: number; startX: number; startY: number } | null) => void,
) {
  if (!drag || drag.id !== chart.id) return;
  setDrag({ ...drag, dx: event.clientX - drag.startX, dy: event.clientY - drag.startY });
}

function handlePointerUp(
  chart: ChartDef,
  event: React.PointerEvent<HTMLDivElement>,
  drag: { id: string; dx: number; dy: number; startX: number; startY: number } | null,
  setDrag: (state: { id: string; dx: number; dy: number; startX: number; startY: number } | null) => void,
  session: ExerciseSession,
  metrics: GridMetrics,
) {
  if (!drag || drag.id !== chart.id) return;
  event.currentTarget.releasePointerCapture(event.pointerId);
  const left = metrics.colX[chart.anchor.col] + drag.dx;
  const top = metrics.rowY(chart.anchor.row) + drag.dy;
  const col = findCol(metrics, left, session.sheet.colCount);
  const row = findRow(metrics, top, session.sheet.rowCount);
  session.updateChart(chart.id, { anchor: { row, col } });
  setDrag(null);
}

function findCol(metrics: GridMetrics, left: number, colCount: number): number {
  if (left < metrics.colX[1]) return 1;
  const last = metrics.colX[colCount + 1];
  if (last !== undefined && left >= last) return colCount;
  for (let c = 1; c <= colCount; c++) {
    if (left >= metrics.colX[c] && left < (metrics.colX[c + 1] ?? Number.MAX_SAFE_INTEGER)) return c;
  }
  return colCount;
}

function findRow(metrics: GridMetrics, top: number, rowCount: number): number {
  const firstY = metrics.rowY(1);
  if (top < firstY) return 1;
  const lastY = metrics.rowY(rowCount);
  if (top >= lastY) return rowCount;
  for (let r = 1; r < rowCount; r++) {
    const y = metrics.rowY(r);
    const nextY = metrics.rowY(r + 1);
    if (top >= y && top < nextY) return r;
  }
  return rowCount;
}

export function ChartSvg({ data, type, width, height }: { data: ChartData; type: ChartType; width: number; height: number }): ReactNode {
  const t = useExcelT();
  const { categories, series } = data;
  const right = type === 'combo' ? 48 : 16;
  const left = 48;
  const top = 12;
  const bottom = 56;
  const plotW = Math.max(1, width - left - right);
  const plotH = Math.max(1, height - top - bottom);

  const numericValues = useMemo(() => series.flatMap(s => s.values.filter((v): v is number => v !== null)), [series]);
  const hasNumbers = numericValues.length > 0;
  const abbrev = categories.length > 8;
  const rotateBottomLabels = categories.length > 12 && type !== 'bar';

  const primaryScale = useMemo(() => {
    if (!hasNumbers) return { min: 0, max: 1, step: 0.5, ticks: [0, 0.5, 1] };
    const vals = type === 'combo' ? series.slice(0, -1).flatMap(s => s.values.filter((v): v is number => v !== null)) : numericValues;
    return niceAxis(vals.length ? Math.min(...vals) : 0, vals.length ? Math.max(...vals) : 1);
  }, [hasNumbers, numericValues, series, type]);

  const secondaryScale = useMemo(() => {
    if (type !== 'combo') return null;
    const last = series[series.length - 1];
    const vals = last ? last.values.filter((v): v is number => v !== null) : [];
    if (!vals.length) return { min: 0, max: 1, step: 0.5, ticks: [0, 0.5, 1], allPct: false };
    const min = Math.min(...vals);
    const max = Math.max(...vals);
    return { ...niceAxis(min, max), allPct: vals.every(v => v >= 0 && v <= 1) };
  }, [series, type]);

  if (!hasNumbers) {
    return (
      <svg viewBox={`0 0 ${width} ${height}`} width="100%" height="100%">
        <text x={width / 2} y={height / 2} textAnchor="middle" dominantBaseline="middle" fill="#9ca3af" fontSize="12" fontFamily="sans-serif">
          {t('Selecciona un rango con números')}
        </text>
      </svg>
    );
  }

  const yScale = (v: number, min: number, max: number) => {
    if (max === min) return top + plotH / 2;
    return top + plotH * (1 - (v - min) / (max - min));
  };
  const xScale = (v: number, min: number, max: number) => {
    if (max === min) return left + plotW / 2;
    return left + plotW * ((v - min) / (max - min));
  };

  let chartBody: ReactNode = null;
  let axes: ReactNode = null;
  const band = type === 'bar' ? plotH / Math.max(1, categories.length) : plotW / Math.max(1, categories.length);

  if (type === 'column' || type === 'line' || type === 'combo') {
    const ticks = primaryScale.ticks.map(v => {
      const y = yScale(v, primaryScale.min, primaryScale.max);
      return (
        <g key={v}>
          <line x1={left} y1={y} x2={width - right} y2={y} stroke="#e5e7eb" strokeWidth="1" />
          <text x={left - 8} y={y} textAnchor="end" dominantBaseline="middle" fill="#6b7280" fontSize="10" fontFamily="sans-serif">
            {v.toLocaleString('en-US')}
          </text>
        </g>
      );
    });

    const catLabels = categories.map((cat, i) => {
      const x = left + band * (i + 0.5);
      const y = height - bottom + 14;
      const label = abbrevLabel(cat, abbrev);
      return (
        <text
          key={i}
          x={x}
          y={y}
          textAnchor={rotateBottomLabels ? 'end' : 'middle'}
          dominantBaseline="hanging"
          fill="#374151"
          fontSize="10"
          fontFamily="sans-serif"
          transform={rotateBottomLabels ? `rotate(-35, ${x}, ${y})` : undefined}
        >
          {label}
        </text>
      );
    });

    const secondaryTicks =
      type === 'combo' && secondaryScale ? (
        <g>
          <line x1={width - right} y1={top} x2={width - right} y2={height - bottom} stroke="#9ca3af" strokeWidth="1" />
          {secondaryScale.ticks.map(v => {
            const y = yScale(v, secondaryScale.min, secondaryScale.max);
            const text = secondaryScale.allPct ? `${Math.round(v * 100)}%` : v.toLocaleString('en-US');
            return (
              <text key={v} x={width - right + 6} y={y} textAnchor="start" dominantBaseline="middle" fill={PALETTE[(series.length - 1) % PALETTE.length]} fontSize="10" fontFamily="sans-serif">
                {text}
              </text>
            );
          })}
          {secondaryScale.allPct && (
            <text x={width - right + 6} y={top - 4} textAnchor="start" dominantBaseline="auto" fill={PALETTE[(series.length - 1) % PALETTE.length]} fontSize="10" fontFamily="sans-serif">
              %
            </text>
          )}
        </g>
      ) : null;

    axes = (
      <g>
        {ticks}
        <line x1={left} y1={top} x2={left} y2={height - bottom} stroke="#9ca3af" strokeWidth="1" />
        <line x1={left} y1={height - bottom} x2={width - right} y2={height - bottom} stroke="#9ca3af" strokeWidth="1" />
        {catLabels}
        {secondaryTicks}
      </g>
    );
  } else if (type === 'bar') {
    const ticks = primaryScale.ticks.map(v => {
      const x = xScale(v, primaryScale.min, primaryScale.max);
      return (
        <g key={v}>
          <line x1={x} y1={top} x2={x} y2={height - bottom} stroke="#e5e7eb" strokeWidth="1" />
          <text x={x} y={height - bottom + 16} textAnchor="middle" dominantBaseline="hanging" fill="#6b7280" fontSize="10" fontFamily="sans-serif">
            {v.toLocaleString('en-US')}
          </text>
        </g>
      );
    });

    const catLabels = categories.map((cat, i) => {
      const y = top + band * (i + 0.5);
      return (
        <text key={i} x={left - 8} y={y} textAnchor="end" dominantBaseline="middle" fill="#374151" fontSize="10" fontFamily="sans-serif">
          {abbrevLabel(cat, abbrev)}
        </text>
      );
    });

    axes = (
      <g>
        {ticks}
        <line x1={left} y1={top} x2={left} y2={height - bottom} stroke="#9ca3af" strokeWidth="1" />
        <line x1={left} y1={height - bottom} x2={width - right} y2={height - bottom} stroke="#9ca3af" strokeWidth="1" />
        {catLabels}
      </g>
    );
  }

  if (type === 'column') {
    const groupW = band * 0.7;
    const sCount = series.length;
    const barW = groupW / (sCount + (sCount - 1) * 0.1);
    chartBody = (
      <g>
        {series.map((ser, j) => (
          <g key={j}>
            {ser.values.map((v, i) => {
              if (v === null) return null;
              const x = left + band * i + (band - groupW) / 2 + j * (barW * 1.1);
              const y = yScale(v, primaryScale.min, primaryScale.max);
              return <rect key={i} x={x} y={y} width={barW} height={height - bottom - y} fill={PALETTE[j % PALETTE.length]} />;
            })}
          </g>
        ))}
      </g>
    );
  } else if (type === 'bar') {
    const groupH = band * 0.7;
    const sCount = series.length;
    const barH = groupH / (sCount + (sCount - 1) * 0.1);
    chartBody = (
      <g>
        {series.map((ser, j) => (
          <g key={j}>
            {ser.values.map((v, i) => {
              if (v === null) return null;
              const y = top + band * i + (band - groupH) / 2 + j * (barH * 1.1);
              const x2 = xScale(v, primaryScale.min, primaryScale.max);
              return <rect key={i} x={left} y={y} width={x2 - left} height={barH} fill={PALETTE[j % PALETTE.length]} />;
            })}
          </g>
        ))}
      </g>
    );
  } else if (type === 'line') {
    const xCenter = (i: number) => left + band * (i + 0.5);
    chartBody = (
      <g>
        {series.map((ser, j) => {
          const color = PALETTE[j % PALETTE.length];
          const segments = contiguousSegments(ser.values);
          return (
            <g key={j}>
              {segments.map((seg, idx) => (
                <polyline
                  key={idx}
                  fill="none"
                  stroke={color}
                  strokeWidth="2"
                  points={seg.map(i => `${xCenter(i)},${yScale(ser.values[i] as number, primaryScale.min, primaryScale.max)}`).join(' ')}
                />
              ))}
              {ser.values.map((v, i) =>
                v === null ? null : (
                  <circle key={i} cx={xCenter(i)} cy={yScale(v, primaryScale.min, primaryScale.max)} r="2.5" fill={color} />
                ),
              )}
            </g>
          );
        })}
      </g>
    );
  } else if (type === 'pie') {
    const first = series[0];
    const values = first ? first.values : [];
    const total = values.reduce<number>((sum, v) => sum + (v ?? 0), 0);
    const cx = width / 2;
    const cy = top + plotH / 2;
    const radius = Math.min(plotW, plotH) / 2 - 10;
    let angle = -Math.PI / 2;
    chartBody = (
      <g>
        {values.map((v, i) => {
          if (v === null || total === 0) return null;
          const slice = (v / total) * Math.PI * 2;
          const a1 = angle;
          const a2 = angle + slice;
          const x1 = cx + Math.cos(a1) * radius;
          const y1 = cy + Math.sin(a1) * radius;
          const x2 = cx + Math.cos(a2) * radius;
          const y2 = cy + Math.sin(a2) * radius;
          const large = slice > Math.PI ? 1 : 0;
          const d = `M ${cx} ${cy} L ${x1} ${y1} A ${radius} ${radius} 0 ${large} 1 ${x2} ${y2} Z`;
          const mid = a1 + slice / 2;
          const lx = cx + Math.cos(mid) * radius * 0.72;
          const ly = cy + Math.sin(mid) * radius * 0.72;
          angle = a2;
          return (
            <g key={i}>
              <path d={d} fill={PALETTE[i % PALETTE.length]} stroke="#fff" strokeWidth="1" />
              {v / total >= 0.03 && (
                <text x={lx} y={ly} textAnchor="middle" dominantBaseline="middle" fill="#374151" fontSize="10" fontFamily="sans-serif">
                  {((v / total) * 100).toFixed(1)}%
                </text>
              )}
            </g>
          );
        })}
        <text x={cx} y={cy + 4} textAnchor="middle" dominantBaseline="middle" fill="#374151" fontSize="12" fontFamily="sans-serif" fontWeight="600">
          {total.toLocaleString('en-US')}
        </text>
      </g>
    );
  } else if (type === 'combo') {
    if (!secondaryScale) return null;
    const columnSeries = series.slice(0, -1);
    const lineSeries = series[series.length - 1];
    const groupW = band * 0.55;
    const sCount = columnSeries.length;
    const barW = sCount > 0 ? groupW / (sCount + (sCount - 1) * 0.1) : 0;
    const xCenter = (i: number) => left + band * (i + 0.5);
    chartBody = (
      <g>
        {columnSeries.map((ser, j) => (
          <g key={j}>
            {ser.values.map((v, i) => {
              if (v === null) return null;
              const x = left + band * i + (band - groupW) / 2 + j * (barW * 1.1);
              const y = yScale(v, primaryScale.min, primaryScale.max);
              return <rect key={i} x={x} y={y} width={barW} height={height - bottom - y} fill={PALETTE[j % PALETTE.length]} />;
            })}
          </g>
        ))}
        {lineSeries && (
          <g>
            {(() => {
              const color = PALETTE[(series.length - 1) % PALETTE.length];
              const segments = contiguousSegments(lineSeries.values);
              return (
                <>
                  {segments.map((seg, idx) => (
                    <polyline
                      key={idx}
                      fill="none"
                      stroke={color}
                      strokeWidth="2.5"
                      points={seg
                        .map(i => `${xCenter(i)},${yScale(lineSeries.values[i] as number, secondaryScale.min, secondaryScale.max)}`)
                        .join(' ')}
                    />
                  ))}
                  {lineSeries.values.map((v, i) =>
                    v === null ? null : (
                      <circle key={i} cx={xCenter(i)} cy={yScale(v, secondaryScale.min, secondaryScale.max)} r="3" fill={color} />
                    ),
                  )}
                </>
              );
            })()}
          </g>
        )}
      </g>
    );
  }

  const legendItems =
    type === 'pie'
      ? categories.map((c, i) => ({ label: c, color: PALETTE[i % PALETTE.length] }))
      : series.map((s, i) => ({ label: s.name, color: PALETTE[i % PALETTE.length] }));
  const legend = legendItems.length > 1 || type === 'pie' ? renderLegend(legendItems, left, plotW, bottom, height) : null;

  return (
    <svg viewBox={`0 0 ${width} ${height}`} width="100%" height="100%" style={{ display: 'block' }}>
      {axes}
      {chartBody}
      {legend}
    </svg>
  );
}

function renderLegend(items: { label: string; color: string }[], left: number, plotW: number, bottom: number, height: number): ReactNode {
  const charW = 6;
  const swatch = 12;
  const gap = 8;
  const truncated = items.map(item => ({ ...item, text: truncateLabel(item.label, 16) }));
  const widths = truncated.map(item => swatch + gap + item.text.length * charW);

  const rows: { item: (typeof truncated)[number]; x: number; width: number }[][] = [];
  let current: { item: (typeof truncated)[number]; x: number; width: number }[] = [];
  let currentW = 0;
  for (let i = 0; i < truncated.length; i++) {
    const w = widths[i];
    if (current.length > 0 && currentW + gap + w > plotW) {
      rows.push(current);
      current = [{ item: truncated[i], x: 0, width: w }];
      currentW = w;
    } else {
      const x = current.length > 0 ? currentW + gap : 0;
      current.push({ item: truncated[i], x, width: w });
      currentW = x + w;
    }
  }
  if (current.length) rows.push(current);
  if (!rows.length) return null;

  const rowHeight = 14;
  const rowGap = 2;
  const totalH = rows.length * rowHeight + (rows.length - 1) * rowGap;
  const startY = height - bottom + (bottom - totalH) / 2;

  return (
    <g>
      {rows.map((row, ri) => {
        const rowW = row.reduce((sum, cell) => sum + (cell.x > 0 ? gap : 0) + cell.width, 0);
        const offset = left + (plotW - rowW) / 2;
        const y = startY + ri * (rowHeight + rowGap);
        return (
          <g key={ri}>
            {row.map((cell, ci) => (
              <g key={ci} transform={`translate(${offset + cell.x}, ${y})`}>
                <rect width={swatch} height={swatch} rx={2} fill={cell.item.color} />
                <text x={swatch + 4} y={swatch / 2} dominantBaseline="middle" fill="#374151" fontSize="10" fontFamily="sans-serif">
                  {cell.item.text}
                </text>
              </g>
            ))}
          </g>
        );
      })}
    </g>
  );
}

function niceAxis(min: number, max: number): { min: number; max: number; step: number; ticks: number[] } {
  let a = min;
  let b = max;
  if (min >= 0) a = 0;
  else if (max <= 0) b = 0;
  const range = b - a || 1;
  const rough = range / 4;
  const exp = Math.floor(Math.log10(rough));
  const frac = rough / 10 ** exp;
  let mult = 1;
  if (frac > 5) mult = 10;
  else if (frac > 2) mult = 5;
  else if (frac > 1) mult = 2;
  const step = mult * 10 ** exp;
  let minAxis = Math.floor(a / step) * step;
  let maxAxis = Math.ceil(b / step) * step;
  if (minAxis === maxAxis) maxAxis += step;
  const ticks: number[] = [];
  for (let v = minAxis; v <= maxAxis + 1e-9; v += step) ticks.push(Number(v.toFixed(10)));
  return { min: minAxis, max: maxAxis, step, ticks };
}

function contiguousSegments(values: (number | null)[]): number[][] {
  const segments: number[][] = [];
  let current: number[] = [];
  for (let i = 0; i < values.length; i++) {
    if (values[i] === null) {
      if (current.length) {
        segments.push(current);
        current = [];
      }
    } else {
      current.push(i);
    }
  }
  if (current.length) segments.push(current);
  return segments;
}

function truncateLabel(text: string, max = 10): string {
  if (text.length <= max) return text;
  return text.slice(0, max) + '…';
}

function abbrevLabel(text: string, abbrev: boolean): string {
  const base = abbrev ? text.slice(0, 3) : text;
  return truncateLabel(base, 10);
}
