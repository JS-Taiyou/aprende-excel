/**
 * Simulador de Excel dentro de un reto: barra de título, cinta de opciones
 * (Inicio, Datos, Fórmulas), barra de fórmulas, hoja y pestañas. Solo habla con la
 * sesión del reto; los términos de la interfaz siguen el idioma de Excel activo.
 */
import { useEffect, useMemo, useRef, useState, useSyncExternalStore, type ReactNode } from 'react';
import { AlignCenter, AlignLeft, AlignRight, ArrowDownAZ, ArrowUpZA, ArrowUpDown, Bold, ChartColumn, ClipboardPaste, Code2, Copy, CopyX, Eraser, FunctionSquare, Italic, ListFilter, PaintBucket, RotateCcw, Scissors, Sigma, Underline, Undo2, Redo2, Check, WandSparkles } from 'lucide-react';
import { Popover, PopoverTrigger, PopoverContent } from '@/components/ui/popover';
import { colToLetters, iterRange, parseRange, rangeAddress, rangesEqual, rangeWidth, type Pos, type RangeRef } from '../../engine/model/refs';
import { currentRegion } from '../../engine/model/api';
import { getCell } from '../../engine/model/sheet';
import { copyCells } from '../../engine/model/ops';
import { hasActiveFilter, visibleRows } from '../../engine/model/filter';
import type { CellFormat, CellValue, NumberFormatId, Sheet } from '../../engine/model/types';
import { validateFormula } from '../../engine/evaluator/parser';
import { resolveFunction } from '../../engine/evaluator/functions';
import { localizeInline } from '../../engine/profile';
import { cn } from '@/lib/utils';
import { useProfile } from '../../lib/use-data';
import { useExcelT } from '../../lib/use-t';
import { Dialog, DialogContent, DialogDescription, DialogHeader, DialogTitle } from '@/components/ui/dialog';
import { Grid, posToAddress, type EditorState, type Move } from './grid';
import { FunctionDialog } from './function-dialog';
import { SortDialog } from './sort-dialog';
import { ChartDialog } from './chart-dialog';
import { FilterDialog } from './filter-dialog';
import { RemoveDuplicatesDialog } from './remove-duplicates-dialog';
import { FormulaExplainer } from '../explain/formula-explainer';
import { ColorizedInput } from './colorized-input';
import { findFormulaRefs } from './ref-highlights';
import type { ExerciseSession } from '../../engine/retos/session';

export interface WorkbookProps {
  session: ExerciseSession;
  /** Editor VBA, si el reto tiene macro. Se muestra como panel inferior. */
  vbaPanel?: ReactNode;
  vbaOpen: boolean;
  onToggleVba: () => void;
  onReset: () => void;
}

type RibbonTab = 'inicio' | 'insertar' | 'datos' | 'formulas';

/** Paleta de relleno y de fuente, como la de Excel. */
const PALETTE = ['#ffffff', '#ffff00', '#92d050', '#00b0f0', '#0070c0', '#7030a0', '#ffc000', '#ff0000', '#bfbfbf', '#000000'];
const FONT_COLORS = ['#000000', '#7f7f7f', '#0070c0', '#00b050', '#ff0000', '#ffc000', '#7030a0', '#ffffff'];

const NUMBER_FORMATS: Array<{ id: NumberFormatId; es: string }> = [
  { id: 'general', es: 'General' },
  { id: 'integer', es: 'Número' },
  { id: 'decimal', es: 'Decimal' },
  { id: 'currency', es: 'Moneda' },
  { id: 'percent', es: 'Porcentaje' },
  { id: 'date', es: 'Fecha' },
];

const MOVES: Record<Move, { row: number; col: number }> = {
  up: { row: -1, col: 0 },
  down: { row: 1, col: 0 },
  left: { row: 0, col: -1 },
  right: { row: 0, col: 1 },
  none: { row: 0, col: 0 },
};

/** ¿La primera fila del rango parece encabezado (todo texto) y debajo hay datos? */
export function looksLikeHeaders(sheet: Sheet, range: RangeRef): boolean {
  if (range.r2 <= range.r1) return false;
  let textHeaders = 0;
  let typed = 0;
  for (let col = range.c1; col <= range.c2; col++) {
    const top = getCell(sheet, range.r1, col)?.value;
    const below = getCell(sheet, range.r1 + 1, col)?.value;
    if (typeof top === 'string' && top.trim()) textHeaders++;
    if (typeof below === 'number' || typeof below === 'boolean') typed++;
  }
  return textHeaders === rangeWidth(range) && (typed > 0 || rangeWidth(range) > 1);
}

function fmt(value: CellValue): string {
  return typeof value === 'number' ? (Number.isInteger(value) ? String(value) : value.toFixed(2)) : '';
}

export function Workbook({ session, vbaPanel, vbaOpen, onToggleVba, onReset }: WorkbookProps) {
  const version = useSyncExternalStore(session.subscribe, session.getVersion, session.getVersion);
  void version;
  const t = useExcelT();
  const profile = useProfile();
  const sheet = session.sheet;
  const { selection, anchor } = session;

  const [tab, setTab] = useState<RibbonTab>('inicio');
  const [editing, setEditing] = useState<EditorState | null>(null);
  const [formulaError, setFormulaError] = useState<string | null>(null);
  const [sortOpen, setSortOpen] = useState(false);
  const [fxOpen, setFxOpen] = useState(false);
  const [fxCurrent, setFxCurrent] = useState<string | undefined>(undefined);
  const [explainOpen, setExplainOpen] = useState(false);
  const [chartOpen, setChartOpen] = useState(false);
  const [filterColumn, setFilterColumn] = useState<number | null>(null);
  const [duplicatesOpen, setDuplicatesOpen] = useState(false);
  const [nameBox, setNameBox] = useState('');
  const clipboard = useRef<{ sheet: number; range: RangeRef; cut: boolean } | null>(null);

  const activeAddress = posToAddress(anchor);
  const activeCell = getCell(sheet, anchor.row, anchor.col);
  const selectionText = rangeAddress(selection);
  const singleCell = selection.r1 === selection.r2 && selection.c1 === selection.c2;
  /** Rango con el que trabajan Ordenar y Autosuma: la tabla detectada si hay una sola celda activa. */
  const table: RangeRef = singleCell ? currentRegion(sheet, anchor.row, anchor.col) : selection;

  useEffect(() => setNameBox(selectionText), [selectionText]);
  // Al cambiar de hoja se abandona cualquier edición.
  useEffect(() => setEditing(null), [sheet.name]);

  const editingHere = !!editing;
  const formulaText = editing?.draft ?? (activeCell?.input ?? '');

  /** Lleva la celda activa a la posición indicada respecto de una celda de origen. */
  const moveActive = (move: Move, from: Pos = anchor) => {
    const next = { row: Math.min(sheet.rowCount, Math.max(1, from.row + MOVES[move].row)), col: Math.min(sheet.colCount, Math.max(1, from.col + MOVES[move].col)) };
    session.select({ r1: next.row, r2: next.row, c1: next.col, c2: next.col }, next);
  };

  /** Confirma la edición en curso. Devuelve false (y explica por qué) si la fórmula no es válida. */
  const commit = (move: Move): boolean => {
    if (!editing) return false;
    if (editing.draft.startsWith('=')) {
      const problem = validateFormula(editing.draft);
      if (problem) {
        setFormulaError(problem);
        return false;
      }
    }
    const { address, draft } = editing;
    setFormulaError(null);
    setEditing(null);
    const from = parseRange(address, sheet.rowCount);
    if (draft !== (getCell(session.sheet, from?.r1 ?? 1, from?.c1 ?? 1)?.input ?? '')) session.write(address, draft);
    if (from) moveActive(move, { row: from.r1, col: from.c1 });
    return true;
  };

  const cancel = () => {
    setEditing(null);
    setFormulaError(null);
  };

  const startBarEdit = () => {
    if (editing) return;
    const draft = activeCell?.input ?? '';
    setEditing({ address: activeAddress, draft, caret: draft.length, bar: true });
  };

  const onKeyCommand = (command: 'undo' | 'redo' | 'copy' | 'cut' | 'paste') => {
    if (command === 'undo') return void session.undo();
    if (command === 'redo') return void session.redo();
    if (command === 'copy' || command === 'cut') {
      clipboard.current = { sheet: session.book.active, range: { ...selection }, cut: command === 'cut' };
      return;
    }
    const clip = clipboard.current;
    if (!clip) return;
    session.commit(book => copyCells(book, { sheet: clip.sheet, range: clip.range }, { sheet: book.active, address: activeAddress }, clip.cut));
    clipboard.current = null;
  };

  const applyFormat = (patch: Partial<CellFormat>) => session.format(selection, patch);

  const quickSort = (direction: 'asc' | 'desc') => {
    try {
      session.sort(table, { headers: looksLikeHeaders(sheet, table), orientation: 'topToBottom', levels: [{ column: colToLetters(anchor.col), direction }] });
    } catch {
      /* columna fuera del rango: no hay nada que ordenar */
    }
  };

  /** Autosuma: suma los números contiguos encima de la celda activa (o a su izquierda). */
  const autoSum = () => {
    const def = resolveFunction('SUM');
    if (!def) return;
    let from = { row: anchor.row - 1, col: anchor.col };
    while (from.row > 1 && typeof getCell(sheet, from.row, from.col)?.value !== 'number') from = { row: from.row - 1, col: from.col };
    let to = from;
    if (typeof getCell(sheet, to.row, to.col)?.value !== 'number') {
      from = { row: anchor.row, col: anchor.col - 1 };
      while (from.col > 1 && typeof getCell(sheet, from.row, from.col)?.value !== 'number') from = { row: from.row, col: from.col - 1 };
      to = from;
      while (typeof getCell(sheet, to.row, to.col - 1)?.value === 'number') to = { row: to.row, col: to.col - 1 };
    } else {
      while (typeof getCell(sheet, to.row - 1, to.col)?.value === 'number') to = { row: to.row - 1, col: to.col };
    }
    const rangeText = from.row === to.row && from.col === to.col ? posToAddress(from) : `${posToAddress(from)}:${posToAddress(to)}`;
    session.write(activeAddress, `=${profile.functionName(def)}(${rangeText})`);
  };

  const stats = useMemo(() => {
    let sum = 0;
    let numbers = 0;
    let count = 0;
    for (const pos of iterRange(selection)) {
      const v = getCell(sheet, pos.row, pos.col)?.value;
      if (typeof v === 'number') {
        sum += v;
        numbers++;
      }
      if (v !== null && v !== undefined && typeof v !== 'object') count++;
    }
    return { sum, numbers, count };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [sheet, selection, version]);

  const boldOn = !!activeCell?.format.bold;
  const italicOn = !!activeCell?.format.italic;
  const underlineOn = !!activeCell?.format.underline;
  const numberFormat = activeCell?.format.number ?? 'general';
  const canUndo = session.canUndo;
  const canRedo = session.canRedo;
  const hasVba = !!session.exercise.vba;

  const ribbonButton = (options: { icon: ReactNode; label?: string; onClick: () => void; on?: boolean; disabled?: boolean; title: string; wide?: boolean }) => (
    <button
      type="button"
      title={options.title}
      aria-label={options.title}
      aria-pressed={options.on}
      disabled={options.disabled}
      onClick={options.onClick}
      className={cn(
        'flex h-[58px] min-w-[30px] flex-col items-center justify-center gap-1 rounded-md px-1.5 text-[11px] text-foreground/90 transition-colors hover:bg-[#e5f1ea] disabled:cursor-not-allowed disabled:opacity-40',
        options.on && 'bg-[#c9e5d4] text-[#0b5a2e]',
        options.wide && 'min-w-[52px]',
      )}
    >
      {options.icon}
      {options.label && <span className="leading-none">{options.label}</span>}
    </button>
  );

  const group = (label: string, children: ReactNode) => (
    <div className="flex h-full flex-col justify-between border-r border-border/70 px-1.5 last:border-r-0">
      <div className="flex flex-1 items-center gap-0.5">{children}</div>
      <span className="pb-0.5 text-center text-[10px] leading-none text-muted-foreground">{label}</span>
    </div>
  );

  const icon = 'h-4 w-4';
  const tabs: Array<{ id: RibbonTab; label: string }> = [
    { id: 'inicio', label: t('Inicio') },
    { id: 'insertar', label: t('Insertar') },
    { id: 'datos', label: t('Datos') },
    { id: 'formulas', label: t('Fórmulas') },
  ];
  const filterOn = !!sheet.autoFilter && rangesEqual(sheet.autoFilter.range, table);
  const filteredRows = sheet.autoFilter && hasActiveFilter(sheet) ? visibleRows(sheet).length : null;

  return (
    <div className="xl-workbook flex h-full min-h-0 flex-col overflow-hidden rounded-lg border bg-white text-[13px] text-foreground shadow-sm">
      {/* Barra de título */}
      <div className="flex h-9 shrink-0 items-center gap-1 bg-[#107c41] px-2 text-white">
        <span className="truncate text-xs font-semibold">{t('Libro1')}</span>
        <span className="ml-1 hidden rounded bg-white/15 px-1.5 py-0.5 text-[10px] font-medium tracking-wide uppercase sm:inline">{t('Simulador')}</span>
        <span className="flex-1" />
        <TitleButton title={t('Deshacer')} disabled={!canUndo} onClick={() => session.undo()}>
          <Undo2 className="h-4 w-4" />
        </TitleButton>
        <TitleButton title={t('Rehacer')} disabled={!canRedo} onClick={() => session.redo()}>
          <Redo2 className="h-4 w-4" />
        </TitleButton>
        {hasVba && (
          <TitleButton title={t('Editor de VBA')} active={vbaOpen} onClick={onToggleVba}>
            <Code2 className="h-4 w-4" />
          </TitleButton>
        )}
        <TitleButton title={t('Reiniciar hoja')} onClick={onReset}>
          <RotateCcw className="h-4 w-4" />
        </TitleButton>
      </div>

      {/* Pestañas de la cinta */}
      <div className="flex h-8 shrink-0 items-end gap-0.5 border-b bg-[#f7f8f7] px-2" role="tablist">
        {tabs.map(item => (
          <button
            key={item.id}
            type="button"
            role="tab"
            aria-selected={tab === item.id}
            onClick={() => setTab(item.id)}
            className={cn('rounded-t-md px-3 py-1 text-xs transition-colors', tab === item.id ? 'bg-white font-semibold text-[#0b5a2e] ring-1 ring-border ring-b-0' : 'text-foreground/80 hover:bg-white/70')}
          >
            {item.label}
          </button>
        ))}
      </div>

      {/* Cinta de opciones */}
      <div className="flex h-[68px] shrink-0 items-stretch overflow-x-auto border-b bg-white px-1">
        {tab === 'inicio' && (
          <>
            {group(t('Portapapeles'), (
              <>
                {ribbonButton({ icon: <Copy className={icon} />, label: t('Copiar'), title: `${t('Copiar')} (Ctrl+C)`, onClick: () => onKeyCommand('copy') })}
                {ribbonButton({ icon: <Scissors className={icon} />, label: t('Cortar'), title: `${t('Cortar')} (Ctrl+X)`, onClick: () => onKeyCommand('cut') })}
                {ribbonButton({ icon: <ClipboardPaste className={icon} />, label: t('Pegar'), title: `${t('Pegar')} (Ctrl+V)`, onClick: () => onKeyCommand('paste') })}
              </>
            ))}
            {group(t('Fuente'), (
              <>
                {ribbonButton({ icon: <Bold className={icon} />, label: undefined, title: `${t('Negrita')} (Ctrl+B)`, on: boldOn, onClick: () => applyFormat({ bold: !boldOn }) })}
                {ribbonButton({ icon: <Italic className={icon} />, title: t('Cursiva'), on: italicOn, onClick: () => applyFormat({ italic: !italicOn }) })}
                {ribbonButton({ icon: <Underline className={icon} />, title: `${t('Subrayado')} (Ctrl+U)`, on: underlineOn, onClick: () => applyFormat({ underline: !underlineOn }) })}
                <ColorPicker
                  title={t('Color de relleno')}
                  icon={<PaintBucket className={icon} />}
                  swatch={activeCell?.format.fill}
                  colors={PALETTE}
                  onPick={color => applyFormat(color === '#ffffff' ? { fill: undefined } : { fill: color })}
                />
                <ColorPicker title="Color de fuente" icon={<span className="font-bold">A</span>} swatch={activeCell?.format.color} colors={FONT_COLORS} onPick={color => applyFormat({ color })} />
              </>
            ))}
            {group(t('Alineación'), (
              <>
                {ribbonButton({ icon: <AlignLeft className={icon} />, title: t('Alinear a la izquierda'), on: activeCell?.format.align === 'left', onClick: () => applyFormat({ align: 'left' }) })}
                {ribbonButton({ icon: <AlignCenter className={icon} />, title: t('Centrar'), on: activeCell?.format.align === 'center', onClick: () => applyFormat({ align: 'center' }) })}
                {ribbonButton({ icon: <AlignRight className={icon} />, title: t('Alinear a la derecha'), on: activeCell?.format.align === 'right', onClick: () => applyFormat({ align: 'right' }) })}
              </>
            ))}
            {group(t('Número'), (
              <select
                aria-label={t('Formato de número')}
                value={numberFormat}
                onChange={event => applyFormat({ number: event.target.value as NumberFormatId })}
                className="h-7 self-center rounded-md border border-input bg-white px-1.5 text-xs"
              >
                {NUMBER_FORMATS.map(item => (
                  <option key={item.id} value={item.id}>
                    {item.id === 'general' ? item.es : t(item.es)}
                  </option>
                ))}
              </select>
            ))}
            {group(t('Celdas'), (
              <>
                {ribbonButton({ icon: <Eraser className={icon} />, label: t('Borrar contenido'), title: t('Borrar contenido'), onClick: () => session.clear(selection, 'contents') })}
                {ribbonButton({ icon: <Eraser className={`${icon} opacity-60`} />, label: t('Borrar formatos'), title: t('Borrar formatos'), onClick: () => session.clear(selection, 'formats') })}
              </>
            ))}
          </>
        )}
        {tab === 'insertar' && (
          <>
            {group(t('Gráficos'), (
              <>
                {ribbonButton({ icon: <ChartColumn className={icon} />, label: t('Insertar gráfico'), title: `${t('Insertar')} → ${t('Insertar gráfico')}…`, wide: true, onClick: () => setChartOpen(true) })}
              </>
            ))}
            <p className="self-center px-3 text-xs text-muted-foreground">
              {t('Rango de datos')}: {rangeAddress(table)} · {singleCell ? t('tabla detectada') : t('Rango de celdas')}
            </p>
          </>
        )}
        {tab === 'datos' && (
          <>
            {group(t('Ordenar'), (
              <>
                {ribbonButton({ icon: <ArrowUpDown className={icon} />, label: t('Ordenar'), title: `${t('Datos')} → ${t('Ordenar')}…`, wide: true, onClick: () => setSortOpen(true) })}
                {ribbonButton({ icon: <ArrowDownAZ className={icon} />, label: t('Ordenar de A a Z'), title: t('Ordenar de A a Z'), wide: true, onClick: () => quickSort('asc') })}
                {ribbonButton({ icon: <ArrowUpZA className={icon} />, label: t('Ordenar de Z a A'), title: t('Ordenar de Z a A'), wide: true, onClick: () => quickSort('desc') })}
              </>
            ))}
            {group(t('Ordenar y filtrar'), (
              <>
                {ribbonButton({ icon: <ListFilter className={icon} />, label: t('Filtro'), title: `${t('Datos')} → ${t('Filtro')}`, wide: true, on: filterOn, onClick: () => session.toggleFilter(table) })}
                {ribbonButton({ icon: <CopyX className={icon} />, label: t('Quitar duplicados'), title: `${t('Datos')} → ${t('Quitar duplicados')}…`, wide: true, onClick: () => setDuplicatesOpen(true) })}
              </>
            ))}
            <p className="self-center px-3 text-xs text-muted-foreground">
              {t('Ordenar por')} {rangeAddress(table)} · {singleCell ? t('tabla detectada') : t('Rango de celdas')}
            </p>
          </>
        )}
        {tab === 'formulas' && (
          <>
            {group(t('Biblioteca de funciones'), (
              <>
                {ribbonButton({ icon: <Sigma className={icon} />, label: t('Autosuma'), title: t('Autosuma'), onClick: autoSum })}
                {ribbonButton({
                  icon: <FunctionSquare className={icon} />,
                  label: t('Insertar función'),
                  title: `${t('Insertar función')} (Mayús+F3)`,
                  wide: true,
                  onClick: () => {
                    setFxCurrent(formulaText);
                    setFxOpen(true);
                  },
                })}
              </>
            ))}
            <p className="self-center px-3 text-xs text-muted-foreground">
              {profile.lang === 'es' ? 'Fórmulas en español' : 'Formulas in English'} · {profile.functionName(resolveFunction('SUM')!)}(A1;A2) → «{profile.separator}»
            </p>
          </>
        )}
      </div>

      {/* Barra de fórmulas */}
      <div className="xl-bar flex h-8 shrink-0 items-center gap-1 border-b bg-white px-1.5">
        <input
          aria-label={t('Cuadro de nombre')}
          value={nameBox}
          spellCheck={false}
          onChange={event => setNameBox(event.target.value)}
          onKeyDown={event => {
            if (event.key === 'Enter') {
              session.selectAddress(nameBox);
              (event.target as HTMLInputElement).blur();
            } else if (event.key === 'Escape') setNameBox(selectionText);
          }}
          className="h-6 w-24 rounded border border-input px-1.5 font-mono text-xs focus:border-[#107c41] focus:outline-none"
        />
        <button
          type="button"
          title={t('Insertar función')}
          aria-label={t('Insertar función')}
          className="flex h-6 w-7 items-center justify-center rounded italic font-semibold text-[#0b5a2e] hover:bg-[#e5f1ea]"
          onClick={() => {
            setFxCurrent(formulaText);
            setFxOpen(true);
          }}
        >
          fx
        </button>
        <button
          type="button"
          title="Explicar esta fórmula"
          aria-label="Explicar esta fórmula"
          className="flex h-6 w-7 items-center justify-center rounded text-[#0b5a2e] hover:bg-[#e5f1ea]"
          onClick={() => setExplainOpen(true)}
        >
          <WandSparkles className="h-4 w-4" />
        </button>
        <div className="relative min-w-0 flex-1">
          <ColorizedInput
            className="h-6 w-full rounded border border-transparent px-1.5 font-mono text-xs focus:border-[#107c41] focus:outline-none"
            inputClassName="xl-formula-input"
            aria-label={t('Barra de fórmulas')}
            value={formulaText}
            spellCheck={false}
            autoComplete="off"
            readOnly={!editingHere}
            placeholder={editingHere ? '' : undefined}
            onFocus={startBarEdit}
            onChange={event => {
              if (!editing) return;
              setEditing({ ...editing, draft: event.target.value, caret: event.target.selectionStart ?? 0, bar: true });
            }}
            onKeyDown={event => {
              if (!editingHere) return;
              if (event.key === 'Enter') {
                event.preventDefault();
                if (!commit(event.altKey ? 'none' : 'down')) return;
                (event.target as HTMLInputElement).blur();
              } else if (event.key === 'Escape') {
                cancel();
              }
            }}
            onBlur={event => {
              const next = event.relatedTarget;
              if (editing && !(next instanceof HTMLElement && next.closest('.xl-scroll'))) commit('none');
            }}
            refs={editing ? findFormulaRefs(editing.draft, sheet.name, sheet.rowCount) : []}
            colorize={!!editing}
            backdropLineHeight={22}
          />
          {formulaError && editingHere && (
            <div className="absolute top-full right-0 left-0 z-30 mt-0.5 rounded-md border border-red-200 bg-red-50 px-2 py-1.5 text-xs text-red-800 shadow-md" role="alert">
              <strong>Hay un problema con esta fórmula:</strong> {formulaError}
              <button type="button" className="ml-2 font-semibold underline" onClick={cancel}>
                {t('Cancelar')}
              </button>
            </div>
          )}
        </div>
      </div>

      {/* Hoja */}
      <Grid
        session={session}
        editing={editing}
        setEditing={setEditing}
        commit={commit}
        cancel={cancel}
        onKeyCommand={onKeyCommand}
        onFilterClick={col => {
          setTab('datos');
          setFilterColumn(col);
        }}
      />

      {vbaOpen && vbaPanel && <div className="flex h-[42%] min-h-[200px] shrink-0 flex-col border-t bg-[#1e1e1e] text-gray-100">{vbaPanel}</div>}

      {/* Pestañas de hojas y barra de estado */}
      <div className="flex h-7 shrink-0 items-stretch border-t bg-[#f3f4f6] text-xs">
        {session.book.sheets.map((item, index) => (
          <button
            key={item.name}
            type="button"
            aria-current={index === session.book.active}
            onClick={() => session.setActiveSheet(index)}
            className={cn('border-r border-border/70 px-3 leading-7', index === session.book.active ? 'bg-white font-semibold text-[#0b5a2e]' : 'text-foreground/75 hover:bg-white/60')}
          >
            {t(item.name)}
          </button>
        ))}
      </div>
      <div className="flex h-6 shrink-0 items-center gap-4 border-t bg-[#107c41] px-2 text-[11px] text-white">
        <span className="font-medium">{editing ? t('Editar') : t('Listo')}</span>
        {session.warnings.length > 0 && <span className="text-yellow-200">{session.warnings[0]}</span>}
        <span className="flex-1" />
        {filteredRows !== null && sheet.autoFilter && (
          <span className="font-medium text-[#dbeafe]">
            {filteredRows} {t('de')} {sheet.autoFilter.range.r2 - sheet.autoFilter.range.r1} {t('registros encontrados')}
          </span>
        )}
        {stats.numbers > 0 && selectionText !== activeAddress && (
          <span>
            {t('Suma')}: {fmt(stats.sum)} &nbsp; {t('Promedio')}: {fmt(stats.sum / stats.numbers)} &nbsp; {t('Cuenta')}: {stats.count}
          </span>
        )}
        <span className="hidden sm:inline">
          {t('Hoja')} {session.book.active + 1} {t('de')} {session.book.sheets.length}
        </span>
      </div>

      <SortDialog open={sortOpen} onOpenChange={setSortOpen} session={session} range={table} />
      <ChartDialog open={chartOpen} onOpenChange={setChartOpen} session={session} range={table} />
      <FilterDialog open={filterColumn !== null} onOpenChange={open => !open && setFilterColumn(null)} session={session} column={filterColumn} />
      <RemoveDuplicatesDialog open={duplicatesOpen} onOpenChange={setDuplicatesOpen} session={session} range={table} />
      <FunctionDialog
        open={fxOpen}
        onOpenChange={open => {
          setFxOpen(open);
          if (!open) setFxCurrent(undefined);
        }}
        current={fxCurrent}
        onInsert={formula => {
          const target = editing?.address ?? activeAddress;
          cancel();
          session.write(target, formula);
        }}
      />
      <Dialog open={explainOpen} onOpenChange={setExplainOpen}>
        <DialogContent className="max-h-[90vh] overflow-y-auto sm:max-w-3xl">
          <DialogHeader>
            <DialogTitle>Explicar esta fórmula</DialogTitle>
            <DialogDescription>Cámbiala aquí para probar variantes: los valores de cada paso salen de la hoja del reto.</DialogDescription>
          </DialogHeader>
          {/* Se monta al abrir para que arranque con la fórmula que haya en la celda en ese momento. */}
          {explainOpen && (
            <FormulaExplainer
              session={session}
              at={anchor}
              initial={formulaText}
              placeholder={localizeInline('=SUMA(A2)/7', profile, resolveFunction)}
              insertLabel={`Insertar en ${activeAddress}`}
              onInsert={formula => {
                session.write(activeAddress, formula);
                setExplainOpen(false);
              }}
            />
          )}
        </DialogContent>
      </Dialog>
    </div>
  );
}

function TitleButton({ title, active, disabled, onClick, children }: { title: string; active?: boolean; disabled?: boolean; onClick: () => void; children: ReactNode }) {
  return (
    <button
      type="button"
      title={title}
      aria-label={title}
      aria-pressed={active}
      disabled={disabled}
      onClick={onClick}
      className={cn('flex h-6 w-7 items-center justify-center rounded disabled:opacity-40', active ? 'bg-white/30' : 'hover:bg-white/15')}
    >
      {children}
    </button>
  );
}

function ColorPicker({ title, icon, swatch, colors, onPick }: { title: string; icon: ReactNode; swatch?: string; colors: string[]; onPick: (color: string) => void }) {
  const [open, setOpen] = useState(false);
  return (
    <Popover open={open} onOpenChange={setOpen}>
      <PopoverTrigger asChild>
        <button type="button" title={title} aria-label={title} aria-expanded={open} className="flex h-[58px] min-w-[30px] flex-col items-center justify-center gap-1 rounded-md px-1.5 hover:bg-[#e5f1ea]">
          {icon}
          <span className={cn('block h-1.5 w-5 rounded-sm border border-black/20', !swatch && 'bg-white')} style={swatch ? { background: swatch } : undefined} />
        </button>
      </PopoverTrigger>
      <PopoverContent className="w-auto grid grid-cols-5 gap-1 p-2" align="start" role="menu" aria-label={title}>
        {colors.map(color => (
          <button
            key={color}
            type="button"
            role="menuitem"
            aria-label={color}
            title={color}
            onClick={() => {
              onPick(color);
              setOpen(false);
            }}
            className="relative flex h-6 w-6 items-center justify-center rounded border border-black/15 hover:scale-110"
            style={{ background: color }}
          >
            {swatch?.toLowerCase() === color && <Check className="h-4 w-4 text-white drop-shadow-[0_0_1px_black]" />}
          </button>
        ))}
      </PopoverContent>
    </Popover>
  );
}
