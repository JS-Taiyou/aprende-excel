/**
 * Cuadrícula de la hoja: selección, edición, controlador de relleno, teclado y
 * autocompletado de funciones. No conoce el API: solo habla con la sesión del reto.
 */
import { useEffect, useMemo, useRef, useState, type Dispatch, type ReactNode, type SetStateAction } from 'react';
import { ChevronDown } from 'lucide-react';
import { colToLetters, inRange, rangeAddress, union, type Pos, type RangeRef } from '../../engine/model/refs';
import { cellDisplay, getCell } from '../../engine/model/sheet';
import { columnHasFilter, hiddenRows } from '../../engine/model/filter';
import { functionCatalog, resolveFunction, type FnDef } from '../../engine/evaluator/functions';
import { getProfile, translateFormula } from '../../engine/profile';
import { currentRegion } from '../../engine/model/api';
import type { Sheet } from '../../engine/model/types';
import type { ExerciseSession } from '../../engine/retos/session';
import { useExcelT } from '../../lib/use-t';
import { ChartLayer } from './chart-view';
import { ColorizedInput } from './colorized-input';
import { findFormulaRefs } from './ref-highlights';
import { applyPointReference, type PointInsertion } from './point-edit';

export interface EditorState {
  address: string;
  draft: string;
  caret: number;
  /** true si se edita desde la barra de fórmulas (la celda no roba el foco). */
  bar?: boolean;
}

export type Move = 'up' | 'down' | 'left' | 'right' | 'none';

export const ROW_HEIGHT = 22;
const HEADER = 24;
const ROW_HEAD = 44;

/** Geometría de la cuadrícula: posición x de cada columna, posición y de cada fila (sin contar las ocultas) y tamaño total. */
export interface GridMetrics {
  colX: number[];
  rowY: (row: number) => number;
  totalWidth: number;
  totalHeight: number;
  hidden: Set<number>;
}

export function columnWidth(sheet: Sheet, col: number): number {
  return Math.round((sheet.widths.get(col) ?? 12) * 7 + 10);
}

export function gridMetrics(sheet: Sheet, hidden: Set<number>): GridMetrics {
  const xs: number[] = [];
  let x = ROW_HEAD;
  for (let c = 1; c <= sheet.colCount; c++) {
    xs[c] = x;
    x += columnWidth(sheet, c);
  }
  xs[sheet.colCount + 1] = x;
  // Filas ocultas por el autofiltro: no ocupan alto.
  const offset: number[] = [];
  let skipped = 0;
  for (let r = 1; r <= sheet.rowCount + 1; r++) {
    offset[r] = skipped;
    if (hidden.has(r)) skipped++;
  }
  return {
    colX: xs,
    rowY: (r: number) => HEADER + ((r - 1) - (offset[r] ?? 0)) * ROW_HEIGHT,
    totalWidth: x,
    totalHeight: HEADER + (sheet.rowCount - skipped) * ROW_HEIGHT,
    hidden,
  };
}

export function posToAddress(pos: Pos): string {
  return colToLetters(pos.col) + pos.row;
}

/** Función cuyo argumento se está escribiendo (para mostrar su firma). */
export function functionAtCaret(text: string, caret: number): { def: FnDef; arg: number } | null {
  let depth = 0;
  let separators = 0;
  for (let i = caret - 1; i >= 0; i--) {
    const ch = text[i];
    if (ch === '"') {
      let j = i - 1;
      while (j >= 0 && text[j] !== '"') j--;
      i = j;
    } else if (ch === ')') depth++;
    else if (ch === '(') {
      if (depth === 0) {
        let j = i - 1;
        while (j >= 0 && /[\p{L}.0-9_]/u.test(text[j])) j--;
        const def = resolveFunction(text.slice(j + 1, i));
        return def ? { def, arg: separators + 1 } : null;
      }
      depth--;
    } else if ((ch === ';' || ch === ',') && depth === 0) separators++;
  }
  return null;
}

/** Palabra que se está escribiendo justo antes del cursor (para autocompletar). */
export function tokenBeforeCaret(text: string, caret: number): { token: string; start: number } | null {
  const m = /([\p{L}.]+)$/u.exec(text.slice(0, caret));
  return m ? { token: m[1], start: caret - m[1].length } : null;
}

/** Funciones cuyo nombre (en cualquier idioma) empieza por el texto escrito; primero las del idioma activo. */
export function suggestionsFor(token: string): FnDef[] {
  const text = token.toUpperCase().replace(/\.$/, '');
  if (!text) return [];
  const profile = getProfile();
  return functionCatalog()
    .filter(def => [...def.es, ...def.en].some(name => name.toUpperCase().startsWith(text)))
    .sort((a, b) => Number(profile.functionName(b).toUpperCase().startsWith(text)) - Number(profile.functionName(a).toUpperCase().startsWith(text)))
    .slice(0, 7);
}

/** Firma con el argumento actual resaltado. */
export function FunctionHint({ def, arg }: { def: FnDef; arg: number }): ReactNode {
  const profile = getProfile();
  const name = profile.functionName(def);
  // La firma se muestra en el idioma del perfil (nombres de función y separador).
  const sig = translateFormula(def.sig, profile, resolveFunction);
  const body = sig.slice(sig.indexOf('('));
  const parts = body
    .slice(1, -1)
    .split(profile.separator)
    .map(part => part.trim());
  return (
    <span className="font-mono text-xs">
      <span className="font-semibold text-[#107c41]">{name}</span>
      {'('}
      {parts.map((part, index) => (
        <span key={part}>
          {index > 0 && <span className="text-muted-foreground">{profile.separator} </span>}
          <span className={index + 1 === arg ? 'rounded bg-[#c9e5d4] px-0.5 font-semibold text-[#0b5a2e]' : 'text-muted-foreground'}>{part}</span>
        </span>
      ))}
      {')'}
    </span>
  );
}

/** Lista de funciones sugeridas mientras se escribe. */
export function FunctionSuggestions({ items, active, onPick }: { items: FnDef[]; active: number; onPick: (def: FnDef) => void }): ReactNode {
  const profile = getProfile();
  if (!items.length) return null;
  return (
    <div className="xl-suggestions" onMouseDown={event => event.preventDefault()}>
      {items.map((def, index) => {
        const primary = profile.functionName(def);
        const other = def.es[0] === def.en[0] ? '' : profile.lang === 'es' ? def.en[0] : def.es[0];
        return (
          <div key={def.id} className={`flex items-baseline gap-2 px-2 py-1 text-xs ${index === active ? 'bg-[#c9e5d4]' : ''}`} onClick={() => onPick(def)}>
            <span className="font-mono font-semibold">{primary}</span>
            {other && <span className="text-muted-foreground">{other}</span>}
            <span className="truncate text-muted-foreground">{def.help}</span>
          </div>
        );
      })}
    </div>
  );
}

export interface GridProps {
  session: ExerciseSession;
  editing: EditorState | null;
  setEditing: Dispatch<SetStateAction<EditorState | null>>;
  /** Confirma la edición y mueve la celda activa. Devuelve false si la fórmula no era válida. */
  commit: (move: Move) => boolean;
  cancel: () => void;
  onKeyCommand: (command: 'undo' | 'redo' | 'copy' | 'cut' | 'paste') => void;
  /** Abre el filtro de una columna (flecha junto al encabezado de la tabla con autofiltro). */
  onFilterClick?: (col: number) => void;
}

interface DragState {
  start: Pos;
  moved: boolean;
  previous: { anchor: Pos; selection: RangeRef };
}

export function Grid({ session, editing, setEditing, commit, cancel, onKeyCommand, onFilterClick }: GridProps) {
  const sheet = session.sheet;
  const scrollRef = useRef<HTMLDivElement>(null);
  const dragRef = useRef<DragState | null>(null);
  const fillRef = useRef(false);
  const [fillTarget, setFillTarget] = useState<Pos | null>(null);
  const [suggestions, setSuggestions] = useState<FnDef[]>([]);
  const [activeSuggestion, setActiveSuggestion] = useState(0);
  /** Arrastre en modo punto: mientras se edita, arrastrar sobre celdas inserta un rango (B2:B9) en lugar de una celda. */
  const pointRef = useRef<{ start: Pos; last: PointInsertion } | null>(null);
  /** Última referencia insertada en modo punto: persiste tras mouseup para poder reemplazarla en la siguiente selección. */
  const lastPointRef = useRef<PointInsertion | null>(null);

  // Las filas ocultas se derivan del autofiltro en cada repintado (barato: ≤ 200 filas).
  const { colX, rowY, totalWidth, totalHeight, hidden } = gridMetrics(sheet, hiddenRows(sheet));
  const autoFilter = sheet.autoFilter;
  // Referencias de la fórmula en edición: se pintan de color en la cuadrícula y en el editor.
  const refs = useMemo(() => (editing ? findFormulaRefs(editing.draft, sheet.name, sheet.rowCount) : []), [editing?.draft, sheet.name, sheet.rowCount, !!editing]);

  const { selection, anchor } = session;
  const selectionBox = fillTarget ? union(selection, cellBox(fillTarget)) : selection;
  const t = useExcelT();
  // Los gráficos pueden sobresalir a la derecha o abajo de la cuadrícula: el contenedor crece para que se puedan ver.
  const chartsRight = sheet.charts.reduce((max, c) => Math.max(max, colX[c.anchor.col] + c.width), 0);
  const chartsBottom = sheet.charts.reduce((max, c) => Math.max(max, rowY(c.anchor.row) + c.height), 0);
  const containerWidth = Math.max(totalWidth + 200, chartsRight + 24);
  const containerHeight = Math.max(totalHeight + 200, chartsBottom + 24);
  const boxStyle = {
    left: colX[selectionBox.c1],
    top: rowY(selectionBox.r1),
    width: colX[selectionBox.c2 + 1] - colX[selectionBox.c1],
    height: rowY(selectionBox.r2 + 1) - rowY(selectionBox.r1),
  };

  const focusGrid = () => scrollRef.current?.focus({ preventScroll: true });

  const startEdit = (pos: Pos, initial?: string) => {
    const existing = getCell(sheet, pos.row, pos.col)?.input ?? '';
    const draft = initial ?? existing;
    setSuggestions([]);
    setEditing({ address: posToAddress(pos), draft, caret: initial ? 1 : draft.length });
    pointRef.current = null;
    lastPointRef.current = null;
    if (initial) scrollRef.current?.querySelector<HTMLInputElement>('.xl-cell-input')?.focus();
  };

  useEffect(() => {
    if (!editing || editing.bar) return;
    scrollRef.current?.querySelector<HTMLInputElement>('.xl-cell-input')?.focus();
    const input = scrollRef.current?.querySelector<HTMLInputElement>('.xl-cell-input');
    if (input && editing.caret <= input.value.length) input.setSelectionRange(editing.caret, editing.caret);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editing?.address, editing?.bar]);

  useEffect(() => {
    if (!editing) {
      pointRef.current = null;
      lastPointRef.current = null;
    }
  }, [editing]);

  useEffect(() => {
    const up = () => {
      const drag = dragRef.current;
      if (drag && !drag.moved && drag.previous.anchor.row === drag.start.row && drag.previous.anchor.col === drag.start.col && drag.previous.selection.r1 === drag.previous.selection.r2 && drag.previous.selection.c1 === drag.previous.selection.c2) {
        startEdit(drag.start);
      }
      dragRef.current = null;
      pointRef.current = null;
      if (fillRef.current && fillTarget) {
        const target = union(selection, cellBox(fillTarget));
        if (!(target.r1 === selection.r1 && target.c1 === selection.c1 && target.r2 === selection.r2 && target.c2 === selection.c2)) session.fill(selection, target);
      }
      fillRef.current = false;
      setFillTarget(null);
    };
    window.addEventListener('mouseup', up);
    return () => window.removeEventListener('mouseup', up);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [fillTarget, selection, session]);

  const moveAnchor = (delta: { row: number; col: number }, extend: boolean) => {
    const next: Pos = { row: Math.min(sheet.rowCount, Math.max(1, anchor.row + delta.row)), col: Math.min(sheet.colCount, Math.max(1, anchor.col + delta.col)) };
    if (extend) {
      session.select({ r1: Math.min(anchor.row, next.row), r2: Math.max(anchor.row, next.row), c1: Math.min(anchor.col, next.col), c2: Math.max(anchor.col, next.col) }, anchor);
    } else {
      session.select({ r1: next.row, r2: next.row, c1: next.col, c2: next.col }, next);
    }
  };

  const onKeyDown = (event: React.KeyboardEvent<HTMLDivElement>) => {
    if (editing) return;
    const key = event.key;
    const mod = event.ctrlKey || event.metaKey;
    if (mod && key.toLowerCase() === 'z') {
      event.preventDefault();
      onKeyCommand(event.shiftKey ? 'redo' : 'undo');
      return;
    }
    if (mod && key.toLowerCase() === 'y') return void (event.preventDefault(), onKeyCommand('redo'));
    if (mod && key.toLowerCase() === 'b') return void (event.preventDefault(), session.format(selection, { bold: !getCell(sheet, anchor.row, anchor.col)?.format.bold }));
    if (mod && key.toLowerCase() === 'u') return void (event.preventDefault(), session.format(selection, { underline: !getCell(sheet, anchor.row, anchor.col)?.format.underline }));
    if (mod && key.toLowerCase() === 'c') return void onKeyCommand('copy');
    if (mod && key.toLowerCase() === 'x') return void onKeyCommand('cut');
    if (mod && key.toLowerCase() === 'v') return void onKeyCommand('paste');
    if (mod && key.toLowerCase() === 'a') {
      event.preventDefault();
      const region = currentRegion(sheet, anchor.row, anchor.col);
      if (region) session.select(region, anchor);
      return;
    }
    if (key === 'Delete' || key === 'Backspace') return void session.clear(selection);
    if (key === 'F2') return void startEdit(anchor);
    if (key === 'Home') {
      event.preventDefault();
      return void moveAnchor({ row: mod ? 1 - anchor.row : 0, col: 1 - anchor.col }, event.shiftKey);
    }
    const moves: Record<string, { row: number; col: number }> = {
      ArrowUp: { row: -1, col: 0 },
      ArrowDown: { row: 1, col: 0 },
      ArrowLeft: { row: 0, col: -1 },
      ArrowRight: { row: 0, col: 1 },
      Tab: { row: 0, col: event.shiftKey ? -1 : 1 },
      Enter: { row: event.shiftKey ? -1 : 1, col: 0 },
    };
    if (key in moves) {
      event.preventDefault();
      moveAnchor(moves[key], event.shiftKey && key !== 'Tab' && key !== 'Enter');
      return;
    }
    if (key.length === 1 && !mod && !event.altKey) {
      event.preventDefault();
      startEdit(anchor, key);
    }
  };

  const onEditorKeyDown = (event: React.KeyboardEvent<HTMLInputElement>) => {
    const next = editing!.draft;
    if (event.key === 'Escape') return void cancel();
    const usingSuggestions = suggestions.length > 0 && !tokenIsComplete(next, editing!.caret);
    if (usingSuggestions && event.key === 'ArrowDown') return void (event.preventDefault(), setActiveSuggestion(i => Math.min(suggestions.length - 1, i + 1)));
    if (usingSuggestions && event.key === 'ArrowUp') return void (event.preventDefault(), setActiveSuggestion(i => Math.max(0, i - 1)));
    if (usingSuggestions && (event.key === 'Enter' || event.key === 'Tab')) {
      event.preventDefault();
      pick(suggestions[activeSuggestion]);
      return;
    }
    if (event.key === 'Enter') return void (event.preventDefault(), commit(event.altKey ? 'none' : 'down'));
    if (event.key === 'Tab') return void (event.preventDefault(), commit(event.shiftKey ? 'left' : 'right'));
    const arrows: Record<string, Move> = { ArrowUp: 'up', ArrowDown: 'down', ArrowLeft: 'left', ArrowRight: 'right' };
    if (event.key in arrows && !usingSuggestions) return void (event.preventDefault(), commit(arrows[event.key]));
  };

  const tokenIsComplete = (text: string, caret: number): boolean => {
    const token = tokenBeforeCaret(text, caret);
    return !token || token.token === '' ? true : suggestionsFor(token.token).length === 0;
  };

  const pick = (def: FnDef | undefined) => {
    if (!def || !editing) return;
    const token = tokenBeforeCaret(editing.draft, editing.caret);
    if (!token) return;
    const name = getProfile().functionName(def);
    const draft = editing.draft.slice(0, token.start) + name + '(' + editing.draft.slice(editing.caret);
    const caret = token.start + name.length + 1;
    setSuggestions([]);
    setEditing({ ...editing, draft, caret });
    requestAnimationFrame(() => {
      const input = scrollRef.current?.querySelector<HTMLInputElement>('.xl-cell-input');
      if (input) {
        input.focus();
        input.setSelectionRange(caret, caret);
      }
    });
  };

  const updateSuggestions = (draft: string, caret: number) => {
    const token = tokenBeforeCaret(draft, caret);
    const items = token && !draft.slice(caret).match(/^[\p{L}.]/u) ? suggestionsFor(token.token) : [];
    setSuggestions(items);
    setActiveSuggestion(0);
  };

  const address = editing?.address ?? '';
  const anchorPos = useMemo(() => ({ row: Number(address.replace(/\D/g, '')) || anchor.row, col: address ? colNumber(address) : anchor.col }), [address, anchor]);

  // La edición pertenece a `editing.address`, no a la celda activa: en modo punto el foco
  // se mueve a las celdas referenciadas, pero el editor debe seguir visible en su celda.
  const editingActive = !!editing;

  return (
    <div ref={scrollRef} className="xl-scroll" tabIndex={0} onKeyDown={onKeyDown}>
      <div className="relative" style={{ width: containerWidth, height: containerHeight }}>
        <table className="xl-table" style={{ width: totalWidth }}>
          <colgroup>
            <col style={{ width: ROW_HEAD }} />
            {Array.from({ length: sheet.colCount }, (_, i) => (
              <col key={i} style={{ width: columnWidth(sheet, i + 1) }} />
            ))}
          </colgroup>
          <thead>
            <tr style={{ height: HEADER }}>
              <th className="xl-corner" />
              {Array.from({ length: sheet.colCount }, (_, i) => (
                <th key={i} className={i + 1 >= selection.c1 && i + 1 <= selection.c2 ? 'xl-hsel' : ''}>
                  {colToLetters(i + 1)}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {Array.from({ length: sheet.rowCount }, (_, r) => {
              const rowNumber = r + 1;
              const isHidden = hidden.has(rowNumber);
              // Con un filtro ocultando filas, Excel pinta en azul los números de las filas que siguen visibles.
              const filtered = !!autoFilter && hidden.size > 0 && !isHidden && rowNumber > autoFilter.range.r1 && rowNumber <= autoFilter.range.r2;
              return (
                <tr key={r} style={isHidden ? { display: 'none' } : { height: ROW_HEIGHT }}>
                  <th className={`xl-rowhead ${rowNumber >= selection.r1 && rowNumber <= selection.r2 ? 'xl-hsel' : ''} ${filtered ? 'xl-rowhead-filtered' : ''}`}>{rowNumber}</th>
                  {Array.from({ length: sheet.colCount }, (_, c) => {
                    const pos = { row: rowNumber, col: c + 1 };
                    const cell = getCell(sheet, pos.row, pos.col);
                    const selected = inRange(selection, pos);
                    const display = cellDisplay(cell);
                    const numeric = typeof cell?.value === 'number' && cell.format.number !== 'date';
                    // Flecha de filtro junto a los encabezados de la tabla con autofiltro.
                    const filterable = !!autoFilter && rowNumber === autoFilter.range.r1 && pos.col >= autoFilter.range.c1 && pos.col <= autoFilter.range.c2 && !!onFilterClick;
                    const filtering = !!autoFilter && columnHasFilter(autoFilter.columns[pos.col]);
                    return (
                      <td
                        key={c}
                        data-address={posToAddress(pos)}
                        className={`${selected ? 'xl-selected ' : ''}${numeric ? 'xl-num' : ''}${filterable ? ' xl-filterable' : ''}`}
                        style={{
                          fontWeight: cell?.format.bold ? 600 : undefined,
                          fontStyle: cell?.format.italic ? 'italic' : undefined,
                          textDecoration: cell?.format.underline ? 'underline' : undefined,
                          color: cell?.format.color ?? (cell?.spilledFrom ? '#0f6cbd' : undefined),
                          backgroundColor: cell?.format.fill && !selected ? cell.format.fill : undefined,
                          textAlign: cell?.format.align === 'left' ? 'left' : cell?.format.align === 'center' ? 'center' : cell?.format.align === 'right' ? 'right' : undefined,
                        }}
                        title={cell?.circular ? 'Referencia circular' : cell?.spilledFrom ? `Pertenece a la matriz de ${cell.spilledFrom}` : undefined}
                        onMouseDown={event => {
                          event.preventDefault();
                          if (editing) {
                            // Modo punto: pulsar otra celda inserta su referencia sin cerrar la edición;
                            // arrastrar desde ahí convierte esa misma referencia en un rango (B2:B9).
                            // Si no se ha escrito nada desde la última inserción, la nueva referencia
                            // reemplaza a la anterior en lugar de añadirse.
                            if (posToAddress(pos) !== editing.address) {
                              const ref = posToAddress(pos);
                              const result = applyPointReference(editing.draft, editing.caret, ref, lastPointRef.current);
                              lastPointRef.current = result.last;
                              pointRef.current = { start: pos, last: result.last };
                              setEditing({ ...editing, draft: result.draft, caret: result.caret, bar: true });
                              scrollRef.current?.closest('.xl-workbook')?.querySelector<HTMLInputElement>('.xl-formula-input')?.focus({ preventScroll: true });
                              session.select(cellBox(pos), pos);
                            }
                            return;
                          }
                          focusGrid();
                          dragRef.current = { start: pos, moved: false, previous: { anchor: session.anchor, selection: session.selection } };
                          session.select({ r1: pos.row, r2: pos.row, c1: pos.col, c2: pos.col }, pos);
                        }}
                        onMouseEnter={() => {
                          const point = pointRef.current;
                          if (point) {
                            const range: RangeRef = {
                              r1: Math.min(point.start.row, pos.row),
                              r2: Math.max(point.start.row, pos.row),
                              c1: Math.min(point.start.col, pos.col),
                              c2: Math.max(point.start.col, pos.col),
                            };
                            const ref = rangeAddress(range);
                            // No usar una actualización funcional aquí: en desarrollo React StrictMode la
                            // invoca dos veces y, como `point.last` cambia, la segunda vería un estado
                            // distinto y añadiría el rango en vez de reemplazarlo.
                            if (editing) {
                              const result = applyPointReference(editing.draft, editing.caret, ref, point.last);
                              lastPointRef.current = result.last;
                              point.last = result.last;
                              setEditing({ ...editing, draft: result.draft, caret: result.caret, bar: true });
                            }
                            session.select(range, point.start);
                            return;
                          }
                          if (fillRef.current) {
                            setFillTarget(pos);
                            return;
                          }
                          const drag = dragRef.current;
                          if (!drag) return;
                          drag.moved = true;
                          session.select({ r1: Math.min(drag.start.row, pos.row), r2: Math.max(drag.start.row, pos.row), c1: Math.min(drag.start.col, pos.col), c2: Math.max(drag.start.col, pos.col) }, drag.start);
                        }}
                        onDoubleClick={event => {
                          event.preventDefault();
                          if (!editing || posToAddress(pos) === editing.address) return;
                          // Guardar el borrador actual; si es válido, pasar a editar la celda pulsada.
                          if (commit('none')) {
                            session.select(cellBox(pos), pos);
                            startEdit(pos);
                          }
                        }}
                      >
                        {display}
                        {filterable && (
                          <button
                            type="button"
                            className={`xl-filter-btn ${filtering ? 'on' : ''}`}
                            title={t('Filtrar por')}
                            aria-label={`${t('Filtrar por')} ${display || colToLetters(pos.col)}`}
                            aria-haspopup="dialog"
                            onMouseDown={event => {
                              event.stopPropagation();
                              event.preventDefault();
                            }}
                            onClick={event => {
                              event.stopPropagation();
                              onFilterClick(pos.col);
                            }}
                          >
                            <ChevronDown className="size-3" aria-hidden />
                          </button>
                        )}
                      </td>
                    );
                  })}
                </tr>
              );
            })}
          </tbody>
        </table>

        <div className="xl-selection" style={boxStyle}>
          {!editing && (
            <div
              className="xl-fill-handle"
              onMouseDown={event => {
                event.preventDefault();
                event.stopPropagation();
                fillRef.current = true;
              }}
            />
          )}
        </div>

        {/* Referencias de la fórmula en edición: cada rango recibe el mismo color que en el texto. */}
        {refs.map((ref, index) => {
          if (!ref.range) return null;
          const range = {
            r1: Math.min(ref.range.r1, sheet.rowCount),
            r2: Math.min(ref.range.r2, sheet.rowCount),
            c1: Math.min(ref.range.c1, sheet.colCount),
            c2: Math.min(ref.range.c2, sheet.colCount),
          };
          return (
            <div
              key={`${ref.start}-${ref.end}-${index}`}
              className="xl-ref-box"
              style={{
                left: colX[range.c1],
                top: rowY(range.r1),
                width: colX[range.c2 + 1] - colX[range.c1],
                height: rowY(range.r2 + 1) - rowY(range.r1),
                borderColor: ref.color,
              }}
            />
          );
        })}

        {/* Gráficos insertados: flotan sobre la cuadrícula y se mueven con ella. */}
        <ChartLayer session={session} metrics={{ colX, rowY, totalWidth, totalHeight, hidden }} />

        {editingActive && (
          <div className="absolute z-10" style={{ left: colX[anchorPos.col], top: rowY(anchorPos.row), width: colX[anchorPos.col + 1] - colX[anchorPos.col] + 120, height: ROW_HEIGHT }}>
            <div className="xl-cell-editor">
              <ColorizedInput
                className="xl-cell-editor-input"
                inputClassName="xl-cell-input"
                refs={refs}
                colorize={editing!.draft.startsWith('=')}
                backdropLineHeight={18}
                value={editing!.draft}
                spellCheck={false}
                autoComplete="off"
                autoCapitalize="off"
                onChange={(event: React.ChangeEvent<HTMLInputElement>) => {
                  setEditing({ address, draft: event.target.value, caret: event.target.selectionStart ?? 0 });
                  updateSuggestions(event.target.value, event.target.selectionStart ?? 0);
                }}
                onKeyDown={onEditorKeyDown}
                onBlur={event => {
                  // Pasar a la barra de fórmulas no termina la edición: es la misma edición.
                  const next = event.relatedTarget;
                  if (editing && !(next instanceof HTMLElement && next.closest('.xl-bar'))) commit('none');
                }}
                onClick={(event: React.MouseEvent<HTMLInputElement>) => {
                  updateSuggestions(event.currentTarget.value, event.currentTarget.selectionStart ?? 0);
                  if (editing?.bar) setEditing({ ...editing, bar: false });
                }}
              />
            </div>
            <FunctionSuggestions items={suggestions} active={activeSuggestion} onPick={pick} />
          </div>
        )}
      </div>
    </div>
  );
}

/** Rango de una sola celda, como lo piden `union` y `covers`. */
function cellBox(pos: Pos): RangeRef {
  return { r1: pos.row, r2: pos.row, c1: pos.col, c2: pos.col };
}

function colNumber(letters: string): number {
  let n = 0;
  for (const ch of letters.replace(/[^A-Za-z]/g, '').toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n || 1;
}

