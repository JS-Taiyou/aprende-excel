/**
 * Cuadro de filtro de una columna (flecha junto al encabezado): lista de valores
 * con casillas, búsqueda y filtro personalizado por condición (texto o número).
 */
import { useEffect, useMemo, useRef, useState, useSyncExternalStore, type ReactNode } from 'react';
import { Button } from '@/components/ui/button';
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from '@/components/ui/dialog';
import { Input } from '@/components/ui/input';
import { displayAt } from '../../engine/model/api';
import { a1, colToLetters, rangeAddress } from '../../engine/model/refs';
import { columnHasFilter, distinctValues, columnIsNumeric, hasActiveFilter, type DistinctValue } from '../../engine/model/filter';
import type { FilterCondition, FilterOperator } from '../../engine/model/types';
import type { ExerciseSession } from '../../engine/retos/session';
import { useExcelT } from '@/lib/use-t';

export interface FilterDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  session: ExerciseSession;
  /** Columna (número absoluto, 1 = A) cuyo filtro se edita. */
  column: number | null;
}

type CondUI = { op: FilterOperator; value: string };

function blankCond(): CondUI {
  return { op: 'eq', value: '' };
}

export function FilterDialog({ open, onOpenChange, session, column }: FilterDialogProps): ReactNode {
  const t = useExcelT();
  const version = useSyncExternalStore(session.subscribe, session.getVersion, session.getVersion);
  const sheet = session.sheet;

  const [search, setSearch] = useState('');
  const [checked, setChecked] = useState<Set<string>>(new Set());
  const [conditions, setConditions] = useState<CondUI[]>([blankCond(), blankCond()]);
  const [conjunction, setConjunction] = useState<'and' | 'or'>('and');

  // Al abrirse (o cambiar de columna) se inicializa el estado desde el filtro actual.
  const rangeKey = sheet.autoFilter ? rangeAddress(sheet.autoFilter.range) : '';
  useEffect(() => {
    if (!open || column === null || !sheet.autoFilter) return;
    const range = sheet.autoFilter.range;
    const values = distinctValues(sheet, range, column);
    const allKeys = values.map(v => v.key);
    const existing = sheet.autoFilter.columns[column];

    let nextChecked: Set<string>;
    if (existing?.values) nextChecked = new Set(existing.values);
    else nextChecked = new Set(allKeys);

    const nextConds: CondUI[] = [blankCond(), blankCond()];
    if (existing?.conditions) {
      existing.conditions.slice(0, 2).forEach((c, i) => {
        nextConds[i] = { op: c.op, value: c.value === undefined ? '' : String(c.value) };
      });
    }

    setSearch('');
    setChecked(nextChecked);
    setConditions(nextConds);
    setConjunction(existing?.conjunction ?? 'and');
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open, column, rangeKey, session]);

  // Todos los hooks van antes de cualquier `return`: si no, React ve un número de hooks
  // distinto entre renderizaciones y desmonta toda la aplicación.
  const range = sheet.autoFilter?.range ?? null;
  const active = open && column !== null && range !== null;
  const values = useMemo(() => (range && column !== null ? distinctValues(sheet, range, column) : []), [sheet, range, column, version]);
  const allKeys = useMemo(() => values.map(v => v.key), [values]);
  const numeric = range && column !== null ? columnIsNumeric(sheet, range, column) : false;
  const hasSpacesOnly = values.some(v => v.key.trim() === '' && v.key !== '');

  const searchLower = search.trim().toLowerCase();
  const visibleValues = useMemo(
    () => values.filter(v => searchLower === '' || v.key.toLowerCase().includes(searchLower)),
    [values, searchLower],
  );
  const visibleKeys = useMemo(() => visibleValues.map(v => v.key), [visibleValues]);

  const allVisibleChecked = visibleKeys.length > 0 && visibleKeys.every(k => checked.has(k));
  const someVisibleChecked = visibleKeys.some(k => checked.has(k)) && !allVisibleChecked;

  const selectAllRef = useRef<HTMLInputElement>(null);
  useEffect(() => {
    if (selectAllRef.current) selectAllRef.current.indeterminate = someVisibleChecked;
  }, [someVisibleChecked]);

  if (!active) return null;

  const headerText = displayAt(sheet, a1(range.r1, column));
  const header = headerText !== '' ? headerText : `${t('Columna')} ${colToLetters(column)}`;

  const toggleSelectAll = () => {
    setChecked(prev => {
      const next = new Set(prev);
      if (allVisibleChecked) visibleKeys.forEach(k => next.delete(k));
      else visibleKeys.forEach(k => next.add(k));
      return next;
    });
  };

  const toggleValue = (key: string) => {
    setChecked(prev => {
      const next = new Set(prev);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });
  };

  const updateCond = (i: number, patch: Partial<CondUI>) => {
    setConditions(prev => prev.map((c, idx) => (idx === i ? { ...c, ...patch } : c)));
  };

  const opOptions: { op: FilterOperator; label: string }[] = numeric
    ? [
        { op: 'gt', label: t('Mayor que') },
        { op: 'gte', label: t('Mayor o igual que') },
        { op: 'lt', label: t('Menor que') },
        { op: 'lte', label: t('Menor o igual que') },
        { op: 'eq', label: t('Igual a') },
        { op: 'ne', label: t('Distinto de') },
        { op: 'blanks', label: t('Vacías') },
        { op: 'nonBlanks', label: t('No vacías') },
      ]
    : [
        { op: 'eq', label: t('Igual a') },
        { op: 'ne', label: t('Distinto de') },
        { op: 'begins', label: t('Empieza con') },
        { op: 'ends', label: t('Termina en') },
        { op: 'contains', label: t('Contiene') },
        { op: 'notContains', label: t('No contiene') },
        { op: 'blanks', label: t('Vacías') },
        { op: 'nonBlanks', label: t('No vacías') },
      ];

  const apply = () => {
    const complete: FilterCondition[] = [];
    for (const row of conditions) {
      if (row.op === 'blanks' || row.op === 'nonBlanks') {
        complete.push({ op: row.op });
      } else if (row.value !== '') {
        const value = numeric && !Number.isNaN(Number(row.value)) ? Number(row.value) : row.value;
        complete.push({ op: row.op, value });
      }
    }

    if (complete.length > 0) {
      session.setColumnFilter(column, { conditions: complete, conjunction });
    } else {
      const allChecked = allKeys.every(k => checked.has(k));
      if (!allChecked) {
        session.setColumnFilter(column, { conditions: [], conjunction: 'and', values: allKeys.filter(k => checked.has(k)) });
      } else {
        session.setColumnFilter(column, null);
      }
    }
    onOpenChange(false);
  };

  const clearColumn = () => {
    session.setColumnFilter(column, null);
    onOpenChange(false);
  };

  const clearAll = () => {
    session.clearFilters();
    onOpenChange(false);
  };

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="sm:max-w-md">
        <DialogHeader>
          <DialogTitle>
            {t('Filtrar por')} · {header}
          </DialogTitle>
          <DialogDescription>{t('Valores de la columna')}</DialogDescription>
        </DialogHeader>

        <div className="flex flex-col gap-3">
          {/* Filtrar por valor */}
          <div className="rounded-lg border p-2.5">
            <div className="mb-2 text-xs font-medium text-muted-foreground">{t('Filtrar por valor')}</div>
            <Input
              value={search}
              onChange={e => setSearch(e.target.value)}
              placeholder={t('Buscar')}
              className="h-7 text-xs"
              spellCheck={false}
              autoComplete="off"
            />
            <label className="mt-2 flex items-center gap-2 text-xs font-medium">
              <input
                ref={selectAllRef}
                type="checkbox"
                className="size-3.5 accent-brand"
                checked={allVisibleChecked}
                onChange={toggleSelectAll}
              />
              {t('Seleccionar todo')}
            </label>
            <div className="mt-1 max-h-56 overflow-y-auto">
              {visibleValues.map(item => (
                <ValueRow key={item.key} item={item} checked={checked.has(item.key)} onChange={() => toggleValue(item.key)} t={t} />
              ))}
              {visibleValues.length === 0 && <p className="py-2 text-xs text-muted-foreground">{t('No hay valores que coincidan.')}</p>}
            </div>
            {hasSpacesOnly && (
              <p className="mt-2 text-xs text-amber-700 dark:text-amber-300">
                Ojo: hay celdas con solo espacios. Excel no las considera vacías, así que «No vacías» las deja pasar. Para
                ignorarlas usa una columna auxiliar con ESPACIOS o la función FILTRAR.
              </p>
            )}
          </div>

          {/* Filtro personalizado */}
          <div className="rounded-lg border p-2.5">
            <div className="mb-2 text-xs font-medium text-muted-foreground">{t('Filtro personalizado')}</div>
            <div className="flex flex-col gap-2">
              <ConditionRow options={opOptions} row={conditions[0]} numeric={numeric} onChange={patch => updateCond(0, patch)} />
              <div className="flex items-center gap-3 text-xs">
                <label className="flex items-center gap-1.5">
                  <input
                    type="radio"
                    name="filter-conjunction"
                    className="accent-brand"
                    checked={conjunction === 'and'}
                    onChange={() => setConjunction('and')}
                  />
                  {t('Y')}
                </label>
                <label className="flex items-center gap-1.5">
                  <input
                    type="radio"
                    name="filter-conjunction"
                    className="accent-brand"
                    checked={conjunction === 'or'}
                    onChange={() => setConjunction('or')}
                  />
                  {t('O')}
                </label>
              </div>
              <ConditionRow options={opOptions} row={conditions[1]} numeric={numeric} onChange={patch => updateCond(1, patch)} />
            </div>
          </div>
        </div>

        <DialogFooter className="sm:justify-between">
          <div className="flex flex-wrap gap-2">
            {columnHasFilter(sheet.autoFilter?.columns[column]) && (
              <Button variant="ghost" size="xs" onClick={clearColumn}>
                {t('Borrar filtro')}
              </Button>
            )}
            {hasActiveFilter(sheet) && (
              <Button variant="ghost" size="xs" onClick={clearAll}>
                {t('Borrar todos los filtros')}
              </Button>
            )}
          </div>
          <div className="flex gap-2">
            <Button variant="outline" size="sm" onClick={() => onOpenChange(false)}>
              {t('Cancelar')}
            </Button>
            <Button className="bg-brand text-white hover:bg-brand-dark" size="sm" onClick={apply}>
              {t('Aplicar filtro')}
            </Button>
          </div>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
}

function ValueRow({
  item,
  checked,
  onChange,
  t,
}: {
  item: DistinctValue;
  checked: boolean;
  onChange: () => void;
  t: (es: string) => string;
}) {
  return (
    <label className="flex items-center gap-2 py-0.5 text-xs">
      <input type="checkbox" className="size-3.5 accent-brand" checked={checked} onChange={onChange} />
      <span className="min-w-0 flex-1 truncate">{item.key === '' ? t('(Vacías)') : item.key}</span>
      <span className="text-xs text-muted-foreground">{item.count}</span>
    </label>
  );
}

function ConditionRow({
  options,
  row,
  numeric,
  onChange,
}: {
  options: { op: FilterOperator; label: string }[];
  row: CondUI;
  numeric: boolean;
  onChange: (patch: Partial<CondUI>) => void;
}) {
  const showValue = needsValue(row.op);
  return (
    <div className="flex items-center gap-2">
      <select
        value={row.op}
        onChange={e => onChange({ op: e.target.value as FilterOperator })}
        className="h-7 rounded border border-input bg-transparent px-1.5 text-xs outline-none focus-visible:border-ring"
      >
        {options.map(o => (
          <option key={o.op} value={o.op}>
            {o.label}
          </option>
        ))}
      </select>
      {showValue && (
        <Input
          value={row.value}
          onChange={e => onChange({ value: e.target.value })}
          className="h-7 text-xs"
          spellCheck={false}
          autoComplete="off"
        />
      )}
    </div>
  );
}

function needsValue(op: FilterOperator): boolean {
  return op !== 'blanks' && op !== 'nonBlanks';
}
