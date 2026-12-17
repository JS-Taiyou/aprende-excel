/**
 * Página «Explicar una fórmula» (#/explicar): el explicador sobre una hoja de ejemplo
 * que se puede editar, con varias fórmulas de muestra.
 */
import { useMemo, useState, useSyncExternalStore, type ReactNode } from 'react';
import { Info } from 'lucide-react';
import { FormulaExplainer } from './formula-explainer';
import { ExerciseSession } from '../../engine/retos/session';
import { resolveFunction } from '../../engine/evaluator/functions';
import { CALL_COLORS, REF_COLORS, type FormulaExplanation } from '../../engine/explain';
import { localizeInline, type AppProfile } from '../../engine/profile';
import { colToLetters, type Pos } from '../../engine/model/refs';
import { cellDisplay, getCell, resolveRange } from '../../engine/model/sheet';
import { useProfile } from '../../lib/use-data';
import type { Exercise } from '../../../shared/lesson';
import { Button } from '@/components/ui/button';
import { Card, CardContent } from '@/components/ui/card';
import { cn } from '@/lib/utils';

/** Hoja de ejemplo: ventas y gastos de la semana (A y B) y un bloque de pedidos en C10:C15. */
const DEMO_ROWS = [
  ['Ventas', 'Gastos'],
  [120, 12],
  [340, 34],
  [85, 8],
  [410, 25],
  [230, 23],
  [95, 9],
  [180, 18],
  [null, null, 'Pedidos'],
  [null, null, 12],
  [null, null, 18],
  [null, null, 30],
  [null, null, 9],
  [null, null, 22],
  [null, null, 15],
];

/** Celda en la que se calcula la fórmula: fuera de la hoja que se muestra. */
const DEMO_AT: Pos = { row: 2, col: 5 };
const DEMO_ROWS_SHOWN = 15;
const DEMO_COLS_SHOWN = 4;

/** Fórmulas de muestra, escritas como en Excel en español; se traducen si el alumno usa Excel en inglés. */
const EXAMPLES = [
  { label: 'Tres partes y dos SUMA', formula: '=SUMA(A:A)/7-B5+SUMA(C10:C15)' },
  { label: 'Multiplica antes de sumar', formula: '=A2+A3*2' },
  { label: 'SI con PROMEDIO dentro', formula: '=SI(PROMEDIO(A2:A8)>200;"Buena semana";"Semana floja")' },
  { label: 'Porcentaje de gastos', formula: '=REDONDEAR(SUMA(B2:B8)/SUMA(A2:A8)*100;1)' },
  { label: 'BUSCARV', formula: '=BUSCARV(410;A2:B8;2;FALSO)' },
  { label: 'ÍNDICE + COINCIDIR', formula: '=INDICE(B2:B8;COINCIDIR(410;A2:A8;0))' },
];

function demoSession(): ExerciseSession {
  // Es una hoja para jugar, no un reto: por eso no tiene comprobaciones.
  const exercise = {
    scenario: 'Hoja de ejemplo del explicador',
    instructions: ['Cambia los valores y mira cómo cambia el cálculo.'],
    sheets: [{ name: 'Hoja1', rows: DEMO_ROWS }],
    checks: [],
  } as unknown as Exercise;
  return new ExerciseSession(exercise);
}

/**
 * Hoja de ejemplo del explicador. Al hacer clic en una celda se edita; las celdas que
 * usa la fórmula se iluminan con el color de su referencia.
 */
function DemoSheet({ session, explanation }: { session: ExerciseSession; explanation: FormulaExplanation }): ReactNode {
  useSyncExternalStore(session.subscribe, session.getVersion, session.getVersion);
  const [editing, setEditing] = useState<{ row: number; col: number; draft: string } | null>(null);
  const sheet = session.sheet;

  const lit = new Map<string, number>();
  for (const ref of explanation.refs) {
    const range = resolveRange(sheet, ref.formula);
    if (!range) continue;
    for (let row = range.r1; row <= Math.min(range.r2, DEMO_ROWS_SHOWN); row++) {
      for (let col = range.c1; col <= Math.min(range.c2, DEMO_COLS_SHOWN); col++) lit.set(`${row}:${col}`, ref.color);
    }
  }

  const commit = () => {
    if (!editing) return;
    const value = editing.draft.trim();
    if (value) session.write(`${colToLetters(editing.col)}${editing.row}`, value);
    setEditing(null);
  };
  const corner = 'h-6 border-b border-r border-[#d4d0cb] bg-[#f3f2f1] font-normal text-muted-foreground';

  return (
    <div className="self-start overflow-hidden rounded-lg ring-1 ring-foreground/15">
      <p className="bg-[#f3f2f1] px-2.5 py-1.5 text-xs font-semibold">Hoja de ejemplo</p>
      <table className="w-full table-fixed border-collapse text-xs">
        <thead>
          <tr>
            <th scope="col" className={cn(corner, 'w-7')} />
            {Array.from({ length: DEMO_COLS_SHOWN }, (_, index) => index + 1).map(col => (
              <th key={col} scope="col" className={corner}>
                {colToLetters(col)}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {Array.from({ length: DEMO_ROWS_SHOWN }, (_, index) => index + 1).map(row => (
            <tr key={row}>
              <th scope="row" className={cn(corner, 'pr-1.5 text-right')}>
                {row}
              </th>
              {Array.from({ length: DEMO_COLS_SHOWN }, (_, index) => index + 1).map(col => {
                const color = lit.get(`${row}:${col}`);
                const editingHere = editing?.row === row && editing.col === col;
                const text = typeof getCell(sheet, row, col)?.value === 'string';
                return (
                  <td
                    key={col}
                    onClick={() => {
                      if (!editingHere) setEditing({ row, col, draft: getCell(sheet, row, col)?.input ?? '' });
                    }}
                    className={cn('h-6 overflow-hidden border-b border-r border-[#d4d0cb] bg-white px-1.5 tabular-nums text-ellipsis whitespace-nowrap last:border-r-0', text ? 'text-left' : 'text-right', !editingHere && 'cursor-text')}
                    style={color === undefined ? undefined : { boxShadow: `inset 0 0 0 2px ${REF_COLORS[color % REF_COLORS.length]}` }}
                  >
                    {editingHere ? (
                      <input
                        autoFocus
                        value={editing.draft}
                        aria-label={`Celda ${colToLetters(col)}${row}`}
                        onChange={event => setEditing({ ...editing, draft: event.target.value })}
                        onBlur={commit}
                        onKeyDown={event => {
                          if (event.key === 'Enter') commit();
                          else if (event.key === 'Escape') setEditing(null);
                        }}
                        className="h-full w-full bg-white px-1 text-right font-mono outline-none ring-1 ring-[#107c41]"
                      />
                    ) : (
                      cellDisplay(getCell(sheet, row, col))
                    )}
                  </td>
                );
              })}
            </tr>
          ))}
        </tbody>
      </table>
      <p className="flex items-start gap-1.5 bg-[#f3f2f1] px-2.5 py-1.5 text-xs text-muted-foreground">
        <Info className="mt-px size-3.5 shrink-0 text-[#107c41]" />
        <span>
          Haz clic en una celda para cambiarla. La fórmula se calcula como si estuviera en {colToLetters(DEMO_AT.col)}
          {DEMO_AT.row}.
        </span>
      </p>
    </div>
  );
}

export function ExplainPage(): ReactNode {
  const session = useMemo(demoSession, []);
  const profile: AppProfile = useProfile();
  // `nonce` obliga a recargar la fórmula aunque se elija el mismo ejemplo dos veces.
  const [picked, setPicked] = useState(() => ({ formula: localizeInline(EXAMPLES[0].formula, profile, resolveFunction), nonce: 0 }));

  return (
    <div className="mx-auto max-w-6xl px-4 py-8 sm:px-6">
      <header className="max-w-3xl">
        <h1 className="text-3xl font-semibold tracking-tight">Explicar una fórmula</h1>
        <p className="mt-2 text-muted-foreground">
          Pega cualquier fórmula de Excel y te la muestro por colores, te la cuento en palabras y te enseño, paso a paso, cómo la calcula.
        </p>
        <p className="mt-2 flex flex-wrap items-center gap-x-2 gap-y-1 text-sm">
          <span className="font-mono font-bold underline decoration-2 underline-offset-4" style={{ color: CALL_COLORS[0], textDecorationColor: CALL_COLORS[0] }}>
            {profile.functionName(resolveFunction('SUM')!)}
          </span>
          <span>cada función lleva su color, también subrayada en la explicación;</span>
          <span className="font-mono font-semibold" style={{ color: REF_COLORS[0] }}>
            A2
          </span>
          <span>cada referencia, el suyo.</span>
        </p>
      </header>

      <Card className="mt-6 py-4">
        <CardContent>
          <FormulaExplainer
            key={picked.nonce}
            session={session}
            at={DEMO_AT}
            initial={picked.formula}
            placeholder={localizeInline('=SUMA(A2:A8)/7', profile, resolveFunction)}
            renderAside={explanation => <DemoSheet session={session} explanation={explanation} />}
          />
        </CardContent>
      </Card>

      <section className="mt-6">
        <h2 className="text-sm font-semibold">Prueba con estas fórmulas</h2>
        <div className="mt-2 flex flex-wrap gap-2">
          {EXAMPLES.map(example => (
            <Button
              key={example.label}
              type="button"
              variant="outline"
              size="sm"
              className="rounded-full font-normal"
              onClick={() => setPicked(previous => ({ formula: localizeInline(example.formula, profile, resolveFunction), nonce: previous.nonce + 1 }))}
            >
              {example.label}
            </Button>
          ))}
        </div>
      </section>
    </div>
  );
}
