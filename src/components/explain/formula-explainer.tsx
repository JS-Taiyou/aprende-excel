/**
 * Explicador de fórmulas. Escribe o pega una fórmula y la app:
 *   1. la colorea: cada función con su color, cada referencia con el suyo y cada parte
 *      de primer nivel con su fondo,
 *   2. la cuenta en palabras con los mismos colores (subrayado = función, color del
 *      texto = referencia),
 *   3. muestra cómo la calcula Excel paso a paso, con los valores de la hoja.
 * Al pasar el ratón por una función, una referencia o una parte, se marca a la vez en
 * la fórmula, en la frase y en sus pasos.
 */
import { useEffect, useMemo, useRef, useState, useSyncExternalStore, type CSSProperties, type ReactNode } from 'react';
import { CircleCheck, CircleX, CornerDownLeft, Info, ListOrdered, TriangleAlert } from 'lucide-react';
import { CALL_COLORS, REF_COLORS, explainFormula, type ExplainSpan, type FormulaExplanation, type HighlightToken } from '../../engine/explain';
import { colToLetters, type Pos } from '../../engine/model/refs';
import type { ExerciseSession } from '../../engine/retos/session';
import { useProfile } from '../../lib/use-data';
import { Button } from '@/components/ui/button';
import { cn } from '@/lib/utils';

/** Fondos suaves de las partes de primer nivel, en la misma familia de color que las funciones. */
const PART_TINTS = ['#fde4d6', '#d6eff3', '#eeddf6', '#fadfe8', '#e6f3d2', '#fdeacc', '#dfe4fb', '#d8f4ea'];

/** Lo que señala el ratón: una parte, una función o una referencia. */
type Focus = { kind: 'part' | 'call' | 'ref'; id: number } | null;

export interface FormulaExplainerProps {
  /** Hoja con la que se calcula el valor de cada paso. */
  session: ExerciseSession;
  /** Celda en la que iría la fórmula (para avisar de referencias circulares). */
  at?: Pos;
  initial?: string;
  /** Si se da, aparece un botón que lleva la fórmula a la hoja. */
  onInsert?: (formula: string) => void;
  insertLabel?: string;
  placeholder?: string;
  autoFocus?: boolean;
  /** Panel lateral; recibe la explicación (por ejemplo, para iluminar las celdas que usa). */
  renderAside?: (explanation: FormulaExplanation) => ReactNode;
}

/** Misma métrica en el área de texto y en el resaltado que tiene detrás. */
const EDITOR_TEXT = 'block w-full resize-none overflow-hidden px-3 py-2 font-mono text-sm leading-6 whitespace-pre-wrap [overflow-wrap:anywhere]';

function callColor(explanation: FormulaExplanation, call: number): string {
  return CALL_COLORS[(explanation.calls[call]?.color ?? 0) % CALL_COLORS.length];
}

function refColor(explanation: FormulaExplanation, ref: number): string {
  return REF_COLORS[(explanation.refs[ref]?.color ?? 0) % REF_COLORS.length];
}

function partTint(explanation: FormulaExplanation, part: number): string {
  return PART_TINTS[(explanation.parts[part]?.color ?? 0) % PART_TINTS.length];
}

function tokenStyle(token: HighlightToken, explanation: FormulaExplanation): CSSProperties {
  const style: CSSProperties = {};
  if (token.kind === 'reference' && token.color >= 0) style.color = refColor(explanation, token.color);
  if (token.call >= 0 && (token.kind === 'function' || token.kind === 'paren')) {
    style.color = callColor(explanation, token.call);
    if (token.kind === 'function') style.fontWeight = 700;
  }
  if (token.part >= 0) style.backgroundColor = partTint(explanation, token.part);
  return style;
}

function spanStyle(span: ExplainSpan, explanation: FormulaExplanation): CSSProperties {
  const style: CSSProperties = {};
  if (span.ref >= 0) {
    style.color = refColor(explanation, span.ref);
    style.fontWeight = 600;
  }
  if (span.call >= 0) {
    style.textDecorationLine = 'underline';
    style.textDecorationColor = callColor(explanation, span.call);
    style.textDecorationThickness = '2.5px';
    style.textUnderlineOffset = '5px';
  }
  return style;
}

/** Avisa de algo que en Excel daría problema: un nombre desconocido, escrito en el otro idioma, una referencia circular real o falta el «=». */
function isWarning(note: string): boolean {
  return /no reconoce|Escribiste|Esta fórmula va en .*referencia circular|No empieza con/.test(note);
}

/** ¿Se atenúa por no ser lo que señala el ratón? Lo que no pertenece a ningún grupo se queda igual. */
function dimmed(focus: Focus, item: { part?: number; call?: number; ref?: number }): boolean {
  if (!focus) return false;
  if (focus.kind === 'part') return (item.part ?? -1) >= 0 && item.part !== focus.id;
  if (focus.kind === 'call') return (item.call ?? -1) >= 0 && item.call !== focus.id;
  return (item.ref ?? -1) >= 0 && item.ref !== focus.id;
}

function FormulaEditor({
  value,
  onChange,
  onSubmit,
  explanation,
  placeholder,
  autoFocus,
}: {
  value: string;
  onChange: (next: string) => void;
  onSubmit?: () => void;
  explanation: FormulaExplanation;
  placeholder?: string;
  autoFocus?: boolean;
}) {
  const area = useRef<HTMLTextAreaElement>(null);
  const [focused, setFocused] = useState(false);
  // La altura sigue al contenido: el resaltado va detrás y debe coincidir línea a línea.
  useEffect(() => {
    const el = area.current;
    if (!el) return;
    el.style.height = '0px';
    el.style.height = `${Math.max(el.scrollHeight, 64)}px`;
  }, [value]);
  const broken = value.trim() !== '' && !explanation.ok;

  return (
    <div className={cn('relative rounded-lg bg-white ring-1 transition-shadow', broken ? 'ring-red-300' : 'ring-foreground/15', focused && 'ring-2 ring-[#107c41]')}>
      <pre aria-hidden className={cn(EDITOR_TEXT, 'pointer-events-none absolute inset-0 m-0 text-foreground')}>
        {explanation.tokens.map((token, index) => (
          <span key={index} style={tokenStyle(token, explanation)}>
            {token.text}
          </span>
        ))}
        {'\n'}
      </pre>
      <textarea
        ref={area}
        value={value}
        onChange={event => onChange(event.target.value)}
        onFocus={() => setFocused(true)}
        onBlur={() => setFocused(false)}
        onKeyDown={event => {
          if (onSubmit && (event.ctrlKey || event.metaKey) && event.key === 'Enter' && explanation.ok) {
            event.preventDefault();
            onSubmit();
          }
        }}
        rows={2}
        spellCheck={false}
        autoCapitalize="off"
        autoComplete="off"
        autoCorrect="off"
        aria-label="Fórmula"
        aria-invalid={broken}
        placeholder={placeholder}
        autoFocus={autoFocus}
        className={cn(EDITOR_TEXT, 'relative bg-transparent text-transparent caret-foreground outline-none selection:bg-[#107c41]/25 placeholder:text-muted-foreground')}
      />
    </div>
  );
}

export function FormulaExplainer({ session, at, initial = '', onInsert, insertLabel, placeholder, autoFocus, renderAside }: FormulaExplainerProps) {
  const profile = useProfile();
  const version = useSyncExternalStore(session.subscribe, session.getVersion, session.getVersion);
  const [text, setText] = useState(initial);
  const [focus, setFocus] = useState<Focus>(null);
  const sheet = session.sheet;
  const formula = text.trim();
  // Los valores cambian si cambia la hoja (`version`), aunque la fórmula sea la misma.
  const explanation = useMemo(
    () => explainFormula(formula, { profile, sheet, at }),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [formula, profile, sheet, at?.row, at?.col, version],
  );
  const { ok, error, refs, calls, parts, spans, steps, result, notes } = explanation;
  // Avisan de algo que en Excel daría problema: un nombre desconocido, una referencia circular real o falta el «=».
  const warning = notes.some(isWarning);
  const hover = (kind: NonNullable<Focus>['kind'], id: number) => ({ onMouseEnter: () => setFocus({ kind, id }), onMouseLeave: () => setFocus(null) });
  const where = at ? ` (como si estuviera en ${colToLetters(at.col)}${at.row})` : '';

  return (
    <div className="space-y-5">
      <FormulaEditor
        value={text}
        onChange={setText}
        onSubmit={onInsert ? () => onInsert(formula) : undefined}
        explanation={explanation}
        placeholder={placeholder}
        autoFocus={autoFocus}
      />

      {!formula ? (
        <p className="rounded-lg bg-muted/60 px-4 py-3 text-sm text-muted-foreground">
          Escribe una fórmula que empiece por «=». También puedes copiarla de tu Excel y pegarla aquí.
        </p>
      ) : (
        <>
          <div className="flex flex-wrap items-start justify-between gap-3">
            <div className="space-y-1">
              <p
                role="status"
                className={cn(
                  'inline-flex items-center gap-1.5 rounded-full px-2.5 py-1 text-xs font-semibold',
                  !ok ? 'bg-red-100 text-red-800' : warning ? 'bg-amber-100 text-amber-900' : 'bg-[#e5f1ea] text-[#0b5a2e]',
                )}
              >
                {!ok ? <CircleX className="size-3.5" /> : warning ? <TriangleAlert className="size-3.5" /> : <CircleCheck className="size-3.5" />}
                {!ok ? 'No es una fórmula válida' : warning ? 'Fórmula válida, con avisos' : 'Fórmula válida'}
              </p>
              {!ok && <p className="text-sm text-red-700">{error}</p>}
            </div>
            {ok && result && (
              <div className="rounded-lg bg-white px-3 py-2 text-right ring-1 ring-foreground/10">
                <p className="text-xs text-muted-foreground">Resultado{where}</p>
                <p className={cn('font-mono text-lg font-semibold tabular-nums', result.error && 'text-red-700')} title={result.error ? result.display : undefined}>
                  {result.error ? result.display.split(' — ')[0] : result.display}
                </p>
              </div>
            )}
          </div>

          {ok && (
            <>
              <section>
                <h3 className="text-xs font-semibold tracking-wide text-muted-foreground uppercase">En palabras</h3>
                <p className="mt-1.5 text-lg leading-8">
                  {spans.map((span, index) => (
                    <span key={index} style={spanStyle(span, explanation)} className={cn('transition-opacity', dimmed(focus, span) && 'opacity-30')}>
                      {span.text}
                    </span>
                  ))}
                </p>
              </section>

              {parts.length > 1 && (
                <section>
                  <h3 className="text-xs font-semibold tracking-wide text-muted-foreground uppercase">Se divide en {parts.length} partes</h3>
                  <ol className="mt-2 grid gap-2 sm:grid-cols-2 xl:grid-cols-3">
                    {parts.map((part, index) => (
                      <li
                        key={index}
                        {...hover('part', index)}
                        className={cn('rounded-lg px-2.5 py-2 ring-1 transition-opacity', dimmed(focus, { part: index }) && 'opacity-40')}
                        style={{ backgroundColor: partTint(explanation, index), '--tw-ring-color': callColor(explanation, index) } as CSSProperties}
                      >
                        <p className="flex min-w-0 items-center gap-2">
                          <span className="flex size-5 shrink-0 items-center justify-center rounded-full text-xs font-semibold text-white" style={{ backgroundColor: callColor(explanation, index) }}>
                            {index + 1}
                          </span>
                          <code className="truncate font-mono text-xs font-semibold">{part.text}</code>
                        </p>
                        <p className="mt-1 text-xs text-muted-foreground">{part.description}</p>
                      </li>
                    ))}
                  </ol>
                </section>
              )}

              <section className="flex flex-wrap items-center gap-x-6 gap-y-2 text-xs">
                {calls.length > 0 && (
                  <p className="flex flex-wrap items-center gap-1.5">
                    <span className="font-semibold text-muted-foreground">Funciones:</span>
                    {calls.map((callInfo, index) => (
                      <button
                        key={index}
                        type="button"
                        {...hover('call', index)}
                        className={cn('rounded px-1.5 py-0.5 font-mono font-bold underline decoration-2 underline-offset-4 transition-opacity', dimmed(focus, { call: index }) && 'opacity-40')}
                        style={{ color: callColor(explanation, index), textDecorationColor: callColor(explanation, index) }}
                      >
                        {callInfo.name}
                      </button>
                    ))}
                  </p>
                )}
                {refs.length > 0 && (
                  <p className="flex flex-wrap items-center gap-1.5">
                    <span className="font-semibold text-muted-foreground">Referencias:</span>
                    {refs.map((ref, index) => (
                      <button
                        key={index}
                        type="button"
                        {...hover('ref', index)}
                        className={cn('rounded px-1.5 py-0.5 font-mono font-semibold transition-opacity', dimmed(focus, { ref: index }) && 'opacity-40')}
                        style={{ color: refColor(explanation, index) }}
                        title={ref.label}
                      >
                        {ref.formula}
                      </button>
                    ))}
                  </p>
                )}
              </section>

              <div className={cn('grid gap-5', renderAside && 'lg:grid-cols-[minmax(0,1fr)_minmax(0,19rem)]')}>
                <section>
                  <h3 className="flex items-center gap-1.5 text-xs font-semibold tracking-wide text-muted-foreground uppercase">
                    <ListOrdered className="size-3.5" />
                    Cómo la calcula Excel
                  </h3>
                  <ol className="mt-2 space-y-1">
                    {steps.map((step, index) => {
                      const [shown, ...detail] = (step.value ?? '').split(' — ');
                      return (
                        <li
                          key={index}
                          {...(step.call !== undefined ? hover('call', step.call) : {})}
                          className={cn('grid grid-cols-[auto_minmax(0,1fr)_auto] gap-x-3 rounded-md px-2 py-1.5 transition-colors hover:bg-muted/60', step.call !== undefined && dimmed(focus, { call: step.call }) && 'opacity-40')}
                        >
                          <span className="pt-px text-xs text-muted-foreground tabular-nums">{index + 1}.</span>
                          <div className="min-w-0">
                            <code className="font-mono text-[13px] font-semibold" style={step.call !== undefined ? { color: callColor(explanation, step.call) } : undefined}>
                              {step.expr}
                            </code>
                            <p className="text-xs text-muted-foreground">{step.action}</p>
                          </div>
                          <span className={cn('pt-px font-mono text-[13px] tabular-nums', step.error ? 'text-red-700' : 'font-semibold')} title={detail.join(' — ') || undefined}>
                            {shown || '—'}
                          </span>
                        </li>
                      );
                    })}
                  </ol>
                </section>
                {renderAside?.(explanation)}
              </div>

              {notes.length > 0 && (
                <ul className="space-y-1.5 rounded-lg bg-muted/50 p-3 text-sm">
                  {notes.map((note, index) => (
                    <li key={index} className="flex gap-2">
                      {isWarning(note) ? <TriangleAlert className="mt-0.5 size-4 shrink-0 text-amber-600" /> : <Info className="mt-0.5 size-4 shrink-0 text-[#107c41]" />}
                      <span>{note}</span>
                    </li>
                  ))}
                </ul>
              )}
            </>
          )}
        </>
      )}

      {onInsert && (
        <div className="flex justify-end border-t pt-3">
          <Button type="button" disabled={!ok} onClick={() => onInsert(formula)}>
            <CornerDownLeft />
            {insertLabel ?? 'Insertar en la celda'}
          </Button>
        </div>
      )}
    </div>
  );
}
