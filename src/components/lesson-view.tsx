/**
 * Vista de una lección: panel izquierdo con teoría y reto, panel derecho con el
 * simulador de Excel. El simulador (`workbench`) lo aporta el componente padre.
 */
import { useEffect, useState } from 'react';
import type { ReactNode } from 'react';
import {
  ArrowLeft,
  ArrowRight,
  BookOpen,
  CheckCircle2,
  ChevronDown,
  Circle,
  Clock,
  Lightbulb,
  ListChecks,
  RotateCcw,
  Star,
  TriangleAlert,
} from 'lucide-react';
import type { Lesson } from '../../shared/lesson';
import { CATEGORY_LABEL, LEVEL_LABEL } from '../../shared/lesson';
import type { Level } from '../../shared/lesson';
import type { ExerciseSession } from '../engine/retos/session';
import { applySolution } from '../engine/retos/solutions';
import type { AppProfile } from '../engine/profile';
import { CodeBlock, Markdown, Tip } from '../lib/markdown';
import { useExcelT } from '../lib/use-t';
import { cn } from '../lib/utils';
import { Button } from './ui/button';
import { Collapsible, CollapsibleContent, CollapsibleTrigger } from './ui/collapsible';

export interface LessonViewProps {
  lesson: Lesson;
  /** Nulo cuando la lección no tiene reto práctico. */
  session: ExerciseSession | null;
  profile: AppProfile;
  completed: boolean;
  favorite: boolean;
  onToggleFavorite: () => void;
  onBack: () => void;
  /** Siguiente lección del catálogo, si la hay. */
  onNext: (() => void) | null;
  /** Simulador de Excel; se muestra en el panel derecho. */
  workbench: ReactNode;
}

const GREEN_BUTTON = 'bg-brand text-white hover:bg-brand-dark';

const LEVEL_DOT_COLOR: Record<Level, string> = {
  basico: 'bg-emerald-500',
  intermedio: 'bg-amber-500',
  avanzado: 'bg-purple-500',
};

export function LessonView(props: LessonViewProps): ReactNode {
  const { lesson, session, profile, completed, favorite, onToggleFavorite, onBack, onNext, workbench } = props;
  const t = useExcelT();

  // Pasos de teoría: el primero abierto por defecto.
  const [openSteps, setOpenSteps] = useState<Record<number, boolean>>({ 0: true });
  const [hintsShown, setHintsShown] = useState(0);
  const [confirming, setConfirming] = useState(false);
  const [applyError, setApplyError] = useState<string | null>(null);
  const [solutionApplied, setSolutionApplied] = useState(false);
  const [solutionOpen, setSolutionOpen] = useState(false);

  // Al cambiar de lección se restablece todo el estado local.
  useEffect(() => {
    setOpenSteps({ 0: true });
    setHintsShown(0);
    setConfirming(false);
    setApplyError(null);
    setSolutionApplied(false);
    setSolutionOpen(false);
  }, [lesson.id]);

  // Comprobaciones en vivo: la sesión notifica sus cambios y el padre repinta.
  const results = session ? session.check() : [];
  const passed = results.filter(r => r.ok).length;
  const solved = session ? session.solved : false;
  const hints = session?.exercise.hints ?? [];
  const allHintsShown = hints.length > 0 && hintsShown >= hints.length;
  const solutionText = session?.exercise.solution ?? null;
  const hasSolutionOps = !!lesson.solution?.length;
  const vba = session?.exercise.vba ?? null;

  function handleApplySolution(): void {
    if (!session || !lesson.solution) return;
    try {
      applySolution(session, lesson.solution);
      setApplyError(null);
      setSolutionApplied(true);
    } catch (error) {
      setApplyError(error instanceof Error ? error.message : String(error));
    } finally {
      setConfirming(false);
    }
  }

  return (
    <div className="flex h-full min-h-0 flex-col overflow-y-auto lg:flex-row lg:overflow-hidden">
      {/* Panel de la lección */}
      <div className="min-w-0 lg:w-[46%] lg:min-w-[400px] lg:overflow-y-auto">
        <div className="mx-auto max-w-[72ch] px-5 py-6 lg:py-8">
          {/* Encabezado */}
          <header>
            <div className="flex items-center justify-between gap-2">
              <Button type="button" variant="ghost" size="sm" onClick={onBack} className="-ml-2 text-muted-foreground hover:text-foreground">
                <ArrowLeft aria-hidden />
                Catálogo
              </Button>
              <div className="flex items-center gap-1">
                {completed && (
                  <span className="mr-1 inline-flex items-center gap-1 text-xs font-medium text-brand-dark">
                    <CheckCircle2 className="size-3.5" aria-hidden />
                    Completada
                  </span>
                )}
                <Button
                  type="button"
                  variant="ghost"
                  size="icon-sm"
                  onClick={onToggleFavorite}
                  aria-label={favorite ? 'Quitar de favoritos' : 'Agregar a favoritos'}
                  aria-pressed={favorite}
                >
                  <Star className={cn('size-4', favorite ? 'fill-amber-400 text-amber-500' : 'text-muted-foreground')} aria-hidden />
                </Button>
              </div>
            </div>

            <div className="mt-3 text-xs font-medium uppercase tracking-[0.12em] text-brand-dark">
              {CATEGORY_LABEL[lesson.category]}
            </div>

            <h1 className="mt-1.5 text-2xl font-semibold tracking-tight sm:text-[28px]">{lesson.title}</h1>
            <p className="mt-2 text-[15px] leading-relaxed text-muted-foreground">{lesson.summary}</p>

            <div className="mt-3 flex flex-wrap items-center gap-x-2 gap-y-1 text-xs text-muted-foreground">
              <span
                className={cn('size-1.5 rounded-full', LEVEL_DOT_COLOR[lesson.level])}
                title={LEVEL_LABEL[lesson.level]}
                aria-label={LEVEL_LABEL[lesson.level]}
              />
              <span aria-hidden>·</span>
              <span className="inline-flex items-center gap-1">
                <Clock className="size-3" aria-hidden />
                {lesson.duration} min
              </span>
            </div>
          </header>

          {/* Teoría */}
          <section className="mt-8">
            <div className="flex items-center justify-between">
              <h2 className="text-base font-semibold tracking-tight">Teoría</h2>
              <div className="flex gap-1">
                <Button
                  type="button"
                  variant="ghost"
                  size="xs"
                  className="text-muted-foreground"
                  onClick={() => setOpenSteps(Object.fromEntries(lesson.steps.map((_, i) => [i, true])))}
                >
                  Expandir todo
                </Button>
                <Button
                  type="button"
                  variant="ghost"
                  size="xs"
                  className="text-muted-foreground"
                  onClick={() => setOpenSteps({})}
                >
                  Contraer todo
                </Button>
              </div>
            </div>
            <ol className="mt-4">
              {lesson.steps.map((step, i) => {
                const open = !!openSteps[i];
                const isLast = i === lesson.steps.length - 1;
                return (
                  <li key={`${lesson.id}-${i}`} className="relative grid grid-cols-[28px_minmax(0,1fr)] gap-x-3">
                    <div className="relative flex justify-center">
                      <span
                        className={cn(
                          'flex size-6 items-center justify-center rounded-full text-xs font-semibold',
                          open ? 'bg-brand text-white' : 'bg-muted text-muted-foreground',
                        )}
                      >
                        {i + 1}
                      </span>
                      {!isLast && <span className="absolute top-7 -bottom-3 left-[13px] w-px bg-border" />}
                    </div>
                    <Collapsible
                      open={open}
                      onOpenChange={next => setOpenSteps(previous => ({ ...previous, [i]: next }))}
                    >
                      <CollapsibleTrigger asChild>
                        <button
                          type="button"
                          className={cn('flex w-full items-start gap-2 py-2.5 text-left', i === 0 && 'pt-1')}
                          aria-expanded={open}
                        >
                          <ChevronDown
                            className={cn('size-4 shrink-0 text-muted-foreground transition-transform', !open && '-rotate-90')}
                            aria-hidden
                          />
                          <span
                            className={cn(
                              'min-w-0 flex-1 text-sm font-medium leading-6',
                              open ? 'text-foreground' : 'text-muted-foreground',
                            )}
                          >
                            {step.title}
                          </span>
                        </button>
                      </CollapsibleTrigger>
                      <CollapsibleContent>
                        <div className="pb-5">
                          <Markdown text={step.text} profile={profile} />
                          {step.code && <CodeBlock code={step.code} language={step.language ?? 'formula'} profile={profile} />}
                          {step.tip && (
                            <Tip>
                              <Markdown text={step.tip} profile={profile} />
                            </Tip>
                          )}
                        </div>
                      </CollapsibleContent>
                    </Collapsible>
                  </li>
                );
              })}
            </ol>
          </section>

          {/* Reto */}
          {!session ? (
            <p className="mt-8 rounded-lg border border-dashed border-border px-4 py-3 text-sm text-muted-foreground">
              Esta lección no tiene reto práctico.
            </p>
          ) : (
            <section className="mt-8">
              <h2 className="text-base font-semibold tracking-tight">Reto</h2>
              <Markdown text={session.exercise.scenario} profile={profile} />
              <ol className="mt-2 list-decimal space-y-1.5 pl-5 text-[15px]">
                {session.exercise.instructions.map((instruction, i) => (
                  <li key={i}>
                    <Markdown text={instruction} profile={profile} />
                  </li>
                ))}
              </ol>
              {vba && (
                <p className="mt-3 rounded-lg bg-muted px-3 py-2 text-sm">
                  Escribe tu macro en el {t('Editor de VBA')} del simulador y ejecútala.
                  {vba.entryPoint && (
                    <>
                      {' '}
                      Debe llamarse <code className="font-mono">{vba.entryPoint}</code>.
                    </>
                  )}
                </p>
              )}

              {/* Comprobaciones en vivo */}
              <div className="mt-4 rounded-lg bg-muted/50 p-4">
                <div className="flex items-center justify-between gap-2">
                  <h3 className="flex items-center gap-1.5 text-sm font-semibold">
                    <ListChecks className="size-4 text-muted-foreground" aria-hidden />
                    Comprobaciones
                  </h3>
                  <span className="text-xs tabular-nums text-muted-foreground">
                    {passed} / {results.length}
                  </span>
                </div>
                <ul className="mt-3 space-y-2.5">
                  {results.map((result, i) => (
                    <li key={i} className="flex gap-2 text-sm">
                      {result.ok ? (
                        <CheckCircle2 className="mt-0.5 size-4 shrink-0 text-brand" aria-hidden />
                      ) : (
                        <Circle className="mt-0.5 size-4 shrink-0 text-muted-foreground/40" aria-hidden />
                      )}
                      <div className={cn('min-w-0', result.ok ? 'text-foreground' : 'text-muted-foreground')}>
                        <Markdown text={result.description} profile={profile} />
                        {!result.ok && result.hint && (
                          <p className="mt-0.5 text-xs leading-relaxed text-muted-foreground">{result.hint}</p>
                        )}
                      </div>
                    </li>
                  ))}
                </ul>
              </div>

              {/* Pistas progresivas */}
              {hints.length > 0 && (
                <div className="mt-3">
                  {hintsShown < hints.length && (
                    <Button type="button" variant="outline" size="sm" onClick={() => setHintsShown(n => n + 1)}>
                      <Lightbulb aria-hidden />
                      Mostrar pista ({hintsShown + 1} de {hints.length})
                    </Button>
                  )}
                  {hintsShown > 0 && (
                    <div className="mt-2 space-y-2">
                      {hints.slice(0, hintsShown).map((hint, i) => (
                        <Tip key={i}>
                          <p className="text-xs font-semibold text-brand-dark">Pista {i + 1}</p>
                          <Markdown text={hint} profile={profile} />
                        </Tip>
                      ))}
                    </div>
                  )}
                </div>
              )}

              {/* Acciones del reto */}
              <div className="mt-4 flex flex-wrap items-center gap-2">
                <Button
                  type="button"
                  variant={allHintsShown ? 'default' : 'outline'}
                  className={allHintsShown ? GREEN_BUTTON : undefined}
                  onClick={() => session.reset()}
                >
                  <RotateCcw aria-hidden />
                  {t('Reiniciar hoja')}
                </Button>
                {hasSolutionOps && !confirming && (
                  <Button type="button" variant="secondary" onClick={() => setConfirming(true)}>
                    Aplicar solución
                  </Button>
                )}
              </div>
              {confirming && (
                <div className="mt-2 flex flex-wrap items-center gap-2 rounded-lg bg-amber-50 px-3 py-2 text-sm text-amber-900 dark:bg-amber-400/10 dark:text-amber-200">
                  <span className="min-w-0 flex-1">Esto escribirá la respuesta en la hoja y revela la solución.</span>
                  <Button type="button" size="xs" className={GREEN_BUTTON} onClick={handleApplySolution}>
                    Sí, mostrar
                  </Button>
                  <Button type="button" size="xs" variant="ghost" onClick={() => setConfirming(false)}>
                    Cancelar
                  </Button>
                </div>
              )}
              {applyError && (
                <div className="mt-2 flex items-start gap-2 rounded-lg bg-destructive/10 px-3 py-2 text-sm text-destructive" role="alert">
                  <TriangleAlert className="mt-0.5 size-4 shrink-0" aria-hidden />
                  <span className="min-w-0">{applyError}</span>
                </div>
              )}

              {/* Explicación de la solución */}
              {solutionText && solutionApplied && (
                <div className="mt-3 rounded-lg bg-muted/50 p-4">
                  <p className="text-xs font-semibold tracking-wide text-muted-foreground uppercase">Solución</p>
                  <Markdown text={solutionText} profile={profile} />
                </div>
              )}
              {solutionText && !solutionApplied && (
                <Collapsible open={solutionOpen} onOpenChange={setSolutionOpen} className="mt-2">
                  <CollapsibleTrigger asChild>
                    <Button type="button" variant="ghost" size="sm" className="-ml-2 text-muted-foreground hover:text-foreground">
                      <BookOpen aria-hidden />
                      Ver explicación de la solución
                      <ChevronDown className={cn('transition-transform', !solutionOpen && '-rotate-90')} aria-hidden />
                    </Button>
                  </CollapsibleTrigger>
                  <CollapsibleContent>
                    <div className="mt-1 rounded-lg bg-muted/50 p-4">
                      <Markdown text={solutionText} profile={profile} />
                    </div>
                  </CollapsibleContent>
                </Collapsible>
              )}

              {/* Reto superado */}
              {solved && (
                <div className="mt-4 rounded-lg bg-brand-soft p-4 dark:bg-brand/10">
                  <p className="flex items-center gap-2 text-base font-semibold text-brand-dark">
                    <CheckCircle2 className="size-5 text-brand" aria-hidden />
                    ¡Reto superado!
                  </p>
                  {solutionText && !solutionApplied && (
                    <div className="mt-2 text-sm">
                      <Markdown text={solutionText} profile={profile} />
                    </div>
                  )}
                  {onNext && (
                    <Button type="button" onClick={onNext} className={cn('mt-3', GREEN_BUTTON)}>
                      Siguiente lección
                      <ArrowRight aria-hidden />
                    </Button>
                  )}
                </div>
              )}
            </section>
          )}
        </div>
      </div>

      {/* Simulador de Excel */}
      <div className="flex w-full shrink-0 flex-col border-t border-border lg:h-full lg:min-h-0 lg:flex-1 lg:border-t-0 lg:border-l">
        <div className="h-full min-h-[560px] lg:min-h-0">{workbench}</div>
      </div>
    </div>
  );
}
