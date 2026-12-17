/**
 * Editor de VBA con depurador: editar el módulo, ejecutar la macro de corrido o paso
 * a paso (la hoja se actualiza después de cada línea), ver las variables y la salida
 * (Inmediato) y responder a MsgBox / InputBox.
 */
import { useEffect, useMemo, useRef, useState, useSyncExternalStore, type KeyboardEvent } from 'react';
import { Play, RotateCcw, Square, StepForward } from 'lucide-react';
import { compileVba, MacroRunner, type StepEvent } from '../../engine/vba';
import type { ExerciseSession } from '../../engine/retos/session';
import { useExcelT } from '../../lib/use-t';
import { cn } from '@/lib/utils';

export interface VbaEditorProps {
  session: ExerciseSession;
}

type Phase = 'idle' | 'running' | 'paused' | 'done' | 'error';

type PendingDialog =
  | { kind: 'msgbox'; text: string; title: string; buttons: 'ok' | 'yesNo' | 'yesNoCancel'; respond: (result: 'ok' | 'yes' | 'no' | 'cancel') => void }
  | { kind: 'inputbox'; prompt: string; defaultValue: string; respond: (text: string | null) => void };

const SPEEDS = [
  { id: 'lento', label: 'Lento', ms: 650 },
  { id: 'normal', label: 'Normal', ms: 260 },
  { id: 'rapido', label: 'Rápido', ms: 60 },
];

const LINE_HEIGHT = 20;

export function VbaEditor({ session }: VbaEditorProps) {
  useSyncExternalStore(session.subscribe, session.getVersion, session.getVersion);
  const t = useExcelT();
  const code = session.vbaCode;

  const [phase, setPhase] = useState<Phase>('idle');
  const [currentLine, setCurrentLine] = useState(0);
  const [variables, setVariables] = useState<Array<{ name: string; value: string; type: string }>>([]);
  const [output, setOutput] = useState<string[]>([]);
  const [error, setError] = useState<{ message: string; line: number } | null>(null);
  const [dialog, setDialog] = useState<PendingDialog | null>(null);
  const [speed, setSpeed] = useState(SPEEDS[1].ms);
  const [procedure, setProcedure] = useState('');

  const runnerRef = useRef<MacroRunner | null>(null);
  const timerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const autoRef = useRef(false);
  const speedRef = useRef(speed);
  speedRef.current = speed;
  const phaseRef = useRef<Phase>('idle');
  phaseRef.current = phase;
  const bookRef = useRef(session.book);
  const outputRef = useRef<HTMLDivElement>(null);

  const compiled = useMemo(() => compileVba(code), [code]);
  const procedures = compiled.procedures;
  const entry = session.exercise.vba?.entryPoint ?? '';
  const chosen = procedure && procedures.some(p => p.toLowerCase() === procedure.toLowerCase()) ? procedure : (procedures.some(p => p.toLowerCase() === entry.toLowerCase()) ? entry : (procedures[0] ?? ''));

  const lines = code.split('\n');
  const lineCount = Math.max(lines.length, 12);

  useEffect(() => {
    outputRef.current?.scrollTo({ top: outputRef.current.scrollHeight });
  }, [output]);

  // El libro se reemplazó (deshacer, reiniciar, otra hoja): se abandona la ejecución.
  useEffect(() => {
    if (phaseRef.current !== 'idle' && runnerRef.current && bookRef.current !== session.book) stopAll();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [session.book]);

  useEffect(
    () => () => {
      if (timerRef.current) clearTimeout(timerRef.current);
      runnerRef.current?.stop();
    },
    [],
  );

  function clearTimer(): void {
    if (timerRef.current) {
      clearTimeout(timerRef.current);
      timerRef.current = null;
    }
  }

  function stopAll(): void {
    clearTimer();
    runnerRef.current?.stop();
    runnerRef.current = null;
    autoRef.current = false;
    setDialog(null);
    setPhase('idle');
    setCurrentLine(0);
    setVariables([]);
    session.refresh();
  }

  /** Procesa el siguiente evento del intérprete. */
  const stepRef = useRef<() => void>(() => undefined);
  stepRef.current = () => {
    const runner = runnerRef.current;
    if (!runner) return;
    if (runner.dirty) {
      runner.dirty = false;
      session.refresh();
    }
    const ev: StepEvent = runner.next();
    const continueRun = () => {
      if (autoRef.current) timerRef.current = setTimeout(() => stepRef.current(), speedRef.current);
      else stepRef.current();
    };
    switch (ev.kind) {
      case 'line':
        setCurrentLine(ev.line);
        setPhase(autoRef.current ? 'running' : 'paused');
        setVariables(runner.variables());
        if (autoRef.current) timerRef.current = setTimeout(() => stepRef.current(), speedRef.current);
        return;
      case 'output':
        setOutput(prev => [...prev, ev.text]);
        return void stepRef.current();
      case 'msgbox':
        setDialog({ kind: 'msgbox', text: ev.text, title: ev.title, buttons: ev.buttons, respond: result => {
          ev.respond(result);
          setDialog(null);
          continueRun();
        } });
        return;
      case 'inputbox':
        setDialog({ kind: 'inputbox', prompt: ev.prompt, defaultValue: ev.defaultValue, respond: text => {
          ev.respond(text);
          setDialog(null);
          continueRun();
        } });
        return;
      case 'done':
        runnerRef.current = null;
        autoRef.current = false;
        setPhase('done');
        setVariables(runner.variables());
        session.refresh();
        return;
      case 'error':
        runnerRef.current = null;
        autoRef.current = false;
        setError({ message: ev.message, line: ev.line });
        setCurrentLine(ev.line);
        setPhase('error');
        session.refresh();
        return;
    }
  };

  /** Prepara una ejecución. Devuelve false si el módulo no compila. */
  const begin = (): boolean => {
    if (runnerRef.current) stopAll();
    setError(null);
    setCurrentLine(0);
    setVariables([]);
    if (!chosen) {
      setError({ message: 'Escribe al menos un procedimiento Sub … End Sub.', line: 0 });
      setPhase('error');
      return false;
    }
    const runner = new MacroRunner(session.book, code);
    const result = runner.compile();
    if (!result.ok) {
      setError({ message: result.error ?? 'Error de compilación.', line: result.line ?? 0 });
      setCurrentLine(result.line ?? 0);
      setPhase('error');
      return false;
    }
    try {
      runner.start(chosen);
    } catch (e) {
      setError({ message: e instanceof Error ? e.message : String(e), line: 0 });
      setPhase('error');
      return false;
    }
    session.checkpoint();
    bookRef.current = session.book;
    runnerRef.current = runner;
    return true;
  };

  const runAll = () => {
    if (!begin()) return;
    autoRef.current = true;
    stepRef.current();
  };

  const stepOnce = () => {
    if (!runnerRef.current) {
      if (!begin()) return;
    }
    autoRef.current = false;
    stepRef.current();
  };

  const onCodeKeyDown = (event: KeyboardEvent<HTMLTextAreaElement>) => {
    const target = event.currentTarget;
    if (event.key === 'Tab') {
      event.preventDefault();
      const { selectionStart, selectionEnd } = target;
      session.setVbaCode(code.slice(0, selectionStart) + '    ' + code.slice(selectionEnd));
      requestAnimationFrame(() => target.setSelectionRange(selectionStart + 4, selectionStart + 4));
    } else if (event.key === 'Enter') {
      // Conserva la sangría de la línea actual.
      event.preventDefault();
      const { selectionStart, selectionEnd, value } = target;
      const lineStart = value.lastIndexOf('\n', selectionStart - 1) + 1;
      const indent = /^\s*/.exec(value.slice(lineStart, selectionStart))?.[0] ?? '';
      session.setVbaCode(value.slice(0, selectionStart) + '\n' + indent + value.slice(selectionEnd));
      requestAnimationFrame(() => target.setSelectionRange(selectionStart + 1 + indent.length, selectionStart + 1 + indent.length));
    }
  };

  const status =
    phase === 'running' ? `Ejecutando ${chosen}… (línea ${currentLine})` : phase === 'paused' ? `En pausa en la línea ${currentLine}` : phase === 'done' ? `${chosen} terminó sin errores` : phase === 'error' ? 'Error' : compiled.ok ? 'Módulo compilado' : compiled.error ?? '';

  const tool = 'flex items-center gap-1.5 rounded px-2 py-1 text-xs font-medium text-gray-200 transition-colors hover:bg-white/10 disabled:cursor-not-allowed disabled:opacity-40';

  return (
    <div className="relative flex h-full min-h-0 flex-col text-[13px]">
      {/* Barra de herramientas */}
      <div className="flex h-9 shrink-0 items-center gap-1.5 border-b border-white/10 bg-[#2a2a2a] px-2">
        <button type="button" className={cn(tool, 'bg-[#107c41] text-white hover:bg-[#0b5a2e]')} disabled={phase === 'running'} onClick={runAll} title={t('Ejecutar')}>
          <Play className="h-3.5 w-3.5" />
          {t('Ejecutar')}
        </button>
        <button type="button" className={tool} disabled={phase === 'running' || !!dialog} onClick={stepOnce} title={t('Paso a paso')}>
          <StepForward className="h-3.5 w-3.5" />
          {t('Paso a paso')}
        </button>
        <button type="button" className={tool} disabled={phase === 'idle'} onClick={stopAll} title={t('Detener')}>
          <Square className="h-3.5 w-3.5" />
          {t('Detener')}
        </button>
        <button type="button" className={tool} disabled={phase === 'idle' && output.length === 0} onClick={stopAll} title={t('Reiniciar')}>
          <RotateCcw className="h-3.5 w-3.5" />
          {t('Reiniciar')}
        </button>
        <span className="mx-1 h-5 w-px bg-white/15" />
        <label className="flex items-center gap-1.5 text-xs text-gray-400">
          Procedimiento
          <select value={chosen} onChange={event => setProcedure(event.target.value)} className="h-6 rounded border border-white/15 bg-[#1e1e1e] px-1 font-mono text-xs text-gray-100">
            {procedures.map(name => (
              <option key={name} value={name}>
                {name}
              </option>
            ))}
          </select>
        </label>
        <label className="ml-1 flex items-center gap-1.5 text-xs text-gray-400">
          Velocidad
          <select value={speed} onChange={event => setSpeed(Number(event.target.value))} className="h-6 rounded border border-white/15 bg-[#1e1e1e] px-1 text-xs text-gray-100">
            {SPEEDS.map(item => (
              <option key={item.id} value={item.ms}>
                {item.label}
              </option>
            ))}
          </select>
        </label>
      </div>

      <div className="flex min-h-0 flex-1 flex-col">
        {/* Código */}
        <div className="min-h-0 flex-[3] overflow-auto bg-[#1e1e1e]">
          <div className="flex min-h-full">
            <div className="w-12 shrink-0 select-none py-2 text-right font-mono text-xs leading-5 text-gray-500" aria-hidden="true">
              {Array.from({ length: lineCount }, (_, i) => (
                <div key={i} className={cn('pr-2', i + 1 === currentLine && phase !== 'idle' && 'bg-[#365f4a] text-white')}>
                  {i + 1}
                </div>
              ))}
            </div>
            <div className="relative min-w-0 flex-1">
              {/* Resaltado de la línea en ejecución, detrás del área de texto (transparente). */}
              <div className="pointer-events-none absolute inset-0" aria-hidden="true">
                {phase !== 'idle' && currentLine > 0 && <div className={cn('absolute right-0 left-0', phase === 'error' ? 'bg-red-500/25' : 'bg-[#365f4a]/45')} style={{ top: 8 + (currentLine - 1) * LINE_HEIGHT, height: LINE_HEIGHT }} />}
              </div>
              <textarea
                aria-label={t('Editor de VBA')}
                value={code}
                spellCheck={false}
                autoComplete="off"
                autoCapitalize="off"
                rows={lineCount}
                onChange={event => {
                  if (phaseRef.current !== 'idle') stopAll();
                  session.setVbaCode(event.target.value);
                }}
                onKeyDown={onCodeKeyDown}
                className="relative block w-full resize-none bg-transparent py-2 pr-3 pl-2 font-mono text-xs leading-5 text-gray-100 outline-none selection:bg-[#365f4a]"
                style={{ lineHeight: `${LINE_HEIGHT}px` }}
              />
            </div>
          </div>
        </div>

        {/* Variables e Inmediato */}
        <div className="flex h-[38%] min-h-[120px] shrink-0 border-t border-white/10">
          <div className="flex min-w-0 flex-1 flex-col border-r border-white/10 bg-[#252525]">
            <div className="flex h-6 shrink-0 items-center bg-[#2f3b33] px-2 text-[11px] font-semibold tracking-wide text-gray-200 uppercase">{t('Variables')}</div>
            <div className="min-h-0 flex-1 overflow-auto">
              <table className="w-full font-mono text-xs">
                <tbody>
                  {variables.length === 0 ? (
                    <tr>
                      <td colSpan={3} className="px-2 py-2 text-gray-500">
                        {phase === 'idle' ? 'Las variables aparecen al ejecutar la macro.' : 'Sin variables visibles.'}
                      </td>
                    </tr>
                  ) : (
                    variables.map((variable, i) => (
                      <tr key={`${variable.name}-${i}`} className="border-b border-white/5">
                        <td className="px-2 py-0.5 text-gray-300">{variable.name}</td>
                        <td className="px-2 py-0.5 text-amber-200">{variable.value}</td>
                        <td className="px-2 py-0.5 text-gray-500">{variable.type}</td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
          <div className="flex min-w-0 flex-1 flex-col bg-[#252525]">
            <div className="flex h-6 shrink-0 items-center bg-[#2f3b33] px-2 text-[11px] font-semibold tracking-wide text-gray-200 uppercase">{t('Inmediato')}</div>
            <div ref={outputRef} className="min-h-0 flex-1 overflow-auto px-2 py-1 font-mono text-xs leading-5 text-gray-200">
              {output.length === 0 ? <p className="text-gray-500">Aquí aparece lo que la macro imprime con Debug.Print.</p> : output.map((line, i) => <div key={i}>{line}</div>)}
            </div>
          </div>
        </div>
      </div>

      {/* Barra de estado */}
      <div className={cn('flex h-6 shrink-0 items-center gap-3 px-2 text-[11px]', phase === 'error' ? 'bg-red-900/70 text-red-100' : 'bg-[#107c41] text-white')}>
        <span className="font-medium">{status}</span>
        {error && <span className="truncate">Línea {error.line || '—'}: {error.message}</span>}
      </div>

      {/* MsgBox / InputBox */}
      {dialog && (
        <div className="absolute inset-0 z-20 flex items-center justify-center bg-black/45 p-4">
          <div role="dialog" aria-modal="true" aria-label="Microsoft Excel" className="w-full max-w-sm overflow-hidden rounded-lg border border-border bg-white text-foreground shadow-2xl">
            <div className="bg-[#107c41] px-3 py-1.5 text-xs font-semibold text-white">{dialog.kind === 'msgbox' ? dialog.title : 'Entrada'}</div>
            <p className="px-4 py-5 text-center text-sm whitespace-pre-line">{dialog.kind === 'msgbox' ? dialog.text : dialog.prompt}</p>
            {dialog.kind === 'inputbox' && (
              <form
                id="xl-inputbox"
                className="px-4 pb-3"
                onSubmit={event => {
                  event.preventDefault();
                  dialog.respond((event.currentTarget.elements.namedItem('value') as HTMLInputElement).value);
                }}
              >
                <input name="value" defaultValue={dialog.defaultValue} autoFocus className="h-8 w-full rounded border border-input px-2 text-sm focus:border-[#107c41] focus:outline-none" />
              </form>
            )}
            <div className="flex justify-center gap-2 px-4 py-3">
              {dialog.kind === 'msgbox' ? (
                dialog.buttons === 'ok' ? (
                  <DialogButton primary onClick={() => dialog.respond('ok')}>
                    {t('Aceptar')}
                  </DialogButton>
                ) : (
                  <>
                    <DialogButton primary onClick={() => dialog.respond('yes')}>
                      Sí
                    </DialogButton>
                    <DialogButton onClick={() => dialog.respond('no')}>No</DialogButton>
                    {dialog.buttons === 'yesNoCancel' && <DialogButton onClick={() => dialog.respond('cancel')}>{t('Cancelar')}</DialogButton>}
                  </>
                )
              ) : (
                <>
                  <DialogButton primary type="submit" form="xl-inputbox">
                    {t('Aceptar')}
                  </DialogButton>
                  <DialogButton onClick={() => dialog.respond(null)}>{t('Cancelar')}</DialogButton>
                </>
              )}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

function DialogButton({ primary, type, form, onClick, children }: { primary?: boolean; type?: 'button' | 'submit'; form?: string; onClick?: () => void; children: string }) {
  return (
    <button type={type ?? 'button'} form={form} onClick={onClick} className={cn('h-8 min-w-20 rounded-md px-3 text-sm font-medium', primary ? 'bg-[#107c41] text-white hover:bg-[#0b5a2e]' : 'border border-input bg-white text-foreground hover:bg-muted')}>
      {children}
    </button>
  );
}
