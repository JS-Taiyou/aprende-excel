/**
 * API pública del intérprete de VBA paso a paso para "Aprende Excel".
 * La interfaz llama a MacroRunner.next() en un bucle con pausas, repinta la hoja
 * tras cada evento y responde a los cuadros de diálogo con respond().
 */
export type { VbaCompileResult, StepEvent, MacroRunnerOptions, RunResult } from './runtime';

export { compileVba, MacroRunner, runMacroSync } from './runtime';
