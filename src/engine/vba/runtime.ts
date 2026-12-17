/**
 * Intérprete de VBA paso a paso sobre el libro simulado. Implementa un generador
 * reanudable: cada instrucción emite un evento de línea antes de ejecutarse y los
 * cuadros de diálogo (MsgBox/InputBox) suspenden la ejecución hasta que la interfaz
 * responde. `MacroRunner` expone el protocolo de eventos y `runMacroSync` ejecuta
 * hasta el final recalculando el libro tras cada instrucción.
 */
import { recalcBook, evaluateText } from '../evaluator/evaluator';
import { scalar, type EvalResult } from '../evaluator/functions';
import { parseA1, type RangeRef } from '../model/refs';
import { getCell, resolveRange } from '../model/sheet';
import type { Book } from '../model/types';
import { lexLines, VbaSyntaxError } from './tokens';
import { parseProgram, type Expr, type ProcDecl, type Program, type RawArg, type Stmt } from './parser';
import {
  arrayElement,
  BUILTIN_CONSTS,
  findBuiltin,
  type BuiltinCtx,
  type DialogAnswer,
  type RtEvent,
  type RtGen,
} from './builtins';
import {
  callMember,
  cellValueToVba,
  getMember,
  makeRange,
  objDesc,
  rangeGetValue,
  resolveRangeText,
  setMember,
  worksheetFunctionCall,
  WORKSHEET_FUNCTION_NAMES,
  type MemberArg,
  type ObjCtx,
  type VbaObj,
} from './objects';
import {
  baseErrorText,
  coerceToType,
  compareOp,
  EMPTY,
  EndProgramSignal,
  errorText,
  ExitSignal,
  likeMatch,
  logicalOp,
  mkArray,
  mkBool,
  mkDate,
  mkNum,
  mkStr,
  notOp,
  NULLV,
  NOTHING,
  numToStr,
  binOp,
  rtErr,
  StepLimitError,
  toBool,
  toDisplay,
  toNumber,
  toVStr,
  typeName,
  VbaCompileError,
  VbaRuntimeError,
  type VbaArray,
  type VbaValue,
} from './values';

// ───────────── tipos públicos ─────────────

export interface VbaCompileResult {
  ok: boolean;
  error?: string;
  line?: number;
  procedures: string[];
}

export type StepEvent =
  | { kind: 'line'; line: number }
  | { kind: 'output'; text: string }
  | { kind: 'msgbox'; text: string; title: string; buttons: 'ok' | 'yesNo' | 'yesNoCancel'; respond(result: 'ok' | 'yes' | 'no' | 'cancel'): void }
  | { kind: 'inputbox'; prompt: string; title: string; defaultValue: string; respond(text: string | null): void }
  | { kind: 'done' }
  | { kind: 'error'; message: string; line: number };

export interface MacroRunnerOptions {
  now?: Date;
  selection?: string;
  activeCell?: string;
}

export interface RunResult {
  ok: boolean;
  error?: string;
  line?: number;
}

export interface SyncHooks {
  now?: Date;
  onMsgBox?: (text: string, buttons: 'ok' | 'yesNo' | 'yesNoCancel') => 'ok' | 'yes' | 'no' | 'cancel';
  onInputBox?: (prompt: string, defaultValue: string) => string | null;
  onOutput?: (text: string) => void;
}

// ───────────── constantes de límite ─────────────

const MAX_STEPS = 200_000;
const MAX_DEPTH = 128;

// ───────────── entorno de ejecución ─────────────

interface Slot {
  name: string;
  type: string | null;
  value: VbaValue;
  constant?: boolean;
  arrayFixed?: boolean;
}

interface Frame {
  proc: ProcDecl;
  locals: Map<string, Slot>;
  withStack: VbaObj[];
  errorHandler: 'none' | 'resumeNext' | number;
  lastErrorStmt: number;
  lastErrorNext: number;
  hasLastError: boolean;
}

interface EvalArg {
  name?: string;
  value: VbaValue;
  slot?: Slot;
}

function isObjectish(type: string | null): boolean {
  if (!type) return false;
  const c = type.toLowerCase();
  return c === 'object' || c === 'range' || c === 'worksheet' || c === 'workbook';
}

function flatOf(arr: VbaArray, idx: number[]): number {
  let flat = 0;
  for (let d = 0; d < idx.length; d++) {
    const dim = arr.dims[d];
    const size = dim.hi - dim.lo + 1;
    flat = flat * size + (idx[d] - dim.lo);
  }
  return flat;
}

function defaultForType(type: string | null): VbaValue {
  if (!type) return EMPTY;
  switch (type.toLowerCase()) {
    case 'long':
    case 'integer':
    case 'double':
    case 'single':
    case 'currency':
      return mkNum(0, type as 'long');
    case 'string':
      return mkStr('');
    case 'boolean':
      return mkBool(false);
    case 'date':
      return mkDate(0);
    case 'object':
    case 'range':
    case 'worksheet':
    case 'workbook':
      return NOTHING;
    default:
      return EMPTY;
  }
}

export class Interp {
  readonly book: Book;
  readonly program: Program;
  readonly now: Date;
  readonly compareText: boolean;
  private moduleSlots = new Map<string, Slot>();
  private statics = new Map<string, Slot>();
  private frames: Frame[] = [];
  private errNumValue = 0;
  private errDescValue = '';
  private depth = 0;
  private steps = 0;
  private sel: { sheet: Book['sheets'][number]; ref: RangeRef };
  private ac: { sheet: Book['sheets'][number]; pos: { row: number; col: number } };
  /** Portapapeles de Copy/Cut sin destino (visible para futuras extensiones). */
  clipboard: { sheet: Book['sheets'][number]; ref: RangeRef; cut: boolean } | null = null;
  private markDirty: () => void;
  private randState = 987654321;

  constructor(book: Book, program: Program, options: MacroRunnerOptions, markDirty: () => void) {
    this.book = book;
    this.program = program;
    this.now = options.now ?? new Date();
    this.compareText = program.compareText;
    this.markDirty = markDirty;
    const sheet = book.sheets[book.active] ?? book.sheets[0];
    let ref: RangeRef = { r1: 1, r2: 1, c1: 1, c2: 1 };
    if (options.selection) {
      const r = resolveRange(sheet, options.selection);
      if (r) ref = r;
    }
    this.sel = { sheet, ref };
    let pos = { row: ref.r1, col: ref.c1 };
    if (options.activeCell) {
      const p = parseA1(options.activeCell);
      if (p) pos = { row: p.row, col: p.col };
    }
    this.ac = { sheet, pos };
  }

  // ───────────── contexto de objetos ─────────────

  private buildCtx(): ObjCtx {
    const self = this;
    return {
      book: self.book,
      now: self.now,
      activeSheet: () => self.book.sheets[self.book.active] ?? self.book.sheets[0],
      selection: () => self.sel,
      setSelection: (sheet, ref) => {
        self.sel = { sheet, ref };
      },
      activeCell: () => self.ac,
      setActiveCell: (sheet, pos) => {
        self.ac = { sheet, pos };
      },
      lazyValue: (sheet, row, col) => self.lazyValue(sheet, row, col),
      markDirty: () => self.markDirty(),
      compareText: self.compareText,
      setClipboard: (c) => {
        self.clipboard = c;
      },
      clearErr: () => {
        self.errNumValue = 0;
        self.errDescValue = '';
      },
      errNumber: () => mkNum(self.errNumValue, 'long'),
      errDescription: () => mkStr(self.errDescValue),
      setErrNumber: (n) => {
        self.errNumValue = n;
      },
      setErrDescription: (d) => {
        self.errDescValue = d;
      },
    };
  }

  private get c(): ObjCtx {
    if (!this.ctxRef) this.ctxRef = this.buildCtx();
    return this.ctxRef;
  }

  private ctxRef: ObjCtx | null = null;

  private get bctx(): BuiltinCtx {
    if (!this.bctxRef) {
      const self = this;
      this.bctxRef = {
        now: self.now,
        rand: () => self.nextRandom(),
        seedRandom: (seed) => {
          self.randState = seed === undefined ? (Date.now() ^ 0x5f3759df) >>> 0 || 1 : Math.floor(Math.abs(seed) * 65536 + 7) || 1;
        },
        errNumber: () => self.errNumValue,
        errDescription: () => self.errDescValue,
        clearErr: () => {
          self.errNumValue = 0;
          self.errDescValue = '';
        },
        compareText: self.compareText,
        deref: (v) => self.derefSync(v),
      };
    }
    return this.bctxRef;
  }

  private bctxRef: BuiltinCtx | null = null;

  private nextRandom(): number {
    // xorshift32 determinista: Randomize con semilla fija da secuencias repetibles.
    let x = this.randState;
    x ^= x << 13;
    x ^= x >>> 17;
    x ^= x << 5;
    x >>>= 0;
    this.randState = x || 0x9e3779b9;
    return this.randState / 0x100000000;
  }

  /** Lee una celda; si es una fórmula aún sin calcular, la evalúa al vuelo. */
  private lazyValue(sheet: Book['sheets'][number], row: number, col: number): VbaValue {
    const cell = getCell(sheet, row, col);
    if (!cell) return EMPTY;
    if (cell.input.startsWith('=') && cell.value === null) {
      const result: EvalResult = evaluateText(sheet, cell.input, { row, col }, this.now);
      return cellValueToVba(scalar(result));
    }
    return cellValueToVba(cell.value);
  }

  // ───────────── arranque ─────────────

  *main(procName: string): RtGen<VbaValue> {
    yield* this.initModule();
    const proc = this.findProc(procName);
    if (!proc) throw new VbaRuntimeError(35, `Sub o Function no definida: «${procName}»`);
    return yield* this.callProc(proc, []);
  }

  private *initModule(): RtGen<void> {
    for (const st of this.program.moduleDecls) {
      if (st.k !== 'decl') continue;
      for (const item of st.items) {
        const key = item.name.toLowerCase();
        if (st.kind === 'const') {
          const slot: Slot = { name: item.name, type: item.type, value: EMPTY, constant: true };
          slot.value = item.constExpr ? yield* this.evalExpr(item.constExpr) : EMPTY;
          this.moduleSlots.set(key, slot);
          continue;
        }
        const slot: Slot = { name: item.name, type: item.type, value: defaultForType(item.type) };
        if (item.dims === 'dynamic') {
          slot.value = mkArray([]);
        } else if (Array.isArray(item.dims)) {
          const dims: Array<{ lo: number; hi: number }> = [];
          for (const d of item.dims) {
            const lo = d.lo ? Math.round(toNumber(this.derefSync(yield* this.evalExpr(d.lo)))) : 0;
            const hi = Math.round(toNumber(this.derefSync(yield* this.evalExpr(d.hi))));
            dims.push({ lo, hi });
          }
          slot.value = mkArray(dims, defaultForType(item.type));
          slot.arrayFixed = true;
        }
        this.moduleSlots.set(key, slot);
      }
    }
  }

  // ───────────── procedimientos ─────────────

  private findProc(name: string): ProcDecl | null {
    const key = name.toLowerCase();
    return this.program.procs.find(p => p.name.toLowerCase() === key) ?? null;
  }

  private *callProc(proc: ProcDecl, slots: Slot[]): RtGen<VbaValue> {
    if (++this.depth > MAX_DEPTH) {
      this.depth--;
      rtErr(28);
    }
    const frame: Frame = {
      proc,
      locals: new Map(),
      withStack: [],
      errorHandler: 'none',
      lastErrorStmt: -1,
      lastErrorNext: -1,
      hasLastError: false,
    };
    // Los slots se registran con el nombre del parámetro; en ByRef son el mismo
    // objeto de la variable del llamador (el alias vive en el mapa, no en el slot).
    proc.params.forEach((p, i) => frame.locals.set(p.name.toLowerCase(), slots[i]));
    if (proc.kind === 'function') {
      const returnSlot: Slot = { name: proc.name, type: proc.returnType, value: defaultForType(proc.returnType) };
      frame.locals.set(proc.name.toLowerCase(), returnSlot);
    }
    this.frames.push(frame);
    try {
      try {
        yield* this.execBlock(proc.body);
      } catch (e) {
        if (e instanceof ExitSignal && (e.what === 'sub' || e.what === 'function')) {
          // Sale del procedimiento: devolver el valor actual de la función.
        } else {
          throw e;
        }
      }
      const ret = frame.locals.get(proc.name.toLowerCase());
      return proc.kind === 'function' && ret ? ret.value : EMPTY;
    } finally {
      this.frames.pop();
      this.depth--;
    }
  }

  private *bindArgs(proc: ProcDecl, rawArgs: RawArg[]): RtGen<Slot[]> {
    const evaluated = yield* this.evalArgs(rawArgs);
    if (evaluated.length > proc.params.length) {
      rtErr(450, `el procedimiento «${proc.name}» admite ${proc.params.length} argumento(s).`);
    }
    const slots: Slot[] = [];
    for (let i = 0; i < proc.params.length; i++) {
      const p = proc.params[i];
      let sup = evaluated[i];
      if (!sup) {
        if (!p.optional) rtErr(449, `el argumento «${p.name}» del procedimiento «${proc.name}» no es opcional.`);
        const defVal = p.hasDefault && p.def ? yield* this.evalExpr(p.def) : EMPTY;
        sup = { value: defVal };
      }
      let slot: Slot;
      if (!p.byVal && sup.slot) {
        slot = sup.slot;
      } else {
        slot = { name: p.name, type: p.type, value: defaultForType(p.type) };
        slot.value = this.bindCoerce(sup.value, p.type);
      }
      slots.push(slot);
    }
    return slots;
  }

  private bindCoerce(value: VbaValue, type: string | null): VbaValue {
    if (value.k === 'obj') {
      if (type === null || isObjectish(type)) return value;
      rtErr(13, `el parámetro espera ${typeName(type)} y se recibió un objeto.`);
    }
    if (type === null) return value;
    if (isObjectish(type)) rtErr(13, `el parámetro espera un objeto y se recibió ${typeName(type)}.`);
    return coerceToType(value, type);
  }

  // ───────────── bloques e instrucciones ─────────────

  private *execBlock(stmts: Stmt[], quiet = false): RtGen<void> {
    let i = 0;
    while (i < stmts.length) {
      const st = stmts[i];
      if (st.k === 'label') {
        i++;
        continue;
      }
      if (++this.steps > MAX_STEPS) throw new StepLimitError();
      if (!quiet) yield { kind: 'line', line: st.line };
      let jump: number | undefined;
      try {
        jump = yield* this.execStmt(st);
      } catch (e) {
        if (e instanceof VbaRuntimeError) {
          if (e.line === undefined) e.line = st.line;
          const frame = this.currentFrame();
          if (frame) {
            if (frame.errorHandler === 'resumeNext') {
              this.applyErr(e);
              i++;
              continue;
            }
            if (typeof frame.errorHandler === 'number') {
              this.applyErr(e);
              frame.hasLastError = true;
              frame.lastErrorStmt = i;
              frame.lastErrorNext = i + 1;
              i = frame.errorHandler;
              continue;
            }
          }
        }
        throw e;
      }
      i = typeof jump === 'number' ? jump : i + 1;
    }
  }

  private *execStmt(st: Stmt): RtGen<number | undefined> {
    switch (st.k) {
      case 'decl':
        yield* this.execDecl(st);
        return undefined;
      case 'assign': {
        const value = yield* this.evalExpr(st.value);
        yield* this.assignTo(st.target, value, st.isSet, st.line);
        return undefined;
      }
      case 'call':
        yield* this.execCall(st.callee, st.args);
        return undefined;
      case 'if-inline': {
        const cond = yield* this.truthy(st.cond);
        if (cond) yield* this.execBlock(st.then, true);
        else if (st.else) yield* this.execBlock(st.else, true);
        return undefined;
      }
      case 'if':
        yield* this.execIfBlock(st);
        return undefined;
      case 'for':
        yield* this.execFor(st);
        return undefined;
      case 'foreach':
        yield* this.execForEach(st);
        return undefined;
      case 'do':
        yield* this.execDo(st);
        return undefined;
      case 'while':
        yield* this.execWhile(st);
        return undefined;
      case 'with':
        yield* this.execWith(st);
        return undefined;
      case 'exit':
        throw new ExitSignal(st.what);
      case 'end-stmt':
        throw new EndProgramSignal();
      case 'on-error': {
        const frame = this.requireFrame();
        frame.errorHandler = st.mode === 'resumeNext' ? 'resumeNext' : st.mode === 'goto0' ? 'none' : st.idx;
        return undefined;
      }
      case 'resume': {
        const frame = this.requireFrame();
        if (!frame.hasLastError) rtErr(20, 'no hay ningún error activo para reanudar.');
        this.errNumValue = 0;
        this.errDescValue = '';
        if (st.mode === 'same') return frame.lastErrorStmt;
        if (st.mode === 'next') return frame.lastErrorNext;
        return st.idx;
      }
      case 'goto':
        return st.idx;
      case 'label':
        return undefined;
      case 'redim':
        yield* this.execRedim(st);
        return undefined;
      case 'erase':
        yield* this.execErase(st);
        return undefined;
      case 'debug-print': {
        let text = '';
        for (const part of st.parts) {
          if (part.sep === ',') text += ' ';
          const v = this.derefSync(yield* this.evalExpr(part.expr));
          text += toDisplay(v);
        }
        yield { kind: 'output', text: st.trailing ? text : `${text}\n` };
        return undefined;
      }
      case 'stop-stmt':
        return undefined;
      default:
        return undefined;
    }
  }

  private *execIfBlock(st: Extract<Stmt, { k: 'if' }>): RtGen<void> {
    const cond = yield* this.truthy(st.cond);
    if (cond) {
      yield* this.execBlock(st.then);
    } else {
      let taken = false;
      for (const ei of st.elseIfs) {
        yield { kind: 'line', line: ei.line };
        if (yield* this.truthy(ei.cond)) {
          yield* this.execBlock(ei.body);
          taken = true;
          break;
        }
      }
      if (!taken && st.else) {
        if (st.elseLine !== null) yield { kind: 'line', line: st.elseLine };
        yield* this.execBlock(st.else);
      }
    }
    yield { kind: 'line', line: st.endLine };
  }

  private *execFor(st: Extract<Stmt, { k: 'for' }>): RtGen<void> {
    const slot = this.writeSlot(st.varName);
    this.checkNumericSlot(slot);
    const from = toNumber(this.derefSync(yield* this.evalExpr(st.from)));
    const to = toNumber(this.derefSync(yield* this.evalExpr(st.to)));
    const step = st.step ? toNumber(this.derefSync(yield* this.evalExpr(st.step))) : 1;
    if (!Number.isFinite(from) || !Number.isFinite(to) || !Number.isFinite(step)) rtErr(6);
    this.writeCounter(slot, from);
    let first = true;
    for (;;) {
      if (!first) yield { kind: 'line', line: st.line };
      first = false;
      const cur = toNumber(slot.value);
      if (!(step >= 0 ? cur <= to : cur >= to)) break;
      try {
        yield* this.execBlock(st.body);
      } catch (e) {
        if (e instanceof ExitSignal && e.what === 'for') break;
        throw e;
      }
      yield { kind: 'line', line: st.nextLine };
      const nextVal = toNumber(slot.value) + step;
      this.checkCounterOverflow(slot, nextVal);
      this.writeCounter(slot, nextVal);
    }
  }

  private *execForEach(st: Extract<Stmt, { k: 'foreach' }>): RtGen<void> {
    const slot = this.writeSlot(st.varName);
    const container = yield* this.evalExpr(st.container);
    const items = this.forEachItems(container);
    let first = true;
    for (const item of items) {
      if (!first) yield { kind: 'line', line: st.nextLine };
      first = false;
      if (item.k === 'obj') {
        if (slot.type !== null && !isObjectish(slot.type)) {
          rtErr(13, `la variable «${slot.name}» no puede guardar un objeto (usa Variant u Object/Range).`);
        }
        slot.value = item;
      } else {
        slot.value = coerceToType(item, slot.type);
      }
      try {
        yield* this.execBlock(st.body);
      } catch (e) {
        if (e instanceof ExitSignal && e.what === 'for') break;
        throw e;
      }
    }
  }

  private forEachItems(container: VbaValue): VbaValue[] {
    if (container.k === 'arr') return [...container.v.data];
    if (container.k === 'obj' && container.v) {
      if (container.v.kind === 'range') {
        const { sheet, ref } = container.v;
        const items: VbaValue[] = [];
        for (let r = ref.r1; r <= ref.r2; r++) {
          for (let c = ref.c1; c <= ref.c2; c++) items.push({ k: 'obj', v: makeRange(sheet, { r1: r, r2: r, c1: c, c2: c }) });
        }
        return items;
      }
      if (container.v.kind === 'worksheets') {
        return this.book.sheets.map(s => ({ k: 'obj', v: { kind: 'sheet', sheet: s } }) as VbaValue);
      }
    }
    rtErr(13, 'For Each necesita una matriz, un rango o una colección.');
  }

  private *execDo(st: Extract<Stmt, { k: 'do' }>): RtGen<void> {
    const body = () => this.execBlock(st.body);
    const cond = st.cond;
    let first = true;
    if (st.mode === 'whilePre') {
      for (;;) {
        if (!first) yield { kind: 'line', line: st.line };
        first = false;
        if (cond && !(yield* this.truthy(cond))) break;
        try {
          yield* body();
        } catch (e) {
          if (e instanceof ExitSignal && e.what === 'do') return;
          throw e;
        }
        if (!cond) break; // Do…Loop sin condición: una sola pasada protegida por el límite de pasos
      }
      return;
    }
    if (st.mode === 'untilPre') {
      for (;;) {
        if (!first) yield { kind: 'line', line: st.line };
        first = false;
        if (cond && (yield* this.truthy(cond))) break;
        try {
          yield* body();
        } catch (e) {
          if (e instanceof ExitSignal && e.what === 'do') return;
          throw e;
        }
      }
      return;
    }
    for (;;) {
      try {
        yield* body();
      } catch (e) {
        if (e instanceof ExitSignal && e.what === 'do') return;
        throw e;
      }
      yield { kind: 'line', line: st.loopLine };
      if (!cond) break;
      const c = yield* this.truthy(cond);
      if (st.mode === 'whilePost' ? !c : c) break;
    }
  }

  private *execWhile(st: Extract<Stmt, { k: 'while' }>): RtGen<void> {
    let first = true;
    for (;;) {
      if (!first) yield { kind: 'line', line: st.line };
      first = false;
      if (!(yield* this.truthy(st.cond))) break;
      yield* this.execBlock(st.body);
      yield { kind: 'line', line: st.wendLine };
    }
  }

  private *execWith(st: Extract<Stmt, { k: 'with' }>): RtGen<void> {
    const objV = yield* this.evalExpr(st.expr);
    if (objV.k !== 'obj' || !objV.v) rtErr(424, 'With requiere un objeto.');
    const frame = this.requireFrame();
    frame.withStack.push(objV.v);
    try {
      yield* this.execBlock(st.body);
    } finally {
      frame.withStack.pop();
    }
    yield { kind: 'line', line: st.endLine };
  }

  private *execDecl(st: Extract<Stmt, { k: 'decl' }>): RtGen<void> {
    const frame = this.requireFrame();
    const procKey = frame.proc.name.toLowerCase();
    for (const item of st.items) {
      const key = item.name.toLowerCase();
      if (st.kind === 'static') {
        const sk = `${procKey}::${key}`;
        let slot = this.statics.get(sk);
        if (!slot) {
          slot = { name: item.name, type: item.type, value: defaultForType(item.type) };
          if (item.dims === 'dynamic') slot.value = mkArray([]);
          this.statics.set(sk, slot);
        }
        continue;
      }
      if (frame.locals.has(key)) continue; // como en VBA, Dim ejecuta una sola vez
      const slot: Slot = { name: item.name, type: item.type, value: defaultForType(item.type) };
      if (item.dims === 'dynamic') {
        slot.value = mkArray([]);
      } else if (Array.isArray(item.dims)) {
        const dims: Array<{ lo: number; hi: number }> = [];
        for (const d of item.dims) {
          const lo = d.lo ? Math.round(toNumber(this.derefSync(yield* this.evalExpr(d.lo)))) : 0;
          const hi = Math.round(toNumber(this.derefSync(yield* this.evalExpr(d.hi))));
          dims.push({ lo, hi });
        }
        slot.value = mkArray(dims, defaultForType(item.type));
        slot.arrayFixed = true;
      }
      if (st.kind === 'const') {
        slot.constant = true;
        slot.value = item.constExpr ? yield* this.evalExpr(item.constExpr) : EMPTY;
      }
      frame.locals.set(key, slot);
    }
  }

  private *execRedim(st: Extract<Stmt, { k: 'redim' }>): RtGen<void> {
    for (const item of st.items) {
      const slot = this.writeSlot(item.name);
      if (slot.arrayFixed) rtErr(10, `«${item.name}» es una matriz de tamaño fijo y no admite ReDim.`);
      const dims: Array<{ lo: number; hi: number }> = [];
      for (const d of item.dims) {
        const lo = d.lo ? Math.round(toNumber(this.derefSync(yield* this.evalExpr(d.lo)))) : 0;
        const hi = Math.round(toNumber(this.derefSync(yield* this.evalExpr(d.hi))));
        dims.push({ lo, hi });
      }
      const fresh = mkArray(dims, defaultForType(item.type));
      if (st.preserve && slot.value.k === 'arr') {
        const old = slot.value.v;
        if (old.dims.length !== dims.length) {
          rtErr(9, 'ReDim Preserve no puede cambiar el número de dimensiones.');
        }
        const d0o = old.dims[0];
        const d0n = dims[0];
        const d1o = old.dims[1] ?? old.dims[0];
        const d1n = dims[1] ?? dims[0];
        for (let r = Math.max(d0o.lo, d0n.lo); r <= Math.min(d0o.hi, d0n.hi); r++) {
          for (let c = Math.max(d1o.lo, d1n.lo); c <= Math.min(d1o.hi, d1n.hi); c++) {
            const oldIdx = old.dims[1] ? [r, c] : [r];
            const newIdx = dims[1] ? [r, c] : [r];
            fresh.v.data[flatOf(fresh.v, newIdx)] = old.data[flatOf(old, oldIdx)] ?? EMPTY;
          }
        }
      }
      if (item.type) slot.type = item.type;
      slot.value = fresh;
    }
  }

  private *execErase(st: Extract<Stmt, { k: 'erase' }>): RtGen<void> {
    for (const name of st.names) {
      const slot = this.findSlot(name);
      if (!slot) continue;
      if (slot.value.k === 'arr') {
        if (slot.arrayFixed) {
          slot.value = mkArray(slot.value.v.dims, defaultForType(slot.type));
        } else {
          slot.value = mkArray([]);
        }
      } else {
        slot.value = EMPTY;
      }
    }
  }

  // ───────────── asignaciones ─────────────

  private *assignTo(target: Expr, value: VbaValue, isSet: boolean, line: number): RtGen<void> {
    if (target.k === 'var') {
      const slot = this.writeSlot(target.name ?? '');
      if (isSet) this.setObj(slot, value);
      else this.letAssign(slot, value);
      return;
    }
    if (target.k === 'member') {
      const objV = yield* this.evalExpr(target.obj!);
      if (objV.k !== 'obj' || !objV.v) rtErr(424, 'el destino de la asignación debe ser un objeto.');
      setMember(objV.v, target.name ?? '', value, this.c);
      return;
    }
    if (target.k === 'callname' && target.rawArgs && target.rawArgs.length > 0) {
      // a(1) = x  o  Range("A1") = x
      const slot = this.findSlot(target.name ?? '');
      if (slot && slot.value.k === 'arr') {
        const idxs: number[] = [];
        for (const a of target.rawArgs) idxs.push(Math.round(toNumber(this.derefSync(yield* this.evalExpr(a.expr)))));
        const elem = arrayElement(slot.value.v, idxs);
        elem.set(slot.type && !isObjectish(slot.type) ? coerceToType(value, slot.type) : value);
        return;
      }
      const objV = yield* this.evalExpr(target);
      if (objV.k !== 'obj' || !objV.v) rtErr(424, `no se puede asignar: «${target.name}» no es un objeto.`);
      if (objV.v.kind === 'range') setMember(objV.v, 'value', value, this.c);
      else rtErr(438, `la propiedad predeterminada de «${target.name}»`);
      return;
    }
    if (target.k === 'index') {
      const base = yield* this.evalExpr(target.obj!);
      if (base.k !== 'arr') rtErr(438, 'no se puede asignar por índice a este valor.');
      const idxs: number[] = [];
      for (const a of target.args ?? []) idxs.push(Math.round(toNumber(this.derefSync(yield* this.evalExpr(a)))));
      const elem = arrayElement(base.v, idxs);
      elem.set(value);
      return;
    }
    void line;
    rtErr(450, 'asignación no válida.');
  }

  private letAssign(slot: Slot, value: VbaValue): void {
    if (slot.constant) rtErr(13, `«${slot.name}» es una constante y no admite asignaciones.`);
    let v = value;
    if (v.k === 'obj') {
      if (v.v === null) {
        if (isObjectish(slot.type)) rtErr(91);
      } else {
        if (isObjectish(slot.type)) rtErr(13, 'para asignar un objeto usa Set.');
        v = this.defaultOf(v.v);
      }
    }
    slot.value = slot.type === null ? v : coerceToType(v, slot.type);
  }

  private setObj(slot: Slot, value: VbaValue): void {
    if (value.k !== 'obj') rtErr(13, 'Set requiere un objeto.');
    if (slot.type !== null && !isObjectish(slot.type)) {
      rtErr(13, `la variable «${slot.name}» no es un objeto (declárala As Object, As Range o Variant).`);
    }
    slot.value = value;
  }

  private defaultOf(obj: VbaObj): VbaValue {
    if (obj.kind === 'range') return rangeGetValue(obj, this.c);
    if (obj.kind === 'err') return mkNum(this.errNumValue, 'long');
    rtErr(13, 'el objeto no tiene una propiedad predeterminada.');
  }

  // ───────────── llamadas ─────────────

  private *execCall(callee: Expr, args: RawArg[]): RtGen<void> {
    if (callee.k === 'var' || callee.k === 'callname') {
      const raw = args.length > 0 ? args : callee.rawArgs ?? [];
      yield* this.invokeCallname(callee.name ?? '', raw);
      return;
    }
    if (callee.k === 'member') {
      const raw = args.length > 0 ? args : callee.rawArgs ?? [];
      const objV = yield* this.evalExpr(callee.obj!);
      if (objV.k !== 'obj') rtErr(objV.k === 'arr' ? 13 : 424, 'se requiere un objeto para llamar al método.');
      yield* this.memberCall(objV.v, callee.name ?? '', raw);
      return;
    }
    rtErr(450, 'llamada no válida.');
  }

  private *memberCall(obj: VbaObj | null, name: string, rawArgs: RawArg[]): RtGen<VbaValue> {
    if (!obj) rtErr(91);
    const evaluated = yield* this.evalArgs(rawArgs);
    const args: MemberArg[] = evaluated.map(a => ({ name: a.name, value: a.value }));
    return callMember(obj, name, args, this.c);
  }

  private *invokeCallname(name: string, rawArgs: RawArg[]): RtGen<VbaValue> {
    const key = name.toLowerCase();
    const slot = this.findSlot(name);
    if (slot && slot.value.k === 'arr') {
      const idxs: number[] = [];
      for (const a of rawArgs) idxs.push(Math.round(toNumber(this.derefSync(yield* this.evalExpr(a.expr)))));
      return arrayElement(slot.value.v, idxs).value;
    }
    const proc = this.findProc(name);
    if (proc) {
      const slots = yield* this.bindArgs(proc, rawArgs);
      return yield* this.callProc(proc, slots);
    }
    const builtin = findBuiltin(name);
    if (builtin) {
      const evaluated = yield* this.evalArgs(rawArgs);
      return yield* builtin.impl(this.bctx, this.mergeBuiltinArgs(builtin.params, evaluated));
    }
    const globalVal = yield* this.invokeGlobal(key, rawArgs);
    if (globalVal !== null) return globalVal;
    if (WORKSHEET_FUNCTION_NAMES.has(key)) {
      const evaluated = yield* this.evalArgs(rawArgs);
      return worksheetFunctionCall(name, evaluated.map(a => ({ value: a.value })), this.c);
    }
    if (slot) rtErr(13, `«${name}» no es una matriz ni un procedimiento.`);
    rtErr(35, `Sub o Function no definida: «${name}».`);
  }

  private mergeBuiltinArgs(params: string[] | undefined, evaluated: EvalArg[]): Array<VbaValue | undefined> {
    if (!params) return evaluated.map(a => a.value);
    const out: Array<VbaValue | undefined> = new Array(Math.max(params.length, evaluated.length)).fill(undefined);
    let next = 0;
    for (const a of evaluated) {
      const nm = a.name;
      if (nm) {
        const idx = params.findIndex(p => p.toLowerCase() === nm.toLowerCase());
        if (idx >= 0) {
          out[idx] = a.value;
          continue;
        }
      }
      out[next++] = a.value;
    }
    return out;
  }

  /** Invoca los objetos globales con paréntesis: Range("A1"), Cells(1,1), Worksheets("X")… */
  private *invokeGlobal(key: string, rawArgs: RawArg[]): RtGen<VbaValue | null> {
    switch (key) {
      case 'range': {
        const evaluated = yield* this.evalArgs(rawArgs);
        const sheet = this.c.activeSheet();
        if (evaluated.length === 1 && evaluated[0].value.k === 'str') {
          return { k: 'obj', v: makeRange(sheet, resolveRangeText(sheet, evaluated[0].value.v)) };
        }
        if (evaluated.length === 2) {
          return { k: 'obj', v: makeRange(sheet, this.unionOfTwo(sheet, evaluated[0].value, evaluated[1].value)) };
        }
        rtErr(450, 'Range necesita una dirección o dos celdas.');
        break;
      }
      case 'cells': {
        const evaluated = yield* this.evalArgs(rawArgs);
        const cellsObj: VbaObj = { kind: 'rng-cells', range: makeRange(this.c.activeSheet(), { r1: 1, r2: this.c.activeSheet().rowCount, c1: 1, c2: this.c.activeSheet().colCount }) };
        return callMember(cellsObj, 'item', evaluated.map(a => ({ value: a.value })), this.c);
      }
      case 'rows':
      case 'columns': {
        const evaluated = yield* this.evalArgs(rawArgs);
        const obj: VbaObj = key === 'rows' ? { kind: 'sheet-rows', sheet: this.c.activeSheet() } : { kind: 'sheet-cols', sheet: this.c.activeSheet() };
        return callMember(obj, 'item', evaluated.map(a => ({ value: a.value })), this.c);
      }
      case 'worksheets':
      case 'sheets': {
        const evaluated = yield* this.evalArgs(rawArgs);
        if (evaluated.length === 0) return { k: 'obj', v: { kind: 'worksheets' } };
        return callMember({ kind: 'worksheets' }, 'item', evaluated.map(a => ({ value: a.value })), this.c);
      }
      default:
        return null;
    }
    return null;
  }

  private unionOfTwo(sheet: Book['sheets'][number], a: VbaValue, b: VbaValue): RangeRef {
    const refOf = (v: VbaValue): RangeRef => {
      if (v.k === 'str') return resolveRangeText(sheet, v.v);
      if (v.k === 'obj' && v.v?.kind === 'range') return v.v.ref;
      rtErr(13, 'Range necesita direcciones o rangos.');
    };
    const ra = refOf(a);
    const rb = refOf(b);
    return {
      r1: Math.min(ra.r1, rb.r1),
      r2: Math.max(ra.r2, rb.r2),
      c1: Math.min(ra.c1, rb.c1),
      c2: Math.max(ra.c2, rb.c2),
    };
  }

  private *evalArgs(rawArgs: RawArg[]): RtGen<EvalArg[]> {
    const out: EvalArg[] = [];
    for (const raw of rawArgs) {
      if (raw.expr.k === 'var') {
        // Solo los variables existentes se pasan por referencia; las constantes y los
        // objetos globales (xlUp, Range…) se evalúan con normalidad.
        const existing = this.findSlot(raw.expr.name ?? '');
        if (existing) {
          out.push({ name: raw.name, value: existing.value, slot: existing });
          continue;
        }
      }
      out.push({ name: raw.name, value: yield* this.evalExpr(raw.expr) });
    }
    return out;
  }

  // ───────────── expresiones ─────────────

  private *evalExpr(e: Expr): RtGen<VbaValue> {
    switch (e.k) {
      case 'lit-num':
        return mkNum(Number(e.v));
      case 'lit-str':
        return mkStr(String(e.v));
      case 'lit-date':
        return mkDate(Number(e.v));
      case 'lit-bool':
        return mkBool(!!e.v);
      case 'lit-empty':
        return EMPTY;
      case 'lit-null':
        return NULLV;
      case 'lit-nothing':
        return NOTHING;
      case 'var':
        return yield* this.readVar(e.name ?? '');
      case 'callname':
        return yield* this.invokeCallname(e.name ?? '', e.rawArgs ?? []);
      case 'with-ref': {
        const frame = this.currentFrame();
        const obj = frame && frame.withStack.length > 0 ? frame.withStack[frame.withStack.length - 1] : null;
        if (!obj) rtErr(91, 'no hay ningún bloque With activo.');
        return { k: 'obj', v: obj };
      }
      case 'member': {
        const objV = yield* this.evalExpr(e.obj!);
        if (objV.k !== 'obj') rtErr(424, `«${e.name}» requiere un objeto.`);
        if (e.rawArgs && e.rawArgs.length > 0) {
          return yield* this.memberCall(objV.v, e.name ?? '', e.rawArgs);
        }
        if (!objV.v) rtErr(91);
        return getMember(objV.v, e.name ?? '', this.c);
      }
      case 'index': {
        const base = yield* this.evalExpr(e.obj!);
        if (base.k === 'arr') {
          const idxs: number[] = [];
          for (const a of e.args ?? []) idxs.push(Math.round(toNumber(this.derefSync(yield* this.evalExpr(a)))));
          return arrayElement(base.v, idxs).value;
        }
        if (base.k === 'obj' && base.v) {
          const kind = base.v.kind;
          if (kind === 'rng-rows' || kind === 'rng-cols' || kind === 'rng-cells' || kind === 'sheet-rows' || kind === 'sheet-cols') {
            const raw: RawArg[] = (e.args ?? []).map(a => ({ expr: a }));
            const evaluated = yield* this.evalArgs(raw);
            return callMember(base.v, 'item', evaluated.map(a => ({ value: a.value })), this.c);
          }
        }
        rtErr(438, 'no se puede indexar este valor.');
        break;
      }
      case 'bin':
        return yield* this.evalBin(e);
      case 'un': {
        const v = this.derefSync(yield* this.evalExpr(e.a!));
        if (e.op === '-') return mkNum(-toNumber(v));
        if (e.op === '+') return v;
        return notOp(v);
      }
      default:
        return EMPTY;
    }
  }

  private *evalBin(e: Expr): RtGen<VbaValue> {
    const op = e.op ?? '=';
    if (op === 'Is') {
      const a = yield* this.evalExpr(e.a!);
      const b = yield* this.evalExpr(e.b!);
      if (a.k !== 'obj' || b.k !== 'obj') rtErr(13, 'Is compara objetos (usa Nothing para comprobar si están vacíos).');
      return mkBool(a.v === b.v);
    }
    if (op === 'Like') {
      const text = this.derefSync(yield* this.evalExpr(e.a!));
      const pattern = this.derefSync(yield* this.evalExpr(e.b!));
      if (pattern.k !== 'str') rtErr(13, 'Like necesita un patrón de texto.');
      return mkBool(likeMatch(toVStr(text), pattern.v, this.compareText));
    }
    switch (op) {
      case '=':
      case '<>':
      case '<':
      case '>':
      case '<=':
      case '>=': {
        const a = this.derefSync(yield* this.evalExpr(e.a!));
        const b = this.derefSync(yield* this.evalExpr(e.b!));
        return compareOp(op, a, b, this.compareText);
      }
      case 'And':
      case 'Or':
      case 'Xor':
      case 'Eqv':
      case 'Imp': {
        const a = this.derefSync(yield* this.evalExpr(e.a!));
        const b = this.derefSync(yield* this.evalExpr(e.b!));
        return logicalOp(op, a, b);
      }
      default: {
        const a = this.derefSync(yield* this.evalExpr(e.a!));
        const b = this.derefSync(yield* this.evalExpr(e.b!));
        return binOp(op, a, b);
      }
    }
  }

  private derefSync(v: VbaValue): VbaValue {
    if (v.k !== 'obj') return v;
    if (!v.v) rtErr(91);
    if (v.v.kind === 'range') return this.defaultOf(v.v);
    if (v.v.kind === 'err') return mkNum(this.errNumValue, 'long');
    rtErr(13, 'el objeto no tiene una propiedad predeterminada.');
  }

  private *readVar(name: string): RtGen<VbaValue> {
    const slot = this.findSlot(name);
    if (slot) return slot.value;
    const key = name.toLowerCase();
    const cst = BUILTIN_CONSTS[key];
    if (cst) return cst;
    const glob = this.globalObject(key);
    if (glob) return glob;
    const proc = this.findProc(name);
    if (proc) return yield* this.callProc(proc, []);
    // Funciones integradas sin paréntesis: Date, Now, Time, Timer, Rnd…
    const builtin = findBuiltin(name);
    if (builtin) return yield* builtin.impl(this.bctx, []);
    return EMPTY;
  }

  private globalObject(key: string): VbaValue | null {
    switch (key) {
      case 'range':
        rtErr(424, 'Range requiere una dirección (por ejemplo Range("A1")).');
        break;
      case 'cells': {
        const sheet = this.c.activeSheet();
        return { k: 'obj', v: { kind: 'rng-cells', range: makeRange(sheet, { r1: 1, r2: sheet.rowCount, c1: 1, c2: sheet.colCount }) } };
      }
      case 'rows': {
        const sheet = this.c.activeSheet();
        return { k: 'obj', v: { kind: 'sheet-rows', sheet } };
      }
      case 'columns': {
        const sheet = this.c.activeSheet();
        return { k: 'obj', v: { kind: 'sheet-cols', sheet } };
      }
      case 'worksheets':
      case 'sheets':
        return { k: 'obj', v: { kind: 'worksheets' } };
      case 'activesheet':
        return { k: 'obj', v: { kind: 'sheet', sheet: this.c.activeSheet() } };
      case 'activecell': {
        const ac = this.c.activeCell();
        return { k: 'obj', v: makeRange(ac.sheet, { r1: ac.pos.row, r2: ac.pos.row, c1: ac.pos.col, c2: ac.pos.col }) };
      }
      case 'selection': {
        const sel = this.c.selection();
        return sel ? { k: 'obj', v: makeRange(sel.sheet, sel.ref) } : NOTHING;
      }
      case 'thisworkbook':
        return { k: 'obj', v: { kind: 'workbook' } };
      case 'application':
        return { k: 'obj', v: { kind: 'application' } };
      case 'worksheetfunction':
        return { k: 'obj', v: { kind: 'worksheetfunction' } };
      case 'err':
        return { k: 'obj', v: { kind: 'err' } };
      case 'debug':
        return { k: 'obj', v: { kind: 'debug' } };
      default:
        return null;
    }
    return null;
  }

  private *truthy(e: Expr): RtGen<boolean> {
    return toBool(this.derefSync(yield* this.evalExpr(e)));
  }

  // ───────────── variables ─────────────

  private currentFrame(): Frame | null {
    return this.frames.length > 0 ? this.frames[this.frames.length - 1] : null;
  }

  private requireFrame(): Frame {
    const f = this.currentFrame();
    if (!f) rtErr(91, 'no hay ningún procedimiento en ejecución.');
    return f;
  }

  private findSlot(name: string): Slot | null {
    const key = name.toLowerCase();
    const frame = this.currentFrame();
    if (frame) {
      const local = frame.locals.get(key);
      if (local) return local;
      const procKey = frame.proc.name.toLowerCase();
      const stat = this.statics.get(`${procKey}::${key}`);
      if (stat) return stat;
    }
    return this.moduleSlots.get(key) ?? null;
  }

  private getOrCreateSlot(name: string): Slot {
    const existing = this.findSlot(name);
    if (existing) return existing;
    const frame = this.currentFrame();
    const slot: Slot = { name, type: null, value: EMPTY };
    if (frame) frame.locals.set(name.toLowerCase(), slot);
    else this.moduleSlots.set(name.toLowerCase(), slot);
    return slot;
  }

  private writeSlot(name: string): Slot {
    return this.getOrCreateSlot(name);
  }

  private checkNumericSlot(slot: Slot): void {
    if (slot.type === null) return;
    const c = slot.type.toLowerCase();
    if (c === 'long' || c === 'integer' || c === 'double' || c === 'single' || c === 'currency' || c === 'date' || c === 'variant') return;
    rtErr(13, `la variable de control «${slot.name}» debe ser numérica.`);
  }

  private writeCounter(slot: Slot, v: number): void {
    slot.value = slot.type === null ? mkNum(v) : coerceToType(mkNum(v), slot.type);
  }

  private checkCounterOverflow(slot: Slot, v: number): void {
    if (!slot.type) return;
    const c = slot.type.toLowerCase();
    if (c === 'integer' && Math.abs(v) > 32767) rtErr(6);
    if (c === 'long' && Math.abs(v) > 2147483647) rtErr(6);
  }

  private applyErr(e: VbaRuntimeError): void {
    this.errNumValue = e.num;
    this.errDescValue = e.detail ?? baseErrorText(e.num);
  }

  // ───────────── panel de variables ─────────────

  variables(): Array<{ name: string; value: string; type: string }> {
    const slots: Slot[] = [];
    const frame = this.currentFrame();
    if (frame) {
      for (const d of frame.proc.declared) {
        const slot = frame.locals.get(d.name.toLowerCase());
        if (slot) slots.push(slot);
      }
      const procKey = frame.proc.name.toLowerCase();
      for (const [k, slot] of this.statics) {
        if (k.startsWith(`${procKey}::`) && !slots.includes(slot)) slots.push(slot);
      }
    }
    for (const slot of this.moduleSlots.values()) slots.push(slot);
    return slots.map(slot => ({
      name: slot.name,
      value: formatLocalValue(slot),
      type: slot.value.k === 'arr' ? `${typeName(slot.type ?? 'variant')}()` : typeName(slot.type ?? 'variant'),
    }));
  }
}

function formatLocalValue(slot: Slot): string {
  const v = slot.value;
  switch (v.k) {
    case 'empty':
      return 'Vacio';
    case 'nullv':
      return 'Null';
    case 'num':
      return numToStr(v.v);
    case 'str':
      return `"${v.v}"`;
    case 'bool':
      return v.v ? 'Verdadero' : 'Falso';
    case 'date':
      return dateLocal(v.v);
    case 'obj':
      return objDesc(v.v);
    case 'arr': {
      const dims = v.v.dims.length === 0 ? '()' : v.v.dims.map(d => `${d.lo} To ${d.hi}`).join(', ');
      return `${typeName(slot.type ?? 'variant')}(${dims})`;
    }
    case 'cerr':
      return v.v.code;
  }
}

function dateLocal(serial: number): string {
  const base = new Date(Date.UTC(1899, 11, 30) + Math.floor(serial) * 86_400_000);
  const pad = (x: number) => String(x).padStart(2, '0');
  let text = `${pad(base.getUTCDate())}/${pad(base.getUTCMonth() + 1)}/${base.getUTCFullYear()}`;
  const frac = serial - Math.floor(serial);
  if (frac > 0) {
    const t = new Date(Date.UTC(1899, 11, 30) + serial * 86_400_000);
    text += ` ${pad(t.getUTCHours())}:${pad(t.getUTCMinutes())}:${pad(t.getUTCSeconds())}`;
  }
  return text;
}

// ───────────── compilación ─────────────

export function compileModule(code: string): { result: VbaCompileResult; program: Program | null } {
  try {
    const program = parseProgram(lexLines(code));
    return { result: { ok: true, procedures: program.procs.map(p => p.name) }, program };
  } catch (e) {
    if (e instanceof VbaCompileError || e instanceof VbaSyntaxError) {
      const err = e as VbaCompileError | VbaSyntaxError;
      return { result: { ok: false, error: `Error de compilación: ${err.detail} (línea ${err.line})`, line: err.line, procedures: [] }, program: null };
    }
    return {
      result: { ok: false, error: `Error de compilación: error interno (${e instanceof Error ? e.message : String(e)}).`, procedures: [] },
      program: null,
    };
  }
}

export function compileVba(code: string): VbaCompileResult {
  return compileModule(code).result;
}

// ───────────── MacroRunner ─────────────

type RunnerState = 'ready' | 'running' | 'done' | 'error' | 'stopped';

type MainGen = Generator<RtEvent, VbaValue, DialogAnswer | undefined>;

export class MacroRunner {
  /** true desde que la macro cambió el libro hasta que quien llama borra la marca. */
  dirty = false;

  private readonly book: Book;
  private readonly code: string;
  private readonly options: MacroRunnerOptions;
  private compileCache: VbaCompileResult | null = null;
  private program: Program | null = null;
  private interp: Interp | null = null;
  private gen: MainGen | null = null;
  private phase: 'idle' | 'atLine' | 'mid' = 'idle';
  private pendingAnswer: DialogAnswer | undefined = undefined;
  private stateValue: RunnerState = 'ready';
  private procName = '';
  private actionPushed = false;
  private stmtRan = false;
  private currentLineNo = 0;
  private syncMode = false;

  constructor(book: Book, code: string, options: MacroRunnerOptions = {}) {
    this.book = book;
    this.code = code;
    this.options = options;
  }

  /** Analiza y compila el módulo (con caché). */
  compile(): VbaCompileResult {
    if (this.compileCache) return this.compileCache;
    const { result, program } = compileModule(this.code);
    this.compileCache = result;
    this.program = program;
    return result;
  }

  /** Prepara una ejecución; lanza si el módulo no compila o el procedimiento no existe. */
  start(procedure: string): void {
    const c = this.compile();
    if (!c.ok) throw new Error(c.error ?? 'Error de compilación.');
    const proc = this.program?.procs.find(p => p.name.toLowerCase() === procedure.toLowerCase());
    if (!proc) throw new Error(`El procedimiento «${procedure}» no existe en este módulo.`);
    this.procName = procedure;
    this.interp = new Interp(this.book, this.program!, this.options, () => {
      this.dirty = true;
    });
    this.gen = null;
    this.phase = 'idle';
    this.pendingAnswer = undefined;
    this.actionPushed = false;
    this.stmtRan = false;
    this.currentLineNo = 0;
    this.stateValue = 'ready';
  }

  /** Ejecuta hasta el siguiente evento (línea, salida, diálogo, error o fin). */
  next(): StepEvent {
    if (this.stateValue === 'done' || this.stateValue === 'error' || this.stateValue === 'stopped') return { kind: 'done' };
    if (this.stateValue === 'ready') {
      if (!this.interp) throw new Error('Debe llamarse a start() antes de next().');
      this.stateValue = 'running';
      this.gen = this.interp.main(this.procName);
    }
    for (;;) {
      const wasAtLine = this.phase === 'atLine';
      const resume = this.phase !== 'idle';
      const answer = this.phase === 'mid' ? this.pendingAnswer : undefined;
      if (this.phase === 'mid') this.pendingAnswer = undefined;
      let res: IteratorResult<RtEvent, VbaValue>;
      try {
        res = this.gen!.next(resume ? answer : undefined);
      } catch (e) {
        if (wasAtLine) this.recalcIfSync();
        return this.handleCrash(e);
      }
      if (wasAtLine) this.stmtRan = true;
      if (res.done) {
        if (wasAtLine) this.recalcIfSync();
        this.finishSuccess();
        return { kind: 'done' };
      }
      const ev = res.value;
      if (ev.kind === 'line') {
        if (wasAtLine) this.recalcIfSync();
        this.currentLineNo = ev.line;
        this.phase = 'atLine';
        return ev;
      }
      if (ev.kind === 'msgbox') {
        this.phase = 'mid';
        return { ...ev, respond: (result: 'ok' | 'yes' | 'no' | 'cancel') => {
          this.pendingAnswer = result;
        } };
      }
      if (ev.kind === 'inputbox') {
        this.phase = 'mid';
        return { ...ev, respond: (text: string | null) => {
          this.pendingAnswer = text;
        } };
      }
      this.phase = 'mid';
      return ev;
    }
  }

  /** Aborta; las siguientes llamadas a next() devuelven done. No registra la acción de macro. */
  stop(): void {
    if (this.stateValue === 'running' || this.stateValue === 'ready') {
      this.stateValue = 'stopped';
      this.gen = null;
      this.phase = 'idle';
    }
  }

  /** Variables visibles para el panel del depurador, en orden de declaración. */
  variables(): Array<{ name: string; value: string; type: string }> {
    return this.interp?.variables() ?? [];
  }

  state(): RunnerState {
    return this.stateValue;
  }

  private finishSuccess(): void {
    this.stateValue = 'done';
    this.gen = null;
    this.phase = 'idle';
    if (!this.actionPushed && this.procName) {
      this.book.actions.push({ type: 'macro', name: this.procName, completed: true });
      this.actionPushed = true;
    }
  }

  private finishError(message: string, line: number): void {
    this.stateValue = 'error';
    this.gen = null;
    this.phase = 'idle';
    if (!this.actionPushed && this.procName) {
      this.book.actions.push({ type: 'macro', name: this.procName, completed: false, error: message });
      this.actionPushed = true;
    }
  }

  private handleCrash(e: unknown): StepEvent {
    if (e instanceof EndProgramSignal) {
      this.finishSuccess();
      return { kind: 'done' };
    }
    if (e instanceof StepLimitError) {
      const message = "Error '20' en tiempo de ejecución: la macro superó el límite de pasos (posible bucle infinito).";
      this.finishError(message, this.currentLineNo);
      return { kind: 'error', message, line: this.currentLineNo };
    }
    if (e instanceof VbaRuntimeError) {
      const message = errorText(e.num, e.detail);
      const line = e.line ?? this.currentLineNo;
      this.finishError(message, line);
      return { kind: 'error', message, line };
    }
    if (e instanceof RangeError) {
      const message = errorText(28);
      this.finishError(message, this.currentLineNo);
      return { kind: 'error', message, line: this.currentLineNo };
    }
    const message = `Error interno del intérprete: ${e instanceof Error ? e.message : String(e)}`;
    this.finishError(message, this.currentLineNo);
    return { kind: 'error', message, line: this.currentLineNo };
  }

  private recalcIfSync(): void {
    if (this.syncMode && this.stmtRan) {
      recalcBook(this.book, this.options.now ?? new Date());
      this.stmtRan = false;
    }
  }

  /** Uso interno de runMacroSync: ejecuta todo con recálculo por instrucción y respuestas automáticas. */
  runSyncInternal(procedure: string, hooks: SyncHooks): RunResult {
    this.syncMode = true;
    try {
      this.start(procedure);
    } catch (e) {
      return { ok: false, error: e instanceof Error ? e.message : String(e) };
    }
    for (;;) {
      const ev = this.next();
      if (ev.kind === 'done') return { ok: true };
      if (ev.kind === 'error') return { ok: false, error: ev.message, line: ev.line };
      if (ev.kind === 'msgbox') {
        this.pendingAnswer = (hooks.onMsgBox ?? (() => 'ok'))(ev.text, ev.buttons);
        continue;
      }
      if (ev.kind === 'inputbox') {
        this.pendingAnswer = (hooks.onInputBox ?? ((_prompt, d) => d))(ev.prompt, ev.defaultValue);
        continue;
      }
      if (ev.kind === 'output') hooks.onOutput?.(ev.text);
    }
  }
}

// ───────────── ejecución síncrona ─────────────

/** Ejecuta la macro hasta el final recalculando el libro tras cada instrucción. */
export function runMacroSync(book: Book, code: string, procedure: string, hooks: SyncHooks = {}): RunResult {
  const runner = new MacroRunner(book, code, { now: hooks.now });
  const comp = runner.compile();
  if (!comp.ok) return { ok: false, error: comp.error, line: comp.line };
  return runner.runSyncInternal(procedure, hooks);
}
