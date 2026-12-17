/**
 * Analizador sintáctico del subconjunto de VBA y comprobaciones de compilación.
 * Produce un programa con declaraciones de módulo y procedimientos (Sub/Function)
 * cuyos cuerpos son listas de instrucciones con los saltos de etiquetas resueltos.
 */
import { TYPE_NAMES, VbaCompileError } from './values';
import { BUILTIN_CONST_NAMES, BUILTIN_FUNCTION_NAMES } from './builtins';
import { GLOBAL_NAMES, WORKSHEET_FUNCTION_NAMES } from './objects';
import type { SrcLine, Tok } from './tokens';

// ───────────── AST ─────────────

export interface DimSpec {
  lo?: Expr;
  hi: Expr;
}

export interface Declarator {
  name: string;
  /** null = variable simple; 'dynamic' = Dim x(); si no, dimensiones fijas. */
  dims: null | 'dynamic' | DimSpec[];
  type: string | null;
  /** Solo para Const. */
  constExpr?: Expr;
}

export interface ParamDecl {
  name: string;
  optional: boolean;
  byVal: boolean;
  byRef: boolean;
  type: string | null;
  hasDefault: boolean;
  def?: Expr;
}

export interface ProcDecl {
  kind: 'sub' | 'function';
  name: string;
  params: ParamDecl[];
  returnType: string | null;
  body: Stmt[];
  labels: Map<string, number>;
  /** Nombres declarados en orden (parámetros incluidos) para el panel de variables. */
  declared: Array<{ name: string; type: string | null }>;
  line: number;
}

export interface Program {
  optionExplicit: boolean;
  compareText: boolean;
  moduleDecls: Stmt[];
  procs: ProcDecl[];
}

export interface Expr {
  k:
    | 'lit-num'
    | 'lit-str'
    | 'lit-date'
    | 'lit-bool'
    | 'lit-empty'
    | 'lit-null'
    | 'lit-nothing'
    | 'var'
    | 'with-ref'
    | 'member'
    | 'callname'
    | 'index'
    | 'bin'
    | 'un';
  v?: number | string | boolean;
  name?: string;
  obj?: Expr;
  /** Argumentos de llamada a nombre/método (con posibles nombres). */
  rawArgs?: RawArg[];
  /** Índices de acceso a matriz (a(1, 2)). */
  args?: Expr[];
  a?: Expr;
  b?: Expr;
  op?: string;
  line?: number;
}

export interface RawArg {
  name?: string;
  expr: Expr;
}

export type Stmt =
  | { k: 'decl'; kind: 'dim' | 'const' | 'static'; items: Declarator[]; line: number }
  | { k: 'assign'; target: Expr; value: Expr; isSet: boolean; line: number }
  | { k: 'call'; callee: Expr; args: RawArg[]; line: number }
  | { k: 'if-inline'; cond: Expr; then: Stmt[]; else: Stmt[] | null; line: number }
  | { k: 'if'; cond: Expr; then: Stmt[]; elseIfs: Array<{ cond: Expr; body: Stmt[]; line: number }>; else: Stmt[] | null; elseLine: number | null; endLine: number; line: number }
  | { k: 'for'; varName: string; from: Expr; to: Expr; step: Expr | null; body: Stmt[]; nextLine: number; line: number }
  | { k: 'foreach'; varName: string; container: Expr; body: Stmt[]; nextLine: number; line: number }
  | { k: 'do'; mode: 'whilePre' | 'untilPre' | 'whilePost' | 'untilPost'; cond: Expr | null; body: Stmt[]; loopLine: number; line: number }
  | { k: 'while'; cond: Expr; body: Stmt[]; wendLine: number; line: number }
  | { k: 'with'; expr: Expr; body: Stmt[]; endLine: number; line: number }
  | { k: 'exit'; what: 'for' | 'do' | 'sub' | 'function'; line: number }
  | { k: 'end-stmt'; line: number }
  | { k: 'on-error'; mode: 'resumeNext' | 'goto0' | 'label'; labelName?: string; idx: number; line: number }
  | { k: 'resume'; mode: 'same' | 'next' | 'label'; labelName?: string; idx: number; line: number }
  | { k: 'goto'; labelName: string; idx: number; line: number }
  | { k: 'label'; name: string; line: number }
  | { k: 'redim'; preserve: boolean; items: Array<{ name: string; dims: DimSpec[]; type: string | null }>; line: number }
  | { k: 'erase'; names: string[]; line: number }
  | { k: 'debug-print'; parts: Array<{ sep: ',' | ';' | null; expr: Expr }>; trailing: boolean; line: number }
  | { k: 'stop-stmt'; line: number };

export function compileError(detail: string, line: number): never {
  throw new VbaCompileError(detail, line);
}

// ───────────── palabras reservadas ─────────────

const HARD_KEYWORDS = new Set([
  'if', 'then', 'else', 'elseif', 'end', 'sub', 'function', 'dim', 'const', 'static', 'public', 'private', 'global',
  'for', 'each', 'to', 'step', 'next', 'do', 'while', 'until', 'loop', 'wend', 'with', 'exit', 'on', 'resume',
  'goto', 'gosub', 'call', 'set', 'let', 'rem', 'option', 'explicit', 'compare', 'redim', 'preserve', 'erase',
  'stop', 'as', 'byval', 'byref', 'optional', 'in', 'new', 'not', 'and', 'or', 'xor', 'eqv', 'imp', 'like', 'is',
  'true', 'false', 'empty', 'null', 'nothing', 'select', 'case', 'type', 'property', 'friend', 'paramarray', 'withevents',
]);

// ───────────── analizador ─────────────

class Parser {
  private lines: SrcLine[];
  private li = 0;
  private toks: Tok[] = [];
  private p = 0;
  private labelNames = new Set<string>();

  constructor(lines: SrcLine[]) {
    this.lines = lines;
  }

  private loadLine(i: number): void {
    this.li = i;
    this.toks = i < this.lines.length ? this.lines[i].toks : [];
    this.p = 0;
  }

  private get line(): number {
    return this.li < this.lines.length ? this.lines[this.li].no : 0;
  }

  private atLineEnd(): boolean {
    return this.p >= this.toks.length;
  }

  private peek(offset = 0): Tok | null {
    return this.toks[this.p + offset] ?? null;
  }

  private isOp(text: string, offset = 0): boolean {
    const t = this.peek(offset);
    return !!t && t.t === 'op' && t.text === text;
  }

  private isKw(word: string, offset = 0): boolean {
    const t = this.peek(offset);
    return !!t && t.t === 'id' && t.text.toLowerCase() === word;
  }

  private takeOp(text: string): boolean {
    if (this.isOp(text)) {
      this.p++;
      return true;
    }
    return false;
  }

  private takeKw(word: string): boolean {
    if (this.isKw(word)) {
      this.p++;
      return true;
    }
    return false;
  }

  private expectOp(text: string, what?: string): void {
    if (!this.takeOp(text)) compileError(`Se esperaba «${text}»${what ? ` ${what}` : ''}.`, this.line);
  }

  private expectKw(word: string): void {
    if (!this.takeKw(word)) compileError(`Se esperaba «${word}».`, this.line);
  }

  private expectIdentifier(what = 'un identificador'): string {
    const t = this.peek();
    if (!t || t.t !== 'id' || HARD_KEYWORDS.has(t.text.toLowerCase())) compileError(`Se esperaba ${what}.`, this.line);
    this.p++;
    return t.text;
  }

  private nextContentLine(from: number): number {
    let i = from;
    while (i < this.lines.length && this.lines[i].toks.length === 0) i++;
    return i;
  }

  // ───────────── módulo ─────────────

  parseModule(): Program {
    const program: Program = { optionExplicit: false, compareText: false, moduleDecls: [], procs: [] };
    const procNames = new Set<string>();
    let i = this.nextContentLine(0);
    let sawCode = false;
    while (i < this.lines.length) {
      this.loadLine(i);
      const first = this.peek()!;
      const kw = first.t === 'id' ? first.text.toLowerCase() : '';
      if (kw === 'option') {
        if (sawCode) compileError('Las instrucciones Option deben preceder a cualquier otro código del módulo.', this.line);
        this.p++;
        const opt = this.peek();
        if (!opt || opt.t !== 'id') compileError('Se esperaba Explicit o Compare tras «Option».', this.line);
        this.p++;
        const which = opt.text.toLowerCase();
        if (which === 'explicit') {
          program.optionExplicit = true;
        } else if (which === 'compare') {
          const mode = this.expectIdentifier('Text o Binary tras Option Compare').toLowerCase();
          if (mode === 'text') program.compareText = true;
          else if (mode !== 'binary' && mode !== 'database') compileError('Se esperaba Text o Binary tras «Option Compare».', this.line);
        } else {
          compileError('Se esperaba Explicit o Compare tras «Option».', this.line);
        }
        if (!this.atLineEnd()) compileError('Texto no válido después de la instrucción Option.', this.line);
        i = this.nextContentLine(i + 1);
        continue;
      }
      if (kw === 'sub' || kw === 'function' || ((kw === 'public' || kw === 'private' || kw === 'friend' || kw === 'static') && this.isKw('sub', 1)) || ((kw === 'public' || kw === 'private' || kw === 'friend' || kw === 'static') && this.isKw('function', 1))) {
        const proc = this.parseProc(i);
        if (procNames.has(proc.name.toLowerCase())) compileError(`Declaración duplicada en el ámbito actual: «${proc.name}».`, proc.line);
        procNames.add(proc.name.toLowerCase());
        program.procs.push(proc);
        sawCode = true;
        i = this.nextContentLine(this.li + 1);
        continue;
      }
      if (kw === 'public' || kw === 'private' || kw === 'global' || kw === 'dim' || kw === 'const') {
        const stmt = this.parseModuleDecl();
        program.moduleDecls.push(stmt);
        sawCode = true;
        i = this.nextContentLine(this.li + 1);
        continue;
      }
      if (kw === 'property' || kw === 'type' || kw === 'class' || kw === 'declare' || kw === 'event' || kw === 'implements') {
        compileError(`«${first.text}» no está disponible en este intérprete de macros.`, this.line);
      }
      compileError('Instrucción no válida fuera de un procedimiento.', this.line);
    }
    return program;
  }

  private parseModuleDecl(): Stmt {
    const line = this.line;
    let kw = this.peek()!.text.toLowerCase();
    this.p++;
    if (kw === 'public' || kw === 'private' || kw === 'global') {
      if (this.takeKw('const')) kw = 'const';
      else this.takeKw('dim');
    }
    const kind: 'dim' | 'const' = kw === 'const' ? 'const' : 'dim';
    const items = this.parseDeclItems(kind === 'const');
    if (!this.atLineEnd()) compileError('Texto no válido al final de la declaración.', this.line);
    return { k: 'decl', kind, items, line };
  }

  // ───────────── procedimientos ─────────────

  private parseProc(startLine: number): ProcDecl {
    this.loadLine(startLine);
    while (this.isKw('public') || this.isKw('private') || this.isKw('friend') || this.isKw('static')) this.p++;
    const kindTok = this.peek()!;
    const kw = kindTok.text.toLowerCase();
    if (kw !== 'sub' && kw !== 'function') compileError('Se esperaba Sub o Function.', this.line);
    const kind: 'sub' | 'function' = kw === 'sub' ? 'sub' : 'function';
    this.p++;
    const name = this.expectIdentifier('el nombre del procedimiento');
    const params: ParamDecl[] = [];
    if (this.takeOp('(')) {
      if (!this.takeOp(')')) {
        for (;;) {
          params.push(this.parseParam());
          if (this.takeOp(',')) continue;
          this.expectOp(')', 'para cerrar la lista de parámetros');
          break;
        }
      }
    }
    let returnType: string | null = null;
    if (this.takeKw('as')) returnType = this.parseTypeName();
    if (!this.atLineEnd()) compileError('Texto no válido al final de la cabecera del procedimiento.', this.line);
    const headerLine = this.line;
    this.labelNames.clear();

    const body: Stmt[] = [];
    const endKw = kind === 'sub' ? 'sub' : 'function';
    let i = this.nextContentLine(startLine + 1);
    for (;;) {
      if (i >= this.lines.length) compileError(`Bloque ${kind === 'sub' ? 'Sub' : 'Function'} sin «End ${endKw === 'sub' ? 'Sub' : 'Function'}».`, headerLine);
      this.loadLine(i);
      if (this.isKw('end') && this.isKw(endKw, 1)) {
        this.p += 2;
        if (!this.atLineEnd()) compileError('Texto no válido después de «End Sub».', this.line);
        break;
      }
      this.parseStatementsInto(body, true, null);
      i = this.nextContentLine(this.li + 1);
    }

    const proc: ProcDecl = { kind, name, params, returnType, body, labels: new Map(), declared: [], line: headerLine };
    for (const prm of params) proc.declared.push({ name: prm.name, type: prm.type });
    collectDeclared(body, proc.declared);
    resolveLabels(proc);
    return proc;
  }

  private parseParam(): ParamDecl {
    const optional = this.takeKw('optional');
    if (this.isKw('paramarray')) compileError('ParamArray no está disponible en este intérprete de macros.', this.line);
    const byVal = this.takeKw('byval');
    const byRef = this.takeKw('byref');
    const name = this.expectIdentifier('el nombre del parámetro');
    if (this.takeOp('(')) this.expectOp(')', 'para cerrar los paréntesis del parámetro');
    let type: string | null = null;
    if (this.takeKw('as')) type = this.parseTypeName();
    let hasDefault = false;
    let def: Expr | undefined;
    if (this.takeOp('=')) {
      if (!optional) compileError(`El parámetro «${name}» necesita Optional para tener un valor predeterminado.`, this.line);
      hasDefault = true;
      def = this.parseExpr();
    }
    return { name, optional, byVal, byRef, type, hasDefault, def };
  }

  private parseTypeName(): string {
    const t = this.peek();
    if (!t || t.t !== 'id') compileError('Se esperaba un nombre de tipo tras As.', this.line);
    this.p++;
    const lower = t.text.toLowerCase();
    if (!TYPE_NAMES.has(lower)) compileError(`Tipo no definido: «${t.text}».`, this.line);
    return lower;
  }

  // ───────────── instrucciones ─────────────

  private checkStopper(stop: Set<string>): string | null {
    const t = this.peek();
    if (!t || t.t !== 'id') return null;
    const kw = t.text.toLowerCase();
    if (kw === 'end') {
      const nxt = this.peek(1);
      if (nxt && nxt.t === 'id') {
        const nk = nxt.text.toLowerCase();
        if (nk === 'if') return stop.has('endif') ? 'endif' : null;
        if (nk === 'with') return stop.has('endwith') ? 'endwith' : null;
      }
      return null;
    }
    return stop.has(kw) ? kw : null;
  }

  /** Analiza las instrucciones de la línea actual hasta el final o hasta un tope de bloque. */
  private parseStatementsInto(out: Stmt[], allowLabels: boolean, stop: Set<string> | null): void {
    for (;;) {
      if (this.atLineEnd()) return;
      if (stop && this.checkStopper(stop)) return;
      out.push(this.parseOne(allowLabels));
      if (this.takeOp(':')) continue;
      if (!this.atLineEnd() && !this.isKw('else')) compileError('Se esperaba el final de la instrucción.', this.line);
      return;
    }
  }

  private parseOne(allowLabels: boolean): Stmt {
    const line = this.line;
    const t = this.peek()!;
    if (t.t === 'num') {
      // Etiqueta numérica: «10:» o «10 x = 1».
      this.p++;
      this.takeOp(':');
      this.registerLabel(String(t.num ?? ''), line, allowLabels);
      if (this.atLineEnd()) return { k: 'label', name: String(t.num ?? ''), line };
      return this.parseOne(allowLabels);
    }
    if (t.t === 'id') {
      const kw = t.text.toLowerCase();
      if (this.isOp(':', 1)) {
        this.registerLabel(kw, line, allowLabels);
        this.p += 2;
        if (this.atLineEnd()) return { k: 'label', name: kw, line };
        return this.parseOne(allowLabels);
      }
      switch (kw) {
        case 'dim':
        case 'static':
          this.p++;
          return this.parseDecl(kw === 'static' ? 'static' : 'dim', line);
        case 'const':
          this.p++;
          return this.parseDecl('const', line);
        case 'public':
        case 'private':
        case 'global':
          compileError(`«${t.text}» solo puede usarse en el nivel del módulo.`, line);
          break;
        case 'if':
          return this.parseIf(line);
        case 'for':
          return this.parseFor(line);
        case 'do':
          return this.parseDo(line);
        case 'while':
          return this.parseWhile(line);
        case 'with':
          return this.parseWith(line);
        case 'exit':
          return this.parseExit(line);
        case 'end':
          return this.parseEnd(line);
        case 'on':
          return this.parseOnError(line);
        case 'resume':
          return this.parseResume(line);
        case 'goto': {
          this.p++;
          return { k: 'goto', labelName: this.labelRef(), idx: -1, line };
        }
        case 'gosub':
          compileError('GoSub no está disponible en este intérprete de macros.', line);
          break;
        case 'return':
          compileError('Return no está disponible en este intérprete de macros.', line);
          break;
        case 'select':
          compileError('Select Case no está disponible en este intérprete de macros.', line);
          break;
        case 'call':
          return this.parseCall(line);
        case 'set':
          return this.parseAssign(line, true);
        case 'let':
          this.p++;
          return this.parseAssign(line, false);
        case 'redim':
          return this.parseRedim(line);
        case 'erase':
          return this.parseErase(line);
        case 'stop':
          this.p++;
          if (!this.atLineEnd()) compileError('Texto no válido después de Stop.', this.line);
          return { k: 'stop-stmt', line };
        case 'option':
          compileError('Las instrucciones Option deben estar al nivel del módulo.', line);
          break;
        case 'elseif':
        case 'else':
        case 'loop':
        case 'wend':
        case 'next':
          compileError(`«${t.text}» sin el bloque correspondiente.`, line);
          break;
        case 'debug': {
          if (this.isOp('.', 1) && this.isKw('print', 2)) {
            this.p += 3;
            return this.parseDebugPrint(line);
          }
          break;
        }
        default:
          break;
      }
    }
    return this.parseAssignOrCall(line);
  }

  private registerLabel(name: string, line: number, allowLabels: boolean): void {
    if (!allowLabels) compileError('Las etiquetas solo pueden aparecer al nivel del procedimiento.', line);
    if (this.labelNames.has(name)) compileError(`Etiqueta duplicada: «${name}».`, line);
    this.labelNames.add(name);
  }

  private labelRef(): string {
    const t = this.peek();
    if (!t || (t.t !== 'id' && t.t !== 'num')) compileError('Se esperaba el nombre de una etiqueta.', this.line);
    const name = t.t === 'num' ? String(t.num ?? '') : t.text.toLowerCase();
    this.p++;
    return name;
  }

  private parseDecl(kind: 'dim' | 'const' | 'static', line: number): Stmt {
    const items = this.parseDeclItems(kind === 'const');
    if (!this.atLineEnd()) compileError('Texto no válido al final de la declaración.', this.line);
    return { k: 'decl', kind, items, line };
  }

  private parseDeclItems(isConst: boolean): Declarator[] {
    const items: Declarator[] = [];
    for (;;) {
      const name = this.expectIdentifier('el nombre de la variable');
      if (this.isOp('(')) {
        this.p++;
        if (this.takeOp(')')) {
          items.push({ name, dims: 'dynamic', type: null });
        } else {
          const dims: DimSpec[] = [this.parseDimSpec()];
          while (this.takeOp(',')) dims.push(this.parseDimSpec());
          this.expectOp(')', 'para cerrar las dimensiones de la matriz');
          items.push({ name, dims, type: null });
        }
      } else {
        items.push({ name, dims: null, type: null });
      }
      if (this.takeKw('as')) {
        if (this.isKw('new')) compileError('New no está disponible en este intérprete de macros.', this.line);
        items[items.length - 1].type = this.parseTypeName();
      }
      if (isConst) {
        if (this.takeOp('=')) items[items.length - 1].constExpr = this.parseExpr();
        else compileError(`La constante «${name}» necesita un valor con «=».`, this.line);
      }
      if (!this.takeOp(',')) break;
    }
    return items;
  }

  private parseDimSpec(): DimSpec {
    const first = this.parseExpr();
    if (this.takeKw('to')) return { lo: first, hi: this.parseExpr() };
    return { hi: first };
  }

  private parseIf(line: number): Stmt {
    this.p++; // If
    const cond = this.parseExpr();
    this.expectKw('then');
    if (this.atLineEnd()) return this.parseIfBlock(line, cond);
    // If en una línea: instrucciones hasta Else.
    const thenPart: Stmt[] = [];
    let elsePart: Stmt[] | null = null;
    for (;;) {
      if (this.atLineEnd()) break;
      if (this.isKw('else') && (thenPart.length > 0 || elsePart !== null)) {
        this.p++;
        elsePart = [];
        continue;
      }
      const st = this.parseOne(false);
      (elsePart ?? thenPart).push(st);
      if (this.takeOp(':')) continue;
      break;
    }
    if (!this.atLineEnd()) compileError('Se esperaba el final de la instrucción.', this.line);
    return { k: 'if-inline', cond, then: thenPart, else: elsePart, line };
  }

  private parseIfBlock(line: number, cond: Expr): Stmt {
    const thenBody: Stmt[] = [];
    const elseIfs: Array<{ cond: Expr; body: Stmt[]; line: number }> = [];
    let elseBody: Stmt[] | null = null;
    let elseLine: number | null = null;
    let endLine = 0;
    const stop = new Set(['elseif', 'else', 'endif']);
    let target = thenBody;
    let i = this.nextContentLine(this.li + 1);
    for (;;) {
      if (i >= this.lines.length) compileError('Bloque If sin End If.', line);
      this.loadLine(i);
      if (this.isKw('end') && (this.isKw('sub', 1) || this.isKw('function', 1))) {
        compileError('Bloque If sin End If.', line);
      }
      if (this.isKw('end') && this.isKw('if', 1)) {
        endLine = this.line;
        this.p += 2;
        if (!this.atLineEnd()) compileError('Texto no válido después de «End If».', this.line);
        break;
      }
      if (this.isKw('elseif')) {
        const eiLine = this.line;
        this.p++;
        const eiCond = this.parseExpr();
        this.expectKw('then');
        if (!this.atLineEnd()) compileError('En un bloque If, «Then» debe ser lo último de la línea.', this.line);
        const body: Stmt[] = [];
        elseIfs.push({ cond: eiCond, body, line: eiLine });
        target = body;
        i = this.nextContentLine(this.li + 1);
        continue;
      }
      if (this.isKw('else')) {
        this.p++;
        if (!this.atLineEnd()) compileError('En un bloque If, «Else» debe ir solo en su línea.', this.line);
        elseLine = this.line;
        elseBody = [];
        target = elseBody;
        i = this.nextContentLine(this.li + 1);
        continue;
      }
      this.parseStatementsInto(target, false, stop);
      i = this.nextContentLine(this.li + 1);
    }
    return { k: 'if', cond, then: thenBody, elseIfs, else: elseBody, elseLine, endLine, line };
  }

  /** Cuerpo de un bucle hasta la línea que empieza por `stopKw`. */
  private parseLoopBody(body: Stmt[], stopKw: string, startLine: number, declLine: number): number {
    const blockName = stopKw === 'next' ? 'Bloque For sin Next.' : stopKw === 'loop' ? 'Bloque Do sin Loop.' : stopKw === 'wend' ? 'Bloque While sin Wend.' : `Bloque sin «${stopKw}».`;
    const stop = new Set([stopKw]);
    let i = this.nextContentLine(startLine);
    for (;;) {
      if (i >= this.lines.length) compileError(blockName, declLine);
      this.loadLine(i);
      if (this.isKw('end') && (this.isKw('sub', 1) || this.isKw('function', 1))) {
        compileError(blockName, declLine);
      }
      if (this.isKw(stopKw)) return i;
      this.parseStatementsInto(body, false, stop);
      i = this.nextContentLine(this.li + 1);
    }
  }

  private takeNextLine(declLine: number, blockName: string): number {
    const lineNo = this.line;
    this.p++; // Next
    if (!this.atLineEnd()) {
      const t = this.peek()!;
      if (t.t === 'id' && !HARD_KEYWORDS.has(t.text.toLowerCase())) this.p++;
      else compileError(`Se esperaba el nombre de la variable de control tras ${blockName}.`, this.line);
      if (!this.atLineEnd()) compileError('Next con varias variables no está disponible; usa un Next por bucle.', this.line);
    }
    return lineNo;
  }

  private parseFor(line: number): Stmt {
    this.p++; // For
    if (this.takeKw('each')) {
      const varName = this.expectIdentifier('el nombre de la variable de control');
      this.expectKw('in');
      const container = this.parseExpr();
      if (!this.atLineEnd()) compileError('Texto no válido al final de «For Each».', this.line);
      const body: Stmt[] = [];
      this.parseLoopBody(body, 'next', this.li + 1, line);
      const nextLine = this.takeNextLine(line, 'Next');
      return { k: 'foreach', varName, container, body, nextLine, line };
    }
    const varName = this.expectIdentifier('el nombre de la variable de control');
    this.expectOp('=', 'en la instrucción For');
    const from = this.parseExpr();
    this.expectKw('to');
    const to = this.parseExpr();
    let step: Expr | null = null;
    if (this.takeKw('step')) step = this.parseExpr();
    if (!this.atLineEnd()) compileError('Texto no válido al final de «For».', this.line);
    const body: Stmt[] = [];
    this.parseLoopBody(body, 'next', this.li + 1, line);
    const nextLine = this.takeNextLine(line, 'Next');
    return { k: 'for', varName, from, to, step, body, nextLine, line };
  }

  private parseDo(line: number): Stmt {
    this.p++; // Do
    let mode: 'whilePre' | 'untilPre' | null = null;
    let cond: Expr | null = null;
    if (this.takeKw('while')) {
      mode = 'whilePre';
      cond = this.parseExpr();
    } else if (this.takeKw('until')) {
      mode = 'untilPre';
      cond = this.parseExpr();
    }
    if (!this.atLineEnd()) compileError('Texto no válido al final de «Do».', this.line);
    const body: Stmt[] = [];
    const loopIdx = this.parseLoopBody(body, 'loop', this.li + 1, line);
    this.loadLine(loopIdx);
    const loopLine = this.line;
    this.p++; // Loop
    let post: 'while' | 'until' | null = null;
    let postCond: Expr | null = null;
    if (this.takeKw('while')) post = 'while';
    else if (this.takeKw('until')) post = 'until';
    if (post) postCond = this.parseExpr();
    if (!this.atLineEnd()) compileError('Texto no válido al final de «Loop».', this.line);
    if (mode && post) compileError('No se puede combinar While/Until delante y detrás del bucle Do.', line);
    const finalMode = mode ?? (post === 'while' ? 'whilePost' : post === 'until' ? 'untilPost' : 'whilePre');
    return { k: 'do', mode: finalMode, cond: mode ? cond : postCond, body, loopLine, line };
  }

  private parseWhile(line: number): Stmt {
    this.p++; // While
    const cond = this.parseExpr();
    if (!this.atLineEnd()) compileError('Texto no válido al final de «While».', this.line);
    const body: Stmt[] = [];
    const wendIdx = this.parseLoopBody(body, 'wend', this.li + 1, line);
    this.loadLine(wendIdx);
    const wendLine = this.line;
    this.p++;
    if (!this.atLineEnd()) compileError('Texto no válido después de Wend.', this.line);
    return { k: 'while', cond, body, wendLine, line };
  }

  private parseWith(line: number): Stmt {
    this.p++; // With
    const expr = this.parseExpr();
    if (!this.atLineEnd()) compileError('Texto no válido al final de «With».', this.line);
    const body: Stmt[] = [];
    const stop = new Set(['endwith']);
    let endLine = 0;
    let i = this.nextContentLine(this.li + 1);
    for (;;) {
      if (i >= this.lines.length) compileError('Bloque With sin End With.', line);
      this.loadLine(i);
      if (this.isKw('end') && this.isKw('with', 1)) {
        endLine = this.line;
        this.p += 2;
        if (!this.atLineEnd()) compileError('Texto no válido después de «End With».', this.line);
        break;
      }
      this.parseStatementsInto(body, false, stop);
      i = this.nextContentLine(this.li + 1);
    }
    return { k: 'with', expr, body, endLine, line };
  }

  private parseExit(line: number): Stmt {
    this.p++; // Exit
    const t = this.peek();
    if (!t || t.t !== 'id') compileError('Se esperaba For, Do, Sub o Function tras Exit.', line);
    this.p++;
    const kw = t.text.toLowerCase();
    if (kw === 'for' || kw === 'do' || kw === 'sub' || kw === 'function') return { k: 'exit', what: kw, line };
    compileError('Se esperaba For, Do, Sub o Function tras Exit.', line);
  }

  private parseEnd(line: number): Stmt {
    this.p++; // End
    if (this.atLineEnd()) return { k: 'end-stmt', line };
    const kw = this.peek()!.text.toLowerCase();
    if (kw === 'sub' || kw === 'function' || kw === 'if' || kw === 'with') {
      compileError(`«End ${kw}» sin el bloque correspondiente.`, this.line);
    }
    compileError('Se esperaba Sub, Function, If o With tras End.', this.line);
  }

  private parseOnError(line: number): Stmt {
    this.p++; // On
    if (!this.takeKw('error')) compileError('Se esperaba «Error» tras «On».', line);
    if (this.takeKw('resume')) {
      if (!this.takeKw('next')) compileError('Se esperaba «Next» tras «On Error Resume».', line);
      if (!this.atLineEnd()) compileError('Texto no válido al final de «On Error Resume Next».', this.line);
      return { k: 'on-error', mode: 'resumeNext', idx: -1, line };
    }
    if (this.takeKw('goto')) {
      const t = this.peek();
      if (t && t.t === 'num' && t.num === 0) {
        this.p++;
        if (!this.atLineEnd()) compileError('Texto no válido al final de «On Error GoTo 0».', this.line);
        return { k: 'on-error', mode: 'goto0', idx: -1, line };
      }
      const name = this.expectIdentifier('el nombre de la etiqueta tras «On Error GoTo»');
      return { k: 'on-error', mode: 'label', labelName: name.toLowerCase(), idx: -1, line };
    }
    compileError('Se esperaba «Resume Next» o «GoTo …» tras «On Error».', line);
  }

  private parseResume(line: number): Stmt {
    this.p++; // Resume
    if (this.atLineEnd()) return { k: 'resume', mode: 'same', idx: -1, line };
    if (this.takeKw('next')) return { k: 'resume', mode: 'next', idx: -1, line };
    const t = this.peek();
    if (t && (t.t === 'id' || t.t === 'num')) {
      const name = t.t === 'num' ? String(t.num ?? '') : t.text.toLowerCase();
      this.p++;
      return { k: 'resume', mode: 'label', labelName: name, idx: -1, line };
    }
    compileError('Se esperaba Next o una etiqueta tras Resume.', line);
  }

  private parseCall(line: number): Stmt {
    this.p++; // Call
    const lineNo = this.line;
    const expr = this.parseExpr();
    if (this.isOp('(')) {
      const node = this.parseArgsAfterLParen(expr);
      return { k: 'call', callee: node.expr, args: node.args, line: lineNo };
    }
    let args: RawArg[] = [];
    if (!this.atLineEnd() && this.startsOperand()) {
      if (expr.k !== 'var' && expr.k !== 'callname' && expr.k !== 'member') {
        compileError('La instrucción Call necesita un procedimiento.', lineNo);
      }
      args = this.parseCallArgs();
    }
    return { k: 'call', callee: expr, args, line: lineNo };
  }

  private parseAssign(line: number, isSet: boolean): Stmt {
    if (isSet) this.p++; // Set
    const lineNo = this.line;
    // El lado izquierdo se analiza sin comparaciones para que «x = 5» sea asignación
    // y no la expresión de comparación «x = 5».
    const target = this.parsePostfix();
    this.expectOp('=', isSet ? 'en la instrucción Set' : '');
    const value = this.parseExpr();
    if (target.k !== 'var' && target.k !== 'member' && target.k !== 'callname' && target.k !== 'index') {
      compileError('El lado izquierdo de la asignación no es válido.', lineNo);
    }
    // Range("A1") = 5 asigna la propiedad predeterminada: se decide en tiempo de ejecución.
    return { k: 'assign', target, value, isSet, line: lineNo };
  }

  private parseRedim(line: number): Stmt {
    this.p++; // ReDim
    const preserve = this.takeKw('preserve');
    const items: Array<{ name: string; dims: DimSpec[]; type: string | null }> = [];
    for (;;) {
      const t = this.peek();
      if (!t || t.t !== 'id' || HARD_KEYWORDS.has(t.text.toLowerCase())) compileError('Se esperaba el nombre de la matriz tras ReDim.', this.line);
      this.p++;
      this.expectOp('(', 'con las nuevas dimensiones de la matriz');
      const dims: DimSpec[] = [this.parseDimSpec()];
      while (this.takeOp(',')) dims.push(this.parseDimSpec());
      this.expectOp(')', 'para cerrar las dimensiones');
      let type: string | null = null;
      if (this.takeKw('as')) type = this.parseTypeName();
      items.push({ name: t.text, dims, type });
      if (!this.takeOp(',')) break;
    }
    if (!this.atLineEnd()) compileError('Texto no válido al final de ReDim.', this.line);
    return { k: 'redim', preserve, items, line };
  }

  private parseErase(line: number): Stmt {
    this.p++; // Erase
    const names: string[] = [];
    for (;;) {
      const t = this.peek();
      if (!t || t.t !== 'id') compileError('Se esperaba el nombre de una matriz tras Erase.', this.line);
      this.p++;
      names.push(t.text);
      if (!this.takeOp(',')) break;
    }
    if (!this.atLineEnd()) compileError('Texto no válido al final de Erase.', this.line);
    return { k: 'erase', names, line };
  }

  private parseDebugPrint(line: number): Stmt {
    const parts: Array<{ sep: ',' | ';' | null; expr: Expr }> = [];
    let trailing = false;
    if (this.atLineEnd()) return { k: 'debug-print', parts, trailing: false, line };
    for (;;) {
      let sep: ',' | ';' | null = null;
      if (this.isOp(';') || this.isOp(',')) {
        sep = this.peek()!.text as ',' | ';';
        this.p++;
        if (this.atLineEnd()) {
          trailing = true;
          break;
        }
      } else if (parts.length > 0) {
        compileError('Se esperaba «;» o «,» entre los elementos de Debug.Print.', line);
      }
      parts.push({ sep, expr: this.parseExpr() });
      if (this.atLineEnd()) break;
    }
    return { k: 'debug-print', parts, trailing, line };
  }

  /** Instrucción que empieza con una expresión: asignación o llamada. */
  private parseAssignOrCall(line: number): Stmt {
    const t = this.peek()!;
    const lineNo = this.line;
    // Se analiza el posible destino con la cadena de postfijos (variables, miembros,
    // índices) sin consumir el «=» como comparación.
    const expr = this.parsePostfix();
    if (this.takeOp('=')) {
      const value = this.parseExpr();
      if (expr.k !== 'var' && expr.k !== 'member' && expr.k !== 'callname' && expr.k !== 'index') {
        compileError('El lado izquierdo de la asignación no es válido.', lineNo);
      }
      return { k: 'assign', target: expr, value, isSet: false, line: lineNo };
    }
    if (!this.atLineEnd() && this.startsOperand()) {
      if (expr.k !== 'var' && expr.k !== 'callname' && expr.k !== 'member') {
        compileError('Se esperaba el final de la instrucción.', lineNo);
      }
      const args = this.parseCallArgs();
      return { k: 'call', callee: expr, args, line: lineNo };
    }
    if (expr.k === 'var' || expr.k === 'callname' || expr.k === 'member') {
      return { k: 'call', callee: expr, args: [], line: lineNo };
    }
    compileError('Se esperaba el final de la instrucción.', lineNo);
    void t;
    void line;
  }

  private startsOperand(): boolean {
    const t = this.peek();
    if (!t) return false;
    if (t.t === 'num' || t.t === 'str' || t.t === 'date') return true;
    if (t.t === 'op') return t.text === '(' || t.text === '.';
    if (t.t === 'id') return t.text.toLowerCase() !== 'else';
    return false;
  }

  private parseCallArgs(): RawArg[] {
    const args: RawArg[] = [];
    for (;;) {
      const t = this.peek()!;
      if (t.t === 'id' && !HARD_KEYWORDS.has(t.text.toLowerCase()) && this.isOp(':=', 1)) {
        const name = t.text;
        this.p += 2;
        args.push({ name, expr: this.parseExpr() });
      } else {
        args.push({ expr: this.parseExpr() });
      }
      if (!this.takeOp(',')) break;
    }
    return args;
  }

  // ───────────── expresiones ─────────────

  private parseExpr(): Expr {
    return this.parseImp();
  }

  private parseImp(): Expr {
    let a = this.parseEqv();
    while (this.isKw('imp')) {
      this.p++;
      a = { k: 'bin', op: 'Imp', a, b: this.parseEqv(), line: this.line };
    }
    return a;
  }

  private parseEqv(): Expr {
    let a = this.parseXor();
    while (this.isKw('eqv')) {
      this.p++;
      a = { k: 'bin', op: 'Eqv', a, b: this.parseXor(), line: this.line };
    }
    return a;
  }

  private parseXor(): Expr {
    let a = this.parseOr();
    while (this.isKw('xor')) {
      this.p++;
      a = { k: 'bin', op: 'Xor', a, b: this.parseOr(), line: this.line };
    }
    return a;
  }

  private parseOr(): Expr {
    let a = this.parseAnd();
    while (this.isKw('or')) {
      this.p++;
      a = { k: 'bin', op: 'Or', a, b: this.parseAnd(), line: this.line };
    }
    return a;
  }

  private parseAnd(): Expr {
    let a = this.parseNot();
    while (this.isKw('and')) {
      this.p++;
      a = { k: 'bin', op: 'And', a, b: this.parseNot(), line: this.line };
    }
    return a;
  }

  private parseNot(): Expr {
    if (this.isKw('not')) {
      const line = this.line;
      this.p++;
      return { k: 'un', op: 'not', a: this.parseNot(), line };
    }
    return this.parseCmp();
  }

  private parseCmp(): Expr {
    let a = this.parseConcat();
    for (;;) {
      const t = this.peek();
      if (!t) return a;
      if (t.t === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(t.text)) {
        this.p++;
        a = { k: 'bin', op: t.text, a, b: this.parseConcat(), line: this.line };
        continue;
      }
      if (t.t === 'id' && t.text.toLowerCase() === 'like') {
        this.p++;
        a = { k: 'bin', op: 'Like', a, b: this.parseConcat(), line: this.line };
        continue;
      }
      if (t.t === 'id' && t.text.toLowerCase() === 'is') {
        this.p++;
        a = { k: 'bin', op: 'Is', a, b: this.parseConcat(), line: this.line };
        continue;
      }
      return a;
    }
  }

  private parseConcat(): Expr {
    let a = this.parseAdd();
    while (this.isOp('&')) {
      this.p++;
      a = { k: 'bin', op: '&', a, b: this.parseAdd(), line: this.line };
    }
    return a;
  }

  private parseAdd(): Expr {
    let a = this.parseMod();
    while (this.isOp('+') || this.isOp('-')) {
      const op = this.peek()!.text;
      this.p++;
      a = { k: 'bin', op, a, b: this.parseMod(), line: this.line };
    }
    return a;
  }

  private parseMod(): Expr {
    let a = this.parseIntDiv();
    while (this.isKw('mod')) {
      this.p++;
      a = { k: 'bin', op: 'Mod', a, b: this.parseIntDiv(), line: this.line };
    }
    return a;
  }

  private parseIntDiv(): Expr {
    let a = this.parseMul();
    while (this.isOp('\\')) {
      this.p++;
      a = { k: 'bin', op: '\\', a, b: this.parseMul(), line: this.line };
    }
    return a;
  }

  private parseMul(): Expr {
    let a = this.parseUnary();
    while (this.isOp('*') || this.isOp('/')) {
      const op = this.peek()!.text;
      this.p++;
      a = { k: 'bin', op, a, b: this.parseUnary(), line: this.line };
    }
    return a;
  }

  private parseUnary(): Expr {
    if (this.isOp('-') || this.isOp('+')) {
      const op = this.peek()!.text;
      const line = this.line;
      this.p++;
      return { k: 'un', op, a: this.parseUnary(), line };
    }
    return this.parsePow();
  }

  private parsePow(): Expr {
    let a = this.parsePostfix();
    while (this.isOp('^')) {
      this.p++;
      a = { k: 'bin', op: '^', a, b: this.parsePostfix(), line: this.line };
    }
    return a;
  }

  private parsePostfix(): Expr {
    let e = this.parsePrimary();
    for (;;) {
      if (this.isOp('.')) {
        this.p++;
        const t = this.peek();
        if (!t || t.t !== 'id') compileError('Se esperaba el nombre de una propiedad o método tras el punto.', this.line);
        this.p++;
        const node: Expr = { k: 'member', obj: e, name: t.text, line: this.line };
        if (this.isOp('(')) {
          const inv = this.parseArgsAfterLParen(node);
          e = inv.expr;
          continue;
        }
        e = node;
        continue;
      }
      if (this.isOp('(') && (e.k === 'var' || e.k === 'callname' || e.k === 'member' || e.k === 'index')) {
        const name = e.k === 'var' || e.k === 'callname' ? e.name ?? '' : '';
        const base: Expr = e.k === 'var' || e.k === 'callname' ? { k: 'callname', name, line: e.line } : e;
        const inv = this.parseArgsAfterLParen(base);
        e = inv.expr;
        continue;
      }
      return e;
    }
  }

  /** Tras «(» analiza los argumentos y devuelve la expresión de llamada final. */
  private parseArgsAfterLParen(base: Expr): { expr: Expr; args: RawArg[] } {
    this.p++; // (
    const args: RawArg[] = [];
    if (!this.takeOp(')')) {
      for (;;) {
        const t = this.peek();
        if (t && t.t === 'id' && !HARD_KEYWORDS.has(t.text.toLowerCase()) && this.isOp(':=', 1)) {
          const name = t.text;
          this.p += 2;
          args.push({ name, expr: this.parseExpr() });
        } else {
          args.push({ expr: this.parseExpr() });
        }
        if (this.takeOp(',')) continue;
        this.expectOp(')', 'para cerrar la lista de argumentos');
        break;
      }
    }
    if (base.k === 'callname' || base.k === 'member') {
      const node: Expr = { ...base, rawArgs: args };
      return { expr: node, args };
    }
    return { expr: { k: 'index', obj: base, args: args.map(a => a.expr), line: this.line }, args };
  }

  private parsePrimary(): Expr {
    const line = this.line;
    const t = this.peek();
    if (!t) compileError('Se esperaba una expresión.', line);
    if (t.t === 'num') {
      this.p++;
      return { k: 'lit-num', v: t.num, line };
    }
    if (t.t === 'str') {
      this.p++;
      return { k: 'lit-str', v: t.text, line };
    }
    if (t.t === 'date') {
      this.p++;
      return { k: 'lit-date', v: t.num, line };
    }
    if (t.t === 'op') {
      if (t.text === '(') {
        this.p++;
        const e = this.parseExpr();
        this.expectOp(')', 'para cerrar la expresión');
        return e;
      }
      if (t.text === '.') {
        this.p++;
        const name = this.peek();
        if (!name || name.t !== 'id') compileError('Se esperaba el nombre de una propiedad tras el punto.', line);
        this.p++;
        if (this.isOp('(')) {
          return this.parseArgsAfterLParen({ k: 'member', obj: { k: 'with-ref', line }, name: name.text, line }).expr;
        }
        return { k: 'member', obj: { k: 'with-ref', line }, name: name.text, line };
      }
      compileError(`Se esperaba una expresión y se encontró «${t.text}».`, line);
    }
    const kw = t.text.toLowerCase();
    if (kw === 'true' || kw === 'false') {
      this.p++;
      return { k: 'lit-bool', v: kw === 'true', line };
    }
    if (kw === 'empty') {
      this.p++;
      return { k: 'lit-empty', line };
    }
    if (kw === 'null') {
      this.p++;
      return { k: 'lit-null', line };
    }
    if (kw === 'nothing') {
      this.p++;
      return { k: 'lit-nothing', line };
    }
    if (HARD_KEYWORDS.has(kw)) {
      compileError(`La palabra «${t.text}» no se puede usar aquí.`, line);
    }
    this.p++;
    if (this.isOp('(')) {
      return this.parseArgsAfterLParen({ k: 'callname', name: t.text, line }).expr;
    }
    return { k: 'var', name: t.text, line };
  }
}

// ───────────── utilidades posteriores al análisis ─────────────

function collectDeclared(body: Stmt[], out: Array<{ name: string; type: string | null }>): void {
  for (const st of body) {
    if (st.k === 'decl') {
      for (const item of st.items) out.push({ name: item.name, type: item.type });
    } else if (st.k === 'if') {
      collectDeclared(st.then, out);
      for (const ei of st.elseIfs) collectDeclared(ei.body, out);
      if (st.else) collectDeclared(st.else, out);
    } else if (st.k === 'if-inline') {
      collectDeclared(st.then, out);
      if (st.else) collectDeclared(st.else, out);
    } else if (st.k === 'for' || st.k === 'foreach' || st.k === 'do' || st.k === 'while' || st.k === 'with') {
      collectDeclared(st.body, out);
    }
  }
}

/** Completa el mapa de etiquetas del procedimiento y los índices de todos los saltos. */
function resolveLabels(proc: ProcDecl): void {
  const index = new Map<string, number>();
  proc.body.forEach((st, i) => {
    if (st.k === 'label') {
      if (index.has(st.name)) compileError(`Etiqueta duplicada: «${st.name}».`, st.line);
      index.set(st.name, i);
    }
  });
  proc.labels = index;
  const lookup = (name: string | undefined, line: number, kind: string): number => {
    if (!name) compileError(`Se esperaba una etiqueta tras ${kind}.`, line);
    const idx = index.get(name.toLowerCase());
    if (idx === undefined) compileError(`Etiqueta «${name}» no definida (${kind}).`, line);
    return idx;
  };
  const walk = (stmts: Stmt[]): void => {
    for (const st of stmts) {
      if (st.k === 'goto') st.idx = lookup(st.labelName, st.line, 'GoTo');
      else if (st.k === 'on-error' && st.mode === 'label') st.idx = lookup(st.labelName, st.line, 'On Error GoTo');
      else if (st.k === 'resume' && st.mode === 'label') st.idx = lookup(st.labelName, st.line, 'Resume');
      else if (st.k === 'if') {
        walk(st.then);
        for (const ei of st.elseIfs) walk(ei.body);
        if (st.else) walk(st.else);
      } else if (st.k === 'if-inline') {
        walk(st.then);
        if (st.else) walk(st.else);
      } else if (st.k === 'for' || st.k === 'foreach' || st.k === 'do' || st.k === 'while' || st.k === 'with') {
        walk(st.body);
      }
    }
  };
  walk(proc.body);
}

export function parseProgram(lines: SrcLine[]): Program {
  const program = new Parser(lines).parseModule();
  finishChecks(program);
  return program;
}

// ───────────── validación de compilación (nombres, Exit, etiquetas) ─────────────

export function finishChecks(program: Program): void {
  const procNames = new Set(program.procs.map(p => p.name.toLowerCase()));
  const moduleNames = new Set<string>();
  for (const st of program.moduleDecls) {
    if (st.k === 'decl') for (const item of st.items) moduleNames.add(item.name.toLowerCase());
  }
  for (const proc of program.procs) checkProc(program, proc, procNames, moduleNames);
}

function checkProc(program: Program, proc: ProcDecl, procNames: Set<string>, moduleNames: Set<string>): void {
  const explicit = new Set<string>(proc.params.map(p => p.name.toLowerCase()));
  const implicit = new Set<string>();
  const localDecls: string[] = [];
  collectNames(proc.body, explicit, implicit, localDecls);
  const seen = new Set<string>(proc.params.map(p => p.name.toLowerCase()));
  for (const nm of localDecls) {
    if (seen.has(nm)) compileError(`Declaración duplicada en el ámbito actual: «${nm}».`, proc.line);
    seen.add(nm);
  }
  const scope = program.optionExplicit ? explicit : new Set<string>([...explicit, ...implicit]);
  const ctx: CheckCtx = { program, proc, scope, procNames, moduleNames, inFor: false, inDo: false };
  void explicit;
  checkStmts(proc.body, ctx);
}

interface CheckCtx {
  program: Program;
  proc: ProcDecl;
  scope: Set<string>;
  procNames: Set<string>;
  moduleNames: Set<string>;
  inFor: boolean;
  inDo: boolean;
}

function collectNames(body: Stmt[], explicit: Set<string>, implicit: Set<string>, localDecls: string[]): void {
  const walk = (stmts: Stmt[]): void => {
    for (const st of stmts) {
      switch (st.k) {
        case 'decl':
          for (const item of st.items) {
            const n = item.name.toLowerCase();
            explicit.add(n);
            localDecls.push(n);
          }
          break;
        case 'assign':
          for (const n of assignedNames(st.target)) implicit.add(n.toLowerCase());
          break;
        case 'call': {
          const callee = st.callee;
          if (callee.k === 'var' && st.args.length === 0) implicit.add((callee.name ?? '').toLowerCase());
          break;
        }
        case 'for':
          implicit.add(st.varName.toLowerCase());
          walk(st.body);
          break;
        case 'foreach':
          implicit.add(st.varName.toLowerCase());
          walk(st.body);
          break;
        case 'redim':
          for (const item of st.items) implicit.add(item.name.toLowerCase());
          break;
        case 'erase':
          for (const n of st.names) implicit.add(n.toLowerCase());
          break;
        case 'if':
          walk(st.then);
          for (const ei of st.elseIfs) walk(ei.body);
          if (st.else) walk(st.else);
          break;
        case 'if-inline':
          walk(st.then);
          if (st.else) walk(st.else);
          break;
        case 'do':
        case 'while':
        case 'with':
          walk(st.body);
          break;
        default:
          break;
      }
    }
  };
  walk(body);
}

/** Nombres de variable que una asignación declara implícitamente. */
function assignedNames(target: Expr): string[] {
  if (target.k === 'var') return [target.name ?? ''];
  if (target.k === 'callname') return [target.name ?? ''];
  return [];
}

function isKnownCallable(name: string, ctx: CheckCtx): boolean {
  const n = name.toLowerCase();
  return ctx.scope.has(n) || ctx.procNames.has(n) || BUILTIN_FUNCTION_NAMES.has(n) || GLOBAL_NAMES.has(n) || WORKSHEET_FUNCTION_NAMES.has(n) || ctx.moduleNames.has(n);
}

function isKnownValue(name: string, ctx: CheckCtx): boolean {
  const n = name.toLowerCase();
  return ctx.scope.has(n) || ctx.procNames.has(n) || BUILTIN_CONST_NAMES.has(n) || BUILTIN_FUNCTION_NAMES.has(n) || GLOBAL_NAMES.has(n) || ctx.moduleNames.has(n);
}

function checkVarName(name: string | undefined, line: number, ctx: CheckCtx, what: string): void {
  if (name === undefined) return;
  if (!ctx.program.optionExplicit) return;
  const n = name.toLowerCase();
  if (!ctx.scope.has(n) && !ctx.procNames.has(n) && !BUILTIN_CONST_NAMES.has(n) && !BUILTIN_FUNCTION_NAMES.has(n) && !GLOBAL_NAMES.has(n) && !ctx.moduleNames.has(n)) {
    compileError(`Variable no definida: «${name}» (${what}).`, line);
  }
}

function checkStmts(stmts: Stmt[], ctx: CheckCtx): void {
  for (const st of stmts) checkStmt(st, ctx);
}

function checkStmt(st: Stmt, ctx: CheckCtx): void {
  switch (st.k) {
    case 'decl':
      for (const item of st.items) if (item.constExpr) checkExpr(item.constExpr, ctx);
      break;
    case 'assign':
      checkVarName(targetName(st.target), st.line, ctx, 'asignación');
      checkExpr(st.target, ctx);
      checkExpr(st.value, ctx);
      break;
    case 'call': {
      const callee = st.callee;
      if (callee.k === 'var' && st.args.length === 0) {
        const n = (callee.name ?? '').toLowerCase();
        if (!ctx.procNames.has(n) && !BUILTIN_FUNCTION_NAMES.has(n)) {
          compileError(`Instrucción no válida: «${callee.name}» no es un procedimiento.`, st.line);
        }
        break;
      }
      if (callee.k === 'var') {
        const n = (callee.name ?? '').toLowerCase();
        if (!isKnownCallable(n, ctx)) {
          if (ctx.program.optionExplicit) compileError(`Variable no definida: «${callee.name}».`, st.line);
          compileError(`Sub o Function no definida: «${callee.name}».`, st.line);
        }
        for (const a of st.args) checkExpr(a.expr, ctx);
        break;
      }
      checkExpr(callee, ctx);
      for (const a of st.args) checkExpr(a.expr, ctx);
      break;
    }
    case 'if-inline':
      checkExpr(st.cond, ctx);
      checkStmts(st.then, ctx);
      if (st.else) checkStmts(st.else, ctx);
      break;
    case 'if':
      checkExpr(st.cond, ctx);
      checkStmts(st.then, ctx);
      for (const ei of st.elseIfs) {
        checkExpr(ei.cond, ctx);
        checkStmts(ei.body, ctx);
      }
      if (st.else) checkStmts(st.else, ctx);
      break;
    case 'for':
      checkVarName(st.varName, st.line, ctx, 'bucle For');
      checkExpr(st.from, ctx);
      checkExpr(st.to, ctx);
      if (st.step) checkExpr(st.step, ctx);
      ctx.inFor = true;
      checkStmts(st.body, ctx);
      ctx.inFor = false;
      break;
    case 'foreach':
      checkVarName(st.varName, st.line, ctx, 'bucle For Each');
      checkExpr(st.container, ctx);
      ctx.inFor = true;
      checkStmts(st.body, ctx);
      ctx.inFor = false;
      break;
    case 'do':
      if (st.cond) checkExpr(st.cond, ctx);
      ctx.inDo = true;
      checkStmts(st.body, ctx);
      ctx.inDo = false;
      break;
    case 'while':
      checkExpr(st.cond, ctx);
      checkStmts(st.body, ctx);
      break;
    case 'with':
      checkExpr(st.expr, ctx);
      checkStmts(st.body, ctx);
      break;
    case 'exit':
      if (st.what === 'for' && !ctx.inFor) compileError('Exit For solo es válido dentro de un bucle For.', st.line);
      if (st.what === 'do' && !ctx.inDo) compileError('Exit Do solo es válido dentro de un bucle Do.', st.line);
      if (st.what === 'sub' && ctx.proc.kind !== 'sub') compileError('Exit Sub solo es válido en un procedimiento Sub.', st.line);
      if (st.what === 'function' && ctx.proc.kind !== 'function') compileError('Exit Function solo es válido en un procedimiento Function.', st.line);
      break;
    case 'redim':
      for (const item of st.items) {
        checkVarName(item.name, st.line, ctx, 'ReDim');
        for (const d of item.dims) {
          if (d.lo) checkExpr(d.lo, ctx);
          checkExpr(d.hi, ctx);
        }
      }
      break;
    case 'erase':
      for (const n of st.names) checkVarName(n, st.line, ctx, 'Erase');
      break;
    case 'debug-print':
      for (const part of st.parts) checkExpr(part.expr, ctx);
      break;
    default:
      break;
  }
}

function targetName(target: Expr): string | undefined {
  if (target.k === 'var') return target.name;
  if (target.k === 'callname') return target.name;
  return undefined;
}

function checkExpr(e: Expr, ctx: CheckCtx): void {
  switch (e.k) {
    case 'var': {
      const n = (e.name ?? '').toLowerCase();
      if (isKnownValue(n, ctx)) return;
      if (!ctx.program.optionExplicit && ctx.scope.has(n)) return;
      compileError(`Variable no definida: «${e.name}» (lectura).`, e.line ?? ctx.proc.line);
      return;
    }
    case 'callname': {
      const n = (e.name ?? '').toLowerCase();
      if (!isKnownCallable(n, ctx)) {
        if (ctx.program.optionExplicit) compileError(`Variable no definida: «${e.name}» (lectura).`, e.line ?? ctx.proc.line);
        compileError(`Sub o Function no definida: «${e.name}».`, e.line ?? ctx.proc.line);
      }
      for (const a of e.rawArgs ?? []) checkExpr(a.expr, ctx);
      return;
    }
    case 'member':
      if (e.obj) checkExpr(e.obj, ctx);
      return;
    case 'index':
      if (e.obj) checkExpr(e.obj, ctx);
      for (const a of e.args ?? []) checkExpr(a, ctx);
      return;
    case 'bin':
      checkExpr(e.a!, ctx);
      checkExpr(e.b!, ctx);
      return;
    case 'un':
      checkExpr(e.a!, ctx);
      return;
    default:
      return;
  }
}
