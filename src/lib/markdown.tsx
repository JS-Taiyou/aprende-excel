/**
 * Renderizador de Markdown mínimo y sin dependencias para el dialecto de las
 * lecciones: párrafos, encabezados, listas, bloques de código cercados,
 * citas (como consejo), tablas GFM y enlaces. Todo el texto pasa por
 * `localizeText` para seguir al idioma de Excel; los atributos y URL nunca.
 */
import { Fragment, useState } from 'react';
import type { ReactNode } from 'react';
import { Check, Copy, Lightbulb } from 'lucide-react';
import { localizeInline, localizeText, translateFormula } from '../engine/profile';
import type { AppProfile } from '../engine/profile';
import { resolveFunction } from '../engine/evaluator/functions';
import { Button } from '../components/ui/button';
import { cn } from './utils';

// ───────────── análisis del texto ─────────────

type Align = 'left' | 'center' | 'right';

type Block =
  | { t: 'p'; lines: string[] }
  | { t: 'h'; level: 2 | 3; text: string }
  | { t: 'ul'; items: string[] }
  | { t: 'ol'; items: string[] }
  | { t: 'quote'; lines: string[] }
  | { t: 'code'; language: string | null; code: string }
  | { t: 'table'; header: string[]; aligns: Align[]; rows: string[][] };

function splitTableCells(line: string): string[] {
  const trimmed = line.trim().replace(/^\|/, '').replace(/\|$/, '');
  return trimmed.split('|').map(cell => cell.trim());
}

function isTableSeparator(line: string): boolean {
  const cells = splitTableCells(line);
  return cells.length > 0 && cells.every(cell => /^:?-{3,}:?$/.test(cell));
}

function alignsOf(separator: string): Align[] {
  return splitTableCells(separator).map(cell => {
    if (cell.startsWith(':') && cell.endsWith(':')) return 'center';
    if (cell.endsWith(':')) return 'right';
    return 'left';
  });
}

/** Divide el texto de una lección en bloques. */
export function parseBlocks(text: string): Block[] {
  const lines = text.replace(/\r\n?/g, '\n').split('\n');
  const blocks: Block[] = [];
  let paragraph: string[] = [];

  const flushParagraph = () => {
    if (paragraph.length) {
      blocks.push({ t: 'p', lines: paragraph });
      paragraph = [];
    }
  };

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];

    // Bloque de código cercado (``` opcionalmente seguido del lenguaje).
    const fence = /^```(\S*)\s*$/.exec(line);
    if (fence) {
      flushParagraph();
      const body: string[] = [];
      i++;
      while (i < lines.length && !/^```\s*$/.test(lines[i])) {
        body.push(lines[i]);
        i++;
      }
      blocks.push({ t: 'code', language: fence[1] || null, code: body.join('\n') });
      continue;
    }

    // Encabezados ## y ###.
    const heading = /^(#{1,6})\s+(.+?)\s*#*\s*$/.exec(line);
    if (heading) {
      flushParagraph();
      blocks.push({ t: 'h', level: heading[1].length <= 2 ? 2 : 3, text: heading[2] });
      continue;
    }

    // Cita → consejo.
    const quote = /^>\s?(.*)$/.exec(line);
    if (quote) {
      flushParagraph();
      const body: string[] = [quote[1]];
      while (i + 1 < lines.length) {
        const more = /^>\s?(.*)$/.exec(lines[i + 1]);
        if (!more) break;
        body.push(more[1]);
        i++;
      }
      blocks.push({ t: 'quote', lines: body });
      continue;
    }

    // Tabla GFM: fila de encabezado + separador |---|.
    if (line.trim().startsWith('|') && i + 1 < lines.length && isTableSeparator(lines[i + 1])) {
      flushParagraph();
      const header = splitTableCells(line);
      const aligns = alignsOf(lines[i + 1]);
      const rows: string[][] = [];
      i += 2;
      while (i < lines.length && lines[i].trim().startsWith('|')) {
        const cells = splitTableCells(lines[i]);
        rows.push(cells);
        i++;
      }
      i--;
      blocks.push({ t: 'table', header, aligns, rows });
      continue;
    }

    // Lista con viñetas.
    const bullet = /^-\s+(.*)$/.exec(line.trim());
    if (bullet) {
      flushParagraph();
      const items: string[] = [bullet[1]];
      while (i + 1 < lines.length) {
        const more = /^-\s+(.*)$/.exec(lines[i + 1].trim());
        if (!more) break;
        items.push(more[1]);
        i++;
      }
      blocks.push({ t: 'ul', items });
      continue;
    }

    // Lista ordenada.
    const ordered = /^\d+[.)]\s+(.*)$/.exec(line.trim());
    if (ordered && /^\d/.test(line.trim())) {
      flushParagraph();
      const items: string[] = [ordered[1]];
      while (i + 1 < lines.length) {
        const more = /^\d+[.)]\s+(.*)$/.exec(lines[i + 1].trim());
        if (!more || !/^\d/.test(lines[i + 1].trim())) break;
        items.push(more[1]);
        i++;
      }
      blocks.push({ t: 'ol', items });
      continue;
    }

    if (!line.trim()) {
      flushParagraph();
      continue;
    }
    paragraph.push(line.trim());
  }
  flushParagraph();
  return blocks;
}

// ───────────── texto en línea ─────────────

type Piece =
  | { t: 'text'; v: string }
  | { t: 'code'; v: string }
  | { t: 'link'; text: string; url: string };

/** Parte el texto en código, enlaces y texto normal (sin interpretar nada aún). */
function splitInline(text: string): Piece[] {
  const pieces: Piece[] = [];
  // 1) `código` — se aparta antes que nada.
  const codeRe = /`([^`\n]+)`/g;
  let last = 0;
  let m: RegExpExecArray | null;
  while ((m = codeRe.exec(text)) !== null) {
    if (m.index > last) pieces.push({ t: 'text', v: text.slice(last, m.index) });
    pieces.push({ t: 'code', v: m[1] });
    last = m.index + m[0].length;
  }
  if (last < text.length) pieces.push({ t: 'text', v: text.slice(last) });
  // 2) [texto](https://…) dentro de los tramos de texto.
  const withLinks: Piece[] = [];
  const linkRe = /\[([^\]\n]+)\]\(([^)\s]+)\)/g;
  for (const piece of pieces) {
    if (piece.t !== 'text') {
      withLinks.push(piece);
      continue;
    }
    let start = 0;
    let lm: RegExpExecArray | null;
    linkRe.lastIndex = 0;
    while ((lm = linkRe.exec(piece.v)) !== null) {
      if (lm.index > start) withLinks.push({ t: 'text', v: piece.v.slice(start, lm.index) });
      withLinks.push({ t: 'link', text: lm[1], url: lm[2] });
      start = lm.index + lm[0].length;
    }
    if (start < piece.v.length) withLinks.push({ t: 'text', v: piece.v.slice(start) });
  }
  return withLinks;
}

/** Negrita y cursiva sobre un texto ya localizado. */
function renderEmphasis(text: string, keyBase: string): ReactNode[] {
  const nodes: ReactNode[] = [];
  const re = /\*\*([^*\n]+)\*\*|\*([^*\n]+)\*/g;
  let last = 0;
  let k = 0;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    if (m.index > last) nodes.push(text.slice(last, m.index));
    if (m[1] !== undefined) nodes.push(<strong key={`${keyBase}-b${k++}`} className="font-semibold">{m[1]}</strong>);
    else nodes.push(<em key={`${keyBase}-i${k++}`}>{m[2]}</em>);
    last = m.index + m[0].length;
  }
  if (last < text.length) nodes.push(text.slice(last));
  return nodes;
}

/** Texto en línea localizado: código, enlaces, negrita y cursiva. */
function renderInline(text: string, profile: AppProfile, keyBase: string): ReactNode[] {
  return splitInline(text).map((piece, i) => {
    const key = `${keyBase}-${i}`;
    if (piece.t === 'code') {
      return (
        <code key={key} className="rounded bg-muted px-1 py-0.5 font-mono text-[0.875em]">
          {localizeInline(piece.v, profile, resolveFunction)}
        </code>
      );
    }
    if (piece.t === 'link') {
      // Los atributos y la URL no se localizan; solo el texto visible.
      const safe = /^https?:\/\//i.test(piece.url);
      return (
        <a
          key={key}
          href={safe ? piece.url : undefined}
          target={safe ? '_blank' : undefined}
          rel={safe ? 'noreferrer' : undefined}
          className="font-medium text-brand-dark underline underline-offset-2 hover:text-brand"
        >
          {localizeText(piece.text, profile, resolveFunction)}
        </a>
      );
    }
    return (
      <Fragment key={key}>{renderEmphasis(localizeText(piece.v, profile, resolveFunction), key)}</Fragment>
    );
  });
}

// ───────────── bloque de código ─────────────

/** Texto que se muestra para un bloque cercado, según el perfil de Excel. */
function displayedCode(code: string, language: string | null, profile: AppProfile): string {
  if (language === 'formula') {
    return code
      .split('\n')
      .map(line => (line.trimStart().startsWith('=') ? translateFormula(line, profile, resolveFunction) : line))
      .join('\n');
  }
  if (language === 'vba') return code;
  // `text` o sin lenguaje: texto explicativo que puede nombrar funciones o errores.
  return localizeText(code, profile, resolveFunction);
}

/** Bloque de código con botón para copiar lo que se muestra (ya localizado). */
export function CodeBlock({ code, language, profile, className }: { code: string; language: string | null; profile: AppProfile; className?: string }) {
  const [copied, setCopied] = useState(false);
  const shown = displayedCode(code, language, profile);

  const copy = async () => {
    try {
      await navigator.clipboard.writeText(shown);
      setCopied(true);
      setTimeout(() => setCopied(false), 1500);
    } catch {
      // Sin permiso del portapapeles: se ignora en silencio.
    }
  };

  return (
    <div className={cn('group/code relative my-3', className)}>
      <pre className="overflow-x-auto rounded-lg bg-muted px-3.5 py-3 font-mono text-[13px] leading-relaxed text-foreground">
        <code>{shown}</code>
      </pre>
      <Button
        type="button"
        variant="outline"
        size="icon-sm"
        onClick={copy}
        aria-label={copied ? 'Copiado' : 'Copiar código'}
        className="absolute top-1.5 right-1.5 bg-background/80 opacity-0 backdrop-blur transition-opacity group-focus-within/code:opacity-100 group-hover/code:opacity-100"
      >
        {copied ? <Check className="size-3.5 text-brand" /> : <Copy className="size-3.5" />}
      </Button>
    </div>
  );
}

// ───────────── consejo ─────────────

/** Llamada de consejo con tinte verde de Excel (la usan las citas y los tips). */
export function Tip({ children }: { children: ReactNode }) {
  return (
    <div className="my-3 flex gap-2.5 rounded-lg bg-brand-soft px-3.5 py-3 text-sm text-foreground dark:bg-brand/10">
      <Lightbulb className="mt-0.5 size-4 shrink-0 text-brand" aria-hidden />
      <div className="min-w-0">{children}</div>
    </div>
  );
}

// ───────────── componente principal ─────────────

export function Markdown({ text, profile }: { text: string; profile: AppProfile }) {
  const blocks = parseBlocks(text);
  return (
    <div className="text-[15px]/relaxed text-foreground [&>*:first-child]:mt-0 [&>*:last-child]:mb-0">
      {blocks.map((block, i) => {
        const key = `b${i}`;
        switch (block.t) {
          case 'p':
            return (
              <p key={key} className="my-2 max-w-[68ch] leading-relaxed first:mt-0 last:mb-0">
                {renderInline(block.lines.join(' '), profile, key)}
              </p>
            );
          case 'h':
            return block.level === 2 ? (
              <h3 key={key} className="mt-5 mb-2 text-lg font-semibold tracking-tight first:mt-0">
                {renderInline(block.text, profile, key)}
              </h3>
            ) : (
              <h4 key={key} className="mt-4 mb-1.5 text-base font-semibold tracking-tight first:mt-0">
                {renderInline(block.text, profile, key)}
              </h4>
            );
          case 'ul':
            return (
              <ul key={key} className="my-2 max-w-[68ch] list-disc space-y-1 pl-5 first:mt-0 last:mb-0">
                {block.items.map((item, j) => (
                  <li key={`${key}-${j}`}>{renderInline(item, profile, `${key}-${j}`)}</li>
                ))}
              </ul>
            );
          case 'ol':
            return (
              <ol key={key} className="my-2 max-w-[68ch] list-decimal space-y-1 pl-5 first:mt-0 last:mb-0">
                {block.items.map((item, j) => (
                  <li key={`${key}-${j}`} className="pl-0.5">
                    {renderInline(item, profile, `${key}-${j}`)}
                  </li>
                ))}
              </ol>
            );
          case 'quote':
            return (
              <Tip key={key}>
                {block.lines.map((line, j) => (
                  <p key={`${key}-${j}`} className="my-1 leading-relaxed first:mt-0 last:mb-0">
                    {renderInline(line, profile, `${key}-${j}`)}
                  </p>
                ))}
              </Tip>
            );
          case 'code':
            return <CodeBlock key={key} code={block.code} language={block.language} profile={profile} />;
          case 'table':
            return (
              <div key={key} className="my-3 max-w-full overflow-x-auto first:mt-0 last:mb-0">
                <table className="w-full border-collapse text-sm">
                  <thead>
                    <tr>
                      {block.header.map((cell, j) => (
                        <th
                          key={`${key}-h${j}`}
                          scope="col"
                          className={cn(
                            'border border-border bg-muted px-2.5 py-1.5 font-semibold',
                            block.aligns[j] === 'center' && 'text-center',
                            block.aligns[j] === 'right' && 'text-right',
                            (!block.aligns[j] || block.aligns[j] === 'left') && 'text-left',
                          )}
                        >
                          {renderInline(cell, profile, `${key}-h${j}`)}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {block.rows.map((row, j) => (
                      <tr key={`${key}-r${j}`} className="even:bg-muted/40">
                        {row.map((cell, k) => (
                          <td
                            key={`${key}-r${j}c${k}`}
                            className={cn(
                              'border border-border px-2.5 py-1.5 align-top',
                              block.aligns[k] === 'center' && 'text-center',
                              block.aligns[k] === 'right' && 'text-right',
                              (!block.aligns[k] || block.aligns[k] === 'left') && 'text-left',
                            )}
                          >
                            {renderInline(cell, profile, `${key}-r${j}c${k}`)}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            );
        }
      })}
    </div>
  );
}
