/**
 * `<input>` de una sola línea cuyas referencias (A1, B2:D10…) se pintan de colores mientras se
 * edita una fórmula, como en la barra de fórmulas y en la celda de Excel. Un `<input>` no admite
 * colores por fragmento, así que el texto real va transparente y detrás hay una capa con los
 * mismos tipos y rellenos que dibuja el texto coloreado; la capa se desplaza con el scroll del
 * input para que nunca se desalinee.
 */
import { useMemo, useRef, type InputHTMLAttributes } from 'react';
import { cn } from '../../lib/utils';
import { splitByRefs, type FormulaRef } from './ref-highlights';

interface ColorizedInputProps extends Omit<InputHTMLAttributes<HTMLInputElement>, 'value' | 'className'> {
  value: string;
  refs: FormulaRef[];
  /** true mientras se edita: el texto se dibuja en la capa de atrás con las referencias coloreadas. */
  colorize: boolean;
  /** Clases que llevan el input y, para alinearse con él, también la capa de atrás. */
  className?: string;
  /** Clases extra solo para el input (p. ej. variantes de foco). */
  inputClassName?: string;
  /** Alto de línea de la capa de atrás, para centrar el texto igual que el input. */
  backdropLineHeight: number;
}

export function ColorizedInput({ value, refs, colorize, className, inputClassName, backdropLineHeight, onScroll, ...rest }: ColorizedInputProps) {
  const backdropRef = useRef<HTMLDivElement>(null);
  const parts = useMemo(() => (colorize ? splitByRefs(value, refs) : []), [colorize, value, refs]);
  return (
    <>
      {colorize && (
        <div
          aria-hidden
          className={cn('pointer-events-none absolute inset-0 overflow-hidden border-transparent bg-transparent whitespace-pre text-left', className)}
        >
          <div ref={backdropRef} style={{ lineHeight: `${backdropLineHeight}px` }}>
            {parts.map((part, i) =>
              part.color ? (
                <span key={i} style={{ color: part.color }}>
                  {part.text}
                </span>
              ) : (
                part.text
              ),
            )}
          </div>
        </div>
      )}
      <input
        {...rest}
        value={value}
        onScroll={event => {
          if (backdropRef.current) backdropRef.current.style.transform = `translateX(${-event.currentTarget.scrollLeft}px)`;
          onScroll?.(event);
        }}
        className={cn('relative', className, colorize && 'bg-transparent text-transparent caret-foreground selection:bg-primary/20', inputClassName)}
      />
    </>
  );
}
