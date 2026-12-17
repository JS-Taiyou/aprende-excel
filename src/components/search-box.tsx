/**
 * Buscador de la cabecera: mientras se escribe muestra los mejores resultados y
 * permite saltar directamente a una lección (↑ ↓ Enter) o verlos todos.
 */
import { useEffect, useRef, useState, type KeyboardEvent, type ReactNode } from 'react';
import { Search } from 'lucide-react';
import { CATEGORY_LABEL } from '../../shared/lesson';
import { cn } from '@/lib/utils';
import type { SearchResult } from '../lib/api';

export interface SearchBoxProps {
  query: string;
  onQueryChange: (query: string) => void;
  /** Resultados actuales de la búsqueda (el catálogo si la consulta está vacía). */
  results: SearchResult[];
  searching: boolean;
  onOpenLesson: (id: string) => void;
  /** Ver todos los resultados (Enter sin ningún resultado activo). */
  onSubmit: () => void;
  size?: 'sm' | 'lg';
  autoFocus?: boolean;
  /** Solo el campo, sin lista desplegable (la portada ya muestra los resultados debajo). */
  plain?: boolean;
  placeholder?: string;
}

const MAX_ITEMS = 7;

export function SearchBox({ query, onQueryChange, results, searching, onOpenLesson, onSubmit, size = 'sm', autoFocus, plain, placeholder }: SearchBoxProps) {
  const [open, setOpen] = useState(false);
  const [active, setActive] = useState(0);
  const rootRef = useRef<HTMLDivElement>(null);
  const inputRef = useRef<HTMLInputElement>(null);
  const items = plain ? [] : results.slice(0, MAX_ITEMS);
  const showKbd = size === 'sm' && !plain;

  useEffect(() => setActive(0), [query]);

  useEffect(() => {
    if (plain) return;
    const down = (event: MouseEvent) => {
      if (!rootRef.current?.contains(event.target as Node)) setOpen(false);
    };
    window.addEventListener('mousedown', down);
    return () => window.removeEventListener('mousedown', down);
  }, [plain]);

  const onKeyDown = (event: KeyboardEvent<HTMLInputElement>) => {
    if (event.key === 'Escape') {
      setOpen(false);
      inputRef.current?.blur();
      return;
    }
    if (!items.length) {
      if (event.key === 'Enter') {
        event.preventDefault();
        onSubmit();
      }
      return;
    }
    if (event.key === 'ArrowDown') {
      event.preventDefault();
      setOpen(true);
      setActive(i => Math.min(items.length - 1, i + 1));
    } else if (event.key === 'ArrowUp') {
      event.preventDefault();
      setActive(i => Math.max(0, i - 1));
    } else if (event.key === 'Enter') {
      event.preventDefault();
      setOpen(false);
      const pick = items[Math.min(active, items.length - 1)];
      // Con la consulta vacía la lista es el catálogo: Enter va a la vista de resultados.
      if (query.trim() && pick) {
        onOpenLesson(pick.id);
      } else {
        onSubmit();
      }
    }
  };

  const openLesson = (id: string) => {
    setOpen(false);
    inputRef.current?.blur();
    onOpenLesson(id);
  };

  return (
    <div ref={rootRef} className={cn('relative', !plain && 'w-full max-w-xl')}>
      <div className="relative">
        <Search className={cn('pointer-events-none absolute top-1/2 left-3 -translate-y-1/2 text-muted-foreground', size === 'lg' ? 'h-5 w-5' : 'h-4 w-4')} />
        <input
          ref={inputRef}
          type="search"
          role="combobox"
          aria-expanded={open && items.length > 0}
          aria-label="Buscar lecciones"
          autoFocus={autoFocus}
          value={query}
          spellCheck={false}
          autoComplete="off"
          placeholder={placeholder ?? 'Busca lo que quieres hacer en Excel…'}
          className={cn(
            'w-full border border-border bg-background text-foreground shadow-xs transition-colors placeholder:text-muted-foreground focus-visible:border-brand focus-visible:ring-2 focus-visible:ring-brand/25',
            size === 'lg' ? 'h-12 rounded-xl pr-9 pl-10 text-base' : 'h-8 rounded-lg pr-9 pl-9 text-sm',
            showKbd && 'pr-14',
          )}
          onChange={event => {
            onQueryChange(event.target.value);
            if (!plain) setOpen(true);
          }}
          onFocus={() => !plain && setOpen(true)}
          onKeyDown={onKeyDown}
        />
        {searching && (
          <span className={cn('absolute top-1/2 h-3 w-3 -translate-y-1/2 animate-spin rounded-full border-2 border-muted-foreground/40 border-t-brand', showKbd ? 'right-8' : 'right-3')} aria-label="Buscando" />
        )}
        {showKbd && (
          <kbd className="pointer-events-none absolute top-1/2 right-2.5 hidden -translate-y-1/2 rounded border border-border bg-muted px-1.5 py-0.5 text-[10px] font-medium text-muted-foreground md:inline-block">
            Ctrl K
          </kbd>
        )}
      </div>

      {open && query.trim() && (
        <div className="absolute top-full right-0 left-0 z-40 mt-2 overflow-hidden rounded-lg border bg-popover text-popover-foreground shadow-lg" role="listbox">
          {items.length ? (
            items.map((lesson, index) => (
              <button
                key={lesson.id}
                type="button"
                role="option"
                aria-selected={index === active}
                className={cn('flex w-full items-start gap-3 px-4 py-2.5 text-left', index === active ? 'bg-brand-soft' : 'hover:bg-muted/60')}
                onMouseEnter={() => setActive(index)}
                onClick={() => openLesson(lesson.id)}
              >
                <span className="min-w-0 flex-1">
                  <span className="block truncate text-sm font-medium">{lesson.title}</span>
                  <span className="block truncate text-xs text-muted-foreground">{CATEGORY_LABEL[lesson.category]}</span>
                </span>
              </button>
            ))
          ) : (
            <p className="px-4 py-3 text-sm text-muted-foreground">{searching ? <span className="flex items-center gap-2"><Spinner />Buscando…</span> : 'Sin resultados. Enter para ver sugerencias.'}</p>
          )}
          <button type="button" className="block w-full border-t px-4 py-2 text-left text-xs text-brand-dark hover:bg-muted/60" onClick={() => {
            setOpen(false);
            onSubmit();
          }}>
            Ver todos los resultados →
          </button>
        </div>
      )}
    </div>
  );
}

function Spinner(): ReactNode {
  return <span className="inline-block h-3 w-3 animate-spin rounded-full border-2 border-muted-foreground/40 border-t-brand" aria-hidden="true" />;
}
