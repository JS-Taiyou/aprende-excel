/**
 * Fila de lección para el catálogo y los resultados de búsqueda.
 * Toda la fila es un botón (estirado detrás del contenido); la estrella de
 * favoritos y las pildoras de coincidencia son interactivas de forma independiente.
 */
import { CheckCircle2, Circle, Clock, Search, Sparkles, Star, Type } from 'lucide-react';
import type { Meta, SearchResult, SearchMatch } from '../lib/api';
import { CATEGORY_LABEL, LEVEL_LABEL } from '../../shared/lesson';
import type { Level } from '../../shared/lesson';
import { cn } from '../lib/utils';

/** Tinte por nivel: básico verde, intermedio ámbar, avanzado morado. */
export const LEVEL_STYLES: Record<Level, string> = {
  basico: 'bg-emerald-50 text-emerald-700 ring-emerald-600/25 dark:bg-emerald-500/10 dark:text-emerald-300 dark:ring-emerald-400/25',
  intermedio: 'bg-amber-50 text-amber-800 ring-amber-600/25 dark:bg-amber-500/10 dark:text-amber-300 dark:ring-amber-400/25',
  avanzado: 'bg-purple-50 text-purple-700 ring-purple-600/25 dark:bg-purple-500/10 dark:text-purple-300 dark:ring-purple-400/25',
};

const LEVEL_DOT: Record<Level, string> = {
  basico: 'bg-emerald-500',
  intermedio: 'bg-amber-500',
  avanzado: 'bg-purple-500',
};

/** Icono diminuto de por qué coincidió, para los tipos que no son de concepto. */
const MATCH_ICONS: Record<SearchMatch['kind'], typeof Search | null> = {
  concept: null,
  lexical: Search,
  trigram: Type,
  semantic: Sparkles,
};

const MAX_CHIPS = 4;

export function LessonRow({ lesson, onOpen, onToggleFavorite, showCategory, meta }: {
  lesson: SearchResult;
  onOpen: (id: string) => void;
  onToggleFavorite: (id: string) => void;
  showCategory?: boolean;
  meta?: Meta | null;
}) {
  const chips = lesson.matches.slice(0, MAX_CHIPS);
  const hidden = lesson.matches.length - chips.length;

  return (
    <div className="group relative grid grid-cols-[auto_minmax(0,1fr)_auto] items-start gap-3 px-1 py-3 hover:bg-muted/50 sm:items-center">
      {/* La fila completa es un botón real, estirado detrás del contenido. */}
      <button
        type="button"
        onClick={() => onOpen(lesson.id)}
        aria-label={`Abrir la lección: ${lesson.title}`}
        className="absolute inset-0 z-0 outline-none focus-visible:ring-2 focus-visible:ring-ring/60"
      />

      {/* Columna 1: indicador de completada. */}
      <div className="pointer-events-none relative z-10 pt-0.5 sm:pt-0">
        {lesson.completed ? (
          <CheckCircle2 className="size-4 text-brand" aria-hidden />
        ) : (
          <Circle className="size-4 text-muted-foreground/40" aria-hidden />
        )}
      </div>

      {/* Columna 2: título, resumen y coincidencias. */}
      <div className="pointer-events-none relative z-10 min-w-0">
        <h3 className="text-sm font-medium leading-snug text-foreground">{lesson.title}</h3>
        <p className="mt-0.5 text-sm text-muted-foreground line-clamp-2 sm:line-clamp-1">{lesson.summary}</p>
        {chips.length > 0 && (
          <div className="pointer-events-auto relative z-10 mt-1.5 flex flex-wrap gap-1">
            {chips.map((match, i) => {
              const Icon = MATCH_ICONS[match.kind];
              return (
                <span
                  key={`${match.kind}-${i}`}
                  title={match.detail}
                  className={cn(
                    'inline-flex max-w-[230px] items-center gap-1 truncate rounded-full px-2 py-0.5 text-[11px] font-medium',
                    match.kind === 'concept'
                      ? 'bg-brand-soft text-brand-dark dark:bg-brand/10 dark:text-brand-dark'
                      : 'bg-muted text-muted-foreground',
                  )}
                >
                  {Icon && <Icon className="size-3 shrink-0" aria-hidden />}
                  <span className="truncate">{match.label}</span>
                </span>
              );
            })}
            {hidden > 0 && (
              <span title="Otras coincidencias" className="text-[11px] text-muted-foreground">
                +{hidden}
              </span>
            )}
          </div>
        )}
      </div>

      {/* Columna 3: metadatos y favoritos. */}
      <div className="pointer-events-none relative z-10 flex items-center gap-3 text-xs text-muted-foreground">
        {showCategory && (
          <>
            <span className="hidden truncate sm:inline">{CATEGORY_LABEL[lesson.category]}</span>
            <span className="hidden sm:inline" aria-hidden>·</span>
          </>
        )}
        <span className="inline-flex items-center gap-1.5">
          <span className={cn('size-1.5 rounded-full', LEVEL_DOT[lesson.level])} aria-hidden />
          {LEVEL_LABEL[lesson.level]}
        </span>
        <span className="inline-flex items-center gap-1 tabular-nums">
          <Clock className="size-3" aria-hidden />
          {lesson.duration} min
        </span>
        <button
          type="button"
          onClick={() => onToggleFavorite(lesson.id)}
          aria-label={lesson.favorite ? `Quitar «${lesson.title}» de favoritos` : `Agregar «${lesson.title}» a favoritos`}
          aria-pressed={lesson.favorite}
          className={cn(
            'pointer-events-auto -m-1 rounded p-1 outline-none transition-opacity focus-visible:opacity-100 focus-visible:ring-2 focus-visible:ring-ring/60',
            lesson.favorite ? 'opacity-100' : 'opacity-0 group-hover:opacity-100',
          )}
        >
          <Star
            className={cn(
              'size-4 transition-colors',
              lesson.favorite ? 'fill-amber-400 text-amber-500' : 'text-muted-foreground/60 hover:text-amber-500',
            )}
            aria-hidden
          />
        </button>
      </div>
    </div>
  );
}
