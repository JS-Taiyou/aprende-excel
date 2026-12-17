/**
 * Pantalla principal: catálogo (héroe + búsqueda + temas + lecciones agrupadas)
 * y modo resultados (filtros + lo que entendió el buscador + filas).
 */
import type { ReactNode } from 'react';
import { ArrowRight, Eraser, RotateCw, TriangleAlert, WandSparkles } from 'lucide-react';
import { useProfile } from '../lib/use-data';
import type { AppData, SearchState } from '../lib/use-data';
import type { SearchSuggestion } from '../lib/api';
import type { AppProfile } from '../engine/profile';
import { resolveFunction } from '../engine/evaluator/functions';
import { CATEGORY_DESCRIPTION, CATEGORY_LABEL, CATEGORY_ORDER } from '../../shared/lesson';
import { LessonRow } from './lesson-card';
import { SearchBox } from './search-box';
import { Alert, AlertDescription, AlertTitle } from './ui/alert';
import { Button } from './ui/button';
import { Markdown } from '../lib/markdown';
import { cn } from '../lib/utils';

export interface HomeProps {
  data: AppData;
  search: SearchState;
  levels: string[];
  setLevels: (next: string[]) => void;
  categories: string[];
  setCategories: (next: string[]) => void;
  onOpenLesson: (id: string) => void;
  /** Abre el explicador de fórmulas. */
  onOpenExplain: () => void;
  /** Si el usuario ha pedido explícitamente ver resultados. */
  resultsRequested: boolean;
  /** Acción de submit que fija la consulta pedida y vuelve al inicio. */
  onSubmitSearch: () => void;
}

/** Botón primario con el acento verde de Excel. */
const GREEN_QUERY_BUTTON = 'bg-brand text-white hover:bg-brand-dark';

/** Consultas de ejemplo para el héroe y para el estado vacío. */
const EXAMPLES = [
  'ordenar por varios criterios',
  'buscarv',
  'de mayor a menor',
  'quitar espacios de más',
  'macro para colorear filas',
];

function toggleIn(list: string[], id: string): string[] {
  return list.includes(id) ? list.filter(item => item !== id) : [...list, id];
}

function ExampleChips({ onPick }: { onPick: (query: string) => void }) {
  return (
    <div className="flex flex-wrap items-center gap-x-1.5 gap-y-1 text-sm">
      <span className="text-muted-foreground">Prueba con:</span>
      {EXAMPLES.map((example, i) => (
        <span key={example} className="inline-flex items-center gap-x-1.5">
          <button
            type="button"
            onClick={() => onPick(example)}
            className="text-brand-dark hover:underline underline-offset-4"
          >
            {example}
          </button>
          {i < EXAMPLES.length - 1 && <span className="text-muted-foreground" aria-hidden>·</span>}
        </span>
      ))}
    </div>
  );
}

function FilterCheckbox({ id, label, count, checked, onToggle }: {
  id: string;
  label: string;
  count: number;
  checked: boolean;
  onToggle: () => void;
}) {
  return (
    <label htmlFor={id} className="flex cursor-pointer items-center gap-2 py-1 text-sm">
      <input
        id={id}
        type="checkbox"
        checked={checked}
        onChange={onToggle}
        className="size-3.5 accent-brand"
      />
      <span className="min-w-0 flex-1 truncate">{label}</span>
      <span className="text-xs tabular-nums text-muted-foreground">{count}</span>
    </label>
  );
}

function LoadingSkeleton() {
  return (
    <div className="animate-pulse" role="status" aria-label="Cargando lecciones">
      <div className="mx-auto mt-10 max-w-xl space-y-3 text-center">
        <div className="mx-auto h-8 w-64 rounded-lg bg-muted" />
        <div className="mx-auto h-12 w-full rounded-xl bg-muted" />
        <p className="pt-2 text-sm text-muted-foreground">Cargando…</p>
      </div>
      <div className="mt-10 grid grid-cols-1 gap-3 md:grid-cols-2 lg:grid-cols-3">
        {[0, 1, 2, 3, 4, 5].map(i => (
          <div key={i} className="h-28 rounded-xl bg-muted" />
        ))}
      </div>
    </div>
  );
}

function ErrorNotice({ message, onRetry }: { message: string; onRetry?: () => void }) {
  return (
    <Alert variant="destructive" className="mt-10">
      <TriangleAlert aria-hidden />
      <AlertTitle>No se pudo cargar el catálogo</AlertTitle>
      <AlertDescription>
        <p>{message}</p>
        <p>Asegúrate de que el API está corriendo (por ejemplo, con <code className="font-mono">npm run dev</code>).</p>
        {onRetry && (
          <Button type="button" size="sm" className="mt-3 bg-brand text-white hover:bg-brand-dark" onClick={onRetry}>
            <RotateCw aria-hidden />
            Reintentar
          </Button>
        )}
      </AlertDescription>
    </Alert>
  );
}

// ─────────── modo catálogo ───────────

function CatalogRail({ data, onOpenExplain }: {
  data: AppData;
  onOpenExplain: () => void;
}) {
  const meta = data.meta;
  if (!meta) return null;
  const total = data.catalog.length;
  const done = data.catalog.filter(l => l.completed).length;
  const percent = total > 0 ? Math.round((done / total) * 100) : 0;

  return (
    <aside className="order-first space-y-8 lg:order-none lg:sticky lg:top-16 lg:self-start">
      {/* Temas */}
      <div>
        <h2 className="text-xs font-semibold uppercase tracking-wider text-muted-foreground">Temas</h2>
        <ul className="mt-3 space-y-0.5">
          {meta.categories.map(category => (
            <li key={category.id}>
              <button
                type="button"
                onClick={() => {
                  const element = document.getElementById(`tema-${category.id}`);
                  element?.scrollIntoView({ behavior: 'smooth', block: 'start' });
                }}
                className="flex w-full items-center justify-between rounded-md px-1 py-1 text-left text-sm text-muted-foreground hover:bg-muted/50 hover:text-foreground"
              >
                <span className="truncate">{category.label}</span>
                <span className="tabular-nums text-muted-foreground/80">{category.count}</span>
              </button>
            </li>
          ))}
        </ul>
      </div>

      {/* Progreso */}
      <div>
        <h2 className="text-xs font-semibold uppercase tracking-wider text-muted-foreground">Tu progreso</h2>
        <p className="mt-3 text-sm text-muted-foreground">{done} de {total} lecciones</p>
        <div className="mt-2 h-1 w-full rounded-full bg-muted">
          <div className="h-1 rounded-full bg-brand transition-all" style={{ width: `${percent}%` }} aria-hidden />
        </div>
      </div>

      {/* Explicador */}
      <button
        type="button"
        onClick={onOpenExplain}
        className="group flex w-full items-start gap-3 text-left"
      >
        <WandSparkles className="mt-0.5 size-4 shrink-0 text-brand" aria-hidden />
        <span className="text-sm text-muted-foreground transition-colors group-hover:text-foreground">
          Pega una fórmula y te la explica paso a paso, con los colores de cada parte.
        </span>
      </button>
    </aside>
  );
}

function CatalogView({ data, search, onOpenLesson, onOpenExplain, onSubmitSearch }: {
  data: AppData;
  search: SearchState;
  onOpenLesson: (id: string) => void;
  onOpenExplain: () => void;
  onSubmitSearch: () => void;
}) {
  const meta = data.meta;
  if (!meta) return null;
  const last = data.progress.lastLesson ? data.catalog.find(l => l.id === data.progress.lastLesson) : null;

  return (
    <div className="mx-auto w-full max-w-5xl px-5 py-10 sm:px-8 sm:py-14">
      {/* Héroe */}
      <section>
        <p className="text-xs font-medium uppercase tracking-[0.14em] text-brand-dark">Tutoriales interactivos · en español</p>
        <h1 className="mt-3 max-w-2xl text-4xl font-semibold tracking-tight text-balance sm:text-5xl">Aprende Excel practicando</h1>
        <p className="mt-3 max-w-xl text-lg text-muted-foreground">
          Escribe lo que quieres hacer, lee la explicación y resuélvelo en una hoja simulada que se comprueba sola.
        </p>
        <div className="mt-6 max-w-2xl">
          <SearchBox
            query={search.query}
            onQueryChange={search.setQuery}
            results={search.results}
            searching={search.searching}
            onOpenLesson={onOpenLesson}
            onSubmit={onSubmitSearch}
            size="lg"
            autoFocus
            placeholder="Escribe lo que quieres hacer en Excel…"
          />
        </div>
        <div className="mt-3">
          <ExampleChips onPick={search.setQuery} />
        </div>
        <button
          type="button"
          onClick={onOpenExplain}
          className="group mt-4 flex items-center gap-1.5 text-left text-sm text-muted-foreground hover:text-foreground"
        >
          <WandSparkles className="size-3.5" aria-hidden />
          ¿No entiendes una fórmula? Pégala en el explicador
          <ArrowRight className="size-3.5 transition-transform group-hover:translate-x-0.5" aria-hidden />
        </button>
      </section>

      {/* Continúa donde te quedaste */}
      {last && (
        <section className="mt-10">
          <button
            type="button"
            onClick={() => onOpenLesson(last.id)}
            className="group flex w-full items-center gap-3 rounded-lg bg-brand-soft px-4 py-3 text-left"
          >
            <ArrowRight className="size-4 text-brand transition-transform group-hover:translate-x-0.5" aria-hidden />
            <span className="min-w-0 flex-1">
              <span className="block text-xs font-medium uppercase tracking-wide text-brand-dark">Continúa donde te quedaste</span>
              <span className="block text-sm font-medium">{last.title}</span>
              <span className="block truncate text-sm text-muted-foreground">{last.summary}</span>
            </span>
          </button>
        </section>
      )}

      {/* Contenido principal: lista + rail */}
      <div className="mt-12 grid gap-10 lg:grid-cols-[minmax(0,1fr)_240px] lg:gap-14">
        {/* Lecciones agrupadas por tema */}
        <div>
          {CATEGORY_ORDER.map(categoryId => {
            const lessons = data.catalog.filter(l => l.category === categoryId).sort((a, b) => a.order - b.order);
            if (!lessons.length) return null;
            return (
              <section key={categoryId} id={`tema-${categoryId}`} className="mt-10 first:mt-0">
                <div className="flex items-baseline gap-2">
                  <h2 className="text-base font-semibold tracking-tight">{CATEGORY_LABEL[categoryId]}</h2>
                  <span className="text-sm text-muted-foreground">{lessons.length}</span>
                </div>
                <p className="text-sm text-muted-foreground">{CATEGORY_DESCRIPTION[categoryId]}</p>
                <div className="mt-3 border-t border-border">
                  {lessons.map(lesson => (
                    <div key={lesson.id} className="border-b border-border">
                      <LessonRow lesson={lesson} meta={meta} onOpen={onOpenLesson} onToggleFavorite={data.toggleFavorite} />
                    </div>
                  ))}
                </div>
              </section>
            );
          })}
        </div>

        {/* Rail lateral */}
        <CatalogRail data={data} onOpenExplain={onOpenExplain} />
      </div>
    </div>
  );
}

// ─────────── modo resultados ───────────

/** Aviso en tinte ámbar: se entendió el tema pero aún no hay lección que lo cubra. */
function NoteCallout({ note, profile, className }: { note: string; profile: AppProfile; className?: string }) {
  return (
    <div className={cn('flex items-start gap-2 rounded-lg border border-amber-300/60 bg-amber-50 px-3 py-2 text-sm text-amber-900 dark:border-amber-400/30 dark:bg-amber-400/10 dark:text-amber-200', className)}>
      <TriangleAlert className="mt-0.5 size-4 shrink-0" aria-hidden />
      <div className="min-w-0">
        <Markdown text={note} profile={profile} />
      </div>
    </div>
  );
}

/** Sugerencia del buscador: repetir la consulta corregida o abrir la lección más parecida. */
function SuggestionCard({ suggestion, profile, onQuery, onOpenLesson, className }: {
  suggestion: SearchSuggestion;
  profile: AppProfile;
  onQuery: (query: string) => void;
  onOpenLesson: (id: string) => void;
  className?: string;
}) {
  return (
    <div className={cn('flex flex-wrap items-center gap-x-3 gap-y-2 rounded-lg bg-brand-soft px-3 py-2 text-sm dark:bg-brand/10', className)}>
      <div className="min-w-0 flex-1">
        <Markdown text={suggestion.text} profile={profile} />
      </div>
      {suggestion.kind === 'query' ? (
        <Button type="button" size="sm" className={GREEN_QUERY_BUTTON} onClick={() => onQuery(suggestion.query)}>
          Buscar «{suggestion.query}»
        </Button>
      ) : (
        <Button type="button" size="sm" className={GREEN_QUERY_BUTTON} onClick={() => onOpenLesson(suggestion.lessonId)}>
          Abrir la lección
        </Button>
      )}
    </div>
  );
}

function FiltersSidebar({ data, levels, setLevels, categories, setCategories }: {
  data: AppData;
  levels: string[];
  setLevels: (next: string[]) => void;
  categories: string[];
  setCategories: (next: string[]) => void;
}) {
  const meta = data.meta;
  if (!meta) return null;
  const active = levels.length > 0 || categories.length > 0;

  return (
    <div className="w-full shrink-0 lg:w-56">
      <div className="flex items-center justify-between gap-2">
        <h2 className="text-xs font-semibold uppercase tracking-wider text-muted-foreground">Filtros</h2>
        {active && (
          <Button variant="ghost" size="xs" onClick={() => { setLevels([]); setCategories([]); }}>
            <Eraser aria-hidden />
            Limpiar filtros
          </Button>
        )}
      </div>
      <fieldset className="mt-4 border-t border-border pt-4">
        <legend className="text-[11px] font-medium tracking-wide text-muted-foreground uppercase">Nivel</legend>
        <div className="mt-1.5 space-y-0.5">
          {meta.levels.map(level => (
            <FilterCheckbox
              key={level.id}
              id={`filtro-nivel-${level.id}`}
              label={level.label}
              count={level.count}
              checked={levels.includes(level.id)}
              onToggle={() => setLevels(toggleIn(levels, level.id))}
            />
          ))}
        </div>
      </fieldset>
      <fieldset className="mt-4 border-t border-border pt-4">
        <legend className="text-[11px] font-medium tracking-wide text-muted-foreground uppercase">Tema</legend>
        <div className="mt-1.5 space-y-0.5">
          {meta.categories.map(category => (
            <FilterCheckbox
              key={category.id}
              id={`filtro-tema-${category.id}`}
              label={category.label}
              count={category.count}
              checked={categories.includes(category.id)}
              onToggle={() => setCategories(toggleIn(categories, category.id))}
            />
          ))}
        </div>
      </fieldset>
    </div>
  );
}

function ResultsView({ data, search, levels, setLevels, categories, setCategories, onOpenLesson }: {
  data: AppData;
  search: SearchState;
  levels: string[];
  setLevels: (next: string[]) => void;
  categories: string[];
  setCategories: (next: string[]) => void;
  onOpenLesson: (id: string) => void;
}) {
  const profile = useProfile();
  const meta = data.meta;
  if (!meta) return null;
  const response = search.response;
  const results = search.results;
  const query = search.query.trim();
  const filtersActive = levels.length > 0 || categories.length > 0;
  const count = results.length;
  const empty = !search.searching && count === 0;
  const suggestion = response?.suggestion;

  return (
    <div className="mt-6 flex flex-col gap-8 lg:flex-row lg:gap-12">
      <aside className="w-full shrink-0 lg:w-56">
        <FiltersSidebar data={data} levels={levels} setLevels={setLevels} categories={categories} setCategories={setCategories} />
      </aside>

      <div className="min-w-0 flex-1">
        {/* Lo que entendió el buscador */}
        {response && (response.interpreted.length > 0 || response.functions.length > 0 || response.fuzzy.length > 0) && !empty && (
          <div className="space-y-1.5">
            {response.interpreted.length > 0 && (
              <p className="flex flex-wrap items-center gap-1.5 text-sm">
                <span className="text-muted-foreground">Entendí:</span>
                {response.interpreted.map(concept => (
                  <span
                    key={concept.id}
                    title={concept.label}
                    className="inline-flex h-5 items-center rounded-full bg-brand-soft px-2 text-xs font-medium text-brand-dark dark:bg-brand/10 dark:text-brand-dark"
                  >
                    {concept.label}
                  </span>
                ))}
              </p>
            )}
            {response.functions.length > 0 && (
              <p className="flex flex-wrap items-center gap-1.5 text-sm">
                <span className="text-muted-foreground">Funciones:</span>
                {response.functions.map(name => {
                  const def = resolveFunction(name);
                  const shown = def ? profile.functionName(def) : name;
                  return (
                    <code key={name} className="rounded bg-muted px-1.5 py-0.5 font-mono text-xs">{shown}</code>
                  );
                })}
              </p>
            )}
            {response.fuzzy.length > 0 && (
              <p className="flex flex-wrap items-center gap-1.5 text-sm">
                <span className="text-muted-foreground">¿Quisiste decir</span>
                {response.fuzzy.map(f => (
                  <Button
                    key={f.from}
                    type="button"
                    variant="outline"
                    size="xs"
                    className="rounded-full"
                    onClick={() => search.setQuery(response.correctedQuery)}
                  >
                    «{f.to}»
                  </Button>
                ))}
                <span className="text-muted-foreground">?</span>
              </p>
            )}
          </div>
        )}

        {/* Nota honesta cuando sí hay resultados */}
        {response?.note && !empty && <NoteCallout note={response.note} profile={profile} className="mt-3" />}

        {/* Sugerencia (repetir la consulta corregida o abrir la lección más parecida) */}
        {suggestion && !empty && (
          <SuggestionCard suggestion={suggestion} profile={profile} onQuery={search.setQuery} onOpenLesson={onOpenLesson} className="mt-3" />
        )}

        {/* Conteo y lista */}
        <p className="mt-4 text-sm text-muted-foreground" role="status">
          {search.searching
            ? 'Buscando…'
            : `${count} ${count === 1 ? 'resultado' : 'resultados'}${query ? ` para «${query}»` : ''}`}
        </p>

        {count > 0 && (
          <div className="mt-3 border-t border-border">
            {results.map(lesson => (
              <div key={lesson.id} className="border-b border-border">
                <LessonRow lesson={lesson} meta={meta} showCategory onOpen={onOpenLesson} onToggleFavorite={data.toggleFavorite} />
              </div>
            ))}
          </div>
        )}

        {/* Estado vacío */}
        {empty && (
          <div className="mt-3 rounded-lg border border-dashed border-border p-8 text-center">
            <p className="text-base font-medium">
              Sin resultados{query ? ` para «${query}»` : ''}
            </p>
            <p className="mt-1 text-sm text-muted-foreground">
              Revisa los filtros o prueba con otras palabras.
            </p>
            {response?.note && <NoteCallout note={response.note} profile={profile} className="mx-auto mt-4 max-w-xl" />}
            {suggestion && (
              <SuggestionCard
                suggestion={suggestion}
                profile={profile}
                onQuery={search.setQuery}
                onOpenLesson={onOpenLesson}
                className="mx-auto mt-3 max-w-xl"
              />
            )}
            {filtersActive && (
              <Button
                type="button"
                variant="outline"
                size="sm"
                className="mt-4"
                onClick={() => { setLevels([]); setCategories([]); }}
              >
                <Eraser aria-hidden />
                Limpiar filtros
              </Button>
            )}
            <div className="mt-4 flex flex-col items-center gap-1.5">
              <p className="text-xs text-muted-foreground">Prueba con:</p>
              <ExampleChips onPick={search.setQuery} />
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

// ─────────── componente principal ───────────

export function Home(props: HomeProps): ReactNode {
  const { data, search, levels, setLevels, categories, setCategories, onOpenLesson, onOpenExplain, resultsRequested, onSubmitSearch } = props;
  const filtersActive = levels.length > 0 || categories.length > 0;
  const resultsMode = resultsRequested || filtersActive;

  return (
    <div className="relative min-h-0 flex-1">
      {data.pendingSave && (
        <p className="absolute top-2 right-3 text-xs text-muted-foreground" role="status">Guardando…</p>
      )}
      {data.loading ? (
        <div className="mx-auto w-full max-w-5xl px-5 py-10 sm:px-8 sm:py-14">
          <LoadingSkeleton />
        </div>
      ) : data.error ? (
        <div className="mx-auto w-full max-w-5xl px-5 py-10 sm:px-8 sm:py-14">
          <ErrorNotice message={data.error} onRetry={data.retry} />
        </div>
      ) : resultsMode ? (
        <div className="mx-auto w-full max-w-5xl px-5 py-10 sm:px-8 sm:py-14">
          <ResultsView
            data={data}
            search={search}
            levels={levels}
            setLevels={setLevels}
            categories={categories}
            setCategories={setCategories}
            onOpenLesson={onOpenLesson}
          />
        </div>
      ) : (
        <CatalogView data={data} search={search} onOpenLesson={onOpenLesson} onOpenExplain={onOpenExplain} onSubmitSearch={onSubmitSearch} />
      )}
    </div>
  );
}
