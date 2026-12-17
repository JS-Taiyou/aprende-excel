/**
 * Armazón de la aplicación: cabecera con el buscador y el interruptor de idioma de
 * Excel, y tres vistas según el hash: catálogo/resultados (#/), lección (#/leccion/id)
 * y explicador de fórmulas (#/explicar).
 */
import { useEffect, useMemo, useState, useSyncExternalStore } from 'react';
import { Table2, WandSparkles } from 'lucide-react';
import { TooltipProvider } from '@/components/ui/tooltip';
import { Button } from '@/components/ui/button';
import { api } from './lib/api';
import { useAppData, useProfile, useSearch, type AppData } from './lib/use-data';
import type { Lesson } from '../shared/lesson';
import type { AppProfile } from './engine/profile';
import { ExerciseSession } from './engine/retos/session';
import { Home } from './components/home';
import { ExplainPage } from './components/explain/explain-page';
import { LangToggle } from './components/lang-toggle';
import { LessonView } from './components/lesson-view';
import { SearchBox } from './components/search-box';
import { Workbook } from './components/excel/workbook';
import { VbaEditor } from './components/excel/vba-editor';

export type Route = { view: 'home' } | { view: 'lesson'; id: string } | { view: 'explain' };

export function navigate(path: string): void {
  window.location.hash = path.startsWith('#') ? path.slice(1) : path;
}

function parseHash(hash: string): Route {
  const lesson = /^#\/leccion\/([a-z0-9-]+)/.exec(hash);
  if (lesson) return { view: 'lesson', id: lesson[1] };
  return /^#\/explicar\b/.test(hash) ? { view: 'explain' } : { view: 'home' };
}

function useRoute(): Route {
  const [route, setRoute] = useState<Route>(() => parseHash(window.location.hash));
  useEffect(() => {
    const onChange = () => {
      setRoute(parseHash(window.location.hash));
      window.scrollTo(0, 0);
    };
    window.addEventListener('hashchange', onChange);
    return () => window.removeEventListener('hashchange', onChange);
  }, []);
  return route;
}

const NO_SUBSCRIBE = () => () => undefined;
const NO_VERSION = () => 0;

function LessonPage({ id, data, profile, onBack }: { id: string; data: AppData; profile: AppProfile; onBack: () => void }) {
  const [state, setState] = useState<{ id: string; lesson: Lesson | null; error: string | null }>({ id, lesson: null, error: null });

  useEffect(() => {
    let alive = true;
    api
      .lesson(id)
      .then(res => {
        if (!alive) return;
        setState({ id, lesson: res.lesson, error: null });
        data.saveProgress({ lastLesson: res.lesson.id });
      })
      .catch((e: unknown) => alive && setState({ id, lesson: null, error: e instanceof Error ? e.message : 'No se pudo cargar la lección.' }));
    return () => {
      alive = false;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [id]);

  const lesson = state.id === id ? state.lesson : null;
  const session = useMemo(() => (lesson?.exercise ? new ExerciseSession(lesson.exercise) : null), [lesson]);
  useSyncExternalStore(session ? session.subscribe : NO_SUBSCRIBE, session ? session.getVersion : NO_VERSION, NO_VERSION);

  const index = data.catalog.findIndex(item => item.id === lesson?.id);
  const nextId = index >= 0 ? (data.catalog[index + 1]?.id ?? null) : null;
  const completed = !!lesson && data.progress.completed.includes(lesson.id);
  const favorite = !!lesson && data.progress.favorites.includes(lesson.id);
  const solved = session?.solved ?? false;

  // Superar el reto marca la lección como completada (una sola vez).
  useEffect(() => {
    if (lesson && solved && !completed) data.toggleCompleted(lesson.id, true);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [lesson?.id, solved, completed]);

  const [vbaOpen, setVbaOpen] = useState(false);

  if (state.id === id && state.error) {
    return (
      <div className="mx-auto max-w-xl p-10 text-center">
        <h1 className="text-xl font-semibold">No se pudo abrir la lección</h1>
        <p className="mt-2 text-muted-foreground">{state.error}</p>
        <button type="button" onClick={onBack} className="mt-6 rounded-md bg-brand px-4 py-2 font-medium text-white hover:bg-brand-dark">
          ← Volver al catálogo
        </button>
      </div>
    );
  }

  if (!lesson) {
    return <p className="p-10 text-center text-muted-foreground">Cargando lección…</p>;
  }

  return (
    <LessonView
      lesson={lesson}
      session={session}
      profile={profile}
      completed={completed}
      favorite={favorite}
      onToggleFavorite={() => data.toggleFavorite(lesson.id)}
      onBack={onBack}
      onNext={nextId ? () => navigate(`/leccion/${nextId}`) : null}
      workbench={
        session ? (
          <Workbook
            session={session}
            vbaOpen={vbaOpen}
            onToggleVba={() => setVbaOpen(v => !v)}
            onReset={() => session.reset()}
            vbaPanel={session.exercise.vba ? <VbaEditor session={session} /> : undefined}
          />
        ) : null
      }
    />
  );
}

export default function App() {
  const data = useAppData();
  const profile = useProfile();
  const [levels, setLevels] = useState<string[]>([]);
  const [categories, setCategories] = useState<string[]>([]);
  // La búsqueda vive en la raíz para que la cabecera y la portada compartan la misma consulta.
  const search = useSearch(data.catalog, levels, categories);
  const route = useRoute();
  const [submittedQuery, setSubmittedQuery] = useState('');

  const openLesson = (id: string) => navigate(`/leccion/${id}`);
  const goHome = () => {
    if (route.view !== 'home') navigate('/');
  };
  const onSubmitSearch = () => {
    setSubmittedQuery(search.query.trim());
    goHome();
  };

  // Al escribir en el buscador desde otra vista se vuelve al catálogo.
  useEffect(() => {
    if (route.view !== 'home' && search.query.trim()) navigate('/');
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [search.query]);

  // Al borrar la consulta se restablece el modo resultados.
  useEffect(() => {
    if (search.query.trim() === '') setSubmittedQuery('');
  }, [search.query]);

  // Atajo global para enfocar el buscador de la cabecera: Ctrl/Cmd+K o '/' fuera de un campo.
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      const target = event.target as HTMLElement | null;
      const isTyping =
        target &&
        (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.tagName === 'SELECT' || target.isContentEditable);
      if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'k') {
        event.preventDefault();
        const input = document.querySelector<HTMLInputElement>('header input[type="search"]');
        input?.focus();
        input?.select();
      } else if (event.key === '/' && !isTyping) {
        event.preventDefault();
        const input = document.querySelector<HTMLInputElement>('header input[type="search"]');
        input?.focus();
        input?.select();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  return (
    <TooltipProvider>
      <div className="flex min-h-screen flex-col bg-background text-foreground">
        <header className="sticky top-0 z-50 flex h-12 items-center gap-3 border-b bg-background/90 px-3 backdrop-blur sm:px-5">
          <button type="button" onClick={goHome} className="flex shrink-0 items-center gap-2" aria-label="Aprende Excel — inicio">
            <span className="flex size-6 items-center justify-center rounded-md bg-brand text-white">
              <Table2 className="size-3.5" />
            </span>
            <span className="hidden text-sm font-semibold tracking-tight text-foreground sm:inline">Aprende Excel</span>
          </button>
          <SearchBox query={search.query} onQueryChange={search.setQuery} results={search.results} searching={search.searching} onOpenLesson={openLesson} onSubmit={onSubmitSearch} />
          <Button type="button" variant="ghost" size="sm" className="gap-1.5 font-normal text-muted-foreground hover:text-foreground" onClick={() => navigate('/explicar')}>
            <WandSparkles className="size-3.5" />
            <span className="hidden md:inline">Explicar fórmula</span>
            <span className="sr-only md:hidden">Explicar fórmula</span>
          </Button>
          <span className="flex-1" />
          {data.pendingSave && <span className="hidden text-xs text-muted-foreground md:inline">Guardando…</span>}
          <LangToggle value={profile.lang} onChange={data.changeLang} />
        </header>

        <main className="min-h-0 flex-1">
          {route.view === 'lesson' ? (
            <div style={{ height: 'calc(100vh - 3.5rem)' }} className="min-h-[640px]">
              <LessonPage key={route.id} id={route.id} data={data} profile={profile} onBack={goHome} />
            </div>
          ) : route.view === 'explain' ? (
            <ExplainPage />
          ) : (
            <Home data={data} search={search} levels={levels} setLevels={setLevels} categories={categories} setCategories={setCategories} onOpenLesson={openLesson} onOpenExplain={() => navigate('/explicar')} resultsRequested={submittedQuery !== ''} onSubmitSearch={onSubmitSearch} />
          )}
        </main>
      </div>
    </TooltipProvider>
  );
}
