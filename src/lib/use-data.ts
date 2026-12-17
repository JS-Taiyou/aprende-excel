/**
 * Datos de la aplicación (catálogo, metadatos, progreso, idioma de Excel) y la
 * búsqueda, compartidos por todas las vistas.
 */
import { useCallback, useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react';
import type { ExcelLang } from '../engine/profile';
import { getProfile, setExcelLang, subscribeProfile } from '../engine/profile';
import { api, type Meta, type Progress, type SearchResponse, type SearchResult } from './api';

const LANG_KEY = 'aprende_excel.lang';

/** Perfil de Excel activo; se actualiza al cambiar el interruptor de idioma. */
export function useProfile() {
  return useSyncExternalStore(subscribeProfile, getProfile, getProfile);
}

export function useDebounced<T>(value: T, delay: number): T {
  const [debounced, setDebounced] = useState(value);
  useEffect(() => {
    const timer = setTimeout(() => setDebounced(value), delay);
    return () => clearTimeout(timer);
  }, [value, delay]);
  return debounced;
}

const EMPTY_PROGRESS: Progress = { completed: [], favorites: [], lastLesson: null, excelLang: 'es' };

export interface AppData {
  meta: Meta | null;
  catalog: SearchResult[];
  progress: Progress;
  loading: boolean;
  error: string | null;
  /** El último guardado falló (sin conexión con el API). */
  pendingSave: boolean;
  saveProgress: (patch: Partial<Progress>) => void;
  toggleCompleted: (lessonId: string, completed?: boolean) => void;
  toggleFavorite: (lessonId: string) => void;
  changeLang: (lang: ExcelLang) => void;
  /** Vuelve a pedir el catálogo (el API puede no haber estado listo). */
  retry: () => void;
}

export function useAppData(): AppData {
  const [meta, setMeta] = useState<Meta | null>(null);
  const [catalog, setCatalog] = useState<SearchResult[]>([]);
  const [progress, setProgress] = useState<Progress>(EMPTY_PROGRESS);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [pendingSave, setPendingSave] = useState(false);
  const [attempt, setAttempt] = useState(0);
  const progressRef = useRef(progress);
  progressRef.current = progress;

  // El idioma guardado en el navegador manda hasta que llega el del servidor.
  useEffect(() => {
    const saved = localStorage.getItem(LANG_KEY);
    if (saved === 'en' || saved === 'es') setExcelLang(saved);
  }, []);

  useEffect(() => {
    let alive = true;
    setLoading(true);
    setError(null);
    Promise.all([api.meta(), api.lessons()])
      .then(([m, lessons]) => {
        if (!alive) return;
        setMeta(m);
        setCatalog(lessons.lessons.map(l => ({ ...l, score: 0, matches: [], completed: lessons.progress.completed.includes(l.id), favorite: lessons.progress.favorites.includes(l.id) })));
        setProgress(lessons.progress);
        if (!localStorage.getItem(LANG_KEY)) setExcelLang(lessons.progress.excelLang);
      })
      .catch((e: unknown) => setError(e instanceof Error ? e.message : 'No se pudo cargar el catálogo.'))
      .finally(() => alive && setLoading(false));
    return () => {
      alive = false;
    };
  }, [attempt]);

  const timer = useRef<ReturnType<typeof setTimeout> | null>(null);
  const flush = useCallback(() => {
    const snapshot = progressRef.current;
    void api
      .saveProgress(snapshot)
      .then(res => {
        setPendingSave(false);
        setProgress(prev => ({ ...prev, lastLesson: res.progress.lastLesson }));
      })
      .catch(() => setPendingSave(true));
  }, []);

  useEffect(() => () => {
    if (timer.current) clearTimeout(timer.current);
  }, []);

  const saveProgress = useCallback(
    (patch: Partial<Progress>) => {
      setProgress(prev => {
        const next = { ...prev, ...patch };
        if (timer.current) clearTimeout(timer.current);
        timer.current = setTimeout(flush, 500);
        return next;
      });
    },
    [flush],
  );

  /** Marca (o desmarca) una lección como completada. Sin `completed`, alterna. */
  const toggleCompleted = useCallback(
    (lessonId: string, completed?: boolean) => {
      const current = [...progressRef.current.completed];
      const has = current.includes(lessonId);
      const target = completed === undefined ? !has : completed;
      saveProgress({ completed: target ? (has ? current : [...current, lessonId]) : current.filter(id => id !== lessonId) });
    },
    [saveProgress],
  );

  const toggleFavorite = useCallback(
    (lessonId: string) => {
      const current = progressRef.current;
      saveProgress({ favorites: current.favorites.includes(lessonId) ? current.favorites.filter(id => id !== lessonId) : [...current.favorites, lessonId] });
    },
    [saveProgress],
  );

  const changeLang = useCallback(
    (lang: ExcelLang) => {
      setExcelLang(lang);
      localStorage.setItem(LANG_KEY, lang);
      saveProgress({ excelLang: lang });
    },
    [saveProgress],
  );

  const retry = useCallback(() => setAttempt(n => n + 1), []);

  return useMemo(
    () => ({ meta, catalog, progress, loading, error, pendingSave, saveProgress, toggleCompleted, toggleFavorite, changeLang, retry }),
    [meta, catalog, progress, loading, error, pendingSave, saveProgress, toggleCompleted, toggleFavorite, changeLang, retry],
  );
}

export interface SearchState {
  query: string;
  setQuery: (q: string) => void;
  response: SearchResponse | null;
  searching: boolean;
  results: SearchResult[];
}

/** Búsqueda con retardo mientras se escribe; con la consulta vacía devuelve el catálogo. */
export function useSearch(catalog: SearchResult[], levels: string[], categories: string[]): SearchState {
  const [query, setQuery] = useState('');
  const debounced = useDebounced(query, 220);
  const [response, setResponse] = useState<SearchResponse | null>(null);
  const [searching, setSearching] = useState(false);
  const seq = useRef(0);

  useEffect(() => {
    const current = ++seq.current;
    if (!debounced.trim() && !levels.length && !categories.length) {
      setResponse(null);
      setSearching(false);
      return;
    }
    setSearching(true);
    api
      .search(debounced, levels, categories)
      .then(res => current === seq.current && setResponse(res))
      .catch(() => current === seq.current && setResponse(null))
      .finally(() => current === seq.current && setSearching(false));
  }, [debounced, levels, categories]);

  // Sin búsqueda activa se muestra el catálogo en su orden natural.
  const results = response?.results ?? catalog;

  return { query, setQuery, response, searching, results };
}
