/**
 * Cliente del API (/api). El progreso se identifica con un id anónimo que este
 * navegador genera la primera vez.
 */
import type { Category, Lesson, LessonSummary, Level } from '../../shared/lesson';

/** Sugerencia cuando no hubo resultados: repetir la consulta corregida o abrir la lección más parecida. */
export type SearchSuggestion = { kind: 'query'; query: string; text: string } | { kind: 'lesson'; lessonId: string; text: string };

export interface SearchMatch {
  kind: 'concept' | 'semantic' | 'lexical' | 'trigram';
  label: string;
  detail: string;
}

export interface SearchResult extends LessonSummary {
  score: number;
  matches: SearchMatch[];
  completed: boolean;
  favorite: boolean;
}

export interface SearchResponse {
  results: SearchResult[];
  /** Conceptos de Excel que el intérprete reconoció en la consulta. */
  interpreted: Array<{ id: string; label: string }>;
  functions: string[];
  fuzzy: Array<{ from: string; to: string }>;
  correctedQuery: string;
  /** Aviso honesto: se entendió el tema pero aún no hay lección que lo cubra. */
  note: string | null;
  suggestion: SearchSuggestion | null;
  engine: { semantic: 'ok' | 'off'; reason: string | null };
  tookMs: number;
}

export interface Progress {
  completed: string[];
  favorites: string[];
  lastLesson: string | null;
  excelLang: 'es' | 'en';
}

export interface Meta {
  levels: Array<{ id: Level; label: string; count: number }>;
  categories: Array<{ id: Category; label: string; description: string; count: number }>;
  concepts: Array<{ id: string; label: string; parent: string | null; related: string[]; category: string; count: number }>;
  engine: { semantic: boolean; model: string; reason: string | null };
}

const USER_KEY = 'aprende_excel.user';

export function userId(): string {
  let id = localStorage.getItem(USER_KEY);
  if (!id || !/^[A-Za-z0-9_-]{6,80}$/.test(id)) {
    id = crypto.randomUUID();
    localStorage.setItem(USER_KEY, id);
  }
  return id;
}

async function request<T>(path: string, init?: RequestInit): Promise<T> {
  const res = await fetch(`/api${path}`, {
    ...init,
    headers: { 'content-type': 'application/json', 'x-user-id': userId(), ...(init?.headers ?? {}) },
  });
  if (!res.ok) {
    const body = (await res.json().catch(() => null)) as { error?: string } | null;
    throw new Error(body?.error ?? `El servidor respondió ${res.status}.`);
  }
  return (await res.json()) as T;
}

function buildQuery(params: Record<string, string | string[] | undefined>): string {
  const search = new URLSearchParams();
  for (const [key, value] of Object.entries(params)) {
    if (value === undefined || value === '' || (Array.isArray(value) && !value.length)) continue;
    search.set(key, Array.isArray(value) ? value.join(',') : value);
  }
  const text = search.toString();
  return text ? `?${text}` : '';
}

export const api = {
  meta: () => request<Meta>('/meta'),
  lessons: () => request<{ lessons: LessonSummary[]; progress: Progress }>('/lessons'),
  lesson: (id: string) => request<{ lesson: Lesson }>(`/lessons/${encodeURIComponent(id)}`),
  search: (q: string, levels: string[] = [], categories: string[] = []) =>
    request<SearchResponse>(`/search${buildQuery({ q, levels, categories })}`),
  saveProgress: (progress: Progress) =>
    request<{ progress: Progress }>('/progress', { method: 'PUT', body: JSON.stringify(progress) }),
};
