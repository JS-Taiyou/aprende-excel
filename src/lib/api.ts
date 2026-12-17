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

export function generateUserId(): string {
  // Camino principal: crypto.randomUUID cuando existe (HTTPS / localhost).
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    try {
      return crypto.randomUUID();
    } catch {
      // En contextos no seguros (p. ej. LAN HTTP) puede estar definido pero lanzar.
    }
  }

  // Workaround: getRandomValues suele estar disponible incluso en HTTP.
  if (typeof crypto !== 'undefined' && typeof crypto.getRandomValues === 'function') {
    try {
      const bytes = new Uint8Array(16);
      crypto.getRandomValues(bytes);
      // UUID v4: versión 0100 en los 4 bits más significativos del sexto byte.
      bytes[6] = (bytes[6] & 0x0f) | 0x40;
      // Variante RFC4122: 10 en los 2 bits más significativos del octavo byte.
      bytes[8] = (bytes[8] & 0x3f) | 0x80;
      const hex = Array.from(bytes, b => b.toString(16).padStart(2, '0')).join('');
      return `${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20, 32)}`;
    } catch {
      // Último recurso si getRandomValues falla.
    }
  }

  // Último recurso para contextos sin crypto (p. ej. HTTP en Android Chrome).
  return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => {
    const r = (Math.random() * 16) | 0;
    const v = c === 'x' ? r : (r & 0x3) | 0x8;
    return v.toString(16);
  });
}

export function userId(): string {
  let id = localStorage.getItem(USER_KEY);
  if (!id || !/^[A-Za-z0-9_-]{6,80}$/.test(id)) {
    id = generateUserId();
    localStorage.setItem(USER_KEY, id);
  }
  return id;
}

/** Intentos extra cuando el API tarda un instante en contestar (p. ej. se está reiniciando en desarrollo). */
const RETRY_DELAYS_MS = [350, 900];

function sleep(ms: number): Promise<void> {
  return new Promise(resolve => setTimeout(resolve, ms));
}

/** true si la petición se puede repetir sin efectos secundarios (todas las de este cliente lo son). */
function isRepeatable(method: string): boolean {
  return method === 'GET' || method === 'PUT' || method === 'HEAD';
}

/**
 * Petición al API con reintentos acotados: si la red falla o el servidor responde 502/503/504
 * (el proxy de Vite mientras el API de desarrollo arranca), espera un poco y vuelve a intentar,
 * hasta dos veces. Nunca repite una petición que el servidor ya procesó con otro error.
 */
async function request<T>(path: string, init?: RequestInit): Promise<T> {
  const method = (init?.method ?? 'GET').toUpperCase();
  const attempts = isRepeatable(method) ? RETRY_DELAYS_MS.length + 1 : 1;
  let lastError: Error | null = null;
  for (let attempt = 0; attempt < attempts; attempt++) {
    if (attempt > 0) await sleep(RETRY_DELAYS_MS[attempt - 1]);
    let res: Response;
    try {
      res = await fetch(`/api${path}`, {
        ...init,
        headers: { 'content-type': 'application/json', 'x-user-id': userId(), ...(init?.headers ?? {}) },
      });
    } catch (error) {
      // Fallo de red (API apagado o reiniciando): vale la pena reintentar.
      lastError = error instanceof Error ? error : new Error(String(error));
      continue;
    }
    if (res.ok) return (await res.json()) as T;
    const body = (await res.json().catch(() => null)) as { error?: string } | null;
    const message = body?.error ?? `El servidor respondió ${res.status}.`;
    if ((res.status === 502 || res.status === 503 || res.status === 504) && attempt < attempts - 1) {
      lastError = new Error(message);
      continue;
    }
    throw new Error(message);
  }
  throw lastError ?? new Error('No se pudo contactar el servidor.');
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
