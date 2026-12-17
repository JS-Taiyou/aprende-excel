/**
 * Cliente del API: reintentos acotados ante fallos de red o 502/503/504 (el API de desarrollo
 * reiniciando), sin repetir errores que el servidor ya procesó.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

const OriginalFetch = globalThis.fetch;

function localStorageStub(): Storage {
  const map = new Map<string, string>();
  return {
    get length() {
      return map.size;
    },
    clear: () => map.clear(),
    getItem: (k: string) => map.get(k) ?? null,
    key: (i: number) => [...map.keys()][i] ?? null,
    removeItem: (k: string) => void map.delete(k),
    setItem: (k: string, v: string) => void map.set(k, v),
  } as Storage;
}

describe('request del API', () => {
  beforeEach(() => {
    vi.stubGlobal('localStorage', localStorageStub());
    vi.useFakeTimers();
  });
  afterEach(() => {
    vi.useRealTimers();
    vi.unstubAllGlobals();
    globalThis.fetch = OriginalFetch;
  });

  it('reintenta tras un 502 y devuelve la respuesta siguiente', async () => {
    const fetchMock = vi
      .fn()
      .mockResolvedValueOnce(new Response('Bad Gateway', { status: 502 }))
      .mockResolvedValueOnce(new Response(JSON.stringify({ lessons: [1, 2], progress: {} }), { status: 200 }));
    vi.stubGlobal('fetch', fetchMock);
    const { api } = await import('../src/lib/api');
    const pending = api.lessons();
    await vi.runAllTimersAsync();
    const result = await pending;
    expect(result.lessons).toEqual([1, 2]);
    expect(fetchMock).toHaveBeenCalledTimes(2);
  });

  it('reintenta tras un fallo de red y termina lanzando si el API no vuelve', async () => {
    const fetchMock = vi.fn().mockRejectedValue(new TypeError('Failed to fetch'));
    vi.stubGlobal('fetch', fetchMock);
    const { api } = await import('../src/lib/api');
    const pending = api.meta();
    pending.catch(() => undefined);
    await vi.runAllTimersAsync();
    await expect(pending).rejects.toThrow('Failed to fetch');
    expect(fetchMock).toHaveBeenCalledTimes(3);
  });

  it('no reintenta un 404: el servidor ya respondió', async () => {
    const fetchMock = vi.fn().mockResolvedValue(new Response(JSON.stringify({ error: 'No existe la lección.' }), { status: 404 }));
    vi.stubGlobal('fetch', fetchMock);
    const { api } = await import('../src/lib/api');
    await expect(api.lesson('no-existe')).rejects.toThrow('No existe la lección.');
    expect(fetchMock).toHaveBeenCalledTimes(1);
  });
});
