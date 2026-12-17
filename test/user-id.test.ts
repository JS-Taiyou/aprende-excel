import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { generateUserId, userId } from '../src/lib/api';

const USER_KEY = 'aprende_excel.user';
const UUID_V4_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i;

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

describe('generateUserId', () => {
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it('usa crypto.randomUUID cuando está disponible', () => {
    vi.stubGlobal('crypto', { randomUUID: () => '11111111-2222-3333-4444-555555555555' } as unknown as Crypto);
    expect(generateUserId()).toBe('11111111-2222-3333-4444-555555555555');
  });

  it('cae a getRandomValues si randomUUID lanza', () => {
    const deterministic = new Uint8Array([
      0x01, 0x23, 0x45, 0x67, 0x89, 0xab, 0xcd, 0xef, 0xfe, 0xdc, 0xba, 0x98, 0x76, 0x54, 0x32, 0x10,
    ]);
    vi.stubGlobal('crypto', {
      randomUUID: () => {
        throw new Error('insecure context');
      },
      getRandomValues: (buf: Uint8Array) => {
        buf.set(deterministic);
        return buf;
      },
    } as unknown as Crypto);
    expect(generateUserId()).toBe('01234567-89ab-4def-bedc-ba9876543210');
  });

  it('genera un UUID v4 válido con solo getRandomValues', () => {
    const deterministic = new Uint8Array([
      0x01, 0x23, 0x45, 0x67, 0x89, 0xab, 0xcd, 0xef, 0xfe, 0xdc, 0xba, 0x98, 0x76, 0x54, 0x32, 0x10,
    ]);
    vi.stubGlobal('crypto', {
      getRandomValues: (buf: Uint8Array) => {
        buf.set(deterministic);
        return buf;
      },
    } as unknown as Crypto);
    const id = generateUserId();
    expect(id).toBe('01234567-89ab-4def-bedc-ba9876543210');
    expect(id).toMatch(UUID_V4_RE);
  });

  it('usa el fallback Math.random cuando no hay crypto útil', () => {
    vi.stubGlobal('crypto', undefined as unknown as Crypto);
    const id = generateUserId();
    expect(id).toMatch(UUID_V4_RE);
  });

  it('usa el fallback si getRandomValues lanza', () => {
    vi.stubGlobal('crypto', {
      getRandomValues: () => {
        throw new Error('no entropy');
      },
    } as unknown as Crypto);
    const id = generateUserId();
    expect(id).toMatch(UUID_V4_RE);
  });
});

describe('userId', () => {
  beforeEach(() => {
    vi.stubGlobal('localStorage', localStorageStub());
  });
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it('persiste un nuevo id en localStorage', () => {
    vi.stubGlobal('crypto', { randomUUID: () => 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee' } as unknown as Crypto);
    expect(userId()).toBe('aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee');
    expect(localStorage.getItem(USER_KEY)).toBe('aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee');
  });

  it('reutiliza el id guardado en localStorage', () => {
    localStorage.setItem(USER_KEY, 'existing-id-123456');
    expect(userId()).toBe('existing-id-123456');
  });

  it('regenera el id si el valor almacenado no es válido', () => {
    vi.stubGlobal('crypto', { randomUUID: () => '00000000-1111-4222-8333-444444444444' } as unknown as Crypto);
    localStorage.setItem(USER_KEY, 'x');
    const id = userId();
    expect(id).toBe('00000000-1111-4222-8333-444444444444');
    expect(localStorage.getItem(USER_KEY)).toBe(id);
  });
});
