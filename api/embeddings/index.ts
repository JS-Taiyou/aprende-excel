/**
 * Embeddings: un mismo contrato (`Embedder`) con dos transportes del mismo modelo
 * de Cloudflare (`@cf/baai/bge-m3`, multilingüe, 1024 dimensiones):
 *  - binding `AI` dentro de un Worker,
 *  - API REST de Cloudflare (desarrollo local en Node o despliegues fuera de Workers).
 * Si no hay ninguno configurado, la búsqueda funciona sin la capa semántica.
 */
export const EMBEDDING_MODEL = '@cf/baai/bge-m3';
export const EMBEDDING_DIMENSIONS = 1024;
const REST_URL = 'https://api.cloudflare.com/client/v4/accounts';
const BATCH = 64;

export interface Embedder {
  readonly model: string;
  readonly ready: boolean;
  /** Por qué no está disponible, para mostrarlo en la interfaz de desarrollo. */
  readonly reason?: string;
  embed(texts: string[]): Promise<number[][]>;
}

export interface EmbeddingConfig {
  /** Binding `AI` de Workers AI. */
  ai?: unknown;
  /** Cuenta de Cloudflare para el transporte REST. */
  accountId?: string;
  /** Token con permiso "Workers AI Read" para el transporte REST. */
  apiToken?: string;
}

interface WorkersAiBinding {
  run(model: string, input: { text: string[] }): Promise<{ data: number[][]; shape: number[] }>;
}

function checkRows(rows: unknown, texts: string[]): number[][] {
  if (!Array.isArray(rows) || rows.length !== texts.length) throw new Error('El modelo de embeddings devolvió un número inesperado de vectores.');
  return (rows as unknown[]).map(row => {
    if (!Array.isArray(row) || row.length === 0 || !(row as unknown[]).every(n => typeof n === 'number' && Number.isFinite(n))) {
      throw new Error('El modelo de embeddings devolvió un vector no válido.');
    }
    return row as number[];
  });
}

async function runRest(accountId: string, apiToken: string, texts: string[]): Promise<number[][]> {
  const out: number[][] = [];
  for (let i = 0; i < texts.length; i += BATCH) {
    const batch = texts.slice(i, i + BATCH);
    const res = await fetch(`${REST_URL}/${accountId}/ai/run/${EMBEDDING_MODEL}`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${apiToken}`, 'Content-Type': 'application/json' },
      body: JSON.stringify({ text: batch }),
    });
    if (!res.ok) throw new Error(`Workers AI respondió ${res.status}: ${(await res.text()).slice(0, 200)}`);
    const json = (await res.json()) as { success?: boolean; result?: { data?: number[][] }; errors?: Array<{ message?: string }> };
    if (!json.success || !json.result?.data) throw new Error(`Workers AI no devolvió embeddings: ${json.errors?.map(e => e.message).join('; ') ?? 'error desconocido'}`);
    out.push(...checkRows(json.result.data, batch));
  }
  return out;
}

/** Elige el transporte según la configuración disponible. */
export function createEmbedder(config: EmbeddingConfig): Embedder {
  if (config.ai && typeof config.ai === 'object' && 'run' in config.ai && typeof (config.ai as WorkersAiBinding).run === 'function') {
    const ai = config.ai as WorkersAiBinding;
    return {
      model: EMBEDDING_MODEL,
      ready: true,
      async embed(texts) {
        const out: number[][] = [];
        for (let i = 0; i < texts.length; i += BATCH) {
          const batch = texts.slice(i, i + BATCH);
          const result = await ai.run(EMBEDDING_MODEL, { text: batch });
          out.push(...checkRows(result.data, batch));
        }
        return out;
      },
    };
  }
  if (config.accountId && config.apiToken) {
    return {
      model: EMBEDDING_MODEL,
      ready: true,
      embed: texts => runRest(config.accountId!, config.apiToken!, texts),
    };
  }
  return {
    model: EMBEDDING_MODEL,
    ready: false,
    reason: 'Sin conexión con Workers AI: falta el binding AI (Worker) o CF_ACCOUNT_ID y CF_API_TOKEN (local).',
    embed: async () => {
      throw new Error('Embeddings no configurados.');
    },
  };
}

export function toVectorLiteral(vector: number[]): string {
  return `[${vector.join(',')}]`;
}

export function cosineLabel(score: number): string {
  return `${Math.max(0, Math.min(100, Math.round(score * 100)))}%`;
}
