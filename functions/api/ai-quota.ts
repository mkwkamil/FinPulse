import { AI_LIMITS, type AiMode, type AiQuotaStatus } from '../../src/types/ai';

export interface KVNamespaceLike {
  get(key: string): Promise<string | null>;
  put(
    key: string,
    value: string,
    options?: { expirationTtl?: number },
  ): Promise<void>;
}

export interface AiEnv {
  GEMINI_API_KEY?: string;
  GEMINI_MODEL?: string;
  AI_QUOTA?: KVNamespaceLike;
}

export function currentMonthKey(now = new Date()): string {
  const y = now.getUTCFullYear();
  const m = String(now.getUTCMonth() + 1).padStart(2, '0');
  return `${y}-${m}`;
}

export function quotaKvKey(mode: AiMode, month: string): string {
  return `quota:${mode}:${month}`;
}

export async function readQuotaCount(
  kv: KVNamespaceLike | undefined,
  mode: AiMode,
  month: string,
): Promise<number> {
  if (!kv) return 0;
  const raw = await kv.get(quotaKvKey(mode, month));
  const parsed = raw ? Number.parseInt(raw, 10) : 0;
  return Number.isFinite(parsed) && parsed >= 0 ? parsed : 0;
}

export async function buildQuotaStatus(
  env: AiEnv,
  authenticatedUser: string | null,
  now = new Date(),
): Promise<AiQuotaStatus> {
  const month = currentMonthKey(now);
  const [importsUsed, editsUsed] = await Promise.all([
    readQuotaCount(env.AI_QUOTA, 'import', month),
    readQuotaCount(env.AI_QUOTA, 'edit', month),
  ]);

  return {
    month,
    importsUsed,
    importsLimit: AI_LIMITS.import,
    importsRemaining: Math.max(0, AI_LIMITS.import - importsUsed),
    editsUsed,
    editsLimit: AI_LIMITS.edit,
    editsRemaining: Math.max(0, AI_LIMITS.edit - editsUsed),
    serverConfigured: Boolean(env.GEMINI_API_KEY && env.GEMINI_API_KEY.trim().length > 0),
    kvConfigured: Boolean(env.AI_QUOTA),
    authenticatedUser,
  };
}

export function jsonResponse(body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: {
      'Content-Type': 'application/json; charset=utf-8',
      'Cache-Control': 'no-store',
    },
  });
}

export async function handleAiQuotaRequest(
  request: Request,
  env: AiEnv,
  now = new Date(),
): Promise<Response> {
  const email = request.headers.get('Cf-Access-Authenticated-User-Email');
  const status = await buildQuotaStatus(env, email, now);
  return jsonResponse(status, 200);
}

export async function onRequestGet(context: {
  request: Request;
  env: AiEnv;
}): Promise<Response> {
  return handleAiQuotaRequest(context.request, context.env);
}
