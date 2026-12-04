import { AI_EDIT_MONTHLY_LIMIT, type AiQuotaStatus } from '../../src/types/ai';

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

export function quotaKvKey(month: string): string {
  return `quota:edit:${month}`;
}

export async function readEditQuotaCount(
  kv: KVNamespaceLike | undefined,
  month: string,
): Promise<number> {
  if (!kv) return 0;
  const raw = await kv.get(quotaKvKey(month));
  const parsed = raw ? Number.parseInt(raw, 10) : 0;
  return Number.isFinite(parsed) && parsed >= 0 ? parsed : 0;
}

export async function buildQuotaStatus(
  env: AiEnv,
  authenticatedUser: string | null,
  now = new Date(),
): Promise<AiQuotaStatus> {
  const month = currentMonthKey(now);
  const editsUsed = await readEditQuotaCount(env.AI_QUOTA, month);

  return {
    month,
    editsUsed,
    editsLimit: AI_EDIT_MONTHLY_LIMIT,
    editsRemaining: Math.max(0, AI_EDIT_MONTHLY_LIMIT - editsUsed),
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
