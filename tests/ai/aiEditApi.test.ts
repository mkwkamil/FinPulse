import { describe, expect, it } from 'vitest';
import { handleAiRequest } from '../../functions/api/ai';
import { handleAiQuotaRequest, type KVNamespaceLike } from '../../functions/api/ai-quota';

function createMemoryKv(): KVNamespaceLike {
  const store = new Map<string, string>();
  return {
    async get(k) {
      return store.get(k) ?? null;
    },
    async put(k, v) {
      store.set(k, v);
    },
  };
}

describe('Cloudflare Pages Function /api/ai — Edytor AI i twardy limit 50/mies. w KV', () => {
  it('egzekwuje fail-closed bez KV, zwraca poprawne headcount/amount, respektuje limit 50 i obejście BYOK', async () => {
    const now = new Date('2027-03-10T12:00:00Z');

    // 1. Fail-closed gdy jest klucz właściciela, ale brak AI_QUOTA
    const noKvRes = await handleAiRequest(
      new Request('https://finpulse.pages.dev/api/ai', {
        method: 'POST',
        body: JSON.stringify({ mode: 'edit', prompt: 'dodaj IT', structure: {} }),
      }),
      { GEMINI_API_KEY: 'owner-secret' },
      fetch,
      now,
    );
    expect(noKvRes.status).toBe(503);

    const kv = createMemoryKv();
    const env = {
      GEMINI_API_KEY: 'owner-secret',
      GEMINI_MODEL: 'gemini-3.5-flash-lite',
      AI_QUOTA: kv,
    };

    // 2. Błąd upstream 500 NIE zużywa limitu
    const failFetch: typeof fetch = async () => new Response('err', { status: 500 });
    const errRes = await handleAiRequest(
      new Request('https://finpulse.pages.dev/api/ai', {
        method: 'POST',
        body: JSON.stringify({ mode: 'edit', prompt: 'dodaj IT', structure: {} }),
      }),
      env,
      failFetch,
      now,
    );
    expect(errRes.status).toBe(502);
    expect(await kv.get('quota:edit:2027-03')).toBeNull();

    // 3. Poprawna odpowiedź Gemini ze ścisłym schematem addDepartments + addCostLines
    const okFetch: typeof fetch = async () =>
      new Response(
        JSON.stringify({
          candidates: [
            {
              content: {
                parts: [
                  {
                    text: JSON.stringify({
                      explanation: 'Dodano dział IT i licencje.',
                      questions: [],
                      addCategories: [],
                      addDepartments: [{ code: 'IT', name: 'IT', headcount: 2, rentWeight: 10 }],
                      updateDepartments: [{ code: 'SPRZ', headcount: 6 }],
                      addProducts: [],
                      updateProducts: [{ code: 'PROD_X', netPrice: 130 }],
                      addCostLines: [
                        {
                          name: 'Licencje',
                          catCode: 'ADM',
                          behavior: 'FIXED',
                          calcMode: 'MONTHLY_FIXED',
                          amount: 4500,
                          allocMode: 'DIRECT',
                          targetDeptCode: 'IT',
                          hasOwnSlider: true,
                        },
                      ],
                      setAssumptions: [{ key: 'citRate', value: 0.09 }],
                      otherOperations: [],
                    }),
                  },
                ],
              },
            },
          ],
        }),
        { status: 200, headers: { 'Content-Type': 'application/json' } },
      );

    const okRes = await handleAiRequest(
      new Request('https://finpulse.pages.dev/api/ai', {
        method: 'POST',
        body: JSON.stringify({ mode: 'edit', prompt: 'Dodaj dział IT (2 osoby) i Licencje 4500', structure: {} }),
      }),
      env,
      okFetch,
      now,
    );
    expect(okRes.status).toBe(200);
    const body = (await okRes.json()) as {
      result: {
        operations: Array<{
          type: string;
          headcount?: number;
          amount?: number;
          key?: string;
          value?: number;
          patch?: { headcount?: number; netPrice?: number };
        }>;
      };
      quota: { editsUsed: number; editsRemaining: number };
    };
    expect(body.result.operations).toHaveLength(5);
    expect(body.result.operations[0].headcount).toBe(2);
    expect(body.result.operations[1].type).toBe('UPDATE_DEPARTMENT');
    expect(body.result.operations[1].patch?.headcount).toBe(6);
    expect(body.result.operations[2].type).toBe('UPDATE_PRODUCT');
    expect(body.result.operations[2].patch?.netPrice).toBe(130);
    expect(body.result.operations[3].amount).toBe(4500);
    expect(body.result.operations[4].type).toBe('SET_ASSUMPTION');
    expect(body.result.operations[4].key).toBe('citRate');
    expect(body.result.operations[4].value).toBe(0.09);
    expect(body.quota.editsUsed).toBe(1);
    expect(body.quota.editsRemaining).toBe(49);

    // 4. Gdy KV osiągnie 50 -> 429 QUOTA_EXCEEDED
    await kv.put('quota:edit:2027-03', '50');
    const blockedRes = await handleAiRequest(
      new Request('https://finpulse.pages.dev/api/ai', {
        method: 'POST',
        body: JSON.stringify({ mode: 'edit', prompt: 'dodaj koszt', structure: {} }),
      }),
      env,
      okFetch,
      now,
    );
    expect(blockedRes.status).toBe(429);

    // 5. Własny klucz BYOK omija limit 50
    const byokRes = await handleAiRequest(
      new Request('https://finpulse.pages.dev/api/ai', {
        method: 'POST',
        headers: { 'X-User-Gemini-Key': 'user-key' },
        body: JSON.stringify({ mode: 'edit', prompt: 'dodaj koszt', structure: {} }),
      }),
      env,
      okFetch,
      now,
    );
    expect(byokRes.status).toBe(200);

    // 6. Endpoint /api/ai-quota odczytuje nagłówek Cloudflare Access
    const quotaRes = await handleAiQuotaRequest(
      new Request('https://finpulse.pages.dev/api/ai-quota', {
        headers: { 'Cf-Access-Authenticated-User-Email': 'cfo@firma.pl' },
      }),
      env,
      now,
    );
    const quotaJson = (await quotaRes.json()) as {
      editsUsed: number;
      editsLimit: number;
      authenticatedUser: string | null;
    };
    expect(quotaJson.editsUsed).toBe(50);
    expect(quotaJson.editsLimit).toBe(50);
    expect(quotaJson.authenticatedUser).toBe('cfo@firma.pl');
  });
});
