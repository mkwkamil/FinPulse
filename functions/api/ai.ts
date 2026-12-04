import {
  AI_EDIT_MONTHLY_LIMIT,
  type AiEditRequest,
  type AiEditResponse,
  type RawGeminiEditOp,
} from '../../src/types/ai';
import type { SpecOperation } from '../../src/builder/specOps';
import {
  type AiEnv,
  buildQuotaStatus,
  currentMonthKey,
  jsonResponse,
  quotaKvKey,
  readEditQuotaCount,
} from './ai-quota';

const MAX_BODY_BYTES = 120_000;
const DEFAULT_GEMINI_MODEL = 'gemini-3.5-flash-lite';

const EDIT_RESPONSE_SCHEMA = {
  type: 'OBJECT',
  required: [
    'explanation',
    'questions',
    'addCategories',
    'addDepartments',
    'addCostLines',
    'otherOperations',
  ],
  properties: {
    explanation: { type: 'STRING' },
    questions: { type: 'ARRAY', items: { type: 'STRING' } },
    addCategories: {
      type: 'ARRAY',
      description: 'Nowe kategorie kosztów do dodania (pusta tablica jeśli brak).',
      items: {
        type: 'OBJECT',
        required: ['code', 'name'],
        properties: {
          code: { type: 'STRING', description: 'Krótki kod kategorii, np. ESG lub TECH' },
          name: { type: 'STRING', description: 'Pełna nazwa kategorii' },
        },
      },
    },
    addDepartments: {
      type: 'ARRAY',
      description: 'Nowe działy do dodania (pusta tablica jeśli brak).',
      items: {
        type: 'OBJECT',
        required: ['code', 'name', 'headcount', 'rentWeight'],
        properties: {
          code: { type: 'STRING', description: 'Krótki kod działu wielkimi literami, np. IT' },
          name: { type: 'STRING', description: 'Pełna nazwa działu, np. IT i systemy' },
          headcount: { type: 'NUMBER', description: 'Liczba osób / etatów z polecenia użytkownika (np. 2)' },
          rentWeight: { type: 'NUMBER', description: 'Waga najmu w punktach z polecenia użytkownika (np. 10 lub 0)' },
          colorHex: { type: 'STRING', description: 'Opcjonalny kolor #RRGGBB' },
        },
      },
    },
    addCostLines: {
      type: 'ARRAY',
      description: 'Nowe pozycje kosztów do dodania (pusta tablica jeśli brak).',
      items: {
        type: 'OBJECT',
        required: [
          'name',
          'catCode',
          'behavior',
          'calcMode',
          'amount',
          'allocMode',
          'targetDeptCode',
          'hasOwnSlider',
        ],
        properties: {
          name: { type: 'STRING', description: 'Nazwa pozycji kosztowej, np. Licencje oprogramowania' },
          catCode: { type: 'STRING', description: 'Kod kategorii: MAT, PRZ, LOG, MKS, PER, ADM, AMO, FIN lub nowa kategoria' },
          behavior: { type: 'STRING', enum: ['FIXED', 'VARIABLE'] },
          calcMode: {
            type: 'STRING',
            enum: ['MONTHLY_FIXED', 'ANNUAL_SPREAD', 'PCT_OF_REVENUE'],
            description: 'MONTHLY_FIXED = kwota miesięczna, ANNUAL_SPREAD = kwota roczna /12, PCT_OF_REVENUE = ułamek przychodów np. 0.018',
          },
          amount: { type: 'NUMBER', description: 'Liczbowa kwota kosztu z polecenia (np. 4500 dla 4500 zł/mies., 24000 dla 24000 zł/rok, 0.018 dla 1.8%)' },
          allocMode: { type: 'STRING', enum: ['DIRECT', 'HEADCOUNT', 'RENT'] },
          targetDeptCode: { type: 'STRING', description: 'Kod działu dla 100% alokacji (np. IT, ADM, SPRZ) lub pusty string przy HEADCOUNT/RENT' },
          hasOwnSlider: { type: 'BOOLEAN' },
        },
      },
    },
    otherOperations: {
      type: 'ARRAY',
      description: 'Pozostałe operacje edycji/usuwania/alokacji/założeń (pusta tablica jeśli brak).',
      items: {
        type: 'OBJECT',
        required: ['type'],
        properties: {
          type: {
            type: 'STRING',
            enum: [
              'UPDATE_DEPARTMENT',
              'REMOVE_DEPARTMENT',
              'UPDATE_COST_LINE',
              'REMOVE_COST_LINE',
              'SET_ALLOCATION_WEIGHTS',
              'SET_ASSUMPTION',
              'UPDATE_METADATA',
            ],
          },
          code: { type: 'STRING' },
          name: { type: 'STRING' },
          headcount: { type: 'NUMBER' },
          rentWeight: { type: 'NUMBER' },
          catCode: { type: 'STRING' },
          behavior: { type: 'STRING', enum: ['FIXED', 'VARIABLE'] },
          calcMode: { type: 'STRING', enum: ['MONTHLY_FIXED', 'ANNUAL_SPREAD', 'PCT_OF_REVENUE', 'MONTHLY_SERIES'] },
          amount: { type: 'NUMBER' },
          allocMode: { type: 'STRING', enum: ['DIRECT', 'HEADCOUNT', 'RENT'] },
          lineCode: { type: 'STRING' },
          reallocateToCode: { type: 'STRING' },
          weightsEntries: {
            type: 'ARRAY',
            items: {
              type: 'OBJECT',
              required: ['deptCode', 'share'],
              properties: {
                deptCode: { type: 'STRING' },
                share: { type: 'NUMBER' },
              },
            },
          },
          assumptionKey: { type: 'STRING' },
          assumptionValue: { type: 'NUMBER' },
          companyName: { type: 'STRING' },
          budgetTitle: { type: 'STRING' },
          currency: { type: 'STRING' },
        },
      },
    },
  },
};

function convertRawOpToSpecOp(raw: RawGeminiEditOp): SpecOperation | null {
  const weightsObj =
    raw.weightsEntries && raw.weightsEntries.length > 0
      ? Object.fromEntries(raw.weightsEntries.map((w) => [w.deptCode, w.share]))
      : undefined;

  switch (raw.type) {
    case 'UPDATE_DEPARTMENT':
      if (!raw.code) return null;
      return {
        type: 'UPDATE_DEPARTMENT',
        code: raw.code,
        patch: {
          ...(raw.name !== undefined ? { name: raw.name } : {}),
          ...(raw.colorHex !== undefined ? { colorHex: raw.colorHex } : {}),
          ...(raw.headcount !== undefined ? { headcount: raw.headcount } : {}),
          ...(raw.rentWeight !== undefined ? { rentWeight: raw.rentWeight } : {}),
        },
      };
    case 'REMOVE_DEPARTMENT':
      if (!raw.code) return null;
      return {
        type: 'REMOVE_DEPARTMENT',
        code: raw.code,
        reallocateToCode: raw.reallocateToCode,
      };
    case 'UPDATE_COST_LINE':
      if (!raw.code && !raw.lineCode) return null;
      return {
        type: 'UPDATE_COST_LINE',
        code: raw.code ?? raw.lineCode!,
        patch: {
          ...(raw.name !== undefined ? { name: raw.name } : {}),
          ...(raw.catCode !== undefined ? { catCode: raw.catCode } : {}),
          ...(raw.behavior !== undefined ? { behavior: raw.behavior } : {}),
          ...(raw.calcMode !== undefined ? { calcMode: raw.calcMode } : {}),
          ...(raw.amount !== undefined ? { amount: raw.amount } : {}),
          ...(raw.allocMode !== undefined ? { allocMode: raw.allocMode } : {}),
          ...(weightsObj !== undefined ? { weights: weightsObj } : {}),
          ...(raw.hasOwnSlider !== undefined ? { hasOwnSlider: raw.hasOwnSlider } : {}),
        },
      };
    case 'REMOVE_COST_LINE':
      if (!raw.code && !raw.lineCode) return null;
      return { type: 'REMOVE_COST_LINE', code: raw.code ?? raw.lineCode! };
    case 'SET_ALLOCATION_WEIGHTS':
      if (!raw.lineCode && !raw.code) return null;
      return {
        type: 'SET_ALLOCATION_WEIGHTS',
        lineCode: raw.lineCode ?? raw.code!,
        allocMode: raw.allocMode ?? 'DIRECT',
        weights: weightsObj,
      };
    case 'SET_ASSUMPTION':
      if (!raw.assumptionKey || raw.assumptionValue === undefined) return null;
      return {
        type: 'SET_ASSUMPTION',
        key: raw.assumptionKey as never,
        value: Number(raw.assumptionValue),
      };
    case 'UPDATE_METADATA':
      return {
        type: 'UPDATE_METADATA',
        patch: {
          ...(raw.companyName !== undefined ? { companyName: raw.companyName } : {}),
          ...(raw.budgetTitle !== undefined ? { budgetTitle: raw.budgetTitle } : {}),
          ...(raw.currency !== undefined ? { currency: raw.currency } : {}),
        },
      };
    default:
      return null;
  }
}

function buildEditSystemPrompt(): string {
  return [
    'Jesteś ekspertem FP&A wspierającym kontrolera finansowego w aplikacji FinPulse.',
    'Na podstawie polecenia użytkownika po polsku oraz struktury bieżącego modelu finansowego zwróć wyłącznie JSON zgodny ze schematem.',
    'Zasady KRYTYCZNE:',
    '1. Nowe kategorie wpisuj do tablicy addCategories, nowe działy do addDepartments, nowe pozycje kosztów do addCostLines, a pozostałe zmiany (edycje/usuwanie/alokacje) do otherOperations.',
    '2. Używaj istniejących kodów działów i kategorii (np. PROD, LOG, MKT, SPRZ, ADM, FIN; kategorie MAT, PRZ, LOG, MKS, PER, ADM, AMO, FIN).',
    '3. ZAWSZE wpisuj dokładne liczby z polecenia do pól: headcount (liczba osób/etatów), rentWeight (waga najmu), amount (kwota kosztu).',
    '4. Dla % przychodów (np. "1,8% przychodów"): calcMode="PCT_OF_REVENUE", amount=0.018. Dla kwoty rocznej (np. "24 000 zł rocznie"): calcMode="ANNUAL_SPREAD", amount=24000. Dla miesięcznej ("4 500 zł miesięcznie"): calcMode="MONTHLY_FIXED", amount=4500.',
    '5. Jeśli polecenie jest niejasne i brakuje kwoty, zostaw tablice operacji puste i zadaj krótkie pytania w questions.',
    'Przykład dla "Dodaj dział IT (2 osoby, 10 pkt najmu) i koszt Licencje 4 500 zł miesięcznie w 100% na IT":',
    '{"explanation":"Dodano dział IT (2 etaty, najem 10) oraz koszt Licencje (4500 PLN/mies. na IT).","questions":[],"addCategories":[],"addDepartments":[{"code":"IT","name":"IT","headcount":2,"rentWeight":10}],"addCostLines":[{"name":"Licencje","catCode":"ADM","behavior":"FIXED","calcMode":"MONTHLY_FIXED","amount":4500,"allocMode":"DIRECT","targetDeptCode":"IT","hasOwnSlider":true}],"otherOperations":[]}',
  ].join('\n');
}

export async function handleAiRequest(
  request: Request,
  env: AiEnv,
  fetchImpl: typeof fetch = fetch,
  now = new Date(),
): Promise<Response> {
  if (request.method !== 'POST') {
    return jsonResponse({ error: 'Metoda niedozwolona (wymagany POST).', code: 'BAD_REQUEST' }, 405);
  }

  const rawText = await request.text();
  if (rawText.length > MAX_BODY_BYTES) {
    return jsonResponse(
      { error: 'Żądanie przekracza dozwolony limit rozmiaru.', code: 'BAD_REQUEST' },
      413,
    );
  }

  let body: AiEditRequest;
  try {
    body = JSON.parse(rawText) as AiEditRequest;
  } catch {
    return jsonResponse({ error: 'Nieprawidłowy JSON żądania.', code: 'BAD_REQUEST' }, 400);
  }

  if (!body || body.mode !== 'edit' || !body.prompt) {
    return jsonResponse({ error: 'Wymagane pola: mode="edit" oraz prompt.', code: 'BAD_REQUEST' }, 400);
  }

  const email = request.headers.get('Cf-Access-Authenticated-User-Email');
  const byokKey = request.headers.get('X-User-Gemini-Key')?.trim() || '';
  const usedByok = byokKey.length > 0;
  const month = currentMonthKey(now);

  if (!usedByok) {
    if (!env.GEMINI_API_KEY || !env.GEMINI_API_KEY.trim()) {
      return jsonResponse(
        {
          error: 'Klucz GEMINI_API_KEY nie jest skonfigurowany w Cloudflare. Użyj własnego klucza API lub skonfiguruj serwer.',
          code: 'NOT_CONFIGURED',
          quota: await buildQuotaStatus(env, email, now),
        },
        503,
      );
    }
    if (!env.AI_QUOTA) {
      return jsonResponse(
        {
          error: 'Magazyn liczników AI_QUOTA (Cloudflare KV) nie jest podpięty — wywołania z kluczem właściciela są zablokowane ze względów bezpieczeństwa.',
          code: 'NOT_CONFIGURED',
          quota: await buildQuotaStatus(env, email, now),
        },
        503,
      );
    }

    const used = await readEditQuotaCount(env.AI_QUOTA, month);
    if (used >= AI_EDIT_MONTHLY_LIMIT) {
      const quota = await buildQuotaStatus(env, email, now);
      return jsonResponse(
        {
          error: `Wykorzystano miesięczny limit poleceń edycji AI (${used}/${AI_EDIT_MONTHLY_LIMIT}). Możesz edytować model formularzami bez limitu albo wkleić własny klucz Google AI Studio (BYOK).`,
          code: 'QUOTA_EXCEEDED',
          quota,
        },
        429,
      );
    }
  }

  const apiKey = usedByok ? byokKey : env.GEMINI_API_KEY!.trim();
  const model = (env.GEMINI_MODEL && env.GEMINI_MODEL.trim()) || DEFAULT_GEMINI_MODEL;
  const geminiUrl = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent`;

  let upstreamRes: Response;
  try {
    upstreamRes = await fetchImpl(geminiUrl, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'x-goog-api-key': apiKey,
      },
      body: JSON.stringify({
        systemInstruction: { parts: [{ text: buildEditSystemPrompt() }] },
        contents: [
          {
            role: 'user',
            parts: [{ text: JSON.stringify({ prompt: body.prompt, structure: body.structure }) }],
          },
        ],
        generationConfig: {
          temperature: 0.1,
          responseMimeType: 'application/json',
          responseSchema: EDIT_RESPONSE_SCHEMA,
        },
      }),
    });
  } catch (err) {
    return jsonResponse(
      {
        error: `Błąd połączenia z Gemini API: ${err instanceof Error ? err.message : String(err)}`,
        code: 'UPSTREAM_ERROR',
      },
      502,
    );
  }

  if (!upstreamRes.ok) {
    const errTxt = await upstreamRes.text().catch(() => '');
    return jsonResponse(
      {
        error: `Gemini API zwróciło błąd HTTP ${upstreamRes.status}${errTxt ? `: ${errTxt.slice(0, 280)}` : ''}`,
        code: 'UPSTREAM_ERROR',
      },
      upstreamRes.status >= 500 ? 502 : upstreamRes.status,
    );
  }

  let parsedResult: AiEditResponse;
  try {
    const data = (await upstreamRes.json()) as {
      candidates?: Array<{ content?: { parts?: Array<{ text?: string }> } }>;
    };
    const jsonText = data.candidates?.[0]?.content?.parts?.[0]?.text;
    if (!jsonText) throw new Error('Pusta odpowiedź tekstowa z Gemini.');
    const rawObj = JSON.parse(jsonText) as Record<string, unknown>;

    const operations: SpecOperation[] = [];

    const rawCats = Array.isArray(rawObj.addCategories)
      ? (rawObj.addCategories as Array<{ code?: string; name?: string }>)
      : [];
    for (const c of rawCats) {
      if (c.name || c.code) {
        operations.push({
          type: 'ADD_CATEGORY',
          code: c.code ?? c.name ?? 'CAT',
          name: c.name ?? c.code ?? 'Nowa kategoria',
        });
      }
    }

    const rawDepts = Array.isArray(rawObj.addDepartments)
      ? (rawObj.addDepartments as Array<{
          code?: string;
          name?: string;
          headcount?: number;
          rentWeight?: number;
          colorHex?: string;
        }>)
      : [];
    for (const d of rawDepts) {
      if (d.name || d.code) {
        operations.push({
          type: 'ADD_DEPARTMENT',
          code: d.code ?? d.name ?? 'DEPT',
          name: d.name ?? d.code ?? 'Nowy dział',
          headcount: Number(d.headcount ?? 0) || 0,
          rentWeight: Number(d.rentWeight ?? 0) || 0,
          colorHex: d.colorHex,
        });
      }
    }

    const rawCosts = Array.isArray(rawObj.addCostLines)
      ? (rawObj.addCostLines as Array<{
          name?: string;
          catCode?: string;
          behavior?: 'FIXED' | 'VARIABLE';
          calcMode?: 'MONTHLY_FIXED' | 'ANNUAL_SPREAD' | 'PCT_OF_REVENUE';
          amount?: number;
          allocMode?: 'DIRECT' | 'HEADCOUNT' | 'RENT';
          targetDeptCode?: string;
          hasOwnSlider?: boolean;
        }>)
      : [];
    for (const cl of rawCosts) {
      if (cl.name) {
        operations.push({
          type: 'ADD_COST_LINE',
          name: cl.name,
          catCode: cl.catCode ?? 'ADM',
          behavior: cl.behavior === 'VARIABLE' ? 'VARIABLE' : 'FIXED',
          calcMode: cl.calcMode ?? 'MONTHLY_FIXED',
          amount: Number(cl.amount ?? 0) || 0,
          allocMode: cl.allocMode ?? 'DIRECT',
          targetDeptCode: cl.targetDeptCode?.trim() || undefined,
          hasOwnSlider: cl.hasOwnSlider ?? true,
        });
      }
    }

    const rawOther = Array.isArray(rawObj.otherOperations)
      ? (rawObj.otherOperations as RawGeminiEditOp[])
      : [];
    operations.push(
      ...rawOther
        .map(convertRawOpToSpecOp)
        .filter((x): x is SpecOperation => x !== null),
    );

    parsedResult = {
      operations,
      explanation: String(rawObj.explanation ?? ''),
      questions: Array.isArray(rawObj.questions)
        ? rawObj.questions.map((q) => String(q))
        : [],
    };
  } catch (err) {
    return jsonResponse(
      {
        error: `Nie udało się zinterpretować odpowiedzi Gemini: ${err instanceof Error ? err.message : String(err)}`,
        code: 'UPSTREAM_ERROR',
      },
      502,
    );
  }

  if (!usedByok && env.AI_QUOTA) {
    const prev = await readEditQuotaCount(env.AI_QUOTA, month);
    await env.AI_QUOTA.put(quotaKvKey(month), String(prev + 1), {
      expirationTtl: 45 * 24 * 60 * 60,
    });
  }

  const quota = await buildQuotaStatus(env, email, now);
  return jsonResponse({
    result: parsedResult,
    quota,
    usedByok,
    model,
  });
}

export async function onRequestPost(context: {
  request: Request;
  env: AiEnv;
}): Promise<Response> {
  return handleAiRequest(context.request, context.env);
}
