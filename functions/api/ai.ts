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

const ALLOWED_ASSUMPTION_KEYS = [
  'citRate',
  'ovLimit',
  'ovMargin',
  'minCash',
  'dsoB2b',
  'dsoOnline',
  'dpoRaw',
  'avgWage',
  'zusRate',
  'rentMonthly',
  'salesFixedMonthly',
  'otherFixedMonthly',
  'mktPerfRate',
  'subcontractRate',
  'procCost',
  'onlineShare',
  'exportShare',
  'q4Share',
  'capexAmount',
  'capexMonth',
  'loanAmount',
  'loanMargin',
  'wibor3m',
  'wibor1m',
] as const;

const EDIT_RESPONSE_SCHEMA = {
  type: 'OBJECT',
  required: [
    'explanation',
    'questions',
    'addCategories',
    'addDepartments',
    'updateDepartments',
    'addProducts',
    'updateProducts',
    'addCostLines',
    'setAssumptions',
    'setRawPricesQ',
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
    updateDepartments: {
      type: 'ARRAY',
      description: 'Modyfikacje istniejących działów (etaty, najem, nazwa) — pusta tablica jeśli brak.',
      items: {
        type: 'OBJECT',
        required: ['code'],
        properties: {
          code: { type: 'STRING', description: 'Istniejący kod działu, np. SPRZ, MKT, PROD, ADM, LOG, FIN' },
          name: { type: 'STRING', description: 'Nowa nazwa (tylko jeśli zmieniana)' },
          headcount: { type: 'NUMBER', description: 'Nowa liczba etatów (tylko jeśli zmieniana)' },
          rentWeight: { type: 'NUMBER', description: 'Nowa waga najmu (tylko jeśli zmieniana)' },
        },
      },
    },
    addProducts: {
      type: 'ARRAY',
      description: 'Nowe produkty do dodania do sprzedaży (pusta tablica jeśli brak).',
      items: {
        type: 'OBJECT',
        required: ['name', 'annualVolume', 'netPrice', 'unit'],
        properties: {
          code: { type: 'STRING', description: 'Opcjonalny kod produktu, np. PROD_D' },
          name: { type: 'STRING', description: 'Nazwa produktu, np. Produkt D' },
          annualVolume: { type: 'NUMBER', description: 'Roczny wolumen sprzedaży (np. 20000)' },
          netPrice: { type: 'NUMBER', description: 'Cena sprzedaży netto za jednostkę (np. 80)' },
          unit: { type: 'STRING', description: 'Jednostka miary, domyślnie kg' },
        },
      },
    },
    updateProducts: {
      type: 'ARRAY',
      description: 'Modyfikacje istniejących produktów (cena netto, roczny wolumen, nazwa) — pusta tablica jeśli brak.',
      items: {
        type: 'OBJECT',
        required: ['code'],
        properties: {
          code: { type: 'STRING', description: 'Istniejący kod produktu ze struktury, np. PROD_X, PROD_Y, PROD_Z' },
          name: { type: 'STRING', description: 'Nowa nazwa produktu (tylko jeśli zmieniana)' },
          annualVolume: { type: 'NUMBER', description: 'Nowy roczny wolumen sprzedaży (tylko jeśli zmieniany)' },
          netPrice: { type: 'NUMBER', description: 'Nowa cena netto (tylko jeśli zmieniana)' },
          unit: { type: 'STRING', description: 'Nowa jednostka (tylko jeśli zmieniana)' },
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
          startMonth: { type: 'NUMBER', description: 'Opcjonalny miesiąc startu (1-12) dla kosztu jednorazowego lub okresowego. Dla kosztu całorocznego pomiń lub ustaw 1.' },
          endMonth: { type: 'NUMBER', description: 'Opcjonalny miesiąc końca (1-12). Dla kosztu jednorazowego w marcu: startMonth=3, endMonth=3. Dla IV-IX: startMonth=4, endMonth=9.' },
        },
      },
    },
    setAssumptions: {
      type: 'ARRAY',
      description: 'Zmiany globalnych założeń finansowych i operacyjnych (CIT, overdraft, minimalna gotówka, DSO/DPO, płace, czynsz, CAPEX, miesiąc CAPEX, marże kredytu) — pusta tablica jeśli brak.',
      items: {
        type: 'OBJECT',
        required: ['key', 'value'],
        properties: {
          key: {
            type: 'STRING',
            enum: [...ALLOWED_ASSUMPTION_KEYS],
          },
          value: {
            type: 'NUMBER',
            description: 'Wartość liczbowa (dla stawek % zawsze jako ułamek, np. 9% = 0.09; dla kwot w PLN np. 4000000; dla dni np. 45; dla miesiąca 1-12).',
          },
        },
      },
    },
    setRawPricesQ: {
      type: 'ARRAY',
      description: 'Zmiany kwartalnych cen surowca S (PLN/kg) w Q1-Q4 — pusta tablica jeśli brak.',
      items: {
        type: 'OBJECT',
        required: ['quarter', 'price'],
        properties: {
          quarter: { type: 'NUMBER', description: 'Numer kwartału: 1, 2, 3 lub 4' },
          price: { type: 'NUMBER', description: 'Cena surowca S w PLN/kg, np. 48' },
        },
      },
    },
    otherOperations: {
      type: 'ARRAY',
      description: 'Pozostałe operacje (usuwanie działu/produktu/kosztu, zmiana alokacji, zmiana nazwy spółki/tytułu/waluty) — pusta tablica jeśli brak.',
      items: {
        type: 'OBJECT',
        required: ['type'],
        properties: {
          type: {
            type: 'STRING',
            enum: [
              'REMOVE_DEPARTMENT',
              'REMOVE_PRODUCT',
              'UPDATE_COST_LINE',
              'REMOVE_COST_LINE',
              'SET_ALLOCATION_WEIGHTS',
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
    case 'REMOVE_PRODUCT':
      if (!raw.code) return null;
      return { type: 'REMOVE_PRODUCT', code: raw.code };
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
    '1. Używaj właściwych tablic: addCategories (nowe kategorie), addDepartments (nowe działy), updateDepartments (zmiana etatów/najmu istniejącego działu), addProducts (nowe produkty), updateProducts (zmiana ceny/wolumenu istniejącego produktu), addCostLines (nowe koszty — także jednorazowe i okresowe przez startMonth/endMonth), setAssumptions (zmiana założeń finansowych), setRawPricesQ (kwartalne ceny surowca S w Q1-Q4), otherOperations (usuwanie, zmiana alokacji, zmiana nazwy spółki/tytułu/waluty).',
    '2. Używaj wyłącznie kodów ze struktury modelu: działy (np. PROD, LOG, MKT, SPRZ, ADM, FIN), produkty (np. PROD_X, PROD_Y, PROD_Z), kategorie (MAT, PRZ, LOG, MKS, PER, ADM, AMO, FIN lub nowo dodana kategoria).',
    '3. ZAWSZE wpisuj dokładne liczby do pól numerycznych. Jeśli użytkownik poda zmianę względną (np. "podnieś średnią pensję o 10%", "obniż czynsz o 15%", "wydłuż DPO o 15 dni"), odczytaj bieżącą wartość ze structure.assumptions (lub structure.products / structure.rawPricesQ), wylicz dokładną nową wartość i wpisz ją do wyniku.',
    '4. Koszty jednorazowe i harmonogramy (addCostLines):',
    '   - Koszt całoroczny: calcMode="MONTHLY_FIXED" (kwota/mies.), "ANNUAL_SPREAD" (kwota/rok /12) lub "PCT_OF_REVENUE" (ułamek przychodów, np. 0.018).',
    '   - Koszt jednorazowy w konkretnym miesiącu (np. "Targi 45 000 zł w marcu"): calcMode="MONTHLY_FIXED", amount=45000, startMonth=3, endMonth=3.',
    '   - Koszt w wybranym zakresie miesięcy (np. "Wdrożenie ERP 12 000 zł/mies. od kwietnia do września"): calcMode="MONTHLY_FIXED", amount=12000, startMonth=4, endMonth=9.',
    '5. Słownik kluczy setAssumptions: citRate (ułamek, 9% = 0.09), ovLimit (PLN), ovMargin (marża overdraftu, ułamek), minCash (PLN), dsoB2b (dni), dsoOnline (dni), dpoRaw (dni), avgWage (PLN/mies./etat), zusRate (ułamek), rentMonthly (PLN/mies.), salesFixedMonthly (PLN/mies.), otherFixedMonthly (PLN/mies.), mktPerfRate (ułamek), subcontractRate (ułamek), procCost (PLN/kg), onlineShare (ułamek), exportShare (ułamek), q4Share (ułamek), capexAmount (PLN), capexMonth (numer miesiąca 1-12), loanAmount (PLN), loanMargin (marża kredytu, ułamek), wibor3m/wibor1m (ułamek).',
    '6. Jeśli polecenie jest niejasne lub brakuje kluczowej liczby, zostaw tablice operacji puste i zadaj krótkie pytania po polsku w questions.',
    'Przykład dla "Dodaj dział IT (2 osoby, 10 pkt najmu) i koszt Licencje 4 500 zł miesięcznie w 100% na IT":',
    '{"explanation":"Dodano dział IT (2 etaty, najem 10) oraz koszt Licencje (4500 PLN/mies. na IT).","questions":[],"addCategories":[],"addDepartments":[{"code":"IT","name":"IT","headcount":2,"rentWeight":10}],"updateDepartments":[],"addProducts":[],"updateProducts":[],"addCostLines":[{"name":"Licencje","catCode":"ADM","behavior":"FIXED","calcMode":"MONTHLY_FIXED","amount":4500,"allocMode":"DIRECT","targetDeptCode":"IT","hasOwnSlider":true}],"setAssumptions":[],"setRawPricesQ":[],"otherOperations":[]}',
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

    const rawUpdDepts = Array.isArray(rawObj.updateDepartments)
      ? (rawObj.updateDepartments as Array<{
          code?: string;
          name?: string;
          headcount?: number;
          rentWeight?: number;
        }>)
      : [];
    for (const ud of rawUpdDepts) {
      if (ud.code) {
        operations.push({
          type: 'UPDATE_DEPARTMENT',
          code: ud.code,
          patch: {
            ...(ud.name !== undefined ? { name: ud.name } : {}),
            ...(ud.headcount !== undefined ? { headcount: Number(ud.headcount) } : {}),
            ...(ud.rentWeight !== undefined ? { rentWeight: Number(ud.rentWeight) } : {}),
          },
        });
      }
    }

    const rawProds = Array.isArray(rawObj.addProducts)
      ? (rawObj.addProducts as Array<{
          code?: string;
          name?: string;
          annualVolume?: number;
          netPrice?: number;
          unit?: string;
        }>)
      : [];
    for (const p of rawProds) {
      if (p.name) {
        operations.push({
          type: 'ADD_PRODUCT',
          code: p.code,
          name: p.name,
          annualVolume: Number(p.annualVolume ?? 0) || 0,
          netPrice: Number(p.netPrice ?? 0) || 0,
          unit: p.unit?.trim() || 'kg',
        });
      }
    }

    const rawUpdProds = Array.isArray(rawObj.updateProducts)
      ? (rawObj.updateProducts as Array<{
          code?: string;
          name?: string;
          annualVolume?: number;
          netPrice?: number;
          unit?: string;
        }>)
      : [];
    for (const up of rawUpdProds) {
      if (up.code) {
        operations.push({
          type: 'UPDATE_PRODUCT',
          code: up.code,
          patch: {
            ...(up.name !== undefined ? { name: up.name } : {}),
            ...(up.annualVolume !== undefined ? { annualVolume: Number(up.annualVolume) } : {}),
            ...(up.netPrice !== undefined ? { netPrice: Number(up.netPrice) } : {}),
            ...(up.unit !== undefined ? { unit: up.unit } : {}),
          },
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
          startMonth?: number;
          endMonth?: number;
        }>)
      : [];
    for (const cl of rawCosts) {
      if (cl.name) {
        const amount = Number(cl.amount ?? 0) || 0;
        const hasStart = cl.startMonth !== undefined && Number.isFinite(Number(cl.startMonth));
        const hasEnd = cl.endMonth !== undefined && Number.isFinite(Number(cl.endMonth));
        const sMonth = hasStart ? Math.max(1, Math.min(12, Math.round(Number(cl.startMonth)))) : 1;
        const eMonth = hasEnd
          ? Math.max(sMonth, Math.min(12, Math.round(Number(cl.endMonth))))
          : hasStart
            ? sMonth
            : 12;
        const isPartialSchedule =
          (hasStart || hasEnd) &&
          !(sMonth === 1 && eMonth === 12) &&
          cl.calcMode !== 'PCT_OF_REVENUE';

        if (isPartialSchedule) {
          const activeMonths = eMonth - sMonth + 1;
          const perMonth =
            cl.calcMode === 'ANNUAL_SPREAD' ? amount / Math.max(1, activeMonths) : amount;
          const monthlyAmounts = Array.from({ length: 12 }, (_, idx) => {
            const m = idx + 1;
            return m >= sMonth && m <= eMonth ? perMonth : 0;
          });
          operations.push({
            type: 'ADD_COST_LINE',
            name: cl.name,
            catCode: cl.catCode ?? 'ADM',
            behavior: cl.behavior === 'VARIABLE' ? 'VARIABLE' : 'FIXED',
            calcMode: 'MONTHLY_SERIES',
            amount: perMonth,
            monthlyAmounts,
            allocMode: cl.allocMode ?? 'DIRECT',
            targetDeptCode: cl.targetDeptCode?.trim() || undefined,
            hasOwnSlider: cl.hasOwnSlider ?? true,
          });
        } else {
          operations.push({
            type: 'ADD_COST_LINE',
            name: cl.name,
            catCode: cl.catCode ?? 'ADM',
            behavior: cl.behavior === 'VARIABLE' ? 'VARIABLE' : 'FIXED',
            calcMode: cl.calcMode ?? 'MONTHLY_FIXED',
            amount,
            allocMode: cl.allocMode ?? 'DIRECT',
            targetDeptCode: cl.targetDeptCode?.trim() || undefined,
            hasOwnSlider: cl.hasOwnSlider ?? true,
          });
        }
      }
    }

    const rawAssumptions = Array.isArray(rawObj.setAssumptions)
      ? (rawObj.setAssumptions as Array<{ key?: string; value?: number }>)
      : [];
    for (const a of rawAssumptions) {
      if (a.key && a.value !== undefined && Number.isFinite(Number(a.value))) {
        operations.push({
          type: 'SET_ASSUMPTION',
          key: a.key as never,
          value: Number(a.value),
        });
      }
    }

    const rawPricesArr = Array.isArray(rawObj.setRawPricesQ)
      ? (rawObj.setRawPricesQ as Array<{ quarter?: number; price?: number }>)
      : [];
    if (rawPricesArr.length > 0) {
      const qPatch: { q1?: number; q2?: number; q3?: number; q4?: number } = {};
      for (const item of rawPricesArr) {
        const q = Math.round(Number(item.quarter));
        const price = Number(item.price);
        if (!Number.isFinite(price)) continue;
        if (q === 1) qPatch.q1 = price;
        else if (q === 2) qPatch.q2 = price;
        else if (q === 3) qPatch.q3 = price;
        else if (q === 4) qPatch.q4 = price;
      }
      if (
        qPatch.q1 !== undefined ||
        qPatch.q2 !== undefined ||
        qPatch.q3 !== undefined ||
        qPatch.q4 !== undefined
      ) {
        operations.push({ type: 'SET_RAW_PRICES_Q', ...qPatch });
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
