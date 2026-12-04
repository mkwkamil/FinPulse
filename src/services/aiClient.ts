import type { AnyModelSpec } from '@/builder/modelSpec';
import { BETA_STANDARD_LINE_CODES } from '@/builder/modelSpec';
import type {
  AiApiErrorBody,
  AiApiSuccess,
  AiEditResponse,
  AiEditStructureSummary,
  AiQuotaStatus,
} from '@/types/ai';

const BYOK_STORAGE_KEY = 'finpulse:byok_gemini_key';

export function getStoredByokKey(): string {
  try {
    return sessionStorage.getItem(BYOK_STORAGE_KEY) ?? '';
  } catch {
    return '';
  }
}

export function setStoredByokKey(key: string): void {
  try {
    const trimmed = key.trim();
    if (trimmed) {
      sessionStorage.setItem(BYOK_STORAGE_KEY, trimmed);
    } else {
      sessionStorage.removeItem(BYOK_STORAGE_KEY);
    }
  } catch {
    // Brak sessionStorage (np. tryb testowy Node)
  }
}

export function summarizeSpecForAi(spec: AnyModelSpec): AiEditStructureSummary {
  const stdSet = new Set<string>(BETA_STANDARD_LINE_CODES);
  const costLines =
    spec.kind === 'BETA'
      ? [
          ...BETA_STANDARD_LINE_CODES.map((c) => ({
            code: c,
            name: c,
            catCode: 'STD',
            behavior: (
              c === 'COST_RAW' ||
              c === 'COST_PROC' ||
              c === 'COST_SUB' ||
              c === 'COST_LOG' ||
              c === 'COST_MKT'
                ? 'VARIABLE'
                : 'FIXED'
            ) as 'FIXED' | 'VARIABLE',
            editable: !stdSet.has(c) || false,
          })),
          ...spec.customCostLines.map((cl) => ({
            code: cl.code,
            name: cl.name,
            catCode: cl.catCode,
            behavior: cl.behavior,
            editable: true,
          })),
        ]
      : spec.costLines.map((cl) => ({
          code: cl.code,
          name: cl.name,
          catCode: cl.catCode,
          behavior: cl.behavior,
          editable: true,
        }));

  const products =
    spec.kind === 'BETA'
      ? spec.products.map((p) => ({
          code: p.code,
          name: p.name,
          annualVolume: p.annualVolume,
          netPrice: p.netPrice,
          unit: p.unit,
        }))
      : spec.revenueLines.map((rl) => ({
          code: rl.code,
          name: rl.name,
          annualVolume: rl.monthlyAmounts.reduce((a, b) => a + b, 0),
          netPrice: 1,
          unit: spec.metadata.currency,
        }));

  const assumptions: Record<string, number> =
    spec.kind === 'BETA'
      ? {
          citRate: spec.assumptions.citRate,
          ovLimit: spec.assumptions.ovLimit,
          ovMargin: spec.assumptions.ovMargin,
          minCash: spec.assumptions.minCash,
          dsoB2b: spec.assumptions.dsoB2b,
          dsoOnline: spec.assumptions.dsoOnline,
          dpoRaw: spec.assumptions.dpoRaw,
          avgWage: spec.assumptions.avgWage,
          zusRate: spec.assumptions.zusRate,
          rentMonthly: spec.assumptions.rentMonthly,
          salesFixedMonthly: spec.assumptions.salesFixedMonthly,
          otherFixedMonthly: spec.assumptions.otherFixedMonthly,
          mktPerfRate: spec.assumptions.mktPerfRate,
          subcontractRate: spec.assumptions.subcontractRate,
          procCost: spec.assumptions.procCost,
          onlineShare: spec.assumptions.onlineShare,
          exportShare: spec.assumptions.exportShare,
          q4Share: spec.assumptions.q4Share,
          capexAmount: spec.assumptions.capexAmount,
          capexMonth: spec.assumptions.capexMonth,
          loanAmount: spec.assumptions.loanAmount,
          loanMargin: spec.assumptions.loanMargin,
          wibor3m: spec.assumptions.wibor3m,
          wibor1m: spec.assumptions.wibor1m,
        }
      : {
          citRate: spec.nonOperating.citRate,
          ovLimit: spec.nonOperating.ovLimit,
          minCash: spec.nonOperating.minCash,
        };

  return {
    modelKind: spec.kind,
    companyName: spec.metadata.companyName,
    currency: spec.metadata.currency,
    departments: spec.departments.map((d) => ({
      code: d.code,
      name: d.name,
      headcount: d.headcount,
      rentWeight: d.rentWeight,
    })),
    products,
    categories: spec.categories.map((c) => ({
      code: c.code,
      name: c.name,
      shortName: c.shortName,
    })),
    costLines,
    assumptions,
    ...(spec.kind === 'BETA' ? { rawPricesQ: [...spec.assumptions.rawPricesQ] as [number, number, number, number] } : {}),
    periodCount: spec.metadata.periodHeaders.length,
  };
}

export class AiClientError extends Error {
  readonly code?: AiApiErrorBody['code'];
  readonly quota?: AiQuotaStatus;
  readonly status: number;

  constructor(
    message: string,
    status: number,
    code?: AiApiErrorBody['code'],
    quota?: AiQuotaStatus,
  ) {
    super(message);
    this.status = status;
    this.code = code;
    this.quota = quota;
  }
}

export async function fetchAiQuota(): Promise<AiQuotaStatus | null> {
  try {
    const res = await fetch('/api/ai-quota', {
      method: 'GET',
      credentials: 'same-origin',
      headers: { Accept: 'application/json' },
    });
    const contentType = res.headers.get('Content-Type') ?? '';
    if (!res.ok || !contentType.includes('application/json')) {
      return null;
    }
    return (await res.json()) as AiQuotaStatus;
  } catch {
    return null;
  }
}

export async function requestAiEdit(
  prompt: string,
  spec: AnyModelSpec,
  byokKey?: string,
): Promise<AiApiSuccess<AiEditResponse>> {
  const headers: Record<string, string> = {
    'Content-Type': 'application/json',
    Accept: 'application/json',
  };
  const key = (byokKey ?? getStoredByokKey()).trim();
  if (key) {
    headers['X-User-Gemini-Key'] = key;
  }

  const res = await fetch('/api/ai', {
    method: 'POST',
    credentials: 'same-origin',
    headers,
    body: JSON.stringify({
      mode: 'edit',
      prompt,
      structure: summarizeSpecForAi(spec),
    }),
  });

  const contentType = res.headers.get('Content-Type') ?? '';
  if (!contentType.includes('application/json')) {
    if (res.status === 404) {
      throw new AiClientError(
        'Endpoint /api/ai jest niedostępny w bieżącym środowisku (uruchom przez Cloudflare Pages lub użyj zakładek formularzowych bez AI).',
        404,
        'NOT_CONFIGURED',
      );
    }
    throw new AiClientError(
      `Serwer nie zwrócił odpowiedzi JSON (HTTP ${res.status} — sprawdź sesję Cloudflare Access).`,
      res.status,
      'UPSTREAM_ERROR',
    );
  }

  const data = (await res.json()) as AiApiSuccess<AiEditResponse> | AiApiErrorBody;
  if (!res.ok) {
    const errBody = data as AiApiErrorBody;
    throw new AiClientError(
      errBody.error || `Błąd serwera AI (HTTP ${res.status})`,
      res.status,
      errBody.code,
      errBody.quota,
    );
  }

  return data as AiApiSuccess<AiEditResponse>;
}
