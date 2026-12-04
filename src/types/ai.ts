import type { SpecOperation } from '@/builder/specOps';
import type { AllocRuleMode, CustomCostCalcMode } from '@/builder/modelSpec';

export const AI_EDIT_MONTHLY_LIMIT = 250 as const;

export interface AiQuotaStatus {
  month: string;
  editsUsed: number;
  editsLimit: number;
  editsRemaining: number;
  serverConfigured: boolean;
  kvConfigured: boolean;
  authenticatedUser: string | null;
}

export interface AiEditStructureSummary {
  modelKind: 'BETA' | 'REPORTING';
  companyName: string;
  currency: string;
  departments: Array<{ code: string; name: string; headcount: number; rentWeight: number }>;
  products: Array<{
    code: string;
    name: string;
    annualVolume: number;
    netPrice: number;
    unit: string;
  }>;
  categories: Array<{ code: string; name: string; shortName: string }>;
  costLines: Array<{
    code: string;
    name: string;
    catCode: string;
    behavior: 'FIXED' | 'VARIABLE';
    editable: boolean;
  }>;
  assumptions?: Record<string, number>;
  rawPricesQ?: [number, number, number, number];
  periodCount: number;
}

export interface AiEditRequest {
  mode: 'edit';
  prompt: string;
  structure: AiEditStructureSummary;
}

export interface AiEditResponse {
  operations: SpecOperation[];
  explanation: string;
  questions: string[];
}

export interface AiApiSuccess<T> {
  result: T;
  quota: AiQuotaStatus;
  usedByok: boolean;
  model: string;
}

export interface AiApiErrorBody {
  error: string;
  code?: 'QUOTA_EXCEEDED' | 'NOT_CONFIGURED' | 'BAD_REQUEST' | 'UPSTREAM_ERROR';
  quota?: AiQuotaStatus;
}

export interface RawGeminiEditOp {
  type: SpecOperation['type'];
  code?: string;
  name?: string;
  colorHex?: string;
  headcount?: number;
  rentWeight?: number;
  catCode?: string;
  behavior?: 'FIXED' | 'VARIABLE';
  calcMode?: CustomCostCalcMode;
  amount?: number;
  allocMode?: AllocRuleMode;
  targetDeptCode?: string;
  hasOwnSlider?: boolean;
  lineCode?: string;
  reallocateToCode?: string;
  weightsEntries?: Array<{ deptCode: string; share: number }>;
  assumptionKey?: string;
  assumptionValue?: number;
  companyName?: string;
  budgetTitle?: string;
  currency?: string;
}
