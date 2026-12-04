import type { SpecOperation } from '@/builder/specOps';
import type { AllocRuleMode, CustomCostCalcMode } from '@/builder/modelSpec';

export const AI_LIMITS = {
  import: 5,
  edit: 50,
} as const;

export type AiMode = keyof typeof AI_LIMITS;

export interface AiQuotaStatus {
  month: string;
  importsUsed: number;
  importsLimit: number;
  importsRemaining: number;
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
  categories: Array<{ code: string; name: string; shortName: string }>;
  costLines: Array<{
    code: string;
    name: string;
    catCode: string;
    behavior: 'FIXED' | 'VARIABLE';
    editable: boolean;
  }>;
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

export type SignPattern = 'POSITIVE' | 'NEGATIVE' | 'MIXED' | 'ZERO';

export type MagnitudeBucket =
  | 'ZERO'
  | 'LT_1K'
  | '1K_10K'
  | '10K_100K'
  | '100K_1M'
  | 'GT_1M';

export interface ProfiledRowSummary {
  rowNumber: number; // 1-based Excel row
  label: string;
  secondaryLabel?: string;
  accountCode?: string;
  signPattern: SignPattern;
  magnitudeBucket: MagnitudeBucket;
  nonZeroCount: number;
  isLikelySumOfAbove: boolean;
}

export interface ProfiledSheetSummary {
  sheetName: string;
  rowCount: number;
  periodColumns: Array<{
    colIndex: number; // 1-based
    colLetter: string;
    headerText: string;
    normalizedIso?: string;
  }>;
  detectedUnitHint: 'PLN' | 'K_PLN' | 'UNKNOWN';
  rows: ProfiledRowSummary[];
}

export interface AiWorkbookProfile {
  fileName: string;
  sheetCount: number;
  sheets: ProfiledSheetSummary[];
}

export type ImportTargetKind =
  | 'REVENUE'
  | 'COST_LINE'
  | 'SUBTOTAL_IGNORE'
  | 'GRANT_OTHER_OP'
  | 'CAPEX'
  | 'BS_ASSET'
  | 'BS_LIAB'
  | 'CF_ITEM'
  | 'IGNORE';

export interface ImportRowMapping {
  sheetName: string;
  rowNumber: number;
  label: string;
  targetKind: ImportTargetKind;
  catCode: string;
  behavior: 'FIXED' | 'VARIABLE';
  allocMode: AllocRuleMode;
  deptCode: string;
  weights?: Record<string, number>;
  confidence: number; // 0..1
  note?: string;
}

export interface ImportMapping {
  sourceFileKind: 'COST_BUDGET' | 'PL_ONLY' | 'FULL_3_STATEMENTS' | 'UNKNOWN';
  companyName: string;
  budgetTitle: string;
  currency: string;
  unitMultiplier: 1 | 1000;
  expenseSignMode: 'ABS' | 'NEGATE' | 'AS_IS';
  primarySheetName: string;
  periodHeaders: string[];
  departments: Array<{
    code: string;
    name: string;
    colorHex?: string;
    headcount: number;
    rentWeight: number;
  }>;
  categories: Array<{
    code: string;
    name: string;
    shortName: string;
  }>;
  rows: ImportRowMapping[];
  detectedBy: 'AI' | 'HEURISTIC' | 'SAVED';
  summary?: string;
}

export interface AiImportRequest {
  mode: 'import';
  profile: AiWorkbookProfile;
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
