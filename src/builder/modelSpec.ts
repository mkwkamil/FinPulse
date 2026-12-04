import type { SliderDefinition } from '@/types/contract';

export interface SpecMetadata {
  schemaVersion: string;
  companyName: string;
  budgetTitle: string;
  currency: string;
  unitScale: number;
  zeroDate: string;
  defaultPeriod: number;
  periodHeaders: string[];
  periodDisplayLabels: string[];
}

export interface SpecProduct {
  code: string;
  name: string;
  annualVolume: number;
  unit: string;
  netPrice: number;
  rawUsageFactor?: number;
  active: boolean;
}

export interface SpecDepartment {
  code: string;
  name: string;
  colorHex: string;
  hasHeadcount: boolean;
  headcount: number;
  hasRentWeight: boolean;
  rentWeight: number;
  notes: string;
}

export interface SpecCategory {
  code: string;
  name: string;
  shortName: string;
  sortOrder: number;
}

export type CustomCostCalcMode =
  | 'MONTHLY_FIXED'
  | 'ANNUAL_SPREAD'
  | 'PCT_OF_REVENUE'
  | 'MONTHLY_SERIES';

export type AllocRuleMode = 'DIRECT' | 'HEADCOUNT' | 'RENT';

export interface SpecAllocAssignment {
  allocMode: AllocRuleMode;
  weights: Record<string, number>;
}

export interface SpecCustomCostLine {
  code: string;
  name: string;
  catCode: string;
  behavior: 'FIXED' | 'VARIABLE';
  calcMode: CustomCostCalcMode;
  /** Kwota miesięczna (MONTHLY_FIXED), roczna (ANNUAL_SPREAD) lub ułamek dziesiętny np. 0.02 (PCT_OF_REVENUE) */
  amount: number;
  /** Używane w MONTHLY_SERIES oraz w trybie REPORTING */
  monthlyAmounts?: number[];
  allocMode: AllocRuleMode;
  weights: Record<string, number>;
  hasOwnSlider: boolean;
}

export interface SpecPresetRow {
  presetId: string;
  presetName: string;
  description: string;
  sliderId: string;
  targetValue: number | null;
}

export interface BetaAssumptions {
  simVolDelta: number;
  simPriceDelta: number;
  simRawPriceDelta: number;
  simProcDelta: number;
  simLogDelta: number;
  simMktDelta: number;
  simWageDelta: number;
  simRentDelta: number;
  simOthFixDelta: number;
  q4Share: number;
  onlineShare: number;
  rawUsage: number;
  rawPricesQ: [number, number, number, number];
  rawPricePrev: number;
  safetyStock: number;
  procCost: number;
  exportShare: number;
  logExport: number;
  logDomestic: number;
  mktPerfRate: number;
  subcontractRate: number;
  avgWage: number;
  zusRate: number;
  rentMonthly: number;
  salesFixedMonthly: number;
  otherFixedMonthly: number;
  citRate: number;
  existingDeprAnnual: number;
  capexAmount: number;
  capexMonth: number;
  newLineDeprRate: number;
  loanAmount: number;
  loanFeeRate: number;
  loanMargin: number;
  wibor3m: number;
  wibor1m: number;
  loanFirstRepMonth: number;
  loanRepFreq: number;
  loanInstallments: number;
  dsoOnline: number;
  dsoB2b: number;
  dpoRaw: number;
  daysInMonth: number;
  grantMonthly: number;
  ovLimit: number;
  ovMargin: number;
  minCash: number;
  shLoanMargin: number;
  boFaNet: number;
  boInvSafety: number;
  boInvRaw: number;
  boInvOther: number;
  boArOnline: number;
  boArB2b: number;
  boOtherAr: number;
  boCash: number;
  boEquity: number;
  boApRaw: number;
  boApOther: number;
  boDeferredGrant: number;
  boLoan: number;
  boOverdraft: number;
  boShLoan: number;
}

export interface BetaModelSpec {
  kind: 'BETA';
  metadata: SpecMetadata;
  products: SpecProduct[];
  departments: SpecDepartment[];
  categories: SpecCategory[];
  /** Nadpisania alokacji dla 12 standardowych linii BETA (klucz = LineCode np. COST_OTH_FIX) */
  standardAllocOverrides: Record<string, SpecAllocAssignment>;
  customCostLines: SpecCustomCostLine[];
  assumptions: BetaAssumptions;
  sliders: SliderDefinition[];
  presets: SpecPresetRow[];
}

export interface SpecRevenueLine {
  code: string;
  name: string;
  monthlyAmounts: number[];
}

export interface ReportingModelSpec {
  kind: 'REPORTING';
  metadata: SpecMetadata;
  departments: SpecDepartment[];
  categories: SpecCategory[];
  revenueLines: SpecRevenueLine[];
  costLines: SpecCustomCostLine[];
  nonOperating: {
    grantMonthly: number[];
    capexMonthly: number[];
    citRate: number;
    ovLimit: number;
    minCash: number;
  };
  openingBalance: {
    faNet: number;
    inventory: number;
    arTrade: number;
    otherAr: number;
    cash: number;
    equity: number;
    apTrade: number;
    deferredGrant: number;
    loan: number;
    overdraft: number;
    shLoan: number;
  };
  simplifiedStatements: boolean;
  sliders?: SliderDefinition[];
  presets?: SpecPresetRow[];
}

export type AnyModelSpec = BetaModelSpec | ReportingModelSpec;

export const BETA_STANDARD_LINE_CODES = [
  'COST_RAW',
  'COST_PROC',
  'COST_SUB',
  'COST_LOG',
  'COST_MKT',
  'COST_SALES_FIX',
  'COST_WAGES',
  'COST_ZUS',
  'COST_RENT',
  'COST_OTH_FIX',
  'COST_DEPR',
  'COST_FIN',
] as const;

export const DEFAULT_CATEGORIES: SpecCategory[] = [
  { code: 'MAT', name: 'Materiały (surowiec S)', shortName: 'Materiały', sortOrder: 10 },
  { code: 'PRZ', name: 'Przetwórstwo i podwykonawcy', shortName: 'Przetwórstwo', sortOrder: 20 },
  { code: 'LOG', name: 'Logistyka', shortName: 'Logistyka', sortOrder: 30 },
  { code: 'MKS', name: 'Marketing i sprzedaż', shortName: 'Marketing i sprzedaż', sortOrder: 40 },
  { code: 'PER', name: 'Personel (płace + ZUS)', shortName: 'Personel', sortOrder: 50 },
  { code: 'ADM', name: 'Lokal i administracja', shortName: 'Lokal i adm.', sortOrder: 60 },
  { code: 'AMO', name: 'Amortyzacja', shortName: 'Amortyzacja', sortOrder: 70 },
  { code: 'FIN', name: 'Koszty finansowe', shortName: 'Finansowe', sortOrder: 80 },
];

export const DEFAULT_SLIDERS_BETA: SliderDefinition[] = [
  { sliderId: 'vol', group: 'Rynek', label: 'Wolumen sprzedaży', targetRef: 'SIM_VOL_DELTA', mode: 'DELTA_PCT', format: 'percent_signed', min: -0.3, max: 0.3, step: 0.01, quickBar: true, sortOrder: 10, unit: '%', tooltip: 'Zmiana wolumenu wszystkich produktów' },
  { sliderId: 'price', group: 'Rynek', label: 'Cena sprzedaży', targetRef: 'SIM_PRICE_DELTA', mode: 'DELTA_PCT', format: 'percent_signed', min: -0.2, max: 0.2, step: 0.01, quickBar: true, sortOrder: 20, unit: '%', tooltip: 'Zmiana cen sprzedaży netto wszystkich produktów' },
  { sliderId: 'raw', group: 'Koszty zmienne', label: 'Cena surowca S', targetRef: 'SIM_RAW_PRICE_DELTA', mode: 'DELTA_PCT', format: 'percent_signed', min: -0.3, max: 0.3, step: 0.01, quickBar: true, sortOrder: 30, unit: '%', tooltip: 'Przesunięcie krzywej cen zakupu surowca Q1–Q4' },
  { sliderId: 'proc', group: 'Koszty zmienne', label: 'Koszt przetworzenia', targetRef: 'SIM_PROC_DELTA', mode: 'DELTA_PCT', format: 'percent_signed', min: -0.3, max: 0.3, step: 0.01, quickBar: false, sortOrder: 40, unit: '%', tooltip: 'Zmiana stawki przetworzenia i konfekcji' },
  { sliderId: 'log', group: 'Koszty zmienne', label: 'Stawki logistyki', targetRef: 'SIM_LOG_DELTA', mode: 'DELTA_PCT', format: 'percent_signed', min: -0.3, max: 0.3, step: 0.01, quickBar: false, sortOrder: 50, unit: '%', tooltip: 'Zmiana stawek logistyki krajowej i eksportowej' },
  { sliderId: 'mkt', group: 'Koszty zmienne', label: 'Marketing performance', targetRef: 'SIM_MKT_DELTA', mode: 'DELTA_PCT', format: 'percent_signed', min: -0.5, max: 0.5, step: 0.01, quickBar: false, sortOrder: 60, unit: '%', tooltip: 'Zmiana intensywności wydatków marketing performance' },
  { sliderId: 'pay', group: 'Koszty stałe', label: 'Stawka wynagrodzeń', targetRef: 'SIM_WAGE_DELTA', mode: 'DELTA_PCT', format: 'percent_signed', min: -0.2, max: 0.2, step: 0.01, quickBar: true, sortOrder: 70, unit: '%', tooltip: 'Zmiana średniego wynagrodzenia brutto' },
  { sliderId: 'rent', group: 'Koszty stałe', label: 'Najem', targetRef: 'SIM_RENT_DELTA', mode: 'DELTA_PCT', format: 'percent_signed', min: -0.3, max: 0.3, step: 0.01, quickBar: false, sortOrder: 80, unit: '%', tooltip: 'Zmiana łącznego kosztu najmu' },
  { sliderId: 'oth', group: 'Koszty stałe', label: 'Pozostałe koszty stałe', targetRef: 'SIM_OTH_FIX_DELTA', mode: 'DELTA_PCT', format: 'percent_signed', min: -0.3, max: 0.3, step: 0.01, quickBar: false, sortOrder: 90, unit: '%', tooltip: 'Zmiana pozostałych kosztów operacyjnych stałych' },
  { sliderId: 'hc_auto', group: 'Obsada (osoby)', label: 'Obsada wg działów', targetRef: 'COL_DEPT_HEADCOUNT', mode: 'TABLE_COLUMN_ABS', format: 'integer_os', min: 0, max: 40, step: 1, quickBar: false, sortOrder: 100, unit: 'os.', tooltip: 'Zmienia łączny koszt płac/ZUS oraz klucz alokacji' },
  { sliderId: 'rn_auto', group: 'Podział najmu (wagi)', label: 'Wagi najmu wg działów', targetRef: 'COL_DEPT_RENT_WEIGHT', mode: 'TABLE_COLUMN_ABS', format: 'weight_share', min: 0, max: 100, step: 5, quickBar: false, sortOrder: 200, unit: 'pkt', tooltip: 'Wagi powierzchni — udziały normalizowane do 100%' },
];

export const DEFAULT_PRESETS_BETA: SpecPresetRow[] = [
  { presetId: 'BASE', presetName: 'Budżet bazowy', description: 'Resetuje mnożniki i przywraca klucze z Excela', sliderId: '', targetValue: null },
  { presetId: 'PESSIMISTIC', presetName: 'Pesymistyczny', description: 'Spadek popytu -15%, presja cenowa i surowcowa +15%', sliderId: 'vol', targetValue: -0.15 },
  { presetId: 'PESSIMISTIC', presetName: 'Pesymistyczny', description: 'Spadek popytu -15%, presja cenowa i surowcowa +15%', sliderId: 'price', targetValue: -0.05 },
  { presetId: 'PESSIMISTIC', presetName: 'Pesymistyczny', description: 'Spadek popytu -15%, presja cenowa i surowcowa +15%', sliderId: 'raw', targetValue: 0.15 },
  { presetId: 'PESSIMISTIC', presetName: 'Pesymistyczny', description: 'Spadek popytu -15%, presja cenowa i surowcowa +15%', sliderId: 'pay', targetValue: 0.05 },
  { presetId: 'PESSIMISTIC', presetName: 'Pesymistyczny', description: 'Spadek popytu -15%, presja cenowa i surowcowa +15%', sliderId: 'log', targetValue: 0.08 },
  { presetId: 'OPTIMISTIC', presetName: 'Optymistyczny', description: 'Wzrost wolumenu +10%, ceny +3%, tańszy surowiec -5%', sliderId: 'vol', targetValue: 0.1 },
  { presetId: 'OPTIMISTIC', presetName: 'Optymistyczny', description: 'Wzrost wolumenu +10%, ceny +3%, tańszy surowiec -5%', sliderId: 'price', targetValue: 0.03 },
  { presetId: 'OPTIMISTIC', presetName: 'Optymistyczny', description: 'Wzrost wolumenu +10%, ceny +3%, tańszy surowiec -5%', sliderId: 'raw', targetValue: -0.05 },
  { presetId: 'OPTIMISTIC', presetName: 'Optymistyczny', description: 'Wzrost wolumenu +10%, ceny +3%, tańszy surowiec -5%', sliderId: 'proc', targetValue: -0.03 },
  { presetId: 'SAVINGS', presetName: 'Oszczędności', description: 'Redukcja kosztów stałych, marketingu i obsady adm./sprz.', sliderId: 'mkt', targetValue: -0.15 },
  { presetId: 'SAVINGS', presetName: 'Oszczędności', description: 'Redukcja kosztów stałych, marketingu i obsady adm./sprz.', sliderId: 'oth', targetValue: -0.15 },
  { presetId: 'SAVINGS', presetName: 'Oszczędności', description: 'Redukcja kosztów stałych, marketingu i obsady adm./sprz.', sliderId: 'rent', targetValue: -0.1 },
  { presetId: 'SAVINGS', presetName: 'Oszczędności', description: 'Redukcja kosztów stałych, marketingu i obsady adm./sprz.', sliderId: 'log', targetValue: -0.05 },
  { presetId: 'SAVINGS', presetName: 'Oszczędności', description: 'Redukcja kosztów stałych, marketingu i obsady adm./sprz.', sliderId: 'hc_auto:ADM', targetValue: 1 },
  { presetId: 'SAVINGS', presetName: 'Oszczędności', description: 'Redukcja kosztów stałych, marketingu i obsady adm./sprz.', sliderId: 'hc_auto:SPRZ', targetValue: 2 },
];

export const DEFAULT_BETA_SPEC: BetaModelSpec = {
  kind: 'BETA',
  metadata: {
    schemaVersion: '1.0',
    companyName: 'BETA Sp. z o.o.',
    budgetTitle: 'Budżet 12M, rok 2027',
    currency: 'PLN',
    unitScale: 1000,
    zeroDate: '2026-12-31',
    defaultPeriod: 10,
    periodHeaders: [
      '2027-01',
      '2027-02',
      '2027-03',
      '2027-04',
      '2027-05',
      '2027-06',
      '2027-07',
      '2027-08',
      '2027-09',
      '2027-10',
      '2027-11',
      '2027-12',
    ],
    periodDisplayLabels: [
      'sty 2027',
      'lut 2027',
      'mar 2027',
      'kwi 2027',
      'maj 2027',
      'cze 2027',
      'lip 2027',
      'sie 2027',
      'wrz 2027',
      'paź 2027',
      'lis 2027',
      'gru 2027',
    ],
  },
  products: [
    { code: 'PROD_X', name: 'Produkt X', annualVolume: 40000, unit: 'kg', netPrice: 90, active: true },
    { code: 'PROD_Y', name: 'Produkt Y', annualVolume: 60000, unit: 'kg', netPrice: 55, active: true },
    { code: 'PROD_Z', name: 'Produkt Z', annualVolume: 30000, unit: 'kg', netPrice: 70, active: true },
  ],
  departments: [
    { code: 'PROD', name: 'Produkcja', colorHex: '#3987e5', hasHeadcount: true, headcount: 14, hasRentWeight: true, rentWeight: 55, notes: 'Założenie robocze' },
    { code: 'LOG', name: 'Logistyka i magazyn', colorHex: '#d95926', hasHeadcount: true, headcount: 4, hasRentWeight: true, rentWeight: 25, notes: '' },
    { code: 'MKT', name: 'Marketing', colorHex: '#199e70', hasHeadcount: true, headcount: 2, hasRentWeight: true, rentWeight: 0, notes: '' },
    { code: 'SPRZ', name: 'Sprzedaż', colorHex: '#c98500', hasHeadcount: true, headcount: 3, hasRentWeight: true, rentWeight: 0, notes: '' },
    { code: 'ADM', name: 'Administracja i zarząd', colorHex: '#d55181', hasHeadcount: true, headcount: 2, hasRentWeight: true, rentWeight: 20, notes: '' },
    { code: 'FIN', name: 'Finansowanie', colorHex: '#9085e9', hasHeadcount: false, headcount: 0, hasRentWeight: false, rentWeight: 0, notes: 'Dział finansowy bez etatów i powierzchni' },
  ],
  categories: DEFAULT_CATEGORIES.map((c) => ({ ...c })),
  standardAllocOverrides: {
    COST_RAW: { allocMode: 'DIRECT', weights: { PROD: 1 } },
    COST_PROC: { allocMode: 'DIRECT', weights: { PROD: 1 } },
    COST_SUB: { allocMode: 'DIRECT', weights: { PROD: 1 } },
    COST_LOG: { allocMode: 'DIRECT', weights: { LOG: 1 } },
    COST_MKT: { allocMode: 'DIRECT', weights: { MKT: 1 } },
    COST_SALES_FIX: { allocMode: 'DIRECT', weights: { SPRZ: 1 } },
    COST_WAGES: { allocMode: 'HEADCOUNT', weights: {} },
    COST_ZUS: { allocMode: 'HEADCOUNT', weights: {} },
    COST_RENT: { allocMode: 'RENT', weights: {} },
    COST_OTH_FIX: { allocMode: 'DIRECT', weights: { ADM: 1 } },
    COST_DEPR: { allocMode: 'DIRECT', weights: { PROD: 1 } },
    COST_FIN: { allocMode: 'DIRECT', weights: { FIN: 1 } },
  },
  customCostLines: [],
  assumptions: {
    simVolDelta: 0,
    simPriceDelta: 0,
    simRawPriceDelta: 0,
    simProcDelta: 0,
    simLogDelta: 0,
    simMktDelta: 0,
    simWageDelta: 0,
    simRentDelta: 0,
    simOthFixDelta: 0,
    q4Share: 0.4,
    onlineShare: 0.75,
    rawUsage: 1.2,
    rawPricesQ: [20, 22, 24, 26],
    rawPricePrev: 20,
    safetyStock: 1000000,
    procCost: 6,
    exportShare: 0.3,
    logExport: 12,
    logDomestic: 4,
    mktPerfRate: 0.08,
    subcontractRate: 0.03,
    avgWage: 7000,
    zusRate: 0.21,
    rentMonthly: 30000,
    salesFixedMonthly: 20000,
    otherFixedMonthly: 40000,
    citRate: 0.19,
    existingDeprAnnual: 500000,
    capexAmount: 2000000,
    capexMonth: 6,
    newLineDeprRate: 0.1,
    loanAmount: 2000000,
    loanFeeRate: 0.01,
    loanMargin: 0.025,
    wibor3m: 0.0385,
    wibor1m: 0.0376,
    loanFirstRepMonth: 9,
    loanRepFreq: 3,
    loanInstallments: 20,
    dsoOnline: 14,
    dsoB2b: 90,
    dpoRaw: 30,
    daysInMonth: 30,
    grantMonthly: 10000,
    ovLimit: 3000000,
    ovMargin: 0.015,
    minCash: 200000,
    shLoanMargin: 0.02,
    boFaNet: 3000000,
    boInvSafety: 1000000,
    boInvRaw: 416000,
    boInvOther: 584000,
    boArOnline: 315000,
    boArB2b: 1185000,
    boOtherAr: 500000,
    boCash: 500000,
    boEquity: 3500000,
    boApRaw: 208000,
    boApOther: 1792000,
    boDeferredGrant: 1000000,
    boLoan: 0,
    boOverdraft: 1000000,
    boShLoan: 0,
  },
  sliders: DEFAULT_SLIDERS_BETA.map((s) => ({ ...s })),
  presets: DEFAULT_PRESETS_BETA.map((p) => ({ ...p })),
};
