import type { EngineCellValue, FinancialEngineSession } from '@/engine/formulaEngine';
import { isDetailedCellError } from '@/engine/formulaEngine';
import { customLineSlug } from './buildBetaWorkbook';
import { formatPeriodDisplayLabel } from './excelStyles';
import {
  BETA_STANDARD_LINE_CODES,
  type AllocRuleMode,
  type AnyModelSpec,
  type BetaAssumptions,
  type BetaModelSpec,
  type CustomCostCalcMode,
  DEFAULT_BETA_SPEC,
  type ReportingModelSpec,
  type SpecAllocAssignment,
  type SpecCustomCostLine,
  type SpecPresetRow,
} from './modelSpec';

function num(v: EngineCellValue, fallback = 0): number {
  if (typeof v === 'number' && Number.isFinite(v)) return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  return fallback;
}

function str(v: EngineCellValue, fallback = ''): string {
  if (v === null || v === undefined || isDetailedCellError(v)) return fallback;
  return String(v).trim();
}

function boolVal(v: EngineCellValue, fallback = true): boolean {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (typeof v === 'string') {
    const u = v.trim().toUpperCase();
    if (u === 'TRUE' || u === '1' || u === 'TAK') return true;
    if (u === 'FALSE' || u === '0' || u === 'NIE') return false;
  }
  return fallback;
}

function safeScalarNum(session: FinancialEngineSession, name: string, fallback: number): number {
  if (!session.engine.hasNamedRange(name)) return fallback;
  return num(session.engine.getNamedScalar(name), fallback);
}

function readCustomCostMeta(session: FinancialEngineSession): Map<
  string,
  {
    calcMode: CustomCostCalcMode;
    amount: number;
    allocMode: AllocRuleMode;
    hasOwnSlider: boolean;
  }
> {
  const map = new Map<
    string,
    { calcMode: CustomCostCalcMode; amount: number; allocMode: AllocRuleMode; hasOwnSlider: boolean }
  >();
  if (!session.engine.hasNamedRange('TBL_CUSTOM_COST_META')) return map;
  const mat = session.engine.getNamedMatrix('TBL_CUSTOM_COST_META');
  for (let r = 1; r < mat.length; r++) {
    const row = mat[r];
    const code = str(row[0]);
    if (!code) continue;
    const cmRaw = str(row[1], 'MONTHLY_FIXED').toUpperCase();
    const calcMode: CustomCostCalcMode =
      cmRaw === 'ANNUAL_SPREAD' ||
      cmRaw === 'PCT_OF_REVENUE' ||
      cmRaw === 'MONTHLY_SERIES' ||
      cmRaw === 'MONTHLY_FIXED'
        ? cmRaw
        : 'MONTHLY_FIXED';
    const amRaw = str(row[3], 'DIRECT').toUpperCase();
    const allocMode: AllocRuleMode =
      amRaw === 'HEADCOUNT' || amRaw === 'RENT' ? amRaw : 'DIRECT';
    map.set(code, {
      calcMode,
      amount: num(row[2], 0),
      allocMode,
      hasOwnSlider: boolVal(row[4], true),
    });
  }
  return map;
}

function inferAllocMode(allocRule: string): AllocRuleMode {
  const low = allocRule.toLowerCase();
  if (low.includes('obsad')) return 'HEADCOUNT';
  if (low.includes('najm') || low.includes('powierzchn')) return 'RENT';
  return 'DIRECT';
}

function readSeriesTable(
  session: FinancialEngineSession,
  rangeName: string,
  periodCount: number,
): Map<string, { name: string; months: number[] }> {
  const out = new Map<string, { name: string; months: number[] }>();
  if (!session.engine.hasNamedRange(rangeName)) return out;
  const mat = session.engine.getNamedMatrix(rangeName);
  for (let r = 1; r < mat.length; r++) {
    const row = mat[r];
    const code = str(row[0]);
    if (!code) continue;
    const months = Array.from({ length: periodCount }, (_, m) => num(row[2 + m], 0));
    out.set(code, { name: str(row[1], code), months });
  }
  return out;
}

export function extractSpecFromSession(session: FinancialEngineSession): AnyModelSpec {
  const domain = session.baseDomain;
  if (!domain) {
    throw new Error('Brak poprawnego modelu domenowego — nie można wyekstrahować struktury.');
  }

  const isReporting =
    (session.engine.hasNamedRange('META_MODEL_TYPE') &&
      str(session.engine.getNamedScalar('META_MODEL_TYPE')).toUpperCase() === 'REPORTING') ||
    !session.engine.hasNamedRange('TBL_RAW_PRICES_Q');

  const metaMap = readCustomCostMeta(session);
  const periods = domain.metadata.periodHeaders;
  const periodDisplayLabels = periods.map(formatPeriodDisplayLabel);

  const departments = domain.allocation.departments.map((d) => ({
    code: d.code,
    name: d.name,
    colorHex: d.colorHex,
    hasHeadcount: d.hasHeadcount,
    headcount: d.headcount,
    hasRentWeight: d.hasRentWeight,
    rentWeight: d.rentWeight,
    notes: d.notes,
  }));

  const categories = domain.allocation.categories.map((c) => ({
    code: c.code,
    name: c.name,
    shortName: c.shortName,
    sortOrder: c.sortOrder,
  }));

  const presets: SpecPresetRow[] = [];
  for (const p of domain.presets) {
    const entries = Object.entries(p.values);
    if (entries.length === 0) {
      presets.push({
        presetId: p.id,
        presetName: p.name,
        description: p.description,
        sliderId: '',
        targetValue: null,
      });
    } else {
      for (const [sid, val] of entries) {
        presets.push({
          presetId: p.id,
          presetName: p.name,
          description: p.description,
          sliderId: sid,
          targetValue: val,
        });
      }
    }
  }

  if (isReporting) {
    const srcRev = readSeriesTable(session, 'TBL_REP_REVENUE', periods.length);
    const srcCost = readSeriesTable(session, 'TBL_REP_COSTS', periods.length);

    const revenueLines =
      srcRev.size > 0
        ? Array.from(srcRev.entries()).map(([code, v]) => ({
            code,
            name: v.name,
            monthlyAmounts: v.months,
          }))
        : domain.pl.rows
            .filter(
              (r) =>
                r.lineCode.startsWith('PL_REV_') && r.lineCode !== 'PL_REV_TOTAL',
            )
            .map((r) => ({
              code: r.lineCode,
              name: r.label,
              monthlyAmounts: [...r.months],
            }));

    const costLineByCode = new Map(
      domain.allocation.costLines.map((cl) => [cl.lineCode, cl]),
    );
    const costLines: SpecCustomCostLine[] = domain.allocation.matrix.map((row) => {
      const m = metaMap.get(row.lineCode);
      const src = srcCost.get(row.lineCode);
      const fallbackMonths = costLineByCode.get(row.lineCode)?.months;
      const monthlyAmounts = src?.months ?? fallbackMonths ?? Array(periods.length).fill(0);
      return {
        code: row.lineCode,
        name: row.lineName,
        catCode: row.catCode,
        behavior: row.costBehavior,
        calcMode: m?.calcMode ?? 'MONTHLY_SERIES',
        amount: m?.amount ?? 0,
        monthlyAmounts,
        allocMode: m?.allocMode ?? inferAllocMode(row.allocRule),
        weights: { ...row.weights },
        hasOwnSlider: m?.hasOwnSlider ?? false,
      };
    });

    const simplified =
      session.engine.hasNamedRange('META_SIMPLIFIED_STATEMENTS')
        ? boolVal(session.engine.getNamedScalar('META_SIMPLIFIED_STATEMENTS'), true)
        : domain.excelAuditChecks.some((c) => c.checkCode === 'CHK_SIMPLIFIED_BS_CF');

    const grantRow = domain.pl.byCode.PL_GRANT_RELEASE;
    const capexRow = domain.cf.byCode.CF_CAPEX;

    const reportingSpec: ReportingModelSpec = {
      kind: 'REPORTING',
      metadata: {
        ...domain.metadata,
        periodDisplayLabels,
      },
      departments,
      categories,
      revenueLines,
      costLines,
      nonOperating: {
        grantMonthly: grantRow ? [...grantRow.months] : Array(periods.length).fill(0),
        capexMonthly: capexRow ? capexRow.months.map((v) => Math.abs(v)) : Array(periods.length).fill(0),
        citRate: safeScalarNum(session, 'CFG_CIT', 0.19),
        ovLimit: safeScalarNum(session, 'CFG_OV_LIMIT', 0),
        minCash: safeScalarNum(session, 'CFG_MIN_CASH', 0),
      },
      openingBalance: {
        faNet: safeScalarNum(session, 'BO_FA_NET', domain.bs.byCode.BS_FA_NET?.zeroValue ?? 0),
        inventory: safeScalarNum(session, 'BO_INV_TOTAL', domain.bs.byCode.BS_INVENTORY?.zeroValue ?? 0),
        arTrade: safeScalarNum(session, 'BO_AR_TOTAL', domain.bs.byCode.BS_AR_TRADE?.zeroValue ?? 0),
        otherAr: safeScalarNum(session, 'BO_OTHER_AR', domain.bs.byCode.BS_AR_OTHER?.zeroValue ?? 0),
        cash: safeScalarNum(session, 'BO_CASH', domain.bs.byCode.BS_CASH?.zeroValue ?? 0),
        equity: safeScalarNum(session, 'BO_EQUITY', domain.bs.byCode.BS_EQUITY?.zeroValue ?? 0),
        apTrade: safeScalarNum(session, 'BO_AP_TOTAL', domain.bs.byCode.BS_AP_TRADE?.zeroValue ?? 0),
        deferredGrant: safeScalarNum(session, 'BO_DEFERRED_GRANT', domain.bs.byCode.BS_DEFERRED_GRANT?.zeroValue ?? 0),
        loan: safeScalarNum(session, 'BO_LOAN', domain.bs.byCode.BS_LOAN?.zeroValue ?? 0),
        overdraft: safeScalarNum(session, 'BO_OVERDRAFT', domain.bs.byCode.BS_OVERDRAFT?.zeroValue ?? 0),
        shLoan: safeScalarNum(session, 'BO_SH_LOAN', domain.bs.byCode.BS_SH_LOAN?.zeroValue ?? 0),
      },
      simplifiedStatements: simplified,
      sliders: domain.sliderDefinitions.filter((s) => !s.sliderId.startsWith('cust_')),
      presets,
    };
    return reportingSpec;
  }

  // Tryb BETA
  const defA = DEFAULT_BETA_SPEC.assumptions;
  const rawMat = session.engine.hasNamedRange('TBL_RAW_PRICES_Q')
    ? session.engine.getNamedMatrix('TBL_RAW_PRICES_Q')
    : [];
  const rawPricesQ: [number, number, number, number] = [
    num(rawMat[0]?.[0], defA.rawPricesQ[0]),
    num(rawMat[1]?.[0], defA.rawPricesQ[1]),
    num(rawMat[2]?.[0], defA.rawPricesQ[2]),
    num(rawMat[3]?.[0], defA.rawPricesQ[3]),
  ];

  const assumptions: BetaAssumptions = {
    simVolDelta: safeScalarNum(session, 'SIM_VOL_DELTA', 0),
    simPriceDelta: safeScalarNum(session, 'SIM_PRICE_DELTA', 0),
    simRawPriceDelta: safeScalarNum(session, 'SIM_RAW_PRICE_DELTA', 0),
    simProcDelta: safeScalarNum(session, 'SIM_PROC_DELTA', 0),
    simLogDelta: safeScalarNum(session, 'SIM_LOG_DELTA', 0),
    simMktDelta: safeScalarNum(session, 'SIM_MKT_DELTA', 0),
    simWageDelta: safeScalarNum(session, 'SIM_WAGE_DELTA', 0),
    simRentDelta: safeScalarNum(session, 'SIM_RENT_DELTA', 0),
    simOthFixDelta: safeScalarNum(session, 'SIM_OTH_FIX_DELTA', 0),
    q4Share: safeScalarNum(session, 'CFG_Q4_SHARE', defA.q4Share),
    onlineShare: safeScalarNum(session, 'CFG_ONLINE_SHARE', defA.onlineShare),
    rawUsage: safeScalarNum(session, 'CFG_RAW_USAGE', defA.rawUsage),
    rawPricesQ,
    rawPricePrev: safeScalarNum(session, 'CFG_RAW_PRICE_PREV', defA.rawPricePrev),
    safetyStock: safeScalarNum(session, 'CFG_SAFETY_STOCK', defA.safetyStock),
    procCost: safeScalarNum(session, 'CFG_PROC_COST', defA.procCost),
    exportShare: safeScalarNum(session, 'CFG_EXPORT_SHARE', defA.exportShare),
    logExport: safeScalarNum(session, 'CFG_LOG_EXPORT', defA.logExport),
    logDomestic: safeScalarNum(session, 'CFG_LOG_DOMESTIC', defA.logDomestic),
    mktPerfRate: safeScalarNum(session, 'CFG_MKT_PERF_RATE', defA.mktPerfRate),
    subcontractRate: safeScalarNum(session, 'CFG_SUBCONTRACT_RATE', defA.subcontractRate),
    avgWage: safeScalarNum(session, 'CFG_AVG_WAGE', defA.avgWage),
    zusRate: safeScalarNum(session, 'CFG_ZUS_RATE', defA.zusRate),
    rentMonthly: safeScalarNum(session, 'CFG_RENT_MONTHLY', defA.rentMonthly),
    salesFixedMonthly: safeScalarNum(session, 'CFG_SALES_FIXED_MONTHLY', defA.salesFixedMonthly),
    otherFixedMonthly: safeScalarNum(session, 'CFG_OTHER_FIXED_MONTHLY', defA.otherFixedMonthly),
    citRate: safeScalarNum(session, 'CFG_CIT', defA.citRate),
    existingDeprAnnual: safeScalarNum(session, 'CFG_EXISTING_DEPR_ANNUAL', defA.existingDeprAnnual),
    capexAmount: safeScalarNum(session, 'CFG_CAPEX_AMOUNT', defA.capexAmount),
    capexMonth: safeScalarNum(session, 'CFG_CAPEX_MONTH', defA.capexMonth),
    newLineDeprRate: safeScalarNum(session, 'CFG_NEW_LINE_DEPR_RATE', defA.newLineDeprRate),
    loanAmount: safeScalarNum(session, 'CFG_LOAN_AMOUNT', defA.loanAmount),
    loanFeeRate: safeScalarNum(session, 'CFG_LOAN_FEE_RATE', defA.loanFeeRate),
    loanMargin: safeScalarNum(session, 'CFG_LOAN_MARGIN', defA.loanMargin),
    wibor3m: safeScalarNum(session, 'CFG_WIBOR_3M', defA.wibor3m),
    wibor1m: safeScalarNum(session, 'CFG_WIBOR_1M', defA.wibor1m),
    loanFirstRepMonth: safeScalarNum(session, 'CFG_LOAN_FIRST_REP_MONTH', defA.loanFirstRepMonth),
    loanRepFreq: safeScalarNum(session, 'CFG_LOAN_REP_FREQ', defA.loanRepFreq),
    loanInstallments: safeScalarNum(session, 'CFG_LOAN_INSTALLMENTS', defA.loanInstallments),
    dsoOnline: safeScalarNum(session, 'CFG_DSO_ONLINE', defA.dsoOnline),
    dsoB2b: safeScalarNum(session, 'CFG_DSO_B2B', defA.dsoB2b),
    dpoRaw: safeScalarNum(session, 'CFG_DPO_RAW', defA.dpoRaw),
    daysInMonth: safeScalarNum(session, 'CFG_DAYS_IN_MONTH', defA.daysInMonth),
    grantMonthly: safeScalarNum(session, 'CFG_GRANT_MONTHLY', defA.grantMonthly),
    ovLimit: safeScalarNum(session, 'CFG_OV_LIMIT', defA.ovLimit),
    ovMargin: safeScalarNum(session, 'CFG_OV_MARGIN', defA.ovMargin),
    minCash: safeScalarNum(session, 'CFG_MIN_CASH', defA.minCash),
    shLoanMargin: safeScalarNum(session, 'CFG_SH_LOAN_MARGIN', defA.shLoanMargin),
    boFaNet: safeScalarNum(session, 'BO_FA_NET', defA.boFaNet),
    boInvSafety: safeScalarNum(session, 'BO_INV_SAFETY', defA.boInvSafety),
    boInvRaw: safeScalarNum(session, 'BO_INV_RAW', defA.boInvRaw),
    boInvOther: safeScalarNum(session, 'BO_INV_OTHER', defA.boInvOther),
    boArOnline: safeScalarNum(session, 'BO_AR_ONLINE', defA.boArOnline),
    boArB2b: safeScalarNum(session, 'BO_AR_B2B', defA.boArB2b),
    boOtherAr: safeScalarNum(session, 'BO_OTHER_AR', defA.boOtherAr),
    boCash: safeScalarNum(session, 'BO_CASH', defA.boCash),
    boEquity: safeScalarNum(session, 'BO_EQUITY', defA.boEquity),
    boApRaw: safeScalarNum(session, 'BO_AP_RAW', defA.boApRaw),
    boApOther: safeScalarNum(session, 'BO_AP_OTHER', defA.boApOther),
    boDeferredGrant: safeScalarNum(session, 'BO_DEFERRED_GRANT', defA.boDeferredGrant),
    boLoan: safeScalarNum(session, 'BO_LOAN', defA.boLoan),
    boOverdraft: safeScalarNum(session, 'BO_OVERDRAFT', defA.boOverdraft),
    boShLoan: safeScalarNum(session, 'BO_SH_LOAN', defA.boShLoan),
  };

  const stdSet = new Set<string>(BETA_STANDARD_LINE_CODES);
  const standardAllocOverrides: Record<string, SpecAllocAssignment> = {};
  const customSeries = readSeriesTable(session, 'TBL_CUST_SERIES', periods.length);
  const customCostLines: SpecCustomCostLine[] = [];

  for (const row of domain.allocation.matrix) {
    const mode = inferAllocMode(row.allocRule);
    if (stdSet.has(row.lineCode)) {
      standardAllocOverrides[row.lineCode] = {
        allocMode: mode,
        weights: { ...row.weights },
      };
    } else {
      const m = metaMap.get(row.lineCode);
      const slug = customLineSlug(row.lineCode);
      const scalarAmount = safeScalarNum(session, `CFG_CUST_${slug}`, 0);
      const series = customSeries.get(row.lineCode);
      customCostLines.push({
        code: row.lineCode,
        name: row.lineName,
        catCode: row.catCode,
        behavior: row.costBehavior,
        calcMode: m?.calcMode ?? (series ? 'MONTHLY_SERIES' : 'MONTHLY_FIXED'),
        amount: m?.amount ?? scalarAmount,
        monthlyAmounts: series?.months,
        allocMode: m?.allocMode ?? mode,
        weights: { ...row.weights },
        hasOwnSlider: m?.hasOwnSlider ?? true,
      });
    }
  }

  const betaSpec: BetaModelSpec = {
    kind: 'BETA',
    metadata: {
      ...domain.metadata,
      periodDisplayLabels,
    },
    products: domain.products.map((p) => ({
      code: p.code,
      name: p.name,
      annualVolume: p.annualVolume,
      unit: p.unit,
      netPrice: p.netPrice,
      rawUsageFactor: p.rawUsageFactor,
      active: p.active,
    })),
    departments,
    categories,
    standardAllocOverrides,
    customCostLines,
    assumptions,
    sliders: domain.sliderDefinitions.filter((s) => !s.sliderId.startsWith('cust_')),
    presets,
  };

  return betaSpec;
}
