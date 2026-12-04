import {
  buildReportingWorkbook,
  DEFAULT_CATEGORIES,
  formatPeriodDisplayLabel,
  normalizeCode,
  normalizeWeights,
  type ReportingModelSpec,
  type SpecCategory,
  type SpecCustomCostLine,
  type SpecDepartment,
  type SpecRevenueLine,
  workbookToUint8Array,
} from '@/builder';
import type { ImportMapping } from '@/types/ai';
import type { LocalWorkbookAnalysis } from './workbookProfiler';

const DEPT_COLORS = [
  '#3987e5',
  '#199e70',
  '#d95926',
  '#9085e9',
  '#d55181',
  '#0ea5e9',
  '#f59e0b',
  '#14b8a6',
];

function adjustExpenseValue(raw: number, mode: ImportMapping['expenseSignMode'], mult: number): number {
  const scaled = raw * mult;
  if (mode === 'ABS') return Math.abs(scaled);
  if (mode === 'NEGATE') return -scaled;
  return scaled;
}

export function convertMappingToReportingSpec(
  analysis: LocalWorkbookAnalysis,
  mapping: ImportMapping,
): ReportingModelSpec {
  const sheetByName = new Map(analysis.sheets.map((s) => [s.sheetName, s]));
  const primarySheet =
    sheetByName.get(mapping.primarySheetName) ?? analysis.sheets[0];

  const periodCols = primarySheet?.periodColumns ?? [];
  const P = Math.max(
    1,
    mapping.periodHeaders.length || periodCols.length || 12,
  );
  const periodHeaders = Array.from({ length: P }, (_, i) => {
    const fromMap = mapping.periodHeaders[i]?.trim();
    if (fromMap) return fromMap;
    const fromCol = periodCols[i]?.normalizedIso ?? periodCols[i]?.headerText;
    if (fromCol) return fromCol;
    return `2027-${String((i % 12) + 1).padStart(2, '0')}`;
  });
  const periodDisplayLabels = periodHeaders.map(formatPeriodDisplayLabel);

  // Działy
  const rawDepts =
    mapping.departments.length > 0
      ? mapping.departments
      : [{ code: 'OPS', name: 'Operacje', headcount: 1, rentWeight: 100 }];

  const seenDeptCodes = new Set<string>();
  const departments: SpecDepartment[] = rawDepts.map((d, idx) => {
    let code = normalizeCode(d.code || d.name, `D${idx + 1}`);
    while (seenDeptCodes.has(code)) {
      code = `${code}_${idx + 1}`;
    }
    seenDeptCodes.add(code);
    return {
      code,
      name: d.name.trim() || code,
      colorHex:
        d.colorHex && /^#[0-9a-f]{6}$/i.test(d.colorHex)
          ? d.colorHex
          : DEPT_COLORS[idx % DEPT_COLORS.length],
      hasHeadcount: true,
      headcount: Math.max(0, Math.round(d.headcount ?? 1)),
      hasRentWeight: true,
      rentWeight: Math.max(0, Number(d.rentWeight ?? 0) || 0),
      notes: '',
    };
  });
  const deptCodes = departments.map((d) => d.code);

  // Kategorie
  const catMap = new Map<string, SpecCategory>();
  for (const c of DEFAULT_CATEGORIES) {
    catMap.set(c.code, { ...c });
  }
  mapping.categories.forEach((c, idx) => {
    const code = normalizeCode(c.code || c.name, `CAT${idx + 1}`);
    if (!catMap.has(code)) {
      catMap.set(code, {
        code,
        name: c.name.trim() || code,
        shortName: c.shortName.trim() || c.name.trim() || code,
        sortOrder: (catMap.size + 1) * 10,
      });
    }
  });
  const categories = Array.from(catMap.values()).sort((a, b) => a.sortOrder - b.sortOrder);

  const revenueLines: SpecRevenueLine[] = [];
  const costLines: SpecCustomCostLine[] = [];
  const grantMonthly = Array.from({ length: P }, () => 0);
  const capexMonthly = Array.from({ length: P }, () => 0);

  const usedRevCodes = new Set<string>();
  const usedCostCodes = new Set<string>();
  const mult = mapping.unitMultiplier === 1000 ? 1000 : 1;

  for (const rm of mapping.rows) {
    if (
      rm.targetKind === 'SUBTOTAL_IGNORE' ||
      rm.targetKind === 'IGNORE' ||
      rm.targetKind === 'BS_ASSET' ||
      rm.targetKind === 'BS_LIAB' ||
      rm.targetKind === 'CF_ITEM'
    ) {
      continue;
    }

    const srcSheet = sheetByName.get(rm.sheetName) ?? primarySheet;
    const srcRow = srcSheet?.rows.find((x) => x.rowNumber === rm.rowNumber);
    if (!srcSheet || !srcRow) continue;

    const cols = srcSheet.periodColumns.length > 0 ? srcSheet.periodColumns : periodCols;
    const series = Array.from({ length: P }, (_, m) => {
      const colIdx = cols[m]?.colIndex;
      return colIdx !== undefined ? (srcRow.valuesByCol[colIdx] ?? 0) : 0;
    });

    if (rm.targetKind === 'REVENUE') {
      let code = `REV_${normalizeCode(rm.label, 'REV')}`;
      let i = 2;
      while (usedRevCodes.has(code)) code = `REV_${normalizeCode(rm.label, 'REV')}_${i++}`;
      usedRevCodes.add(code);
      revenueLines.push({
        code,
        name: rm.label,
        monthlyAmounts: series.map((v) => Math.abs(v * mult)),
      });
    } else if (rm.targetKind === 'GRANT_OTHER_OP') {
      series.forEach((v, m) => {
        grantMonthly[m] += Math.abs(v * mult);
      });
    } else if (rm.targetKind === 'CAPEX') {
      series.forEach((v, m) => {
        capexMonthly[m] += Math.abs(v * mult);
      });
    } else if (rm.targetKind === 'COST_LINE') {
      let code = `COST_${normalizeCode(rm.label, 'LINE')}`;
      let i = 2;
      while (usedCostCodes.has(code)) code = `COST_${normalizeCode(rm.label, 'LINE')}_${i++}`;
      usedCostCodes.add(code);

      const catCode = catMap.has(rm.catCode) ? rm.catCode : 'ADM';
      const targetDept = deptCodes.includes(rm.deptCode) ? rm.deptCode : deptCodes[0];
      const weights =
        rm.allocMode === 'DIRECT'
          ? normalizeWeights(rm.weights ?? { [targetDept]: 1 }, deptCodes, targetDept)
          : {};

      const monthlyAmounts = series.map((v) =>
        adjustExpenseValue(v, mapping.expenseSignMode, mult),
      );
      const total = monthlyAmounts.reduce((a, b) => a + b, 0);

      costLines.push({
        code,
        name: rm.label,
        catCode,
        behavior: rm.behavior === 'VARIABLE' ? 'VARIABLE' : 'FIXED',
        calcMode: 'MONTHLY_SERIES',
        amount: total,
        monthlyAmounts,
        allocMode: rm.allocMode ?? 'DIRECT',
        weights,
        hasOwnSlider: false,
      });
    }
  }

  return {
    kind: 'REPORTING',
    metadata: {
      schemaVersion: '1.0',
      companyName: mapping.companyName || 'Importowany model',
      budgetTitle: mapping.budgetTitle || `Budżet ${P}M`,
      currency: mapping.currency || 'PLN',
      unitScale: 1000,
      zeroDate: '2026-12-31',
      defaultPeriod: 0,
      periodHeaders,
      periodDisplayLabels,
    },
    departments,
    categories,
    revenueLines,
    costLines,
    nonOperating: {
      grantMonthly,
      capexMonthly,
      citRate: 0.19,
      ovLimit: 3_000_000,
      minCash: 0,
    },
    openingBalance: {
      faNet: 0,
      inventory: 0,
      arTrade: 0,
      otherAr: 0,
      cash: 500_000,
      equity: 500_000,
      apTrade: 0,
      deferredGrant: grantMonthly.reduce((a, b) => a + b, 0),
      loan: 0,
      overdraft: 0,
      shLoan: 0,
    },
    simplifiedStatements: true,
  };
}

export async function buildWorkbookBytesFromImportMapping(
  analysis: LocalWorkbookAnalysis,
  mapping: ImportMapping,
): Promise<{
  spec: ReportingModelSpec;
  bytes: Uint8Array;
  formulaCount: number;
}> {
  const spec = convertMappingToReportingSpec(analysis, mapping);
  const { wb, formulaCount } = buildReportingWorkbook(spec);
  const bytes = await workbookToUint8Array(wb);
  return { spec, bytes, formulaCount };
}
