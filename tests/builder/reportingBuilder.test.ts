import { describe, expect, it } from 'vitest';
import {
  applySpecOperations,
  buildWorkbookBytesFromSpec,
  DEFAULT_CATEGORIES,
  extractSpecFromSession,
  type ReportingModelSpec,
} from '@/builder';
import { createFinancialEngineSession } from '@/engine/formulaEngine';

function makeSaas6MSpec(): ReportingModelSpec {
  return {
    kind: 'REPORTING',
    metadata: {
      schemaVersion: '1.0',
      companyName: 'CloudFlow SaaS Sp. z o.o.',
      budgetTitle: 'Budżet H1 2027 (6M)',
      currency: 'PLN',
      unitScale: 1000,
      zeroDate: '2026-12-31',
      defaultPeriod: 0,
      periodHeaders: ['2027-01', '2027-02', '2027-03', '2027-04', '2027-05', '2027-06'],
      periodDisplayLabels: ['sty 2027', 'lut 2027', 'mar 2027', 'kwi 2027', 'maj 2027', 'cze 2027'],
    },
    departments: [
      { code: 'ENG', name: 'Inżynieria', colorHex: '#3987e5', hasHeadcount: true, headcount: 6, hasRentWeight: true, rentWeight: 60, notes: '' },
      { code: 'GTM', name: 'Sprzedaż i Marketing', colorHex: '#199e70', hasHeadcount: true, headcount: 4, hasRentWeight: true, rentWeight: 40, notes: '' },
    ],
    categories: DEFAULT_CATEGORIES.map((c) => ({ ...c })),
    revenueLines: [
      { code: 'REV_SUB', name: 'Abonamenty SaaS', monthlyAmounts: [200_000, 210_000, 220_000, 230_000, 240_000, 250_000] },
    ],
    costLines: [
      {
        code: 'COST_CLOUD',
        name: 'Infrastruktura chmurowa',
        catCode: 'PRZ',
        behavior: 'VARIABLE',
        calcMode: 'MONTHLY_SERIES',
        amount: 0,
        monthlyAmounts: [30_000, 31_000, 32_000, 33_000, 34_000, 35_000],
        allocMode: 'DIRECT',
        weights: { ENG: 1, GTM: 0 },
        hasOwnSlider: false,
      },
      {
        code: 'COST_PAYROLL',
        name: 'Wynagrodzenia zespołu',
        catCode: 'PER',
        behavior: 'FIXED',
        calcMode: 'MONTHLY_SERIES',
        amount: 0,
        monthlyAmounts: [120_000, 120_000, 120_000, 120_000, 120_000, 120_000],
        allocMode: 'HEADCOUNT',
        weights: {},
        hasOwnSlider: false,
      },
      {
        code: 'COST_DEPR',
        name: 'Amortyzacja sprzętu',
        catCode: 'AMO',
        behavior: 'FIXED',
        calcMode: 'MONTHLY_SERIES',
        amount: 0,
        monthlyAmounts: [5_000, 5_000, 5_000, 5_000, 5_000, 5_000],
        allocMode: 'DIRECT',
        weights: { ENG: 0.7, GTM: 0.3 },
        hasOwnSlider: false,
      },
    ],
    nonOperating: {
      grantMonthly: [0, 0, 0, 0, 0, 0],
      capexMonthly: [0, 0, 20_000, 0, 0, 0],
      citRate: 0.19,
      ovLimit: 1_000_000,
      minCash: 50_000,
    },
    openingBalance: {
      faNet: 100_000,
      inventory: 0,
      arTrade: 0,
      otherAr: 0,
      cash: 300_000,
      equity: 400_000,
      apTrade: 0,
      deferredGrant: 0,
      loan: 0,
      overdraft: 0,
      shLoan: 0,
    },
    simplifiedStatements: true,
  };
}

describe('Stage F — Uniwersalny Builder Sprawozdawczy (dowolny biznes i dowolna liczba okresów)', () => {
  it('buduje spójny model 6M dla firmy SaaS z zachowaniem równowagi Bilansu, CF i Alokacji oraz ostrzeżeniem o trybie uproszczonym', async () => {
    const spec = makeSaas6MSpec();
    const { bytes, formulaCount } = await buildWorkbookBytesFromSpec(spec);
    expect(formulaCount).toBeGreaterThan(200);

    const session = await createFinancialEngineSession(bytes, 'saas_6m.xlsx');
    try {
      expect(session.baseAudit.contract.valid).toBe(true);
      expect(session.baseAudit.overallStatus).toBe('WARNING'); // tryb uproszczony daje WARNING, nie CRITICAL
      expect(session.baseAudit.integrity.maxBalanceDiff).toBeLessThan(0.01);
      expect(session.baseAudit.integrity.maxCfVsBsDiff).toBeLessThan(0.01);
      expect(session.baseAudit.integrity.maxAllocVsPlDiff).toBeLessThan(0.01);
      expect(session.baseAudit.integrity.maxMatrixRowDeviation).toBeLessThan(1e-4);

      const d = session.baseDomain!;
      expect(d.metadata.periodHeaders).toHaveLength(6);
      // Suma przychodów 200+210+220+230+240+250 = 1 350 tys.
      expect(d.pl.byCode.PL_REV_TOTAL.yearValue).toBeCloseTo(1_350_000, 2);
      // Suma kosztów zmiennych = 195 tys., stałych = 720 tys., EBITDA = 435 tys.
      expect(d.pl.byCode.PL_EBITDA.yearValue).toBeCloseTo(435_000, 2);

      // Symulacja +10% przychodów podnosi przychód o 135 tys.
      const revSlider = d.sliderControls.find((s) => s.targetRef === 'SIM_REV_DELTA')!;
      const sim = session.applyMutations([{ coord: revSlider.cell, value: 0.1 }]);
      expect(sim.domain.pl.byCode.PL_REV_TOTAL.yearValue).toBeCloseTo(1_485_000, 2);
      expect(sim.audit.integrity.maxBalanceDiff).toBeLessThan(0.01);

      // Round-trip ekstrakcji i dodanie nowej pozycji kosztowej
      const extracted = extractSpecFromSession(session);
      expect(extracted.kind).toBe('REPORTING');
      const { nextSpec } = applySpecOperations(extracted, [
        {
          type: 'ADD_COST_LINE',
          name: 'Narzędzia AI',
          catCode: 'ADM',
          behavior: 'FIXED',
          calcMode: 'MONTHLY_FIXED',
          amount: 2_000,
          allocMode: 'DIRECT',
          targetDeptCode: 'ENG',
          hasOwnSlider: true,
        },
      ]);
      const rebuilt = await buildWorkbookBytesFromSpec(nextSpec);
      const session2 = await createFinancialEngineSession(rebuilt.bytes, 'saas_6m_edited.xlsx');
      try {
        expect(session2.baseAudit.contract.valid).toBe(true);
        // 6 miesięcy × 2 000 = 12 000 niższa EBITDA (435 000 - 12 000 = 423 000)
        expect(session2.baseDomain!.pl.byCode.PL_EBITDA.yearValue).toBeCloseTo(423_000, 2);
        expect(session2.baseAudit.integrity.maxBalanceDiff).toBeLessThan(0.01);
      } finally {
        session2.destroy();
      }
    } finally {
      session.destroy();
    }
  });
});
