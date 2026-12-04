import { describe, expect, it } from 'vitest';
import {
  applySpecOperations,
  buildBetaWorkbook,
  buildWorkbookBytesFromSpec,
  DEFAULT_BETA_SPEC,
  extractSpecFromSession,
  workbookToUint8Array,
} from '@/builder';
import { createFinancialEngineSession } from '@/engine/formulaEngine';

describe('Stage A — Parametryczny Builder BETA, operacje struktury i własne pozycje kosztów', () => {
  it('generuje DEFAULT_BETA_SPEC z dokładną liczbą 2421 formuł i przechodzi round-trip ekstrakcji', async () => {
    const { wb, formulaCount } = buildBetaWorkbook(DEFAULT_BETA_SPEC);
    expect(formulaCount).toBe(2421);

    const bytes = await workbookToUint8Array(wb);
    const session = await createFinancialEngineSession(bytes, 'default_beta.xlsx');
    try {
      expect(session.baseAudit.overallStatus).toBe('OK');
      expect(session.baseAudit.parity.mismatchCount).toBe(0);
      expect(session.baseDomain?.pl.byCode.PL_EBITDA.yearValue).toBeCloseTo(-618_200, 2);

      const roundTrippedSpec = extractSpecFromSession(session);
      expect(roundTrippedSpec.kind).toBe('BETA');
      const rebuilt = await buildWorkbookBytesFromSpec(roundTrippedSpec);
      expect(rebuilt.formulaCount).toBe(2421);
    } finally {
      session.destroy();
    }
  });

  it('dodaje dział IT oraz własną pozycję kosztową (4 500 zł/mies. = 54 000 zł/rok), zachowując bilans, CF i alokację w 100%', async () => {
    const { nextSpec } = applySpecOperations(DEFAULT_BETA_SPEC, [
      {
        type: 'ADD_DEPARTMENT',
        code: 'IT',
        name: 'IT i systemy',
        colorHex: '#0ea5e9',
        headcount: 0, // zachowaj łączną obsadę 25, by izolować efekt samego nowego kosztu
        rentWeight: 10,
      },
      {
        type: 'ADD_COST_LINE',
        name: 'Licencje oprogramowania',
        catCode: 'ADM',
        behavior: 'FIXED',
        calcMode: 'MONTHLY_FIXED',
        amount: 4500,
        allocMode: 'DIRECT',
        targetDeptCode: 'IT',
        hasOwnSlider: true,
      },
    ]);

    const { bytes } = await buildWorkbookBytesFromSpec(nextSpec);
    const session = await createFinancialEngineSession(bytes, 'beta_with_it.xlsx');

    try {
      expect(session.baseAudit.contract.valid).toBe(true);
      expect(session.baseAudit.overallStatus).toBe('OK');
      expect(session.baseAudit.parity.mismatchCount).toBe(0);
      expect(session.baseAudit.integrity.maxBalanceDiff).toBeLessThan(0.01);
      expect(session.baseAudit.integrity.maxCfVsBsDiff).toBeLessThan(0.01);
      expect(session.baseAudit.integrity.maxAllocVsPlDiff).toBeLessThan(0.01);
      expect(session.baseAudit.integrity.maxMatrixRowDeviation).toBeLessThan(1e-4);

      const d = session.baseDomain!;
      expect(d.allocation.departments).toHaveLength(7);
      expect(d.allocation.departments.some((dept) => dept.code === 'IT')).toBe(true);

      // EBITDA spada dokładnie o 4 500 * 12 = 54 000 PLN (z -618 200 na -672 200)
      expect(d.pl.byCode.PL_EBITDA.yearValue).toBeCloseTo(-672_200, 2);

      const itDeptCost = d.allocation.deptCosts.find((dc) => dc.deptCode === 'IT')!;
      // IT ma 10/(100+10) = 1/11 najmu (360 000 * 1/11 ≈ 32 727.27) + 54 000 licencji
      expect(itDeptCost.yearTotal).toBeCloseTo(54_000 + 360_000 * (10 / 110), 2);

      // Własny suwak dla Licencji działa na żywo w silniku What-If
      const custSlider = d.sliderControls.find((s) =>
        s.targetRef.startsWith('SIM_CUST_LICENCJE'),
      );
      expect(custSlider).toBeDefined();
      const simRes = session.applyMutations([{ coord: custSlider!.cell, value: 0.5 }]);
      // +50% z 54 000 = +27 000 kosztu -> EBITDA o 27 000 niższa
      expect(simRes.domain.pl.byCode.PL_EBITDA.yearValue).toBeCloseTo(-699_200, 2);
      expect(simRes.audit.integrity.maxBalanceDiff).toBeLessThan(0.01);

      // Round-trip ekstrakcji zachowuje własną pozycję kosztową
      const reExtracted = extractSpecFromSession(session);
      expect(reExtracted.kind).toBe('BETA');
      if (reExtracted.kind === 'BETA') {
        expect(reExtracted.customCostLines).toHaveLength(1);
        expect(reExtracted.customCostLines[0].amount).toBeCloseTo(4500, 2);
      }
    } finally {
      session.destroy();
    }
  });
});
