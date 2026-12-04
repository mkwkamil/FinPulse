import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { createFinancialEngineSession } from '@/engine/formulaEngine';
import { buildWorkbookBytesFromImportMapping } from '@/import/convertMappedWorkbook';
import { buildHeuristicMapping } from '@/import/heuristicMapper';
import { computeWorkbookLayoutFingerprint } from '@/import/mappingStorage';
import { loadRawWorkbookOrCsv, profileWorkbookLocally } from '@/import/workbookProfiler';
import { handleAiRequest } from '../../functions/api/ai';
import { handleAiQuotaRequest, type KVNamespaceLike } from '../../functions/api/ai-quota';

function createMemoryKv(): KVNamespaceLike {
  const store = new Map<string, string>();
  return {
    async get(k) {
      return store.get(k) ?? null;
    },
    async put(k, v) {
      store.set(k, v);
    },
  };
}

async function buildForeignExcelBuffer(): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Budzet_RZiS');
  ws.getCell('A1').value = 'Spółka Alfa Sp. z o.o. — dane w tys. PLN';
  ws.getCell('A2').value = 'Pozycja';
  ws.getCell('B2').value = 'sty 2027';
  ws.getCell('C2').value = 'lut 2027';
  ws.getCell('D2').value = 'mar 2027';

  // Wiersz przychodów
  ws.getCell('A3').value = 'Przychody ze sprzedaży usług';
  ws.getCell('B3').value = 123.45;
  ws.getCell('C3').value = 130.0;
  ws.getCell('D3').value = 140.0;

  // Koszty ujemne + suma matematyczna
  ws.getCell('A4').value = 'Wynagrodzenia zespołu';
  ws.getCell('B4').value = -40.0;
  ws.getCell('C4').value = -42.0;
  ws.getCell('D4').value = -45.0;

  ws.getCell('A5').value = 'Najem biura';
  ws.getCell('B5').value = -10.0;
  ws.getCell('C5').value = -10.0;
  ws.getCell('D5').value = -10.0;

  ws.getCell('A6').value = 'Razem koszty operacyjne';
  ws.getCell('B6').value = -50.0;
  ws.getCell('C6').value = -52.0;
  ws.getCell('D6').value = -55.0;

  const raw = await wb.xlsx.writeBuffer();
  return raw as ArrayBuffer;
}

describe('Stages C & E — Profiler bez wycieku kwot, Smart Import i limity KV 5/50', () => {
  it('profiluje obcy .xlsx (w tys. PLN, koszty ujemne, suma pośrednia) bez umieszczania kwot w profilu AI i konwertuje do Kontraktu v1.0', async () => {
    const buf = await buildForeignExcelBuffer();
    const wb = await loadRawWorkbookOrCsv(buf, 'Alfa_Budzet_2027.xlsx');
    const analysis = profileWorkbookLocally(wb, 'Alfa_Budzet_2027.xlsx');

    // Prywatność: w profilu wysłanym do AI NIE MA surowych kwot liczbowych
    const serializedProfile = JSON.stringify(analysis.profile);
    expect(serializedProfile).not.toContain('123.45');
    expect(serializedProfile).not.toContain('-40');

    const sheet = analysis.profile.sheets[0];
    expect(sheet.detectedUnitHint).toBe('K_PLN');
    expect(sheet.periodColumns.map((p) => p.normalizedIso)).toEqual([
      '2027-01',
      '2027-02',
      '2027-03',
    ]);
    const subtotalProfileRow = sheet.rows.find((r) => r.label.includes('Razem'));
    expect(subtotalProfileRow?.isLikelySumOfAbove).toBe(true);

    const mapping = buildHeuristicMapping(analysis);
    expect(mapping.unitMultiplier).toBe(1000);
    expect(mapping.expenseSignMode).toBe('ABS');
    const subMapped = mapping.rows.find((r) => r.label.includes('Razem'));
    expect(subMapped?.targetKind).toBe('SUBTOTAL_IGNORE');

    const { bytes } = await buildWorkbookBytesFromImportMapping(analysis, mapping);
    const session = await createFinancialEngineSession(bytes, 'alfa_converted.xlsx');
    try {
      expect(session.baseAudit.contract.valid).toBe(true);
      expect(session.baseAudit.integrity.maxBalanceDiff).toBeLessThan(0.01);
      // Przychód = (123.45 + 130 + 140) * 1000 = 393 450
      expect(session.baseDomain!.pl.byCode.PL_REV_TOTAL.yearValue).toBeCloseTo(393_450, 2);
      // Koszty bez podwójnego liczenia sumy pośredniej: (40+42+45+10+10+10)*1000 = 157 000
      expect(session.baseDomain!.pl.byCode.PL_FIX_TOTAL.yearValue).toBeCloseTo(157_000, 2);
    } finally {
      session.destroy();
    }
  });

  it('wczytuje polski plik CSV (średniki i przecinki dziesiętne) i generuje deterministyczny fingerprint układu', async () => {
    const csv = [
      'Pozycja;2027-01;2027-02',
      'Przychody ze sprzedaży;"100 000,50";110000',
      'Marketing performance;12 500,00;13000',
    ].join('\n');
    const u8 = new TextEncoder().encode(csv);
    const wb = await loadRawWorkbookOrCsv(u8, 'raport.csv');
    const analysis = profileWorkbookLocally(wb, 'raport.csv');

    expect(analysis.sheets[0].rows).toHaveLength(2);
    expect(computeWorkbookLayoutFingerprint(analysis)).toContain('2027-01');

    const mapping = buildHeuristicMapping(analysis);
    const { bytes } = await buildWorkbookBytesFromImportMapping(analysis, mapping);
    const session = await createFinancialEngineSession(bytes, 'raport_csv.xlsx');
    try {
      expect(session.baseDomain!.pl.byCode.PL_REV_TOTAL.yearValue).toBeCloseTo(210_000.5, 2);
      expect(session.baseDomain!.pl.byCode.PL_VAR_TOTAL.yearValue).toBeCloseTo(25_500, 2);
    } finally {
      session.destroy();
    }
  });

  it('egzekwuje twarde limity Cloudflare KV (5 importów / 50 edycji), fail-closed bez KV oraz obejście BYOK', async () => {
    const now = new Date('2027-03-10T12:00:00Z');

    // 1. Fail-closed gdy jest klucz właściciela, ale brak KV
    const noKvRes = await handleAiRequest(
      new Request('https://finpulse.pages.dev/api/ai', {
        method: 'POST',
        body: JSON.stringify({ mode: 'edit', prompt: 'dodaj IT', structure: {} }),
      }),
      { GEMINI_API_KEY: 'owner-secret' },
      fetch,
      now,
    );
    expect(noKvRes.status).toBe(503);

    // 2. Poprawne wywołania inkrementują KV, ale błąd upstream NIE spala limitu
    const kv = createMemoryKv();
    const env = { GEMINI_API_KEY: 'owner-secret', GEMINI_MODEL: 'gemini-2.5-pro', AI_QUOTA: kv };

    const failFetch: typeof fetch = async () =>
      new Response('upstream error', { status: 500 });
    const errRes = await handleAiRequest(
      new Request('https://finpulse.pages.dev/api/ai', {
        method: 'POST',
        body: JSON.stringify({ mode: 'import', profile: { fileName: 'x.xlsx', sheetCount: 1, sheets: [] } }),
      }),
      env,
      failFetch,
      now,
    );
    expect(errRes.status).toBe(502);
    expect(await kv.get('quota:import:2027-03')).toBeNull();

    const okImportFetch: typeof fetch = async () =>
      new Response(
        JSON.stringify({
          candidates: [
            {
              content: {
                parts: [
                  {
                    text: JSON.stringify({
                      sourceFileKind: 'COST_BUDGET',
                      companyName: 'Test Sp. z o.o.',
                      budgetTitle: 'Budżet',
                      currency: 'PLN',
                      unitMultiplier: 1,
                      expenseSignMode: 'AS_IS',
                      primarySheetName: 'Arkusz1',
                      periodHeaders: ['2027-01'],
                      departments: [{ code: 'OPS', name: 'Operacje', headcount: 1, rentWeight: 100 }],
                      categories: [{ code: 'ADM', name: 'Adm', shortName: 'Adm' }],
                      rows: [],
                    }),
                  },
                ],
              },
            },
          ],
        }),
        { status: 200, headers: { 'Content-Type': 'application/json' } },
      );

    for (let i = 0; i < 5; i++) {
      const r = await handleAiRequest(
        new Request('https://finpulse.pages.dev/api/ai', {
          method: 'POST',
          body: JSON.stringify({ mode: 'import', profile: { fileName: 'x.xlsx', sheetCount: 1, sheets: [] } }),
        }),
        env,
        okImportFetch,
        now,
      );
      expect(r.status).toBe(200);
    }

    // 6. wywołanie z kluczem właściciela zostaje zablokowane (429 QUOTA_EXCEEDED)
    const blockedRes = await handleAiRequest(
      new Request('https://finpulse.pages.dev/api/ai', {
        method: 'POST',
        body: JSON.stringify({ mode: 'import', profile: { fileName: 'x.xlsx', sheetCount: 1, sheets: [] } }),
      }),
      env,
      okImportFetch,
      now,
    );
    expect(blockedRes.status).toBe(429);

    // Własny klucz (BYOK) omija limit właściciela i nie dotyka KV
    const byokRes = await handleAiRequest(
      new Request('https://finpulse.pages.dev/api/ai', {
        method: 'POST',
        headers: { 'X-User-Gemini-Key': 'user-byok-key' },
        body: JSON.stringify({ mode: 'import', profile: { fileName: 'x.xlsx', sheetCount: 1, sheets: [] } }),
      }),
      env,
      okImportFetch,
      now,
    );
    expect(byokRes.status).toBe(200);

    // Status kwot + nagłówek Cloudflare Access
    const quotaRes = await handleAiQuotaRequest(
      new Request('https://finpulse.pages.dev/api/ai-quota', {
        headers: { 'Cf-Access-Authenticated-User-Email': 'cfo@firma.pl' },
      }),
      env,
      now,
    );
    const quotaJson = (await quotaRes.json()) as {
      importsUsed: number;
      importsRemaining: number;
      editsLimit: number;
      authenticatedUser: string | null;
    };
    expect(quotaJson.importsUsed).toBe(5);
    expect(quotaJson.importsRemaining).toBe(0);
    expect(quotaJson.editsLimit).toBe(50);
    expect(quotaJson.authenticatedUser).toBe('cfo@firma.pl');
  });
});
