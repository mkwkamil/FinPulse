import { DEFAULT_CATEGORIES } from '@/builder/modelSpec';
import { normalizeCode } from '@/builder/specOps';
import type {
  ImportMapping,
  ImportRowMapping,
  ImportTargetKind,
} from '@/types/ai';
import type { LocalWorkbookAnalysis } from './workbookProfiler';

const SUBTOTAL_RE =
  /\b(razem|suma|og[oó][łl]em|mar[zż]a|ebitda|ebit|ebt|wynik\s+(brutto|netto|operacyjny)|zysk\s+(brutto|netto|ze\s+sprzeda[zż]y)|przep[łl]ywy\s+razem|aktywa\s+razem|pasywa\s+razem|kontrola|total|subtotal|gross\s+profit|net\s+income)\b/i;

const REVENUE_RE =
  /\b(przych[oó]d|przychody|sprzeda[zż]|revenue|sales|turnover|abonament|mrr|arr|us[łl]ugi\s+sprzedane|70\d)\b/i;

const GRANT_RE = /\b(dotacj|pozosta[łl]e\s+przychody\s+operacyjne|subsyd|grant)\b/i;
const CAPEX_RE = /\b(capex|nak[łl]ady\s+inwestycyjne|zakup\s+(maszyn|sprz[eę]tu|[sś]rodk[oó]w\s+trwa[łl]ych))\b/i;

function classifyCategoryAndBehavior(label: string, accountCode?: string): {
  catCode: string;
  behavior: 'FIXED' | 'VARIABLE';
  allocMode: 'DIRECT' | 'HEADCOUNT' | 'RENT';
  confidence: number;
} {
  const txt = `${accountCode ?? ''} ${label}`.toLowerCase();

  if (/\b400\b|amortyzacj|depreciation|amortization/.test(txt)) {
    return { catCode: 'AMO', behavior: 'FIXED', allocMode: 'DIRECT', confidence: 0.9 };
  }
  if (/\b75\d\b|odsetk|prowizj|koszty\s+finans|interest|bank\s+fee|finance\s+cost/.test(txt)) {
    return { catCode: 'FIN', behavior: 'FIXED', allocMode: 'DIRECT', confidence: 0.9 };
  }
  if (/\b40[45]\b|wynagrodzen|p[łl]ac|pensj|zus|premi|benef|szkolen|wages|salary|payroll/.test(txt)) {
    return { catCode: 'PER', behavior: 'FIXED', allocMode: 'HEADCOUNT', confidence: 0.9 };
  }
  if (/surow|materi|towar|cogs|koszt\s+w[łl]asny\s+sprzeda|\b401\b|zu[zż]ycie\s+mater/.test(txt)) {
    return { catCode: 'MAT', behavior: 'VARIABLE', allocMode: 'DIRECT', confidence: 0.85 };
  }
  if (/podwykonaw|przetw[oó]r|produkcj|hosting|chmur|subcontract|manufacturing/.test(txt)) {
    return { catCode: 'PRZ', behavior: 'VARIABLE', allocMode: 'DIRECT', confidence: 0.8 };
  }
  if (/logist|transport|kurier|fulfillment|spedyc|wysy[łl]k|magazyn|shipping|freight/.test(txt)) {
    return { catCode: 'LOG', behavior: 'VARIABLE', allocMode: 'DIRECT', confidence: 0.85 };
  }
  if (/marketing|reklam|performance|google\s+ads|meta\s+ads|targi|sprzeda[zż]|prowizj.*handl/.test(txt)) {
    return { catCode: 'MKS', behavior: 'VARIABLE', allocMode: 'DIRECT', confidence: 0.8 };
  }
  if (/najem|czynsz|biur|media|energ|pr[aą]d|licencj|oprogram|księgow|doradz|us[łl]ug.*obce|\b402\b|rent|office|software/.test(txt)) {
    return {
      catCode: 'ADM',
      behavior: 'FIXED',
      allocMode: /najem|czynsz|powierzch|biur|rent/.test(txt) ? 'RENT' : 'DIRECT',
      confidence: 0.8,
    };
  }

  return { catCode: 'ADM', behavior: 'FIXED', allocMode: 'DIRECT', confidence: 0.55 };
}

export function buildHeuristicMapping(analysis: LocalWorkbookAnalysis): ImportMapping {
  // Wybierz arkusz główny z największą liczbą wierszy danych i okresów
  const rankedSheets = [...analysis.sheets].sort((a, b) => {
    const scoreA = a.rows.length * 2 + a.periodColumns.length * 5;
    const scoreB = b.rows.length * 2 + b.periodColumns.length * 5;
    return scoreB - scoreA;
  });
  const primary = rankedSheets[0];

  const periodHeaders =
    primary && primary.periodColumns.length > 0
      ? primary.periodColumns.map(
          (p, i) =>
            p.normalizedIso ??
            `2027-${String((i % 12) + 1).padStart(2, '0')}`,
        )
      : Array.from({ length: 12 }, (_, i) => `2027-${String(i + 1).padStart(2, '0')}`);

  const unitMultiplier: 1 | 1000 = analysis.sheets.some(
    (s) => s.detectedUnitHint === 'K_PLN',
  )
    ? 1000
    : 1;

  // Wykryj czy koszty są przeważnie ujemne
  let negCosts = 0;
  let posCosts = 0;
  for (const s of analysis.sheets) {
    for (const r of s.rows) {
      if (r.isLikelySumOfAbove || SUBTOTAL_RE.test(r.label) || REVENUE_RE.test(r.label)) {
        continue;
      }
      if (r.signPattern === 'NEGATIVE') negCosts++;
      else if (r.signPattern === 'POSITIVE') posCosts++;
    }
  }
  const expenseSignMode = negCosts > posCosts ? 'ABS' : 'AS_IS';

  // Zbierz ewentualne działy z secondaryLabel albo arkuszy
  const deptPalette = ['#3987e5', '#199e70', '#d95926', '#9085e9', '#d55181', '#0ea5e9'];
  const deptMap = new Map<string, { code: string; name: string }>();

  for (const s of analysis.sheets) {
    for (const r of s.rows) {
      if (r.secondaryLabel && r.secondaryLabel.length >= 2 && r.secondaryLabel.length <= 28) {
        const code = normalizeCode(r.secondaryLabel, 'DZ');
        if (!deptMap.has(code)) {
          deptMap.set(code, { code, name: r.secondaryLabel });
        }
      }
    }
  }

  if (deptMap.size === 0) {
    deptMap.set('OPS', { code: 'OPS', name: 'Operacje' });
    deptMap.set('ADM', { code: 'ADM', name: 'Administracja i Zarząd' });
  }

  const departments = Array.from(deptMap.values()).map((d, idx) => ({
    code: d.code,
    name: d.name,
    colorHex: deptPalette[idx % deptPalette.length],
    headcount: 1,
    rentWeight: idx === 0 ? 60 : Math.max(10, Math.round(40 / Math.max(1, deptMap.size - 1))),
  }));

  const defaultDeptCode = departments[0]?.code ?? 'OPS';
  const admDeptCode =
    departments.find((d) => /adm|zarz|biur|fin/i.test(d.name))?.code ?? defaultDeptCode;

  const rows: ImportRowMapping[] = [];
  let revCount = 0;
  let costCount = 0;

  for (const sheet of analysis.sheets) {
    for (const r of sheet.rows) {
      if (r.nonZeroCount === 0) {
        rows.push({
          sheetName: sheet.sheetName,
          rowNumber: r.rowNumber,
          label: r.label,
          targetKind: 'IGNORE',
          catCode: 'ADM',
          behavior: 'FIXED',
          allocMode: 'DIRECT',
          deptCode: defaultDeptCode,
          confidence: 0.9,
          note: 'Wiersz zerowy / nagłówek sekcji',
        });
        continue;
      }

      let targetKind: ImportTargetKind = 'COST_LINE';
      let confidence = 0.75;
      let note: string | undefined;

      if (r.isLikelySumOfAbove || SUBTOTAL_RE.test(r.label)) {
        targetKind = 'SUBTOTAL_IGNORE';
        confidence = r.isLikelySumOfAbove && SUBTOTAL_RE.test(r.label) ? 0.98 : 0.85;
        note = r.isLikelySumOfAbove
          ? 'Wykryto matematycznie jako sumę wierszy powyżej'
          : 'Etykieta wskazuje na sumę pośrednią / wynik';
      } else if (GRANT_RE.test(r.label)) {
        targetKind = 'GRANT_OTHER_OP';
        confidence = 0.85;
      } else if (CAPEX_RE.test(r.label)) {
        targetKind = 'CAPEX';
        confidence = 0.85;
      } else if (REVENUE_RE.test(r.label)) {
        targetKind = 'REVENUE';
        confidence = 0.9;
        revCount++;
      } else {
        targetKind = 'COST_LINE';
        costCount++;
      }

      const cls = classifyCategoryAndBehavior(r.label, r.accountCode);
      if (targetKind === 'COST_LINE') {
        confidence = Math.min(confidence, cls.confidence);
      }

      const rowDept =
        r.secondaryLabel && deptMap.has(normalizeCode(r.secondaryLabel, 'DZ'))
          ? normalizeCode(r.secondaryLabel, 'DZ')
          : cls.catCode === 'ADM' || cls.catCode === 'FIN'
            ? admDeptCode
            : defaultDeptCode;

      rows.push({
        sheetName: sheet.sheetName,
        rowNumber: r.rowNumber,
        label: r.label,
        targetKind,
        catCode: cls.catCode,
        behavior: cls.behavior,
        allocMode: cls.allocMode,
        deptCode: rowDept,
        confidence,
        note,
      });
    }
  }

  const cleanCompany = analysis.fileName
    .replace(/\.(xlsx|xlsm|csv)$/i, '')
    .replace(/[_-]+/g, ' ')
    .trim();

  return {
    sourceFileKind: revCount > 0 && costCount > 0 ? 'PL_ONLY' : 'COST_BUDGET',
    companyName: cleanCompany || 'Importowany model',
    budgetTitle: `Budżet ${periodHeaders.length}M (Smart Import)`,
    currency: 'PLN',
    unitMultiplier,
    expenseSignMode,
    primarySheetName: primary?.sheetName ?? analysis.sheets[0]?.sheetName ?? 'Arkusz1',
    periodHeaders,
    departments,
    categories: DEFAULT_CATEGORIES.map((c) => ({
      code: c.code,
      name: c.name,
      shortName: c.shortName,
    })),
    rows,
    detectedBy: 'HEURISTIC',
    summary: `Rozpoznano lokalnie ${revCount} linii przychodów oraz ${costCount} pozycji kosztów.`,
  };
}
