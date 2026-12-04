import { customLineSlug } from './buildBetaWorkbook';
import type {
  AllocRuleMode,
  AnyModelSpec,
  BetaAssumptions,
  BetaModelSpec,
  CustomCostCalcMode,
  SpecCategory,
  SpecCustomCostLine,
  SpecDepartment,
  SpecMetadata,
  SpecProduct,
} from './modelSpec';
import { BETA_STANDARD_LINE_CODES } from './modelSpec';

export type SpecOperation =
  | {
      type: 'ADD_DEPARTMENT';
      code: string;
      name: string;
      colorHex?: string;
      headcount?: number;
      rentWeight?: number;
      hasHeadcount?: boolean;
      hasRentWeight?: boolean;
      notes?: string;
    }
  | {
      type: 'UPDATE_DEPARTMENT';
      code: string;
      patch: Partial<Omit<SpecDepartment, 'code'>>;
    }
  | {
      type: 'REMOVE_DEPARTMENT';
      code: string;
      reallocateToCode?: string;
    }
  | {
      type: 'ADD_CATEGORY';
      code: string;
      name: string;
      shortName?: string;
      sortOrder?: number;
    }
  | {
      type: 'ADD_COST_LINE';
      code?: string;
      name: string;
      catCode: string;
      behavior: 'FIXED' | 'VARIABLE';
      calcMode: CustomCostCalcMode;
      amount: number;
      monthlyAmounts?: number[];
      allocMode: AllocRuleMode;
      weights?: Record<string, number>;
      targetDeptCode?: string;
      hasOwnSlider?: boolean;
    }
  | {
      type: 'UPDATE_COST_LINE';
      code: string;
      patch: Partial<
        Pick<
          SpecCustomCostLine,
          'name' | 'catCode' | 'behavior' | 'calcMode' | 'amount' | 'monthlyAmounts' | 'allocMode' | 'weights' | 'hasOwnSlider'
        >
      >;
    }
  | {
      type: 'REMOVE_COST_LINE';
      code: string;
    }
  | {
      type: 'SET_ALLOCATION_WEIGHTS';
      lineCode: string;
      allocMode: AllocRuleMode;
      weights?: Record<string, number>;
    }
  | {
      type: 'SET_ASSUMPTION';
      key: keyof BetaAssumptions | 'citRate' | 'ovLimit' | 'minCash';
      value: number;
    }
  | {
      type: 'SET_RAW_PRICES_Q';
      q1?: number;
      q2?: number;
      q3?: number;
      q4?: number;
    }
  | {
      type: 'ADD_PRODUCT';
      code?: string;
      name: string;
      annualVolume: number;
      unit?: string;
      netPrice: number;
      active?: boolean;
    }
  | {
      type: 'UPDATE_PRODUCT';
      code: string;
      patch: Partial<Pick<SpecProduct, 'name' | 'annualVolume' | 'netPrice' | 'unit' | 'active'>>;
    }
  | {
      type: 'REMOVE_PRODUCT';
      code: string;
    }
  | {
      type: 'UPDATE_METADATA';
      patch: Partial<Pick<SpecMetadata, 'companyName' | 'budgetTitle' | 'currency'>>;
    };

const DEFAULT_DEPT_PALETTE = [
  '#0ea5e9',
  '#8b5cf6',
  '#ec4899',
  '#14b8a6',
  '#f59e0b',
  '#6366f1',
  '#10b981',
  '#f97316',
];

export function normalizeCode(raw: string, fallbackPrefix = 'ITEM'): string {
  const ascii = raw
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/ł/gi, 'l')
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
  return (ascii || fallbackPrefix).slice(0, 24);
}

export function normalizeWeights(
  weights: Record<string, number> | undefined,
  deptCodes: string[],
  fallbackDeptCode?: string,
): Record<string, number> {
  const clean: Record<string, number> = {};
  for (const dc of deptCodes) {
    clean[dc] = Math.max(0, Number(weights?.[dc] ?? 0) || 0);
  }
  const sum = Object.values(clean).reduce((a, b) => a + b, 0);
  if (sum > 1e-6) {
    for (const dc of deptCodes) {
      clean[dc] = clean[dc] / sum;
    }
    return clean;
  }
  const target =
    fallbackDeptCode && deptCodes.includes(fallbackDeptCode)
      ? fallbackDeptCode
      : deptCodes[0];
  if (target) clean[target] = 1;
  return clean;
}

export function cloneSpec<T extends AnyModelSpec>(spec: T): T {
  return JSON.parse(JSON.stringify(spec)) as T;
}

const ASSUMPTION_LABELS_PL: Record<string, { label: string; kind: 'pct' | 'pln' | 'days' | 'month' | 'num' }> = {
  citRate: { label: 'Stawka CIT', kind: 'pct' },
  ovLimit: { label: 'Limit kredytu w rachunku (overdraft)', kind: 'pln' },
  ovMargin: { label: 'Marża overdraftu', kind: 'pct' },
  minCash: { label: 'Minimalna gotówka', kind: 'pln' },
  dsoB2b: { label: 'Termin płatności B2B (DSO)', kind: 'days' },
  dsoOnline: { label: 'Termin płatności Online (DSO)', kind: 'days' },
  dpoRaw: { label: 'Termin płatności surowca (DPO)', kind: 'days' },
  avgWage: { label: 'Średnie wynagrodzenie brutto / etat', kind: 'pln' },
  zusRate: { label: 'Narzut ZUS pracodawcy', kind: 'pct' },
  rentMonthly: { label: 'Czynsz i najem miesięczny', kind: 'pln' },
  salesFixedMonthly: { label: 'Koszty stałe sprzedaży / mies.', kind: 'pln' },
  otherFixedMonthly: { label: 'Pozostałe koszty stałe / mies.', kind: 'pln' },
  mktPerfRate: { label: 'Marketing performance (% przych.)', kind: 'pct' },
  subcontractRate: { label: 'Podwykonawcy (% przych.)', kind: 'pct' },
  procCost: { label: 'Koszt przetwórstwa / kg', kind: 'pln' },
  onlineShare: { label: 'Udział sprzedaży Online', kind: 'pct' },
  exportShare: { label: 'Udział eksportu', kind: 'pct' },
  q4Share: { label: 'Udział Q4 w sprzedaży', kind: 'pct' },
  capexAmount: { label: 'Nakłady inwestycyjne (CAPEX)', kind: 'pln' },
  capexMonth: { label: 'Miesiąc realizacji CAPEX', kind: 'month' },
  loanAmount: { label: 'Kwota kredytu inwestycyjnego', kind: 'pln' },
  loanMargin: { label: 'Marża kredytu inwestycyjnego', kind: 'pct' },
  wibor3m: { label: 'WIBOR 3M', kind: 'pct' },
  wibor1m: { label: 'WIBOR 1M', kind: 'pct' },
};

function formatAssumptionValue(key: string, value: number): string {
  const meta = ASSUMPTION_LABELS_PL[key];
  if (!meta) return String(value);
  if (meta.kind === 'pct') return `${(value * 100).toFixed(2).replace(/\.?0+$/, '')}%`;
  if (meta.kind === 'days') return `${value} dni`;
  if (meta.kind === 'month') return `miesiąc ${Math.round(value)}`;
  if (meta.kind === 'pln') return `${value.toLocaleString('pl-PL')} PLN`;
  return String(value);
}

export function describeSpecOperation(op: SpecOperation): string {
  switch (op.type) {
    case 'ADD_DEPARTMENT':
      return `Dodaj dział ${op.name} (${normalizeCode(op.code, 'DEPT')}), etaty: ${op.headcount ?? 0}, najem: ${op.rentWeight ?? 0}`;
    case 'UPDATE_DEPARTMENT': {
      const parts: string[] = [];
      if (op.patch.name !== undefined) parts.push(`nazwa: ${op.patch.name}`);
      if (op.patch.headcount !== undefined) parts.push(`etaty: ${op.patch.headcount}`);
      if (op.patch.rentWeight !== undefined) parts.push(`najem: ${op.patch.rentWeight}`);
      return `Zmień dział ${op.code}${parts.length > 0 ? ` (${parts.join(', ')})` : ''}`;
    }
    case 'REMOVE_DEPARTMENT':
      return `Usuń dział ${op.code}${op.reallocateToCode ? ` (przenieś wagi na ${op.reallocateToCode})` : ''}`;
    case 'ADD_CATEGORY':
      return `Dodaj kategorię kosztów ${op.name} (${normalizeCode(op.code, 'CAT')})`;
    case 'ADD_COST_LINE': {
      const unit =
        op.calcMode === 'PCT_OF_REVENUE'
          ? `${(op.amount * 100).toFixed(1)}% przychodów`
          : op.calcMode === 'ANNUAL_SPREAD'
            ? `${op.amount.toLocaleString('pl-PL')} / rok`
            : op.calcMode === 'MONTHLY_SERIES'
              ? (() => {
                  const arr = op.monthlyAmounts ?? [];
                  const nonZero = arr
                    .map((v, i) => ({ v, m: i + 1 }))
                    .filter((x) => Math.abs(x.v) > 1e-6);
                  if (nonZero.length === 1) {
                    return `${nonZero[0].v.toLocaleString('pl-PL')} jednorazowo w mies. ${nonZero[0].m}`;
                  }
                  if (nonZero.length > 1) {
                    const first = nonZero[0].m;
                    const last = nonZero[nonZero.length - 1].m;
                    const allSame = nonZero.every((x) => Math.abs(x.v - nonZero[0].v) < 1e-6);
                    if (allSame && last - first + 1 === nonZero.length) {
                      return `${nonZero[0].v.toLocaleString('pl-PL')} / mies. (mies. ${first}–${last})`;
                    }
                    const total = nonZero.reduce((s, x) => s + x.v, 0);
                    return `harmonogram ${total.toLocaleString('pl-PL')} / rok`;
                  }
                  return 'seria miesięczna';
                })()
              : `${op.amount.toLocaleString('pl-PL')} / mies.`;
      const alloc =
        op.allocMode === 'HEADCOUNT'
          ? 'wg obsady'
          : op.allocMode === 'RENT'
            ? 'wg najmu'
            : op.targetDeptCode
              ? `100% na ${op.targetDeptCode}`
              : 'wg wag ręcznych';
      return `Dodaj koszt "${op.name}" (${unit}, kat. ${op.catCode}, ${op.behavior === 'FIXED' ? 'stały' : 'zmienny'}, alokacja: ${alloc})`;
    }
    case 'UPDATE_COST_LINE':
      return `Zaktualizuj pozycję kosztów ${op.code}`;
    case 'REMOVE_COST_LINE':
      return `Usuń pozycję kosztów ${op.code}`;
    case 'SET_ALLOCATION_WEIGHTS':
      return `Zmień alokację dla ${op.lineCode} (${op.allocMode})`;
    case 'SET_ASSUMPTION': {
      const keyStr = String(op.key);
      const label = ASSUMPTION_LABELS_PL[keyStr]?.label ?? keyStr;
      return `Ustaw założenie: ${label} = ${formatAssumptionValue(keyStr, op.value)}`;
    }
    case 'SET_RAW_PRICES_Q': {
      const parts: string[] = [];
      if (op.q1 !== undefined) parts.push(`Q1: ${op.q1.toLocaleString('pl-PL')} PLN/kg`);
      if (op.q2 !== undefined) parts.push(`Q2: ${op.q2.toLocaleString('pl-PL')} PLN/kg`);
      if (op.q3 !== undefined) parts.push(`Q3: ${op.q3.toLocaleString('pl-PL')} PLN/kg`);
      if (op.q4 !== undefined) parts.push(`Q4: ${op.q4.toLocaleString('pl-PL')} PLN/kg`);
      return `Ustaw ceny surowca S (${parts.join(', ')})`;
    }
    case 'ADD_PRODUCT':
      return `Dodaj produkt "${op.name}" (${op.annualVolume.toLocaleString('pl-PL')} ${op.unit ?? 'kg'}/rok × ${op.netPrice.toLocaleString('pl-PL')} PLN)`;
    case 'UPDATE_PRODUCT': {
      const parts: string[] = [];
      if (op.patch.name !== undefined) parts.push(`nazwa: ${op.patch.name}`);
      if (op.patch.annualVolume !== undefined) {
        parts.push(`wolumen: ${op.patch.annualVolume.toLocaleString('pl-PL')} ${op.patch.unit ?? 'kg'}/rok`);
      }
      if (op.patch.netPrice !== undefined) {
        parts.push(`cena: ${op.patch.netPrice.toLocaleString('pl-PL')} PLN`);
      }
      return `Zmień produkt ${op.code}${parts.length > 0 ? ` (${parts.join(', ')})` : ''}`;
    }
    case 'REMOVE_PRODUCT':
      return `Usuń produkt ${op.code}`;
    case 'UPDATE_METADATA': {
      const parts: string[] = [];
      if (op.patch.companyName) parts.push(`spółka: "${op.patch.companyName}"`);
      if (op.patch.budgetTitle) parts.push(`tytuł: "${op.patch.budgetTitle}"`);
      if (op.patch.currency) parts.push(`waluta: ${op.patch.currency}`);
      return `Zmień opis modelu${parts.length > 0 ? ` (${parts.join(', ')})` : ''}`;
    }
  }
}

export function applySpecOperations(
  baseSpec: AnyModelSpec,
  ops: SpecOperation[],
): { nextSpec: AnyModelSpec; appliedSummaries: string[]; warnings: string[] } {
  const next = cloneSpec(baseSpec);
  const appliedSummaries: string[] = [];
  const warnings: string[] = [];

  for (const op of ops) {
    switch (op.type) {
      case 'ADD_DEPARTMENT': {
        const code = normalizeCode(op.code || op.name, 'DEPT');
        if (next.departments.some((d) => d.code === code)) {
          throw new Error(`Dział o kodzie "${code}" już istnieje w modelu.`);
        }
        const colorHex =
          op.colorHex && /^#[0-9a-f]{6}$/i.test(op.colorHex)
            ? op.colorHex
            : DEFAULT_DEPT_PALETTE[next.departments.length % DEFAULT_DEPT_PALETTE.length];
        const headcount = Math.max(0, Math.round(op.headcount ?? 0));
        const rentWeight = Math.max(0, Number(op.rentWeight ?? 0) || 0);
        const dept: SpecDepartment = {
          code,
          name: op.name.trim() || code,
          colorHex,
          hasHeadcount: op.hasHeadcount ?? (headcount > 0 || true),
          headcount,
          hasRentWeight: op.hasRentWeight ?? (rentWeight > 0 || true),
          rentWeight,
          notes: op.notes ?? '',
        };
        // Wstawiamy przed 'FIN' jeśli istnieje (jak w konwencji BETA) lub na końcu
        const finIdx = next.departments.findIndex((d) => d.code === 'FIN');
        if (finIdx >= 0) {
          next.departments.splice(finIdx, 0, dept);
        } else {
          next.departments.push(dept);
        }
        appliedSummaries.push(describeSpecOperation({ ...op, code }));
        break;
      }

      case 'UPDATE_DEPARTMENT': {
        const dept = next.departments.find((d) => d.code === op.code);
        if (!dept) throw new Error(`Nie znaleziono działu "${op.code}".`);
        if (op.patch.name !== undefined) dept.name = op.patch.name.trim() || dept.name;
        if (op.patch.colorHex !== undefined) dept.colorHex = op.patch.colorHex;
        if (op.patch.hasHeadcount !== undefined) dept.hasHeadcount = op.patch.hasHeadcount;
        if (op.patch.headcount !== undefined) dept.headcount = Math.max(0, Math.round(op.patch.headcount));
        if (op.patch.hasRentWeight !== undefined) dept.hasRentWeight = op.patch.hasRentWeight;
        if (op.patch.rentWeight !== undefined) dept.rentWeight = Math.max(0, op.patch.rentWeight);
        if (op.patch.notes !== undefined) dept.notes = op.patch.notes;
        appliedSummaries.push(describeSpecOperation(op));
        break;
      }

      case 'REMOVE_DEPARTMENT': {
        if (next.departments.length <= 1) {
          throw new Error('Model musi posiadać co najmniej jeden dział.');
        }
        const idx = next.departments.findIndex((d) => d.code === op.code);
        if (idx < 0) throw new Error(`Nie znaleziono działu "${op.code}".`);
        const remainingCodes = next.departments
          .filter((d) => d.code !== op.code)
          .map((d) => d.code);
        const fallback =
          op.reallocateToCode && remainingCodes.includes(op.reallocateToCode)
            ? op.reallocateToCode
            : remainingCodes[0];

        next.departments.splice(idx, 1);

        const reallocateWeights = (w: Record<string, number>) => {
          const oldVal = w[op.code] ?? 0;
          delete w[op.code];
          if (oldVal > 0 && fallback) {
            w[fallback] = (w[fallback] ?? 0) + oldVal;
          }
          return normalizeWeights(w, remainingCodes, fallback);
        };

        if (next.kind === 'BETA') {
          for (const stdCode of BETA_STANDARD_LINE_CODES) {
            const ov = next.standardAllocOverrides[stdCode];
            if (ov && ov.allocMode === 'DIRECT') {
              ov.weights = reallocateWeights({ ...ov.weights });
            }
          }
          for (const cl of next.customCostLines) {
            if (cl.allocMode === 'DIRECT') {
              cl.weights = reallocateWeights({ ...cl.weights });
            }
          }
          next.presets = next.presets.filter(
            (p) => !p.sliderId.endsWith(`:${op.code}`),
          );
        } else {
          for (const cl of next.costLines) {
            if (cl.allocMode === 'DIRECT') {
              cl.weights = reallocateWeights({ ...cl.weights });
            }
          }
        }
        appliedSummaries.push(describeSpecOperation(op));
        break;
      }

      case 'ADD_CATEGORY': {
        const code = normalizeCode(op.code || op.name, 'CAT');
        if (next.categories.some((c) => c.code === code)) {
          throw new Error(`Kategoria o kodzie "${code}" już istnieje.`);
        }
        const maxSort = next.categories.reduce((mx, c) => Math.max(mx, c.sortOrder), 0);
        const cat: SpecCategory = {
          code,
          name: op.name.trim() || code,
          shortName: (op.shortName ?? op.name).trim() || code,
          sortOrder: op.sortOrder ?? maxSort + 10,
        };
        next.categories.push(cat);
        appliedSummaries.push(describeSpecOperation({ ...op, code }));
        break;
      }

      case 'ADD_COST_LINE': {
        const deptCodes = next.departments.map((d) => d.code);
        const catExists = next.categories.some((c) => c.code === op.catCode);
        const catCode = catExists ? op.catCode : (next.categories[0]?.code ?? 'ADM');
        if (!catExists) {
          warnings.push(`Kategoria "${op.catCode}" nie istnieje — przypisano "${catCode}".`);
        }

        const existingCodes = new Set(
          next.kind === 'BETA'
            ? [...BETA_STANDARD_LINE_CODES, ...next.customCostLines.map((c) => c.code)]
            : next.costLines.map((c) => c.code),
        );
        const rawSlug = customLineSlug(op.code || op.name);
        let code = next.kind === 'BETA' ? `COST_CUST_${rawSlug}` : `COST_${rawSlug}`;
        let suffix = 2;
        while (existingCodes.has(code)) {
          code = next.kind === 'BETA' ? `COST_CUST_${rawSlug}_${suffix}` : `COST_${rawSlug}_${suffix}`;
          suffix++;
        }

        let initialWeights: Record<string, number> = {};
        if (op.allocMode === 'DIRECT') {
          if (op.weights && Object.keys(op.weights).length > 0) {
            initialWeights = normalizeWeights(op.weights, deptCodes, op.targetDeptCode);
          } else {
            const target =
              op.targetDeptCode && deptCodes.includes(op.targetDeptCode)
                ? op.targetDeptCode
                : deptCodes[0];
            initialWeights = normalizeWeights(
              target ? { [target]: 1 } : {},
              deptCodes,
              target,
            );
          }
        }

        const periodLen = next.metadata.periodHeaders.length;
        const monthlyAmounts =
          op.calcMode === 'MONTHLY_SERIES'
            ? Array.from({ length: periodLen }, (_, i) => Number(op.monthlyAmounts?.[i] ?? op.amount) || 0)
            : undefined;

        const newLine: SpecCustomCostLine = {
          code,
          name: op.name.trim() || code,
          catCode,
          behavior: op.behavior,
          calcMode: op.calcMode,
          amount: Number(op.amount) || 0,
          monthlyAmounts,
          allocMode: op.allocMode,
          weights: initialWeights,
          hasOwnSlider: op.hasOwnSlider ?? true,
        };

        if (next.kind === 'BETA') {
          next.customCostLines.push(newLine);
        } else {
          next.costLines.push(newLine);
        }
        appliedSummaries.push(describeSpecOperation(op));
        break;
      }

      case 'UPDATE_COST_LINE': {
        const list = next.kind === 'BETA' ? next.customCostLines : next.costLines;
        const line = list.find((c) => c.code === op.code);
        if (!line) {
          throw new Error(`Nie znaleziono edytowalnej pozycji kosztów "${op.code}".`);
        }
        const deptCodes = next.departments.map((d) => d.code);
        if (op.patch.name !== undefined) line.name = op.patch.name.trim() || line.name;
        if (op.patch.catCode !== undefined && next.categories.some((c) => c.code === op.patch.catCode)) {
          line.catCode = op.patch.catCode;
        }
        if (op.patch.behavior !== undefined) line.behavior = op.patch.behavior;
        if (op.patch.calcMode !== undefined) line.calcMode = op.patch.calcMode;
        if (op.patch.amount !== undefined) line.amount = Number(op.patch.amount) || 0;
        if (op.patch.monthlyAmounts !== undefined) line.monthlyAmounts = [...op.patch.monthlyAmounts];
        if (op.patch.allocMode !== undefined) line.allocMode = op.patch.allocMode;
        if (op.patch.weights !== undefined && line.allocMode === 'DIRECT') {
          line.weights = normalizeWeights(op.patch.weights, deptCodes);
        }
        if (op.patch.hasOwnSlider !== undefined) line.hasOwnSlider = op.patch.hasOwnSlider;
        appliedSummaries.push(describeSpecOperation(op));
        break;
      }

      case 'REMOVE_COST_LINE': {
        if (next.kind === 'BETA') {
          const idx = next.customCostLines.findIndex((c) => c.code === op.code);
          if (idx < 0) {
            throw new Error(`Standardowych pozycji modelu BETA ("${op.code}") nie można usunąć — możesz zmienić ich kwoty lub wagi alokacji.`);
          }
          next.customCostLines.splice(idx, 1);
        } else {
          if (next.costLines.length <= 1) {
            throw new Error('Model musi mieć co najmniej jedną pozycję kosztów.');
          }
          const idx = next.costLines.findIndex((c) => c.code === op.code);
          if (idx < 0) throw new Error(`Nie znaleziono pozycji kosztów "${op.code}".`);
          next.costLines.splice(idx, 1);
        }
        appliedSummaries.push(describeSpecOperation(op));
        break;
      }

      case 'SET_ALLOCATION_WEIGHTS': {
        const deptCodes = next.departments.map((d) => d.code);
        const normWeights =
          op.allocMode === 'DIRECT'
            ? normalizeWeights(op.weights, deptCodes)
            : {};

        if (next.kind === 'BETA') {
          if (
            (BETA_STANDARD_LINE_CODES as readonly string[]).includes(op.lineCode)
          ) {
            next.standardAllocOverrides[op.lineCode] = {
              allocMode: op.allocMode,
              weights: normWeights,
            };
          } else {
            const cl = next.customCostLines.find((c) => c.code === op.lineCode);
            if (!cl) throw new Error(`Nie znaleziono linii "${op.lineCode}".`);
            cl.allocMode = op.allocMode;
            cl.weights = normWeights;
          }
        } else {
          const cl = next.costLines.find((c) => c.code === op.lineCode);
          if (!cl) throw new Error(`Nie znaleziono linii "${op.lineCode}".`);
          cl.allocMode = op.allocMode;
          cl.weights = normWeights;
        }
        appliedSummaries.push(describeSpecOperation(op));
        break;
      }

      case 'SET_ASSUMPTION': {
        if (next.kind === 'BETA') {
          if (op.key in next.assumptions && op.key !== 'rawPricesQ') {
            const val =
              op.key === 'capexMonth' || op.key === 'loanFirstRepMonth'
                ? Math.max(1, Math.min(12, Math.round(op.value)))
                : op.value;
            (next.assumptions as unknown as Record<string, number>)[op.key] = val;
          } else {
            throw new Error(`Nieznane założenie BETA: "${String(op.key)}".`);
          }
        } else {
          if (op.key === 'citRate') next.nonOperating.citRate = op.value;
          else if (op.key === 'ovLimit') next.nonOperating.ovLimit = op.value;
          else if (op.key === 'minCash') next.nonOperating.minCash = op.value;
          else {
            warnings.push(`Założenie "${String(op.key)}" dotyczy tylko modelu produkcyjnego BETA.`);
          }
        }
        appliedSummaries.push(describeSpecOperation(op));
        break;
      }

      case 'SET_RAW_PRICES_Q': {
        if (next.kind === 'BETA') {
          const cur = [...next.assumptions.rawPricesQ] as [number, number, number, number];
          if (op.q1 !== undefined) cur[0] = Math.max(0, Number(op.q1) || 0);
          if (op.q2 !== undefined) cur[1] = Math.max(0, Number(op.q2) || 0);
          if (op.q3 !== undefined) cur[2] = Math.max(0, Number(op.q3) || 0);
          if (op.q4 !== undefined) cur[3] = Math.max(0, Number(op.q4) || 0);
          next.assumptions.rawPricesQ = cur;
        } else {
          warnings.push('Ceny kwartalne surowca S dotyczą tylko modelu produkcyjnego BETA.');
        }
        appliedSummaries.push(describeSpecOperation(op));
        break;
      }

      case 'ADD_PRODUCT': {
        if (next.kind === 'BETA') {
          const rawSlug = normalizeCode(
            (op.code || op.name).replace(/^PROD_/i, '').replace(/^PRODUKT[\s_-]+/i, ''),
            'NEW',
          );
          let code = `PROD_${rawSlug}`;
          let idx = 2;
          while (next.products.some((p) => p.code === code)) {
            code = `PROD_${rawSlug}_${idx++}`;
          }
          next.products.push({
            code,
            name: op.name.trim() || code,
            annualVolume: Math.max(0, Number(op.annualVolume) || 0),
            unit: op.unit?.trim() || 'kg',
            netPrice: Math.max(0, Number(op.netPrice) || 0),
            active: op.active ?? true,
          });
        } else {
          const annualRev = (Number(op.annualVolume) || 0) * (Number(op.netPrice) || 0);
          const P = next.metadata.periodHeaders.length;
          const code = `REV_${normalizeCode(op.code || op.name, 'PROD')}`;
          next.revenueLines.push({
            code,
            name: op.name.trim() || code,
            monthlyAmounts: Array.from({ length: P }, () => annualRev / Math.max(1, P)),
          });
        }
        appliedSummaries.push(describeSpecOperation(op));
        break;
      }

      case 'UPDATE_PRODUCT': {
        if (next.kind === 'BETA') {
          const prod = next.products.find(
            (p) =>
              p.code.toUpperCase() === op.code.toUpperCase() ||
              p.name.toLowerCase() === op.code.toLowerCase(),
          );
          if (!prod) throw new Error(`Nie znaleziono produktu "${op.code}".`);
          if (op.patch.name !== undefined && op.patch.name.trim()) {
            prod.name = op.patch.name.trim();
          }
          if (op.patch.annualVolume !== undefined) {
            prod.annualVolume = Math.max(0, Number(op.patch.annualVolume) || 0);
          }
          if (op.patch.netPrice !== undefined) {
            prod.netPrice = Math.max(0, Number(op.patch.netPrice) || 0);
          }
          if (op.patch.unit !== undefined && op.patch.unit.trim()) {
            prod.unit = op.patch.unit.trim();
          }
          if (op.patch.active !== undefined) {
            prod.active = Boolean(op.patch.active);
          }
        } else {
          const rl = next.revenueLines.find(
            (r) => r.code.toUpperCase() === op.code.toUpperCase(),
          );
          if (!rl) throw new Error(`Nie znaleziono linii przychodów "${op.code}".`);
          if (op.patch.name !== undefined && op.patch.name.trim()) {
            rl.name = op.patch.name.trim();
          }
          if (op.patch.annualVolume !== undefined && op.patch.netPrice !== undefined) {
            const annualRev = Math.max(0, Number(op.patch.annualVolume) * Number(op.patch.netPrice));
            const P = rl.monthlyAmounts.length || 12;
            rl.monthlyAmounts = Array.from({ length: P }, () => annualRev / P);
          }
        }
        appliedSummaries.push(describeSpecOperation(op));
        break;
      }

      case 'REMOVE_PRODUCT': {
        if (next.kind === 'BETA') {
          if (next.products.length <= 1) {
            throw new Error('Model musi posiadać co najmniej jeden produkt.');
          }
          const idx = next.products.findIndex((p) => p.code === op.code);
          if (idx < 0) throw new Error(`Nie znaleziono produktu "${op.code}".`);
          next.products.splice(idx, 1);
        } else {
          if (next.revenueLines.length <= 1) {
            throw new Error('Model musi posiadać co najmniej jedną linię przychodów.');
          }
          const idx = next.revenueLines.findIndex((r) => r.code === op.code);
          if (idx < 0) throw new Error(`Nie znaleziono linii przychodów "${op.code}".`);
          next.revenueLines.splice(idx, 1);
        }
        appliedSummaries.push(describeSpecOperation(op));
        break;
      }

      case 'UPDATE_METADATA': {
        if (op.patch.companyName !== undefined) {
          next.metadata.companyName = op.patch.companyName.trim() || next.metadata.companyName;
        }
        if (op.patch.budgetTitle !== undefined) {
          next.metadata.budgetTitle = op.patch.budgetTitle.trim() || next.metadata.budgetTitle;
        }
        if (op.patch.currency !== undefined) {
          next.metadata.currency = op.patch.currency.trim() || next.metadata.currency;
        }
        appliedSummaries.push(describeSpecOperation(op));
        break;
      }
    }
  }

  // Walidacja spójności po wszystkich operacjach: przy pustym najmie upewnij się, że żadna linia nie ma mode RENT
  const totalRent = next.departments.reduce((s, d) => s + (d.hasRentWeight ? d.rentWeight : 0), 0);
  const totalHc = next.departments.reduce((s, d) => s + (d.hasHeadcount ? d.headcount : 0), 0);
  if (totalRent <= 0) {
    warnings.push('Suma wag najmu wynosi 0 — linie alokowane wg najmu mogą nie spełnić warunku 100%.');
  }
  if (totalHc <= 0) {
    warnings.push('Łączna obsada wynosi 0 — linie alokowane wg obsady mogą nie spełnić warunku 100%.');
  }

  return { nextSpec: next, appliedSummaries, warnings };
}
