import ExcelJS from 'exceljs';
import { SHEET_NAMES, type SliderDefinition } from '@/types/contract';
import { customLineSlug } from './buildBetaWorkbook';
import {
  type CellRole,
  FILLS,
  NUM_FMT,
  colLetter,
  evaluateAndCacheWorkbookFormulas,
  fillSectionRow,
  polishWorksheetAppearance,
  qRef,
  rangeRef,
  setFormula,
  setVal,
  styleCell,
} from './excelStyles';
import type {
  ReportingModelSpec,
  SpecCustomCostLine,
} from './modelSpec';

interface RepRowRegistry {
  op: Record<string, number>;
  pl: Record<string, number>;
  bs: Record<string, number>;
  cf: Record<string, number>;
  rt: Record<string, number>;
  srcRev: Record<string, number>;
  srcCost: Record<string, number>;
  srcGrantRow: number;
  srcCapexRow: number;
  allocDept: Record<string, number>;
  allocLine: Record<string, number>;
  costLineRow: Record<string, number>;
  deptCostRow: Record<string, number>;
  ranges: {
    deptStart: number;
    deptEnd: number;
    allocStart: number;
    allocEnd: number;
    costLinesStart: number;
    costLinesEnd: number;
    deptCostsStart: number;
    deptCostsEnd: number;
    costLinesTotalRow: number;
    allocDiffRow: number;
  };
}

function defaultReportingSliders(spec: ReportingModelSpec): SliderDefinition[] {
  const out: SliderDefinition[] = [
    { sliderId: 'rev', group: 'Rynek', label: 'Przychody ze sprzedaży', targetRef: 'SIM_REV_DELTA', mode: 'DELTA_PCT', format: 'percent_signed', min: -0.3, max: 0.3, step: 0.01, quickBar: true, sortOrder: 10, unit: '%', tooltip: 'Mnożnik przychodów wszystkich linii' },
    { sliderId: 'var', group: 'Koszty zmienne', label: 'Koszty zmienne', targetRef: 'SIM_VAR_COST_DELTA', mode: 'DELTA_PCT', format: 'percent_signed', min: -0.3, max: 0.3, step: 0.01, quickBar: true, sortOrder: 20, unit: '%', tooltip: 'Mnożnik wszystkich kosztów zmiennych' },
    { sliderId: 'pay', group: 'Koszty stałe', label: 'Koszty personelu', targetRef: 'SIM_WAGE_DELTA', mode: 'DELTA_PCT', format: 'percent_signed', min: -0.25, max: 0.25, step: 0.01, quickBar: true, sortOrder: 30, unit: '%', tooltip: 'Mnożnik kategorii Personel (PER)' },
    { sliderId: 'rent', group: 'Koszty stałe', label: 'Najem i lokal', targetRef: 'SIM_RENT_DELTA', mode: 'DELTA_PCT', format: 'percent_signed', min: -0.3, max: 0.3, step: 0.01, quickBar: false, sortOrder: 40, unit: '%', tooltip: 'Mnożnik pozycji najmu / lokalu' },
    { sliderId: 'fix', group: 'Koszty stałe', label: 'Pozostałe koszty stałe', targetRef: 'SIM_FIX_COST_DELTA', mode: 'DELTA_PCT', format: 'percent_signed', min: -0.3, max: 0.3, step: 0.01, quickBar: true, sortOrder: 50, unit: '%', tooltip: 'Mnożnik pozostałych kosztów stałych' },
    { sliderId: 'hc_auto', group: 'Obsada (osoby)', label: 'Obsada wg działów', targetRef: 'COL_DEPT_HEADCOUNT', mode: 'TABLE_COLUMN_ABS', format: 'integer_os', min: 0, max: 60, step: 1, quickBar: false, sortOrder: 100, unit: 'os.', tooltip: 'Zmienia klucze alokacji oparte o obsadę' },
    { sliderId: 'rn_auto', group: 'Podział najmu (wagi)', label: 'Wagi najmu wg działów', targetRef: 'COL_DEPT_RENT_WEIGHT', mode: 'TABLE_COLUMN_ABS', format: 'weight_share', min: 0, max: 100, step: 5, quickBar: false, sortOrder: 200, unit: 'pkt', tooltip: 'Zmienia klucze alokacji powierzchniowej' },
  ];
  let idx = 0;
  for (const cl of spec.costLines) {
    if (!cl.hasOwnSlider) continue;
    idx++;
    const slug = customLineSlug(cl.code);
    out.push({
      sliderId: `cust_${slug.toLowerCase()}`,
      group: cl.behavior === 'VARIABLE' ? 'Koszty zmienne (linie)' : 'Koszty stałe (linie)',
      label: cl.name,
      targetRef: `SIM_CUST_${slug}_DELTA`,
      mode: 'DELTA_PCT',
      format: 'percent_signed',
      min: -0.5,
      max: 0.5,
      step: 0.01,
      quickBar: false,
      sortOrder: 60 + idx,
      unit: '%',
      tooltip: `Mnożnik pozycji: ${cl.name}`,
    });
  }
  return out;
}

function buildRep00UI(wb: ExcelJS.Workbook, spec: ReportingModelSpec): void {
  const ws = wb.addWorksheet(SHEET_NAMES.UI);
  ws.views = [{ state: 'frozen', ySplit: 0 }];

  setVal(ws, 1, 1, `FinPulse / ${spec.metadata.companyName} — Konfiguracja modelu sprawozdawczego`, 'title', undefined, 'left');
  setVal(ws, 2, 1, 'Model wygenerowany w uniwersalnym formacie sprawozdawczym Kontraktu Danych v1.0.', 'subtitle', undefined, 'left');

  fillSectionRow(ws, 4, '1. METADANE MODELU', 1, 3);
  ['Klucz', 'Wartość', 'Opis'].forEach((h, idx) =>
    setVal(ws, 5, idx + 1, h, 'tableHeader', undefined, 'left'),
  );

  const metaRows: Array<[string, string | number, string, string?]> = [
    ['META_SCHEMA_VERSION', spec.metadata.schemaVersion || '1.0', 'Wersja kontraktu danych FinPulse'],
    ['META_COMPANY_NAME', spec.metadata.companyName, 'Nazwa spółki wyświetlana w nagłówku'],
    ['META_BUDGET_TITLE', spec.metadata.budgetTitle, 'Tytuł modelu'],
    ['META_CURRENCY', spec.metadata.currency, 'Waluta bazowa sprawozdań'],
    ['META_UNIT_SCALE', spec.metadata.unitScale, 'Skala prezentacji tabel', NUM_FMT.plainInt],
    ['META_ZERO_DATE', spec.metadata.zeroDate, 'Data bilansu otwarcia'],
    ['META_DEFAULT_PERIOD', spec.metadata.defaultPeriod, 'Domyślny okres po uruchomieniu (0 = cały okres)', NUM_FMT.plainInt],
    ['META_MODEL_TYPE', 'REPORTING', 'Tryb modelu (BETA vs REPORTING)'],
    ['META_SIMPLIFIED_STATEMENTS', spec.simplifiedStatements ? 'TRUE' : 'FALSE', 'Czy Bilans/CF wyliczone uproszczoną metodą'],
  ];

  metaRows.forEach(([key, val, desc, fmt], idx) => {
    const r = 6 + idx;
    setVal(ws, r, 1, key, 'tech', undefined, 'left');
    setVal(ws, r, 2, val, 'input', fmt, typeof val === 'number' ? 'right' : 'left');
    setVal(ws, r, 3, desc, 'text', undefined, 'left');
    wb.definedNames.add(rangeRef(SHEET_NAMES.UI, 2, r), key);
  });

  // Sekcja 2: Sliders
  const sliderSecRow = 6 + metaRows.length + 1;
  const sliderHdrRow = sliderSecRow + 1;
  fillSectionRow(ws, sliderSecRow, '2. KONFIGURACJA SUWAKÓW SYMULACJI (WHAT-IF)', 1, 13);
  [
    'SliderID',
    'Group',
    'Label',
    'TargetRef',
    'Mode',
    'Format',
    'Min',
    'Max',
    'Step',
    'QuickBar',
    'SortOrder',
    'Unit',
    'Tooltip',
  ].forEach((h, idx) =>
    setVal(ws, sliderHdrRow, idx + 1, h, 'tableHeader', undefined, idx >= 6 && idx <= 10 ? 'right' : 'left'),
  );

  const sliders = defaultReportingSliders(spec);
  sliders.forEach((s, idx) => {
    const r = sliderHdrRow + 1 + idx;
    const isPct = s.format === 'percent_signed' || s.format === 'percent';
    const rowVals: Array<string | number | boolean> = [
      s.sliderId,
      s.group,
      s.label,
      s.targetRef,
      s.mode,
      s.format,
      s.min,
      s.max,
      s.step,
      s.quickBar,
      s.sortOrder,
      s.unit,
      s.tooltip,
    ];
    rowVals.forEach((val, ci) => {
      const c = ci + 1;
      const role: CellRole =
        c === 1 || c === 4 || c === 5 || c === 6
          ? 'tech'
          : typeof val === 'number'
            ? 'input'
            : 'text';
      const fmt =
        c >= 7 && c <= 9
          ? isPct
            ? NUM_FMT.pct1Zero
            : NUM_FMT.plainInt
          : c === 11
            ? NUM_FMT.plainInt
            : undefined;
      setVal(ws, r, c, val, role, fmt, typeof val === 'number' ? 'right' : c === 10 ? 'center' : 'left');
    });
  });

  const sliderEndRow = sliderHdrRow + sliders.length;
  wb.definedNames.add(rangeRef(SHEET_NAMES.UI, 1, sliderHdrRow, 13, sliderEndRow), 'TBL_UI_SLIDERS');

  // Sekcja 3: Presets
  const presetSecRow = sliderEndRow + 2;
  const presetHdrRow = presetSecRow + 1;
  fillSectionRow(ws, presetSecRow, '3. PREDEFINIOWANE SCENARIUSZE (PRESETY)', 1, 5);
  ['PresetID', 'PresetName', 'Description', 'SliderID', 'TargetValue'].forEach((h, idx) =>
    setVal(ws, presetHdrRow, idx + 1, h, 'tableHeader', undefined, idx === 4 ? 'right' : 'left'),
  );

  const presets = spec.presets ?? [
    { presetId: 'BASE', presetName: 'Budżet bazowy', description: 'Wartości źródłowe bez mnożników', sliderId: '', targetValue: null },
    { presetId: 'PESSIMISTIC', presetName: 'Pesymistyczny', description: 'Przychody -12%, koszty +10%', sliderId: 'rev', targetValue: -0.12 },
    { presetId: 'PESSIMISTIC', presetName: 'Pesymistyczny', description: 'Przychody -12%, koszty +10%', sliderId: 'var', targetValue: 0.1 },
    { presetId: 'PESSIMISTIC', presetName: 'Pesymistyczny', description: 'Przychody -12%, koszty +10%', sliderId: 'fix', targetValue: 0.08 },
    { presetId: 'OPTIMISTIC', presetName: 'Optymistyczny', description: 'Przychody +10%, koszty stałe -5%', sliderId: 'rev', targetValue: 0.1 },
    { presetId: 'OPTIMISTIC', presetName: 'Optymistyczny', description: 'Przychody +10%, koszty stałe -5%', sliderId: 'fix', targetValue: -0.05 },
  ];

  presets.forEach((p, idx) => {
    const r = presetHdrRow + 1 + idx;
    setVal(ws, r, 1, p.presetId, 'tech', undefined, 'left');
    setVal(ws, r, 2, p.presetName, 'text', undefined, 'left');
    setVal(ws, r, 3, p.description, 'text', undefined, 'left');
    setVal(ws, r, 4, p.sliderId, 'tech', undefined, 'left');
    if (p.targetValue === null) {
      setVal(ws, r, 5, null, 'input', undefined, 'right');
    } else {
      setVal(ws, r, 5, p.targetValue, 'input', NUM_FMT.pct1, 'right');
    }
  });
  const presetEndRow = presetHdrRow + presets.length;
  wb.definedNames.add(rangeRef(SHEET_NAMES.UI, 1, presetHdrRow, 5, presetEndRow), 'TBL_UI_PRESETS');

  // Sekcja 4: Metadane pozycji kosztowych
  const metaSecRow = presetEndRow + 2;
  const metaHdrRow = metaSecRow + 1;
  fillSectionRow(ws, metaSecRow, '4. METADANE POZYCJI KOSZTOWYCH', 1, 5);
  ['LineCode', 'CalcMode', 'Amount', 'AllocMode', 'HasOwnSlider'].forEach((h, idx) =>
    setVal(ws, metaHdrRow, idx + 1, h, 'tableHeader', undefined, idx === 2 ? 'right' : 'left'),
  );
  spec.costLines.forEach((cl, idx) => {
    const r = metaHdrRow + 1 + idx;
    setVal(ws, r, 1, cl.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, cl.calcMode, 'tech', undefined, 'left');
    setVal(ws, r, 3, cl.amount, 'input', cl.calcMode === 'PCT_OF_REVENUE' ? NUM_FMT.pct2 : NUM_FMT.pln2, 'right');
    setVal(ws, r, 4, cl.allocMode, 'tech', undefined, 'left');
    setVal(ws, r, 5, cl.hasOwnSlider, 'input', undefined, 'center');
  });
  const metaEndRow = metaHdrRow + spec.costLines.length;
  wb.definedNames.add(rangeRef(SHEET_NAMES.UI, 1, metaHdrRow, 5, metaEndRow), 'TBL_CUSTOM_COST_META');

  ws.columns = [
    { width: 28 },
    { width: 24 },
    { width: 42 },
    { width: 22 },
    { width: 18 },
    { width: 16 },
    { width: 10 },
    { width: 10 },
    { width: 10 },
    { width: 10 },
    { width: 10 },
    { width: 10 },
    { width: 44 },
  ];
  polishWorksheetAppearance(ws, { tabColor: 'FF64748B' });
}

function buildRep01Assumptions(
  wb: ExcelJS.Workbook,
  reg: RepRowRegistry,
  spec: ReportingModelSpec,
): { headcountRow: number } {
  const ws = wb.addWorksheet(SHEET_NAMES.ASSUMPTIONS);
  ws.views = [{ state: 'frozen', ySplit: 5 }];
  const periodLabels = spec.metadata.periodDisplayLabels;
  const P = periodLabels.length;

  setVal(ws, 1, 1, `${spec.metadata.companyName} — Założenia i dane źródłowe (${spec.metadata.budgetTitle})`, 'title', undefined, 'left');
  setVal(ws, 2, 1, `Uniwersalny model sprawozdawczy. Waluta bazowa: ${spec.metadata.currency}.`, 'subtitle', undefined, 'left');
  setVal(ws, 3, 1, 'Możesz bezpośrednio edytować miesięczne kwoty w sekcjach Przychody / Koszty poniżej lub używać suwaków symulacji What-If.', 'infoBanner', undefined, 'left');
  for (let c = 2; c <= 5; c++) styleCell(ws.getCell(3, c), 'infoBanner');

  ['Kod (Named Range)', 'Założenie', 'Wartość', 'Jedn.', 'Uwagi'].forEach((h, idx) =>
    setVal(ws, 5, idx + 1, h, 'tableHeader', undefined, idx === 2 ? 'right' : 'left'),
  );

  let row = 6;
  const addSection = (title: string) => {
    fillSectionRow(ws, row, title, 1, Math.max(5, 2 + P));
    row++;
  };
  const addParam = (
    name: string | null,
    label: string,
    val: number | string,
    unit: string,
    notes: string,
    fmt: string,
    role: CellRole = 'input',
  ): number => {
    const r = row++;
    setVal(ws, r, 1, name ?? '', 'tech', undefined, 'left');
    setVal(ws, r, 2, label, 'text', undefined, 'left');
    if (role === 'formula' || role === 'link' || role === 'subtotal' || role === 'total') {
      setFormula(ws, r, 3, String(val), role, fmt, 'right');
    } else {
      setVal(ws, r, 3, val, role, fmt, 'right');
    }
    setVal(ws, r, 4, unit, 'text', undefined, 'center');
    setVal(ws, r, 5, notes, 'text', undefined, 'left');
    if (name) wb.definedNames.add(rangeRef(SHEET_NAMES.ASSUMPTIONS, 3, r), name);
    return r;
  };

  addSection('A. MNOŻNIKI SYMULACJI WHAT-IF');
  const simRows: Array<[string, string, string]> = [
    ['SIM_REV_DELTA', 'Szok przychodów ze sprzedaży', 'Zmiana procentowa wszystkich przychodów'],
    ['SIM_VAR_COST_DELTA', 'Szok kosztów zmiennych', 'Zmiana wszystkich kosztów zmiennych'],
    ['SIM_WAGE_DELTA', 'Szok kosztów personelu (PER)', 'Zmiana kosztów wynagrodzeń / ZUS'],
    ['SIM_RENT_DELTA', 'Szok kosztów najmu / lokalu', 'Zmiana kosztów powierzchni i najmu'],
    ['SIM_FIX_COST_DELTA', 'Szok pozostałych kosztów stałych', 'Zmiana pozostałych kosztów stałych'],
  ];
  for (const cl of spec.costLines) {
    if (cl.hasOwnSlider) {
      const slug = customLineSlug(cl.code);
      simRows.push([`SIM_CUST_${slug}_DELTA`, `Szok: ${cl.name}`, `Indywidualny mnożnik dla ${cl.name}`]);
    }
  }
  for (const [nm, lbl, note] of simRows) {
    const r = addParam(nm, lbl, 0, '%', note, NUM_FMT.pct1Zero, 'input');
    ws.getCell(r, 3).fill = FILLS.inputSoft;
  }

  addSection('B. PARAMETRY PODATKOWE I PŁYNNOŚCIOWE');
  const headcountRow = addParam('CFG_HEADCOUNT_TOTAL', 'Liczba pracowników (łączna z alokacji)', 0, 'osób', '=SUM(COL_DEPT_HEADCOUNT)', NUM_FMT.int, 'input');
  addParam('CFG_CIT', 'Stawka CIT', spec.nonOperating.citRate, '%', 'Podatek od skumulowanego EBT', NUM_FMT.pct1);
  addParam('CFG_OV_LIMIT', 'Limit finansowania krótkoterminowego (Overdraft)', spec.nonOperating.ovLimit, spec.metadata.currency, '', NUM_FMT.pln);
  addParam('CFG_MIN_CASH', 'Minimalny bufor gotówki', spec.nonOperating.minCash, spec.metadata.currency, '', NUM_FMT.pln);
  addParam('CFG_DAYS_IN_MONTH', 'Dni w miesiącu', 30, 'dni', '', NUM_FMT.plainInt);

  const ob = spec.openingBalance;
  addSection(`C. BILANS OTWARCIA – MOMENT ZERO (${spec.metadata.zeroDate})`);
  addParam('BO_FA_NET', 'Aktywa trwałe netto (BO)', ob.faNet, spec.metadata.currency, '', NUM_FMT.pln);
  addParam('BO_INV_TOTAL', 'Zapasy razem (BO)', ob.inventory, spec.metadata.currency, '', NUM_FMT.pln);
  addParam('BO_AR_TOTAL', 'Należności handlowe (BO)', ob.arTrade, spec.metadata.currency, '', NUM_FMT.pln);
  addParam('BO_OTHER_AR', 'Pozostałe należności (BO)', ob.otherAr, spec.metadata.currency, '', NUM_FMT.pln);
  addParam('BO_CASH', 'Środki pieniężne (BO)', ob.cash, spec.metadata.currency, '', NUM_FMT.pln);
  addParam('BO_ASSETS_TOTAL', 'AKTYWA RAZEM (BO)', 'BO_FA_NET+BO_INV_TOTAL+BO_AR_TOTAL+BO_OTHER_AR+BO_CASH', spec.metadata.currency, '', NUM_FMT.pln, 'total');
  addParam('BO_EQUITY', 'Kapitały własne (BO)', ob.equity, spec.metadata.currency, '', NUM_FMT.pln);
  addParam('BO_AP_TOTAL', 'Zobowiązania handlowe (BO)', ob.apTrade, spec.metadata.currency, '', NUM_FMT.pln);
  addParam('BO_DEFERRED_GRANT', 'Rozliczenia międzyokresowe / dotacje (BO)', ob.deferredGrant, spec.metadata.currency, '', NUM_FMT.pln);
  addParam('BO_LOAN', 'Kredyt inwestycyjny (BO)', ob.loan, spec.metadata.currency, '', NUM_FMT.pln);
  addParam('BO_OVERDRAFT', 'Overdraft (BO)', ob.overdraft, spec.metadata.currency, '', NUM_FMT.pln);
  addParam('BO_SH_LOAN', 'Pożyczka od wspólników (BO)', ob.shLoan, spec.metadata.currency, '', NUM_FMT.pln);

  // D. TBL_PRODUCTS (wymagane przez kontrakt v1.0)
  row++;
  addSection('D. LINIE PRZYCHODOWE (TBL_PRODUCTS)');
  const prodHdrRow = row++;
  ['ProductCode', 'ProductName', 'AnnualVolume', 'Unit', 'NetPrice', 'RawUsageFactor', 'ActiveFlag'].forEach((h, idx) =>
    setVal(ws, prodHdrRow, idx + 1, h, 'tableHeader', undefined, idx >= 2 ? 'right' : 'left'),
  );
  const prodStart = row;
  spec.revenueLines.forEach((rev) => {
    const r = row++;
    const annTotal = rev.monthlyAmounts.reduce((s, x) => s + x, 0);
    setVal(ws, r, 1, rev.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, rev.name, 'text', undefined, 'left');
    setVal(ws, r, 3, annTotal, 'input', NUM_FMT.pln, 'right');
    setVal(ws, r, 4, spec.metadata.currency, 'text', undefined, 'center');
    setVal(ws, r, 5, 1, 'input', NUM_FMT.ratio, 'right');
    setVal(ws, r, 6, 0, 'input', NUM_FMT.ratio, 'right');
    setVal(ws, r, 7, true, 'input', undefined, 'center');
  });
  const prodEnd = row - 1;
  wb.definedNames.add(rangeRef(SHEET_NAMES.ASSUMPTIONS, 1, prodHdrRow, 7, prodEnd), 'TBL_PRODUCTS');

  // E. Miesięczne serie źródłowe przychodów i kosztów (TBL_REP_REVENUE & TBL_REP_COSTS)
  row++;
  addSection('E. DANE MIESIĘCZNE — PRZYCHODY (TBL_REP_REVENUE)');
  const revHdrRow = row++;
  ['LineCode', 'Nazwa linii przychodu', ...periodLabels].forEach((h, idx) =>
    setVal(ws, revHdrRow, idx + 1, h, idx === 0 ? 'tech' : 'tableHeader', undefined, idx >= 2 ? 'right' : 'left'),
  );
  spec.revenueLines.forEach((rev) => {
    const r = row++;
    reg.srcRev[rev.code] = r;
    setVal(ws, r, 1, rev.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, rev.name, 'text', undefined, 'left');
    for (let m = 0; m < P; m++) {
      setVal(ws, r, 3 + m, rev.monthlyAmounts[m] ?? 0, 'input', NUM_FMT.pln2, 'right');
    }
  });
  wb.definedNames.add(rangeRef(SHEET_NAMES.ASSUMPTIONS, 1, revHdrRow, 2 + P, row - 1), 'TBL_REP_REVENUE');

  row++;
  addSection('F. DANE MIESIĘCZNE — POZYCJE KOSZTÓW (TBL_REP_COSTS)');
  const costHdrRow = row++;
  ['LineCode', 'Pozycja kosztowa', ...periodLabels].forEach((h, idx) =>
    setVal(ws, costHdrRow, idx + 1, h, idx === 0 ? 'tech' : 'tableHeader', undefined, idx >= 2 ? 'right' : 'left'),
  );
  spec.costLines.forEach((cl) => {
    const r = row++;
    reg.srcCost[cl.code] = r;
    setVal(ws, r, 1, cl.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, cl.name, 'text', undefined, 'left');
    for (let m = 0; m < P; m++) {
      let baseVal = 0;
      if (cl.monthlyAmounts && cl.monthlyAmounts.length > m) {
        baseVal = cl.monthlyAmounts[m] ?? 0;
      } else if (cl.calcMode === 'ANNUAL_SPREAD') {
        baseVal = cl.amount / P;
      } else if (cl.calcMode === 'MONTHLY_FIXED') {
        baseVal = cl.amount;
      }
      setVal(ws, r, 3 + m, baseVal, 'input', NUM_FMT.pln2, 'right');
    }
  });
  wb.definedNames.add(rangeRef(SHEET_NAMES.ASSUMPTIONS, 1, costHdrRow, 2 + P, row - 1), 'TBL_REP_COSTS');

  // G. Parametry nieoperacyjne
  row++;
  addSection('G. DOTACJE / CAPEX MIESIĘCZNY');
  const grantHdr = row++;
  ['Code', 'Opis', ...periodLabels].forEach((h, idx) =>
    setVal(ws, grantHdr, idx + 1, h, idx === 0 ? 'tech' : 'tableHeader', undefined, idx >= 2 ? 'right' : 'left'),
  );
  reg.srcGrantRow = row++;
  setVal(ws, reg.srcGrantRow, 1, 'SRC_GRANT', 'tech', undefined, 'left');
  setVal(ws, reg.srcGrantRow, 2, 'Pozostałe przychody operacyjne / dotacje', 'text', undefined, 'left');
  for (let m = 0; m < P; m++) {
    setVal(ws, reg.srcGrantRow, 3 + m, spec.nonOperating.grantMonthly[m] ?? 0, 'input', NUM_FMT.pln2, 'right');
  }
  reg.srcCapexRow = row++;
  setVal(ws, reg.srcCapexRow, 1, 'SRC_CAPEX', 'tech', undefined, 'left');
  setVal(ws, reg.srcCapexRow, 2, 'Nakłady inwestycyjne (CapEx)', 'text', undefined, 'left');
  for (let m = 0; m < P; m++) {
    setVal(ws, reg.srcCapexRow, 3 + m, spec.nonOperating.capexMonthly[m] ?? 0, 'input', NUM_FMT.pln2, 'right');
  }

  ws.columns = [
    { width: 26 },
    { width: 42 },
    ...Array.from({ length: Math.max(P, 5) }, () => ({ width: 15 })),
  ];
  polishWorksheetAppearance(ws, { tabColor: 'FF1D4ED8' });
  return { headcountRow };
}

function buildRep02AllocationStructure(
  wb: ExcelJS.Workbook,
  reg: RepRowRegistry,
  spec: ReportingModelSpec,
): { helperStartCol: number; periodCount: number } {
  const ws = wb.addWorksheet(SHEET_NAMES.ALLOCATION);
  ws.views = [{ state: 'frozen', ySplit: 0 }];
  const depts = spec.departments;
  const cats = [...spec.categories].sort((a, b) => a.sortOrder - b.sortOrder);
  const periods = spec.metadata.periodDisplayLabels;
  const P = periods.length;
  const lines = spec.costLines;

  setVal(ws, 1, 2, `${spec.metadata.companyName} — Alokacja kosztów na działy i kategorie`, 'title', undefined, 'left');
  setVal(ws, 2, 2, 'Klucze obsady i najmu oraz macierz przypisania pozycji kosztowych do działów.', 'subtitle', undefined, 'left');

  // 1. TBL_DEPARTMENTS
  fillSectionRow(ws, 4, '1. SŁOWNIK DZIAŁÓW I KLUCZE ALOKACJI (TBL_DEPARTMENTS)', 2, 10);
  const deptHdrRow = 5;
  ['DeptCode', 'DeptName', 'ColorHex', 'HasHeadcount', 'Headcount', 'HeadcountShare', 'HasRentWeight', 'RentWeight', 'RentShare', 'Notes'].forEach((h, idx) =>
    setVal(ws, deptHdrRow, idx + 1, h, 'tableHeader', undefined, idx >= 4 && idx <= 8 && idx !== 6 ? 'right' : idx === 3 || idx === 6 ? 'center' : 'left'),
  );
  const deptStart = 6;
  const deptEnd = deptStart + depts.length - 1;
  reg.ranges.deptStart = deptStart;
  reg.ranges.deptEnd = deptEnd;

  depts.forEach((d, idx) => {
    const r = deptStart + idx;
    reg.allocDept[d.code] = r;
    setVal(ws, r, 1, d.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, d.name, 'text', undefined, 'left');
    setVal(ws, r, 3, d.colorHex, 'tech', undefined, 'left');
    setVal(ws, r, 4, d.hasHeadcount, 'input', undefined, 'center');
    setVal(ws, r, 5, d.headcount, 'input', NUM_FMT.int, 'right');
    ws.getCell(r, 5).fill = FILLS.inputSoft;
    setFormula(ws, r, 6, `IF(SUM(COL_DEPT_HEADCOUNT)=0,0,E${r}/SUM(COL_DEPT_HEADCOUNT))`, 'formula', NUM_FMT.pct1, 'right');
    setVal(ws, r, 7, d.hasRentWeight, 'input', undefined, 'center');
    setVal(ws, r, 8, d.rentWeight, 'input', NUM_FMT.int, 'right');
    ws.getCell(r, 8).fill = FILLS.inputSoft;
    setFormula(ws, r, 9, `IF(SUM(COL_DEPT_RENT_WEIGHT)=0,0,H${r}/SUM(COL_DEPT_RENT_WEIGHT))`, 'formula', NUM_FMT.pct1, 'right');
    setVal(ws, r, 10, d.notes, 'text', undefined, 'left');
  });

  const deptTotalRow = deptEnd + 1;
  setVal(ws, deptTotalRow, 2, 'Razem', 'subtotal', undefined, 'left');
  setFormula(ws, deptTotalRow, 5, `SUM(E${deptStart}:E${deptEnd})`, 'subtotal', NUM_FMT.int, 'right');
  setFormula(ws, deptTotalRow, 6, `SUM(F${deptStart}:F${deptEnd})`, 'subtotal', NUM_FMT.pct1, 'right');
  setFormula(ws, deptTotalRow, 8, `SUM(H${deptStart}:H${deptEnd})`, 'subtotal', NUM_FMT.int, 'right');
  setFormula(ws, deptTotalRow, 9, `SUM(I${deptStart}:I${deptEnd})`, 'subtotal', NUM_FMT.pct1, 'right');

  wb.definedNames.add(rangeRef(SHEET_NAMES.ALLOCATION, 1, deptHdrRow, 10, deptEnd), 'TBL_DEPARTMENTS');
  wb.definedNames.add(rangeRef(SHEET_NAMES.ALLOCATION, 1, deptStart, 1, deptEnd), 'COL_DEPT_CODE');
  wb.definedNames.add(rangeRef(SHEET_NAMES.ALLOCATION, 5, deptStart, 5, deptEnd), 'COL_DEPT_HEADCOUNT');
  wb.definedNames.add(rangeRef(SHEET_NAMES.ALLOCATION, 8, deptStart, 8, deptEnd), 'COL_DEPT_RENT_WEIGHT');
  wb.definedNames.add(rangeRef(SHEET_NAMES.ALLOCATION, 9, deptStart, 9, deptEnd), 'COL_DEPT_RENT_SHARE');

  // 2. TBL_COST_CATEGORIES
  const catSecRow = deptTotalRow + 2;
  const catHdrRow = catSecRow + 1;
  fillSectionRow(ws, catSecRow, '2. SŁOWNIK KATEGORII KOSZTÓW (TBL_COST_CATEGORIES)', 2, 4);
  ['CatCode', 'CatName', 'ShortName', 'SortOrder'].forEach((h, idx) =>
    setVal(ws, catHdrRow, idx + 1, h, 'tableHeader', undefined, idx === 3 ? 'right' : 'left'),
  );
  const catStart = catHdrRow + 1;
  cats.forEach((c, idx) => {
    const r = catStart + idx;
    setVal(ws, r, 1, c.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, c.name, 'text', undefined, 'left');
    setVal(ws, r, 3, c.shortName, 'text', undefined, 'left');
    setVal(ws, r, 4, c.sortOrder, 'input', NUM_FMT.plainInt, 'right');
  });
  const catEnd = catStart + cats.length - 1;
  wb.definedNames.add(rangeRef(SHEET_NAMES.ALLOCATION, 1, catHdrRow, 4, catEnd), 'TBL_COST_CATEGORIES');

  // 3. TBL_ALLOC_MATRIX
  const allocSecRow = catEnd + 2;
  const allocLabelRow = allocSecRow + 1;
  const allocHdrRow = allocLabelRow + 1;
  const rowSumCol = 6 + depts.length;
  const rowCheckCol = rowSumCol + 1;
  const clYearCol = 5 + P;
  const helperStartCol = Math.max(19, Math.max(rowCheckCol, clYearCol) + 2);

  fillSectionRow(ws, allocSecRow, '3. MACIERZ ALOKACJI: POZYCJA KOSZTOWA → DZIAŁ (TBL_ALLOC_MATRIX)', 2, rowCheckCol);
  ['Kod', 'Pozycja kosztowa', 'Kategoria', 'Typ', 'Zasada alokacji', ...depts.map((d) => d.name), 'Suma', 'Kontrola'].forEach((h, idx) =>
    setVal(ws, allocLabelRow, idx + 1, h, 'tableHeader', undefined, idx >= 5 && idx <= 5 + depts.length ? 'right' : idx === 6 + depts.length ? 'center' : 'left'),
  );
  ['LineCode', 'LineName', 'CatCode', 'CostBehavior', 'AllocRule', ...depts.map((d) => d.code), 'RowSum', 'RowCheck'].forEach((h, idx) =>
    setVal(ws, allocHdrRow, idx + 1, h, 'tech', undefined, idx >= 5 && idx <= 5 + depts.length ? 'right' : idx === 6 + depts.length ? 'center' : 'left'),
  );
  setVal(ws, allocSecRow, helperStartCol, 'POMOCNICZE: ALOKACJA ROCZNA (PLN) DLA SUMIF', 'section', undefined, 'left');
  for (let c = helperStartCol + 1; c < helperStartCol + depts.length; c++) styleCell(ws.getCell(allocSecRow, c), 'section');
  depts.forEach((d, idx) => setVal(ws, allocHdrRow, helperStartCol + idx, `${d.code}_PLN_ROK`, 'tech', undefined, 'right'));

  const allocStart = allocHdrRow + 1;
  const allocEnd = allocStart + lines.length - 1;
  reg.ranges.allocStart = allocStart;
  reg.ranges.allocEnd = allocEnd;
  const lastDeptCol = colLetter(5 + depts.length);
  const rowSumColLtr = colLetter(rowSumCol);

  lines.forEach((cl, idx) => {
    const r = allocStart + idx;
    reg.allocLine[cl.code] = r;
    const ruleTxt =
      cl.allocMode === 'HEADCOUNT'
        ? 'wg obsady (Klucze)'
        : cl.allocMode === 'RENT'
          ? 'wg podziału najmu (Klucze)'
          : 'bezpośrednio do działu';
    setVal(ws, r, 1, cl.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, cl.name, 'text', undefined, 'left');
    setVal(ws, r, 3, cl.catCode, 'tech', undefined, 'left');
    setVal(ws, r, 4, cl.behavior, 'tech', undefined, 'left');
    setVal(ws, r, 5, ruleTxt, 'text', undefined, 'left');

    depts.forEach((d, di) => {
      const c = 6 + di;
      const colLtr = colLetter(c);
      if (cl.allocMode === 'HEADCOUNT') {
        setFormula(ws, r, c, `INDEX($F$${deptStart}:$F$${deptEnd},MATCH(${colLtr}$${allocHdrRow},$A$${deptStart}:$A$${deptEnd},0))`, 'formula', NUM_FMT.pct1, 'right');
      } else if (cl.allocMode === 'RENT') {
        setFormula(ws, r, c, `INDEX($I$${deptStart}:$I$${deptEnd},MATCH(${colLtr}$${allocHdrRow},$A$${deptStart}:$A$${deptEnd},0))`, 'formula', NUM_FMT.pct1, 'right');
      } else {
        setVal(ws, r, c, cl.weights?.[d.code] ?? 0, 'input', NUM_FMT.pct1, 'right');
      }
    });

    setFormula(ws, r, rowSumCol, `SUM(F${r}:${lastDeptCol}${r})`, 'formula', NUM_FMT.pct1, 'right');
    setFormula(ws, r, rowCheckCol, `IF(ABS(${rowSumColLtr}${r}-1)<=0.0001,"OK","BLAD")`, 'check', undefined, 'center');
  });

  wb.definedNames.add(rangeRef(SHEET_NAMES.ALLOCATION, 1, allocHdrRow, rowCheckCol, allocEnd), 'TBL_ALLOC_MATRIX');
  wb.definedNames.add(rangeRef(SHEET_NAMES.ALLOCATION, rowSumCol, allocStart, rowSumCol, allocEnd), 'COL_ALLOC_ROW_SUMS');

  // 4. TBL_COST_LINES_MONTHLY
  const clSecRow = allocEnd + 2;
  const clHdrRow = clSecRow + 1;
  fillSectionRow(ws, clSecRow, '4. KOSZTY MIESIĘCZNE WG LINII Z RZIS (TBL_COST_LINES_MONTHLY)', 2, clYearCol);
  ['LineCode', 'LineName', 'CatCode', 'CostBehavior', ...periods, 'Rok'].forEach((h, idx) =>
    setVal(ws, clHdrRow, idx + 1, h, 'tableHeader', undefined, idx >= 4 ? 'right' : 'left'),
  );
  const clStart = clHdrRow + 1;
  const clEnd = clStart + lines.length - 1;
  const clTotalRow = clEnd + 1;
  reg.ranges.costLinesStart = clStart;
  reg.ranges.costLinesEnd = clEnd;
  reg.ranges.costLinesTotalRow = clTotalRow;

  lines.forEach((cl, idx) => {
    const r = clStart + idx;
    reg.costLineRow[cl.code] = r;
    setVal(ws, r, 1, cl.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, cl.name, 'text', undefined, 'left');
    setVal(ws, r, 3, cl.catCode, 'tech', undefined, 'left');
    setVal(ws, r, 4, cl.behavior, 'tech', undefined, 'left');
  });
  setVal(ws, clTotalRow, 2, 'Koszty razem (przed CIT)', 'total', undefined, 'left');
  wb.definedNames.add(rangeRef(SHEET_NAMES.ALLOCATION, 1, clHdrRow, clYearCol, clEnd), 'TBL_COST_LINES_MONTHLY');

  // 5. TBL_DEPT_COSTS_MONTHLY
  const dcSecRow = clTotalRow + 2;
  const dcHdrRow = dcSecRow + 1;
  const dcYearCol = 3 + P;
  const dcShareCol = dcYearCol + 1;
  fillSectionRow(ws, dcSecRow, '5. KOSZTY WG DZIAŁÓW PO ALOKACJI (TBL_DEPT_COSTS_MONTHLY)', 2, dcShareCol);
  ['DeptCode', 'DeptName', ...periods, 'Rok', 'Udział'].forEach((h, idx) =>
    setVal(ws, dcHdrRow, idx + 1, h, 'tableHeader', undefined, idx >= 2 ? 'right' : 'left'),
  );
  const dcStart = dcHdrRow + 1;
  const dcEnd = dcStart + depts.length - 1;
  const dcAllocSumRow = dcEnd + 1;
  const dcRzisSumRow = dcEnd + 2;
  const dcDiffRow = dcEnd + 3;
  reg.ranges.deptCostsStart = dcStart;
  reg.ranges.deptCostsEnd = dcEnd;
  reg.ranges.allocDiffRow = dcDiffRow;

  depts.forEach((d, idx) => {
    const r = dcStart + idx;
    reg.deptCostRow[d.code] = r;
    setVal(ws, r, 1, d.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, d.name, 'text', undefined, 'left');
  });
  setVal(ws, dcAllocSumRow, 2, 'Koszty razem (po alokacji)', 'total', undefined, 'left');
  setVal(ws, dcRzisSumRow, 2, 'Koszty razem wg RZiS (przed CIT)', 'subtotal', undefined, 'left');
  setVal(ws, dcDiffRow, 2, 'Różnica alokacji (powinno być 0)', 'check', undefined, 'left');
  wb.definedNames.add(rangeRef(SHEET_NAMES.ALLOCATION, 1, dcHdrRow, dcShareCol, dcEnd), 'TBL_DEPT_COSTS_MONTHLY');
  wb.definedNames.add(rangeRef(SHEET_NAMES.ALLOCATION, 3, dcDiffRow, dcYearCol, dcDiffRow), 'ROW_ALLOC_DIFF');

  // 6. TBL_DEPT_X_CAT_YEAR
  const matSecRow = dcDiffRow + 2;
  const matLabelRow = matSecRow + 1;
  const matHdrRow = matLabelRow + 1;
  const matStartCol = 3;
  const matLastCatCol = matStartCol + cats.length - 1;
  const matTotalCol = matLastCatCol + 1;
  const matLastCatColLtr = colLetter(matLastCatCol);

  fillSectionRow(ws, matSecRow, '6. MACIERZ ROCZNA: DZIAŁ × KATEGORIA (TBL_DEPT_X_CAT_YEAR)', 2, matTotalCol);
  ['Kod', 'Dział', ...cats.map((c) => c.shortName), 'Razem'].forEach((h, idx) =>
    setVal(ws, matLabelRow, idx + 1, h, 'tableHeader', undefined, idx >= 2 ? 'right' : 'left'),
  );
  ['DeptCode', 'DeptName', ...cats.map((c) => c.code), 'Razem'].forEach((h, idx) =>
    setVal(ws, matHdrRow, idx + 1, h, 'tech', undefined, idx >= 2 ? 'right' : 'left'),
  );
  const matStart = matHdrRow + 1;
  const matEnd = matStart + depts.length - 1;
  const matTotalRow = matEnd + 1;

  depts.forEach((d, di) => {
    const r = matStart + di;
    setVal(ws, r, 1, d.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, d.name, 'text', undefined, 'left');
    cats.forEach((_, ci) => {
      const col = matStartCol + ci;
      const clLtr = colLetter(col);
      const helperColLtr = colLetter(helperStartCol + di);
      setFormula(ws, r, col, `SUMIF($C$${allocStart}:$C$${allocEnd},${clLtr}$${matHdrRow},$${helperColLtr}$${allocStart}:$${helperColLtr}$${allocEnd})`, 'formula', NUM_FMT.pln, 'right');
    });
    setFormula(ws, r, matTotalCol, `SUM(C${r}:${matLastCatColLtr}${r})`, 'subtotal', NUM_FMT.pln, 'right');
  });
  setVal(ws, matTotalRow, 2, 'Razem', 'total', undefined, 'left');
  for (let col = matStartCol; col <= matTotalCol; col++) {
    const clLtr = colLetter(col);
    setFormula(ws, matTotalRow, col, `SUM(${clLtr}${matStart}:${clLtr}${matEnd})`, 'total', NUM_FMT.pln, 'right');
  }
  wb.definedNames.add(rangeRef(SHEET_NAMES.ALLOCATION, 1, matHdrRow, matTotalCol, matEnd), 'TBL_DEPT_X_CAT_YEAR');

  const maxCol = Math.max(helperStartCol + depts.length - 1, clYearCol + 2, 24);
  ws.columns = Array.from({ length: maxCol }, (_, i) => ({
    width: i === 1 ? 34 : i === 4 ? 26 : i === 5 ? 16 : 14,
  }));
  const hiddenCols = [1, ...depts.map((_, i) => helperStartCol + i)];
  polishWorksheetAppearance(ws, { tabColor: 'FF0284C7', hiddenCols });

  return { helperStartCol, periodCount: P };
}

function buildRep03Operations(
  wb: ExcelJS.Workbook,
  reg: RepRowRegistry,
  spec: ReportingModelSpec,
): void {
  const ws = wb.addWorksheet(SHEET_NAMES.OPERATIONS);
  ws.views = [{ state: 'frozen', xSplit: 2, ySplit: 5 }];
  const P = spec.metadata.periodHeaders.length;
  const yearCol = 4 + P;
  const yearColLtr = colLetter(yearCol);
  const lastPeriodColLtr = colLetter(3 + P);

  setVal(ws, 1, 2, `${spec.metadata.companyName} — Model sprawozdawczy i przepływów`, 'title', undefined, 'left');
  setVal(ws, 2, 2, 'Przeliczenie przychodów, kosztów, nakładów oraz kaskady płynności.', 'subtitle', undefined, 'left');

  ['LINE_CODE', 'Pozycja', 'Moment zero', ...spec.metadata.periodHeaders, 'Rok'].forEach((h, idx) =>
    setVal(ws, 3, idx + 1, h, idx === 0 ? 'tech' : 'tableHeader', undefined, idx <= 1 ? 'left' : 'right'),
  );
  wb.definedNames.add(rangeRef(SHEET_NAMES.OPERATIONS, 4, 3, 3 + P, 3), 'META_PERIOD_HEADERS');

  let row = 5;
  const addOpRow = (opts: {
    code: string;
    label: string;
    fmt: string;
    role?: CellRole;
    zeroFormula?: string;
    monthFormula: (m: number, col: string, prevCol: string, r: number) => string;
    yearFormula?: (r: number) => string | null;
  }): number => {
    const r = row++;
    reg.op[opts.code] = r;
    const role = opts.role ?? 'formula';
    setVal(ws, r, 1, opts.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, opts.label, role === 'subtotal' || role === 'total' ? role : 'text', undefined, 'left');
    if (opts.zeroFormula) {
      setFormula(ws, r, 3, opts.zeroFormula, 'link', opts.fmt, 'right');
      ws.getCell(r, 3).fill = FILLS.zeroCol;
    } else {
      styleCell(ws.getCell(r, 3), 'text', undefined, 'right');
    }
    for (let m = 1; m <= P; m++) {
      const col = colLetter(3 + m);
      const prevCol = colLetter(2 + m);
      setFormula(ws, r, 3 + m, opts.monthFormula(m, col, prevCol, r), role, opts.fmt, 'right');
    }
    const yf = opts.yearFormula ? opts.yearFormula(r) : `SUM(D${r}:${lastPeriodColLtr}${r})`;
    if (yf) {
      setFormula(ws, r, yearCol, yf, role === 'total' ? 'total' : 'subtotal', opts.fmt, 'right');
    } else {
      styleCell(ws.getCell(r, yearCol), 'text', undefined, 'right');
    }
    return r;
  };

  fillSectionRow(ws, row++, '1. PRZYCHODY', 2, yearCol);
  const revRows: number[] = [];
  spec.revenueLines.forEach((rev) => {
    const srcR = reg.srcRev[rev.code];
    const r = addOpRow({
      code: `OP_REV_${customLineSlug(rev.code)}`,
      label: rev.name,
      fmt: NUM_FMT.pln2,
      monthFormula: (m) => `${qRef(SHEET_NAMES.ASSUMPTIONS, `${colLetter(2 + m)}${srcR}`)}*(1+SIM_REV_DELTA)`,
    });
    revRows.push(r);
  });
  const rRevTot = addOpRow({
    code: 'OP_REV_TOTAL',
    label: 'Przychody razem',
    fmt: NUM_FMT.pln2,
    role: 'total',
    monthFormula: (_m, col) => revRows.map((rr) => `${col}${rr}`).join('+'),
  });

  row++;
  fillSectionRow(ws, row++, '2. KOSZTY OPERACYJNE I POZOSTAŁE', 2, yearCol);
  spec.costLines.forEach((cl) => {
    const slug = customLineSlug(cl.code);
    const groupShock =
      cl.catCode === 'AMO' || cl.catCode === 'FIN'
        ? ''
        : cl.behavior === 'VARIABLE'
          ? '*(1+SIM_VAR_COST_DELTA)'
          : cl.catCode === 'PER'
            ? '*(1+SIM_WAGE_DELTA)'
            : cl.allocMode === 'RENT' || /najem|czynsz|rent|lokal/i.test(cl.name)
              ? '*(1+SIM_RENT_DELTA)'
              : '*(1+SIM_FIX_COST_DELTA)';
    const ownShock = cl.hasOwnSlider ? `*(1+SIM_CUST_${slug}_DELTA)` : '';

    addOpRow({
      code: `OP_COST_${slug}`,
      label: cl.name,
      fmt: NUM_FMT.pln2,
      monthFormula: (m, col) => {
        if (cl.calcMode === 'PCT_OF_REVENUE') {
          return `${col}${rRevTot}*${cl.amount}${groupShock}${ownShock}`;
        }
        const srcR = reg.srcCost[cl.code];
        return `${qRef(SHEET_NAMES.ASSUMPTIONS, `${colLetter(2 + m)}${srcR}`)}${groupShock}${ownShock}`;
      },
    });
  });

  const rGrant = addOpRow({
    code: 'OP_GRANT_RELEASE',
    label: 'Pozostałe przychody operacyjne / dotacje',
    fmt: NUM_FMT.pln2,
    monthFormula: (m) => qRef(SHEET_NAMES.ASSUMPTIONS, `${colLetter(2 + m)}${reg.srcGrantRow}`),
  });

  row++;
  fillSectionRow(ws, row++, '3. ŚRODKI TRWAŁE I AMORTYZACJA', 2, yearCol);
  const rCapex = addOpRow({
    code: 'OP_CAPEX',
    label: 'Nakłady inwestycyjne (CapEx)',
    fmt: NUM_FMT.pln2,
    monthFormula: (m) => qRef(SHEET_NAMES.ASSUMPTIONS, `${colLetter(2 + m)}${reg.srcCapexRow}`),
  });
  const deprCostRows = spec.costLines
    .filter((c) => c.catCode === 'AMO')
    .map((c) => reg.op[`OP_COST_${customLineSlug(c.code)}`]);
  const rDeprTot = addOpRow({
    code: 'OP_DEPR_TOTAL',
    label: 'Amortyzacja razem',
    fmt: NUM_FMT.pln2,
    role: 'subtotal',
    monthFormula: (_m, col) => (deprCostRows.length > 0 ? deprCostRows.map((rr) => `${col}${rr}`).join('+') : '0'),
  });
  addOpRow({
    code: 'OP_FA_NET',
    label: 'Aktywa trwałe netto',
    fmt: NUM_FMT.pln2,
    role: 'total',
    zeroFormula: 'BO_FA_NET',
    monthFormula: (_m, col, prevCol, r) => `${prevCol}${r}+${col}${rCapex}-${col}${rDeprTot}`,
    yearFormula: (r) => `${lastPeriodColLtr}${r}`,
  });

  // Zapasy / należności / zobowiązania stałe w trybie sprawozdawczym + rozliczenie dotacji
  addOpRow({
    code: 'OP_INV_TOTAL',
    label: 'Zapasy',
    fmt: NUM_FMT.pln2,
    zeroFormula: 'BO_INV_TOTAL',
    monthFormula: (_m, _col, prevCol, r) => `${prevCol}${r}`,
    yearFormula: (r) => `${lastPeriodColLtr}${r}`,
  });
  addOpRow({
    code: 'OP_AR_TOTAL',
    label: 'Należności handlowe',
    fmt: NUM_FMT.pln2,
    zeroFormula: 'BO_AR_TOTAL',
    monthFormula: (_m, _col, prevCol, r) => `${prevCol}${r}`,
    yearFormula: (r) => `${lastPeriodColLtr}${r}`,
  });
  addOpRow({
    code: 'OP_OTHER_AR',
    label: 'Pozostałe należności',
    fmt: NUM_FMT.pln2,
    zeroFormula: 'BO_OTHER_AR',
    monthFormula: (_m, _col, prevCol, r) => `${prevCol}${r}`,
    yearFormula: (r) => `${lastPeriodColLtr}${r}`,
  });
  addOpRow({
    code: 'OP_AP_TOTAL',
    label: 'Zobowiązania handlowe',
    fmt: NUM_FMT.pln2,
    zeroFormula: 'BO_AP_TOTAL',
    monthFormula: (_m, _col, prevCol, r) => `${prevCol}${r}`,
    yearFormula: (r) => `${lastPeriodColLtr}${r}`,
  });
  addOpRow({
    code: 'OP_DEFERRED_GRANT',
    label: 'Rozliczenia międzyokresowe bierne',
    fmt: NUM_FMT.pln2,
    zeroFormula: 'BO_DEFERRED_GRANT',
    monthFormula: (_m, col, prevCol, r) => `${prevCol}${r}-${col}${rGrant}`,
    yearFormula: (r) => `${lastPeriodColLtr}${r}`,
  });

  row++;
  fillSectionRow(ws, row++, '4. PŁYNNOŚĆ I FINANSOWANIE BIEŻĄCE (CASH SWEEP)', 2, yearCol);
  const rOvOpen = addOpRow({ code: 'OP_OV_OPEN', label: 'Overdraft – saldo na początek', fmt: NUM_FMT.pln2, monthFormula: () => '0', yearFormula: () => null });
  const rSlOpen = addOpRow({ code: 'OP_SL_OPEN', label: 'Pożyczka wspólników – saldo na początek', fmt: NUM_FMT.pln2, monthFormula: () => '0', yearFormula: () => null });
  const rCashOpen = addOpRow({ code: 'OP_CASH_OPEN', label: 'Gotówka na początek', fmt: NUM_FMT.pln2, monthFormula: () => '0', yearFormula: () => null });
  const rCfoLink = addOpRow({ code: 'OP_CFO_LINK', label: 'Przepływy operacyjne (z CF)', fmt: NUM_FMT.pln2, role: 'link', monthFormula: () => '0', yearFormula: () => null });
  const rCfiLink = addOpRow({ code: 'OP_CFI_LINK', label: 'Przepływy inwestycyjne (z CF)', fmt: NUM_FMT.pln2, role: 'link', monthFormula: () => '0', yearFormula: () => null });
  const rCashBefore = addOpRow({
    code: 'OP_CASH_BEFORE',
    label: 'Gotówka przed finansowaniem bieżącym',
    fmt: NUM_FMT.pln2,
    role: 'subtotal',
    monthFormula: (_m, col) => `${col}${rCashOpen}+${col}${rCfoLink}+${col}${rCfiLink}`,
    yearFormula: () => null,
  });
  const rOvEnd = addOpRow({
    code: 'OP_OV_END',
    label: 'Overdraft – saldo na koniec',
    fmt: NUM_FMT.pln2,
    role: 'subtotal',
    zeroFormula: 'BO_OVERDRAFT',
    monthFormula: (_m, col) => `MIN(MAX(${col}${rOvOpen}+CFG_MIN_CASH-${col}${rCashBefore},0),CFG_OV_LIMIT)`,
    yearFormula: () => null,
  });
  addOpRow({ code: 'OP_OV_DELTA', label: 'Zmiana overdraftu', fmt: NUM_FMT.pln2, monthFormula: (_m, col) => `${col}${rOvEnd}-${col}${rOvOpen}`, yearFormula: () => null });
  const rCashAfterOv = addOpRow({
    code: 'OP_CASH_AFTER_OV',
    label: 'Gotówka po overdrafcie',
    fmt: NUM_FMT.pln2,
    monthFormula: (_m, col) => `${col}${rCashBefore}+(${col}${rOvEnd}-${col}${rOvOpen})`,
    yearFormula: () => null,
  });
  const rSlDisb = addOpRow({ code: 'OP_SL_DISB', label: 'Pożyczka wspólników – uruchomienie', fmt: NUM_FMT.pln2, monthFormula: (_m, col) => `MAX(0,CFG_MIN_CASH-${col}${rCashAfterOv})` });
  const rSlRep = addOpRow({ code: 'OP_SL_REP', label: 'Pożyczka wspólników – spłata', fmt: NUM_FMT.pln2, monthFormula: (_m, col) => `MIN(${col}${rSlOpen},MAX(0,${col}${rCashAfterOv}-CFG_MIN_CASH))` });
  const rSlEnd = addOpRow({
    code: 'OP_SL_END',
    label: 'Pożyczka wspólników – saldo na koniec',
    fmt: NUM_FMT.pln2,
    role: 'subtotal',
    zeroFormula: 'BO_SH_LOAN',
    monthFormula: (_m, col) => `${col}${rSlOpen}+${col}${rSlDisb}-${col}${rSlRep}`,
    yearFormula: () => null,
  });
  const rCashEnd = addOpRow({
    code: 'OP_CASH_END',
    label: 'Gotówka na koniec miesiąca',
    fmt: NUM_FMT.pln2,
    role: 'total',
    zeroFormula: 'BO_CASH',
    monthFormula: (_m, col) => `${col}${rCashAfterOv}+${col}${rSlDisb}-${col}${rSlRep}`,
    yearFormula: () => null,
  });
  addOpRow({
    code: 'OP_LOAN_END',
    label: 'Kredyt inwestycyjny – saldo na koniec',
    fmt: NUM_FMT.pln2,
    zeroFormula: 'BO_LOAN',
    monthFormula: (_m, _col, prevCol, r) => `${prevCol}${r}`,
    yearFormula: () => null,
  });

  for (let m = 1; m <= P; m++) {
    const prev = colLetter(2 + m);
    setFormula(ws, rOvOpen, 3 + m, `${prev}${rOvEnd}`, 'formula', NUM_FMT.pln2, 'right');
    setFormula(ws, rSlOpen, 3 + m, `${prev}${rSlEnd}`, 'formula', NUM_FMT.pln2, 'right');
    setFormula(ws, rCashOpen, 3 + m, `${prev}${rCashEnd}`, 'formula', NUM_FMT.pln2, 'right');
  }

  wb.definedNames.add(rangeRef(SHEET_NAMES.OPERATIONS, 4, rOvEnd, 3 + P, rOvEnd), 'ROW_OV_END');
  wb.definedNames.add(rangeRef(SHEET_NAMES.OPERATIONS, 4, rSlEnd, 3 + P, rSlEnd), 'ROW_SL_END');

  void yearColLtr;
  ws.columns = [{ width: 24 }, { width: 44 }, { width: 15 }, ...Array.from({ length: P }, () => ({ width: 14 })), { width: 16 }];
  polishWorksheetAppearance(ws, { tabColor: 'FF475569', hiddenCols: [1] });
}

function buildRep04PL(
  wb: ExcelJS.Workbook,
  reg: RepRowRegistry,
  spec: ReportingModelSpec,
  lineToPl: Record<string, string>,
): void {
  const ws = wb.addWorksheet(SHEET_NAMES.PL);
  ws.views = [{ state: 'frozen', xSplit: 5, ySplit: 4 }];
  const periods = spec.metadata.periodDisplayLabels;
  const P = periods.length;
  const yearCol = 6 + P;
  const lastMColLtr = colLetter(5 + P);
  const yearColLtr = colLetter(yearCol);

  setVal(ws, 1, 5, `${spec.metadata.companyName} — Rachunek zysków i strat (${spec.metadata.currency} netto)`, 'title', undefined, 'left');
  setVal(ws, 2, 5, 'Koszty prezentowane jako wartości dodatnie.', 'subtitle', undefined, 'left');

  const hdrRow = 4;
  ['LINE_CODE', 'ROW_TYPE', 'AGG_MODE', 'WF_ROLE', 'Pozycja', ...periods, 'Rok'].forEach((h, idx) =>
    setVal(ws, hdrRow, idx + 1, h, idx < 4 ? 'tech' : 'tableHeader', undefined, idx >= 5 ? 'right' : 'left'),
  );

  let row = 5;
  const addPlRow = (opts: {
    code: string;
    rowType: string;
    aggMode: string;
    wfRole: string;
    label: string;
    fmt: string;
    role: CellRole;
    monthFormula: (m: number, col: string) => string;
    yearFormula?: (r: number) => string;
  }): number => {
    const r = row++;
    reg.pl[opts.code] = r;
    setVal(ws, r, 1, opts.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, opts.rowType, 'tech', undefined, 'left');
    setVal(ws, r, 3, opts.aggMode, 'tech', undefined, 'left');
    setVal(ws, r, 4, opts.wfRole, 'tech', undefined, 'left');
    setVal(ws, r, 5, opts.label, opts.role === 'subtotal' || opts.role === 'total' || opts.role === 'pct' ? opts.role : 'text', undefined, 'left');
    for (let m = 1; m <= P; m++) {
      const col = colLetter(5 + m);
      setFormula(ws, r, 5 + m, opts.monthFormula(m, col), opts.role, opts.fmt, 'right');
    }
    const yf = opts.yearFormula ? opts.yearFormula(r) : `SUM(F${r}:${lastMColLtr}${r})`;
    setFormula(ws, r, yearCol, yf, opts.role === 'total' ? 'total' : opts.role === 'pct' ? 'pct' : 'subtotal', opts.fmt, 'right');
    return r;
  };

  const opLink = (opCode: string, m: number) => qRef(SHEET_NAMES.OPERATIONS, `${colLetter(3 + m)}${reg.op[opCode]}`);

  const revRowNums: number[] = [];
  spec.revenueLines.forEach((rev, i) => {
    const r = addPlRow({
      code: i === 0 && spec.revenueLines.length === 1 ? 'PL_REV_MAIN' : `PL_REV_${customLineSlug(rev.code)}`,
      rowType: 'DETAIL',
      aggMode: 'SUM',
      wfRole: 'NONE',
      label: rev.name,
      fmt: NUM_FMT.pln,
      role: 'link',
      monthFormula: (m) => opLink(`OP_REV_${customLineSlug(rev.code)}`, m),
    });
    revRowNums.push(r);
  });
  const rRev = addPlRow({
    code: 'PL_REV_TOTAL',
    rowType: 'SUBTOTAL',
    aggMode: 'SUM',
    wfRole: 'START',
    label: 'Przychody ze sprzedaży',
    fmt: NUM_FMT.pln,
    role: 'subtotal',
    monthFormula: (_m, col) => `SUM(${col}${revRowNums[0]}:${col}${revRowNums[revRowNums.length - 1]})`,
  });

  // Koszty zmienne (catCode != AMO, FIN && behavior === VARIABLE)
  const varLines = spec.costLines.filter((c) => c.catCode !== 'AMO' && c.catCode !== 'FIN' && c.behavior === 'VARIABLE');
  const fixLines = spec.costLines.filter((c) => c.catCode !== 'AMO' && c.catCode !== 'FIN' && c.behavior === 'FIXED');
  const amoLines = spec.costLines.filter((c) => c.catCode === 'AMO');
  const finLines = spec.costLines.filter((c) => c.catCode === 'FIN');

  const varRows: number[] = [];
  varLines.forEach((cl) => {
    const slug = customLineSlug(cl.code);
    const plCode = `PL_VAR_${slug}`;
    lineToPl[cl.code] = plCode;
    varRows.push(
      addPlRow({
        code: plCode,
        rowType: 'DETAIL',
        aggMode: 'SUM',
        wfRole: 'DELTA_NEG',
        label: cl.name,
        fmt: NUM_FMT.pln,
        role: 'link',
        monthFormula: (m) => opLink(`OP_COST_${slug}`, m),
      }),
    );
  });
  const rVarTot = addPlRow({
    code: 'PL_VAR_TOTAL',
    rowType: 'SUBTOTAL',
    aggMode: 'SUM',
    wfRole: 'NONE',
    label: 'Koszty zmienne razem',
    fmt: NUM_FMT.pln,
    role: 'subtotal',
    monthFormula: (_m, col) => (varRows.length > 0 ? `SUM(${col}${varRows[0]}:${col}${varRows[varRows.length - 1]})` : '0'),
  });
  const rCm = addPlRow({
    code: 'PL_CONTRIB_MARGIN',
    rowType: 'TOTAL',
    aggMode: 'SUM',
    wfRole: 'SUBTOTAL',
    label: 'Marża po kosztach zmiennych',
    fmt: NUM_FMT.pln,
    role: 'total',
    monthFormula: (_m, col) => `${col}${rRev}-${col}${rVarTot}`,
  });
  addPlRow({
    code: 'PL_CONTRIB_MARGIN_PCT',
    rowType: 'PCT',
    aggMode: 'RATIO_REF',
    wfRole: 'NONE',
    label: '% przychodów (Marża zmienna)',
    fmt: NUM_FMT.pct1,
    role: 'pct',
    monthFormula: (_m, col) => `IF(${col}${rRev}=0,0,${col}${rCm}/${col}${rRev})`,
    yearFormula: () => `IF(${yearColLtr}${rRev}=0,0,${yearColLtr}${rCm}/${yearColLtr}${rRev})`,
  });

  const fixRows: number[] = [];
  fixLines.forEach((cl) => {
    const slug = customLineSlug(cl.code);
    const plCode = `PL_FIX_${slug}`;
    lineToPl[cl.code] = plCode;
    fixRows.push(
      addPlRow({
        code: plCode,
        rowType: 'DETAIL',
        aggMode: 'SUM',
        wfRole: 'DELTA_NEG',
        label: cl.name,
        fmt: NUM_FMT.pln,
        role: 'link',
        monthFormula: (m) => opLink(`OP_COST_${slug}`, m),
      }),
    );
  });
  const rFixTot = addPlRow({
    code: 'PL_FIX_TOTAL',
    rowType: 'SUBTOTAL',
    aggMode: 'SUM',
    wfRole: 'NONE',
    label: 'Koszty stałe razem',
    fmt: NUM_FMT.pln,
    role: 'subtotal',
    monthFormula: (_m, col) => (fixRows.length > 0 ? `SUM(${col}${fixRows[0]}:${col}${fixRows[fixRows.length - 1]})` : '0'),
  });
  const rGrant = addPlRow({
    code: 'PL_GRANT_RELEASE',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    wfRole: 'DELTA_POS',
    label: 'Pozostałe przychody operacyjne / dotacje',
    fmt: NUM_FMT.pln,
    role: 'link',
    monthFormula: (m) => opLink('OP_GRANT_RELEASE', m),
  });
  const rEbitda = addPlRow({
    code: 'PL_EBITDA',
    rowType: 'TOTAL',
    aggMode: 'SUM',
    wfRole: 'SUBTOTAL',
    label: 'EBITDA',
    fmt: NUM_FMT.pln,
    role: 'total',
    monthFormula: (_m, col) => `${col}${rCm}-${col}${rFixTot}+${col}${rGrant}`,
  });
  addPlRow({
    code: 'PL_EBITDA_PCT',
    rowType: 'PCT',
    aggMode: 'RATIO_REF',
    wfRole: 'NONE',
    label: '% przychodów (EBITDA)',
    fmt: NUM_FMT.pct1,
    role: 'pct',
    monthFormula: (_m, col) => `IF(${col}${rRev}=0,0,${col}${rEbitda}/${col}${rRev})`,
    yearFormula: () => `IF(${yearColLtr}${rRev}=0,0,${yearColLtr}${rEbitda}/${yearColLtr}${rRev})`,
  });

  const amoRows: number[] = [];
  amoLines.forEach((cl) => {
    const slug = customLineSlug(cl.code);
    const plCode = amoLines.length === 1 ? 'PL_DEPR' : `PL_DEPR_${slug}`;
    lineToPl[cl.code] = plCode;
    amoRows.push(
      addPlRow({
        code: amoLines.length === 1 ? 'PL_DEPR' : plCode,
        rowType: 'DETAIL',
        aggMode: 'SUM',
        wfRole: 'DELTA_NEG',
        label: cl.name,
        fmt: NUM_FMT.pln,
        role: 'link',
        monthFormula: (m) => opLink(`OP_COST_${slug}`, m),
      }),
    );
  });
  const rDepr =
    amoLines.length === 1
      ? amoRows[0]
      : addPlRow({
          code: 'PL_DEPR',
          rowType: amoLines.length === 0 ? 'DETAIL' : 'SUBTOTAL',
          aggMode: 'SUM',
          wfRole: 'DELTA_NEG',
          label: 'Amortyzacja',
          fmt: NUM_FMT.pln,
          role: amoLines.length === 0 ? 'formula' : 'subtotal',
          monthFormula: (_m, col) => (amoRows.length > 0 ? `SUM(${col}${amoRows[0]}:${col}${amoRows[amoRows.length - 1]})` : '0'),
        });

  const rEbit = addPlRow({
    code: 'PL_EBIT',
    rowType: 'TOTAL',
    aggMode: 'SUM',
    wfRole: 'SUBTOTAL',
    label: 'EBIT',
    fmt: NUM_FMT.pln,
    role: 'total',
    monthFormula: (_m, col) => `${col}${rEbitda}-${col}${rDepr}`,
  });

  const finRows: number[] = [];
  finLines.forEach((cl) => {
    const slug = customLineSlug(cl.code);
    const plCode = `PL_FIN_${slug}`;
    lineToPl[cl.code] = plCode;
    finRows.push(
      addPlRow({
        code: plCode,
        rowType: 'DETAIL',
        aggMode: 'SUM',
        wfRole: 'NONE',
        label: cl.name,
        fmt: NUM_FMT.pln2,
        role: 'link',
        monthFormula: (m) => opLink(`OP_COST_${slug}`, m),
      }),
    );
  });
  const rFinTot = addPlRow({
    code: 'PL_FIN_TOTAL',
    rowType: 'SUBTOTAL',
    aggMode: 'SUM',
    wfRole: 'DELTA_NEG',
    label: 'Koszty finansowe razem',
    fmt: NUM_FMT.pln2,
    role: 'subtotal',
    monthFormula: (_m, col) => (finRows.length > 0 ? `SUM(${col}${finRows[0]}:${col}${finRows[finRows.length - 1]})` : '0'),
  });
  const rEbt = addPlRow({
    code: 'PL_EBT',
    rowType: 'SUBTOTAL',
    aggMode: 'SUM',
    wfRole: 'NONE',
    label: 'Wynik brutto (EBT)',
    fmt: NUM_FMT.pln2,
    role: 'subtotal',
    monthFormula: (_m, col) => `${col}${rEbit}-${col}${rFinTot}`,
  });
  const rCit = addPlRow({
    code: 'PL_CIT',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    wfRole: 'DELTA_NEG',
    label: 'Podatek dochodowy (CIT)',
    fmt: NUM_FMT.pln2,
    role: 'formula',
    monthFormula: (m, col) => {
      if (m === 1) return `MAX(0,CFG_CIT*${col}${rEbt})`;
      const prevCol = colLetter(5 + m - 1);
      return `MAX(0,CFG_CIT*SUM($F${rEbt}:${col}${rEbt}))-SUM($F${rEbt + 1}:${prevCol}${rEbt + 1})`;
    },
  });
  const rNet = addPlRow({
    code: 'PL_NET_INCOME',
    rowType: 'TOTAL',
    aggMode: 'SUM',
    wfRole: 'END',
    label: 'Wynik netto',
    fmt: NUM_FMT.pln2,
    role: 'total',
    monthFormula: (_m, col) => `${col}${rEbt}-${col}${rCit}`,
  });
  addPlRow({
    code: 'PL_NET_MARGIN_PCT',
    rowType: 'PCT',
    aggMode: 'RATIO_REF',
    wfRole: 'NONE',
    label: '% przychodów (Marża netto)',
    fmt: NUM_FMT.pct1,
    role: 'pct',
    monthFormula: (_m, col) => `IF(${col}${rRev}=0,0,${col}${rNet}/${col}${rRev})`,
    yearFormula: () => `IF(${yearColLtr}${rRev}=0,0,${yearColLtr}${rNet}/${yearColLtr}${rRev})`,
  });

  wb.definedNames.add(rangeRef(SHEET_NAMES.PL, 1, hdrRow, yearCol, row - 1), 'STMT_PL');
  ws.columns = [{ width: 22 }, { width: 11 }, { width: 11 }, { width: 11 }, { width: 36 }, ...Array.from({ length: P }, () => ({ width: 13 })), { width: 15 }];
  polishWorksheetAppearance(ws, { tabColor: 'FF0F766E', hiddenCols: [1, 2, 3, 4] });
}

function buildRep05BS(wb: ExcelJS.Workbook, reg: RepRowRegistry, spec: ReportingModelSpec): void {
  const ws = wb.addWorksheet(SHEET_NAMES.BS);
  ws.views = [{ state: 'frozen', xSplit: 6, ySplit: 4 }];
  const periods = spec.metadata.periodDisplayLabels;
  const P = periods.length;
  const lastCol = 6 + P;

  setVal(ws, 1, 5, `${spec.metadata.companyName} — Bilans (${spec.simplifiedStatements ? 'uproszczony, ' : ''}${spec.metadata.currency} netto)`, 'title', undefined, 'left');
  setVal(ws, 2, 5, `Moment zero (${spec.metadata.zeroDate}) oraz stany końcowe okresów.`, 'subtitle', undefined, 'left');

  const hdrRow = 4;
  ['LINE_CODE', 'ROW_TYPE', 'AGG_MODE', 'WF_ROLE', 'Pozycja', 'Moment zero', ...periods].forEach((h, idx) =>
    setVal(ws, hdrRow, idx + 1, h, idx < 4 ? 'tech' : 'tableHeader', undefined, idx >= 5 ? 'right' : 'left'),
  );

  let row = 5;
  const addSection = (code: string, label: string) => {
    const r = row++;
    reg.bs[code] = r;
    setVal(ws, r, 1, code, 'tech', undefined, 'left');
    setVal(ws, r, 2, 'SECTION', 'tech', undefined, 'left');
    setVal(ws, r, 3, 'NONE', 'tech', undefined, 'left');
    setVal(ws, r, 4, 'NONE', 'tech', undefined, 'left');
    fillSectionRow(ws, r, label, 5, lastCol);
  };
  const addBsRow = (opts: {
    code: string;
    rowType: string;
    label: string;
    fmt: string;
    role: CellRole;
    zeroFormula: string;
    monthFormula: (m: number, col: string, prevCol: string) => string;
  }): number => {
    const r = row++;
    reg.bs[opts.code] = r;
    setVal(ws, r, 1, opts.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, opts.rowType, 'tech', undefined, 'left');
    setVal(ws, r, 3, 'LAST', 'tech', undefined, 'left');
    setVal(ws, r, 4, 'NONE', 'tech', undefined, 'left');
    setVal(ws, r, 5, opts.label, opts.role === 'total' || opts.role === 'check' ? opts.role : 'text', undefined, 'left');
    setFormula(ws, r, 6, opts.zeroFormula, 'link', opts.fmt, 'right');
    ws.getCell(r, 6).fill = opts.role === 'total' ? FILLS.total : FILLS.zeroCol;
    for (let m = 1; m <= P; m++) {
      const col = colLetter(6 + m);
      const prevCol = colLetter(5 + m);
      setFormula(ws, r, 6 + m, opts.monthFormula(m, col, prevCol), opts.role, opts.fmt, 'right');
    }
    return r;
  };

  const opLink = (opCode: string, m: number) => qRef(SHEET_NAMES.OPERATIONS, `${colLetter(3 + m)}${reg.op[opCode]}`);
  const plLink = (plCode: string, m: number) => qRef(SHEET_NAMES.PL, `${colLetter(5 + m)}${reg.pl[plCode]}`);

  addSection('BS_SEC_ASSETS', 'AKTYWA');
  const rFa = addBsRow({ code: 'BS_FA_NET', rowType: 'DETAIL', label: 'Aktywa trwałe netto', fmt: NUM_FMT.pln2, role: 'link', zeroFormula: 'BO_FA_NET', monthFormula: (m) => opLink('OP_FA_NET', m) });
  addBsRow({ code: 'BS_INVENTORY', rowType: 'DETAIL', label: 'Zapasy', fmt: NUM_FMT.pln2, role: 'link', zeroFormula: 'BO_INV_TOTAL', monthFormula: (m) => opLink('OP_INV_TOTAL', m) });
  addBsRow({ code: 'BS_AR_TRADE', rowType: 'DETAIL', label: 'Należności handlowe', fmt: NUM_FMT.pln2, role: 'link', zeroFormula: 'BO_AR_TOTAL', monthFormula: (m) => opLink('OP_AR_TOTAL', m) });
  addBsRow({ code: 'BS_AR_OTHER', rowType: 'DETAIL', label: 'Pozostałe należności', fmt: NUM_FMT.pln2, role: 'link', zeroFormula: 'BO_OTHER_AR', monthFormula: (m) => opLink('OP_OTHER_AR', m) });
  const rCash = addBsRow({ code: 'BS_CASH', rowType: 'DETAIL', label: 'Środki pieniężne', fmt: NUM_FMT.pln2, role: 'link', zeroFormula: 'BO_CASH', monthFormula: (m) => opLink('OP_CASH_END', m) });
  const rAssets = addBsRow({ code: 'BS_ASSETS_TOTAL', rowType: 'TOTAL', label: 'AKTYWA RAZEM', fmt: NUM_FMT.pln2, role: 'total', zeroFormula: `SUM(F${rFa}:F${rCash})`, monthFormula: (_m, col) => `SUM(${col}${rFa}:${col}${rCash})` });

  addSection('BS_SEC_LIAB', 'PASYWA');
  const rEq = addBsRow({ code: 'BS_EQUITY', rowType: 'DETAIL', label: 'Kapitały własne (w tym wynik bieżący)', fmt: NUM_FMT.pln2, role: 'formula', zeroFormula: 'BO_EQUITY', monthFormula: (m, _col, prevCol) => `${prevCol}${reg.bs.BS_EQUITY}+${plLink('PL_NET_INCOME', m)}` });
  addBsRow({ code: 'BS_AP_TRADE', rowType: 'DETAIL', label: 'Zobowiązania handlowe', fmt: NUM_FMT.pln2, role: 'link', zeroFormula: 'BO_AP_TOTAL', monthFormula: (m) => opLink('OP_AP_TOTAL', m) });
  addBsRow({ code: 'BS_DEFERRED_GRANT', rowType: 'DETAIL', label: 'Rozliczenia międzyokresowe bierne', fmt: NUM_FMT.pln2, role: 'link', zeroFormula: 'BO_DEFERRED_GRANT', monthFormula: (m) => opLink('OP_DEFERRED_GRANT', m) });
  addBsRow({ code: 'BS_LOAN', rowType: 'DETAIL', label: 'Kredyt inwestycyjny', fmt: NUM_FMT.pln2, role: 'link', zeroFormula: 'BO_LOAN', monthFormula: (m) => opLink('OP_LOAN_END', m) });
  addBsRow({ code: 'BS_OVERDRAFT', rowType: 'DETAIL', label: 'Overdraft / finansowanie krótkoterminowe', fmt: NUM_FMT.pln2, role: 'link', zeroFormula: 'BO_OVERDRAFT', monthFormula: (m) => opLink('OP_OV_END', m) });
  const rSl = addBsRow({ code: 'BS_SH_LOAN', rowType: 'DETAIL', label: 'Pożyczka od wspólników', fmt: NUM_FMT.pln2, role: 'link', zeroFormula: 'BO_SH_LOAN', monthFormula: (m) => opLink('OP_SL_END', m) });
  const rLiab = addBsRow({ code: 'BS_LIAB_TOTAL', rowType: 'TOTAL', label: 'PASYWA RAZEM', fmt: NUM_FMT.pln2, role: 'total', zeroFormula: `SUM(F${rEq}:F${rSl})`, monthFormula: (_m, col) => `SUM(${col}${rEq}:${col}${rSl})` });
  const rChk = addBsRow({ code: 'BS_CHECK_BALANCE', rowType: 'CHECK', label: 'Kontrola: Aktywa − Pasywa (powinno być 0)', fmt: NUM_FMT.pln2, role: 'check', zeroFormula: `F${rAssets}-F${rLiab}`, monthFormula: (_m, col) => `${col}${rAssets}-${col}${rLiab}` });

  wb.definedNames.add(rangeRef(SHEET_NAMES.BS, 1, hdrRow, lastCol, rChk), 'STMT_BS');
  wb.definedNames.add(rangeRef(SHEET_NAMES.BS, 6, rChk, lastCol, rChk), 'ROW_BS_CHECK');

  ws.columns = [{ width: 20 }, { width: 11 }, { width: 11 }, { width: 11 }, { width: 42 }, { width: 15 }, ...Array.from({ length: P }, () => ({ width: 14 }))];
  polishWorksheetAppearance(ws, { tabColor: 'FF0F766E', hiddenCols: [1, 2, 3, 4] });
}

function buildRep06CF(wb: ExcelJS.Workbook, reg: RepRowRegistry, spec: ReportingModelSpec): void {
  const ws = wb.addWorksheet(SHEET_NAMES.CF);
  ws.views = [{ state: 'frozen', xSplit: 5, ySplit: 4 }];
  const periods = spec.metadata.periodDisplayLabels;
  const P = periods.length;
  const yearCol = 6 + P;
  const lastMColLtr = colLetter(5 + P);

  setVal(ws, 1, 5, `${spec.metadata.companyName} — Rachunek przepływów pieniężnych (${spec.simplifiedStatements ? 'uproszczony, ' : ''}${spec.metadata.currency} netto)`, 'title', undefined, 'left');
  setVal(ws, 2, 5, 'Metoda pośrednia uzgodniona z bilansem.', 'subtitle', undefined, 'left');

  const hdrRow = 4;
  ['LINE_CODE', 'ROW_TYPE', 'AGG_MODE', 'WF_ROLE', 'Pozycja', ...periods, 'Rok'].forEach((h, idx) =>
    setVal(ws, hdrRow, idx + 1, h, idx < 4 ? 'tech' : 'tableHeader', undefined, idx >= 5 ? 'right' : 'left'),
  );

  let row = 5;
  const addSection = (code: string, label: string) => {
    const r = row++;
    reg.cf[code] = r;
    setVal(ws, r, 1, code, 'tech', undefined, 'left');
    setVal(ws, r, 2, 'SECTION', 'tech', undefined, 'left');
    setVal(ws, r, 3, 'NONE', 'tech', undefined, 'left');
    setVal(ws, r, 4, 'NONE', 'tech', undefined, 'left');
    fillSectionRow(ws, r, label, 5, yearCol);
  };
  const addCfRow = (opts: {
    code: string;
    rowType: string;
    aggMode: string;
    label: string;
    fmt: string;
    role: CellRole;
    monthFormula: (m: number, col: string) => string;
    yearFormula?: (r: number) => string;
  }): number => {
    const r = row++;
    reg.cf[opts.code] = r;
    setVal(ws, r, 1, opts.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, opts.rowType, 'tech', undefined, 'left');
    setVal(ws, r, 3, opts.aggMode, 'tech', undefined, 'left');
    setVal(ws, r, 4, 'NONE', 'tech', undefined, 'left');
    setVal(ws, r, 5, opts.label, opts.role === 'total' || opts.role === 'subtotal' || opts.role === 'check' ? opts.role : 'text', undefined, 'left');
    for (let m = 1; m <= P; m++) {
      const col = colLetter(5 + m);
      setFormula(ws, r, 5 + m, opts.monthFormula(m, col), opts.role, opts.fmt, 'right');
    }
    const yf = opts.yearFormula ? opts.yearFormula(r) : `SUM(F${r}:${lastMColLtr}${r})`;
    setFormula(ws, r, yearCol, yf, opts.role === 'total' ? 'total' : opts.role === 'check' ? 'check' : 'subtotal', opts.fmt, 'right');
    return r;
  };

  const plLink = (plCode: string, m: number) => qRef(SHEET_NAMES.PL, `${colLetter(5 + m)}${reg.pl[plCode]}`);
  const opLink = (opCode: string, m: number) => qRef(SHEET_NAMES.OPERATIONS, `${colLetter(3 + m)}${reg.op[opCode]}`);
  const bsLink = (bsCode: string, m: number) => qRef(SHEET_NAMES.BS, `${colLetter(6 + m)}${reg.bs[bsCode]}`);

  addSection('CF_SEC_OP', 'DZIAŁALNOŚĆ OPERACYJNA');
  const rNet = addCfRow({ code: 'CF_NET_INCOME', rowType: 'DETAIL', aggMode: 'SUM', label: 'Wynik netto', fmt: NUM_FMT.pln2, role: 'link', monthFormula: (m) => plLink('PL_NET_INCOME', m) });
  addCfRow({ code: 'CF_DEPR', rowType: 'DETAIL', aggMode: 'SUM', label: 'Amortyzacja', fmt: NUM_FMT.pln2, role: 'link', monthFormula: (m) => plLink('PL_DEPR', m) });
  const rGrant = addCfRow({ code: 'CF_GRANT_NONCASH', rowType: 'DETAIL', aggMode: 'SUM', label: 'Rozliczenie dotacji / RMK', fmt: NUM_FMT.pln2, role: 'link', monthFormula: (m) => `-${plLink('PL_GRANT_RELEASE', m)}` });
  const rCfo = addCfRow({ code: 'CF_CFO', rowType: 'TOTAL', aggMode: 'SUM', label: 'Przepływy z działalności operacyjnej', fmt: NUM_FMT.pln2, role: 'total', monthFormula: (_m, col) => `SUM(${col}${rNet}:${col}${rGrant})` });

  addSection('CF_SEC_INV', 'DZIAŁALNOŚĆ INWESTYCYJNA');
  const rCapex = addCfRow({ code: 'CF_CAPEX', rowType: 'DETAIL', aggMode: 'SUM', label: 'Nakłady inwestycyjne (CapEx)', fmt: NUM_FMT.pln2, role: 'link', monthFormula: (m) => `-${opLink('OP_CAPEX', m)}` });
  const rCfi = addCfRow({ code: 'CF_CFI', rowType: 'TOTAL', aggMode: 'SUM', label: 'Przepływy z działalności inwestycyjnej', fmt: NUM_FMT.pln2, role: 'total', monthFormula: (_m, col) => `${col}${rCapex}` });

  addSection('CF_SEC_FIN', 'DZIAŁALNOŚĆ FINANSOWA');
  const rDeltaOv = addCfRow({ code: 'CF_DELTA_OV', rowType: 'DETAIL', aggMode: 'SUM', label: 'Zmiana overdraftu', fmt: NUM_FMT.pln2, role: 'link', monthFormula: (m) => opLink('OP_OV_DELTA', m) });
  addCfRow({ code: 'CF_SH_LOAN_DISB', rowType: 'DETAIL', aggMode: 'SUM', label: 'Pożyczka wspólników – uruchomienie', fmt: NUM_FMT.pln2, role: 'link', monthFormula: (m) => opLink('OP_SL_DISB', m) });
  const rSlRep = addCfRow({ code: 'CF_SH_LOAN_REP', rowType: 'DETAIL', aggMode: 'SUM', label: 'Pożyczka wspólników – spłata', fmt: NUM_FMT.pln2, role: 'link', monthFormula: (m) => `-${opLink('OP_SL_REP', m)}` });
  const rCff = addCfRow({ code: 'CF_CFF', rowType: 'TOTAL', aggMode: 'SUM', label: 'Przepływy z działalności finansowej', fmt: NUM_FMT.pln2, role: 'total', monthFormula: (_m, col) => `SUM(${col}${rDeltaOv}:${col}${rSlRep})` });

  addSection('CF_SEC_CASH', 'STAN ŚRODKÓW PIENIĘŻNYCH');
  const rDeltaCash = addCfRow({ code: 'CF_NET_CASH_CHANGE', rowType: 'SUBTOTAL', aggMode: 'SUM', label: 'Zmiana stanu środków pieniężnych', fmt: NUM_FMT.pln2, role: 'subtotal', monthFormula: (_m, col) => `${col}${rCfo}+${col}${rCfi}+${col}${rCff}` });
  const rCashOpen = addCfRow({ code: 'CF_CASH_OPEN', rowType: 'DETAIL', aggMode: 'FIRST', label: 'Środki pieniężne na początek', fmt: NUM_FMT.pln2, role: 'link', monthFormula: (m) => opLink('OP_CASH_OPEN', m), yearFormula: (r) => `F${r}` });
  const rCashEnd = addCfRow({ code: 'CF_CASH_END', rowType: 'TOTAL', aggMode: 'LAST', label: 'Środki pieniężne na koniec', fmt: NUM_FMT.pln2, role: 'total', monthFormula: (_m, col) => `${col}${rCashOpen}+${col}${rDeltaCash}`, yearFormula: (r) => `${lastMColLtr}${r}` });
  const rChk = addCfRow({
    code: 'CF_CHECK_VS_BS',
    rowType: 'CHECK',
    aggMode: 'LAST',
    label: 'Kontrola: CF – Bilans (powinno być 0)',
    fmt: NUM_FMT.pln2,
    role: 'check',
    monthFormula: (m, col) => `${col}${rCashEnd}-${bsLink('BS_CASH', m)}`,
    yearFormula: () => `${colLetter(yearCol)}${rCashEnd}-${qRef(SHEET_NAMES.BS, `${colLetter(6 + P)}${reg.bs.BS_CASH}`)}`,
  });

  wb.definedNames.add(rangeRef(SHEET_NAMES.CF, 1, hdrRow, yearCol, rChk), 'STMT_CF');
  wb.definedNames.add(rangeRef(SHEET_NAMES.CF, 6, rChk, yearCol, rChk), 'ROW_CF_CHECK');
  ws.columns = [{ width: 22 }, { width: 11 }, { width: 11 }, { width: 11 }, { width: 44 }, ...Array.from({ length: P }, () => ({ width: 14 })), { width: 15 }];
  polishWorksheetAppearance(ws, { tabColor: 'FF0F766E', hiddenCols: [1, 2, 3, 4] });
}

function buildRep07RatiosAndChecks(wb: ExcelJS.Workbook, reg: RepRowRegistry, spec: ReportingModelSpec): void {
  const ws = wb.addWorksheet(SHEET_NAMES.RATIOS);
  ws.views = [{ state: 'frozen', xSplit: 5, ySplit: 4 }];
  const periods = spec.metadata.periodDisplayLabels;
  const P = periods.length;
  const yearCol = 6 + P;
  const yearColLtr = colLetter(yearCol);
  const lastMColLtr = colLetter(5 + P);

  setVal(ws, 1, 5, `${spec.metadata.companyName} — Wskaźniki finansowe i Audytor Integralności`, 'title', undefined, 'left');
  setVal(ws, 2, 5, 'Rentowność, płynność oraz bramki kontrolne modelu.', 'subtitle', undefined, 'left');

  const hdrRow = 4;
  ['LINE_CODE', 'ROW_TYPE', 'AGG_MODE', 'WF_ROLE', 'Wskaźnik', ...periods, 'Rok / Koniec'].forEach((h, idx) =>
    setVal(ws, hdrRow, idx + 1, h, idx < 4 ? 'tech' : 'tableHeader', undefined, idx >= 5 ? 'right' : 'left'),
  );

  let row = 5;
  const addSection = (code: string, label: string) => {
    const r = row++;
    reg.rt[code] = r;
    setVal(ws, r, 1, code, 'tech', undefined, 'left');
    setVal(ws, r, 2, 'SECTION', 'tech', undefined, 'left');
    setVal(ws, r, 3, 'NONE', 'tech', undefined, 'left');
    setVal(ws, r, 4, 'NONE', 'tech', undefined, 'left');
    fillSectionRow(ws, r, label, 5, yearCol);
  };
  const addRtRow = (opts: {
    code: string;
    rowType: string;
    aggMode: string;
    label: string;
    fmt: string;
    monthFormula: (m: number) => string;
    yearFormula: (r: number) => string;
  }): number => {
    const r = row++;
    reg.rt[opts.code] = r;
    setVal(ws, r, 1, opts.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, opts.rowType, 'tech', undefined, 'left');
    setVal(ws, r, 3, opts.aggMode, 'tech', undefined, 'left');
    setVal(ws, r, 4, 'NONE', 'tech', undefined, 'left');
    setVal(ws, r, 5, opts.label, 'text', undefined, 'left');
    for (let m = 1; m <= P; m++) {
      setFormula(ws, r, 5 + m, opts.monthFormula(m), 'formula', opts.fmt, 'right');
    }
    setFormula(ws, r, yearCol, opts.yearFormula(r), 'subtotal', opts.fmt, 'right');
    return r;
  };

  const plCell = (code: string, m: number) => qRef(SHEET_NAMES.PL, `${colLetter(5 + m)}${reg.pl[code]}`);
  const plYearCell = (code: string) => qRef(SHEET_NAMES.PL, `${yearColLtr}${reg.pl[code]}`);
  const bsCell = (code: string, m: number) => qRef(SHEET_NAMES.BS, `${colLetter(6 + m)}${reg.bs[code]}`);

  addSection('RT_SEC_PROF', 'RENTOWNOŚĆ');
  addRtRow({ code: 'RT_CM_PCT', rowType: 'PCT', aggMode: 'RATIO_REF', label: 'Marża po kosztach zmiennych (%)', fmt: NUM_FMT.pct1, monthFormula: (m) => `IF(${plCell('PL_REV_TOTAL', m)}=0,0,${plCell('PL_CONTRIB_MARGIN', m)}/${plCell('PL_REV_TOTAL', m)})`, yearFormula: () => `IF(${plYearCell('PL_REV_TOTAL')}=0,0,${plYearCell('PL_CONTRIB_MARGIN')}/${plYearCell('PL_REV_TOTAL')})` });
  addRtRow({ code: 'RT_EBITDA_PCT', rowType: 'PCT', aggMode: 'RATIO_REF', label: 'Marża EBITDA (%)', fmt: NUM_FMT.pct1, monthFormula: (m) => `IF(${plCell('PL_REV_TOTAL', m)}=0,0,${plCell('PL_EBITDA', m)}/${plCell('PL_REV_TOTAL', m)})`, yearFormula: () => `IF(${plYearCell('PL_REV_TOTAL')}=0,0,${plYearCell('PL_EBITDA')}/${plYearCell('PL_REV_TOTAL')})` });
  addRtRow({ code: 'RT_EBIT_PCT', rowType: 'PCT', aggMode: 'RATIO_REF', label: 'Marża EBIT (%)', fmt: NUM_FMT.pct1, monthFormula: (m) => `IF(${plCell('PL_REV_TOTAL', m)}=0,0,${plCell('PL_EBIT', m)}/${plCell('PL_REV_TOTAL', m)})`, yearFormula: () => `IF(${plYearCell('PL_REV_TOTAL')}=0,0,${plYearCell('PL_EBIT')}/${plYearCell('PL_REV_TOTAL')})` });
  addRtRow({ code: 'RT_NET_PCT', rowType: 'PCT', aggMode: 'RATIO_REF', label: 'Marża netto (%)', fmt: NUM_FMT.pct1, monthFormula: (m) => `IF(${plCell('PL_REV_TOTAL', m)}=0,0,${plCell('PL_NET_INCOME', m)}/${plCell('PL_REV_TOTAL', m)})`, yearFormula: () => `IF(${plYearCell('PL_REV_TOTAL')}=0,0,${plYearCell('PL_NET_INCOME')}/${plYearCell('PL_REV_TOTAL')})` });

  addSection('RT_SEC_LIQ', 'PŁYNNOŚĆ I ZADŁUŻENIE');
  addRtRow({ code: 'RT_CURRENT_RATIO', rowType: 'RATIO', aggMode: 'LAST', label: 'Płynność bieżąca (Current Ratio)', fmt: NUM_FMT.ratio, monthFormula: (m) => `IF((${bsCell('BS_AP_TRADE', m)}+${bsCell('BS_OVERDRAFT', m)})=0,0,(${bsCell('BS_INVENTORY', m)}+${bsCell('BS_AR_TRADE', m)}+${bsCell('BS_AR_OTHER', m)}+${bsCell('BS_CASH', m)})/(${bsCell('BS_AP_TRADE', m)}+${bsCell('BS_OVERDRAFT', m)}))`, yearFormula: (r) => `${lastMColLtr}${r}` });
  addRtRow({ code: 'RT_NET_DEBT', rowType: 'DETAIL', aggMode: 'LAST', label: `Dług netto (${spec.metadata.currency})`, fmt: NUM_FMT.pln, monthFormula: (m) => `${bsCell('BS_OVERDRAFT', m)}+${bsCell('BS_SH_LOAN', m)}+${bsCell('BS_LOAN', m)}-${bsCell('BS_CASH', m)}`, yearFormula: (r) => `${lastMColLtr}${r}` });
  addRtRow({ code: 'RT_OV_UTIL', rowType: 'PCT', aggMode: 'LAST', label: 'Wykorzystanie limitu overdraftu', fmt: NUM_FMT.pct1, monthFormula: (m) => `IF(CFG_OV_LIMIT=0,0,${bsCell('BS_OVERDRAFT', m)}/CFG_OV_LIMIT)`, yearFormula: (r) => `${lastMColLtr}${r}` });
  const rEqRat = addRtRow({ code: 'RT_EQUITY_RATIO', rowType: 'PCT', aggMode: 'LAST', label: 'Kapitał własny / aktywa', fmt: NUM_FMT.pct1, monthFormula: (m) => `IF(${bsCell('BS_ASSETS_TOTAL', m)}=0,0,${bsCell('BS_EQUITY', m)}/${bsCell('BS_ASSETS_TOTAL', m)})`, yearFormula: (r) => `${lastMColLtr}${r}` });

  wb.definedNames.add(rangeRef(SHEET_NAMES.RATIOS, 1, hdrRow, yearCol, rEqRat), 'STMT_RATIOS');

  const chkSecRow = rEqRat + 2;
  const chkHdrRow = chkSecRow + 1;
  fillSectionRow(ws, chkSecRow, 'AUDYTOR SPÓJNOŚCI MODELU (TBL_AUDIT_CHECKS)', 5, 9);
  ['CheckCode', 'CheckName', 'Severity', 'ActualValue', 'Tolerance', 'Status'].forEach((h, idx) =>
    setVal(ws, chkHdrRow, 4 + idx, h, idx === 0 ? 'tech' : 'tableHeader', undefined, idx === 3 || idx === 4 ? 'right' : idx === 5 || idx === 2 ? 'center' : 'left'),
  );

  const checks: Array<[string, string, 'CRITICAL' | 'WARNING', string, number, string]> = [
    ['CHK_BS_BALANCE', 'Równowaga bilansu (Aktywa = Pasywa)', 'CRITICAL', 'MAX(ABS(MAX(ROW_BS_CHECK)),ABS(MIN(ROW_BS_CHECK)))', 0.01, NUM_FMT.pln2],
    ['CHK_CF_VS_BS', 'Uzgodnienie gotówki CF vs Bilans', 'CRITICAL', 'MAX(ABS(MAX(ROW_CF_CHECK)),ABS(MIN(ROW_CF_CHECK)))', 0.01, NUM_FMT.pln2],
    ['CHK_ALLOC_VS_PL', 'Uzgodnienie kosztów działów vs RZiS (przed CIT)', 'CRITICAL', 'MAX(ABS(MAX(ROW_ALLOC_DIFF)),ABS(MIN(ROW_ALLOC_DIFF)))', 0.01, NUM_FMT.pln2],
    ['CHK_ALLOC_MATRIX_100', 'Każda linia kosztowa alokowana w 100%', 'CRITICAL', 'MAX(ABS(MAX(COL_ALLOC_ROW_SUMS)-1),ABS(MIN(COL_ALLOC_ROW_SUMS)-1))', 0.0001, NUM_FMT.pct2],
    ['CHK_HEADCOUNT_SYNC', 'Spójność etatu łącznego', 'CRITICAL', 'ABS(CFG_HEADCOUNT_TOTAL-SUM(COL_DEPT_HEADCOUNT))', 0.0001, NUM_FMT.ratio],
    ['CHK_OV_LIMIT_BREACH', 'Respektowanie limitu overdraftu', 'CRITICAL', 'MAX(0,MAX(ROW_OV_END)-CFG_OV_LIMIT)', 0.01, NUM_FMT.pln2],
    ['CHK_SH_LOAN_TRIGGERED', 'Uruchomienie awaryjnej pożyczki wspólników (ostrzeżenie)', 'WARNING', 'MAX(ROW_SL_END)', 0.01, NUM_FMT.pln2],
  ];
  if (spec.simplifiedStatements) {
    checks.push([
      'CHK_SIMPLIFIED_BS_CF',
      'Bilans i Cash Flow wyliczone metodą uproszczoną (brak pełnego bilansu w pliku źródłowym)',
      'WARNING',
      '1',
      0,
      NUM_FMT.plainInt,
    ]);
  }

  const chkStart = chkHdrRow + 1;
  checks.forEach(([code, name, sev, formula, tol, fmt], idx) => {
    const r = chkStart + idx;
    setVal(ws, r, 4, code, 'tech', undefined, 'left');
    setVal(ws, r, 5, name, 'text', undefined, 'left');
    setVal(ws, r, 6, sev, 'tech', undefined, 'center');
    setFormula(ws, r, 7, formula, 'formula', fmt, 'right');
    setVal(ws, r, 8, tol, 'input', fmt, 'right');
    setFormula(ws, r, 9, `IF(G${r}<=H${r},"OK",IF(F${r}="WARNING","UWAGA","BLAD"))`, 'check', undefined, 'center');
  });
  wb.definedNames.add(rangeRef(SHEET_NAMES.RATIOS, 4, chkHdrRow, 9, chkStart + checks.length - 1), 'TBL_AUDIT_CHECKS');

  ws.columns = [{ width: 20 }, { width: 11 }, { width: 11 }, { width: 24 }, { width: 46 }, { width: 14 }, ...Array.from({ length: P + 2 }, () => ({ width: 14 }))];
  polishWorksheetAppearance(ws, { tabColor: 'FF7C3AED', hiddenCols: [1, 2, 3, 4] });
}

function wireRepLinks(
  wb: ExcelJS.Workbook,
  reg: RepRowRegistry,
  headcountRow: number,
  allocMeta: { helperStartCol: number; periodCount: number },
  spec: ReportingModelSpec,
  lineToPl: Record<string, string>,
): void {
  const wsAsm = wb.getWorksheet(SHEET_NAMES.ASSUMPTIONS)!;
  const wsAlloc = wb.getWorksheet(SHEET_NAMES.ALLOCATION)!;
  const wsOp = wb.getWorksheet(SHEET_NAMES.OPERATIONS)!;
  const P = allocMeta.periodCount;

  setFormula(wsAsm, headcountRow, 3, 'SUM(COL_DEPT_HEADCOUNT)', 'link', NUM_FMT.int, 'right');

  for (let m = 1; m <= P; m++) {
    const cfCol = colLetter(5 + m);
    setFormula(wsOp, reg.op.OP_CFO_LINK, 3 + m, qRef(SHEET_NAMES.CF, `${cfCol}${reg.cf.CF_CFO}`), 'link', NUM_FMT.pln2, 'right');
    setFormula(wsOp, reg.op.OP_CFI_LINK, 3 + m, qRef(SHEET_NAMES.CF, `${cfCol}${reg.cf.CF_CFI}`), 'link', NUM_FMT.pln2, 'right');
  }

  const clYearCol = 5 + P;
  const clLastMColLtr = colLetter(4 + P);
  const clYearColLtr = colLetter(clYearCol);

  for (const cl of spec.costLines) {
    const clRow = reg.costLineRow[cl.code];
    const plCode = lineToPl[cl.code];
    const plRow = reg.pl[plCode];
    for (let m = 1; m <= P; m++) {
      const plCol = colLetter(5 + m);
      setFormula(wsAlloc, clRow, 4 + m, qRef(SHEET_NAMES.PL, `${plCol}${plRow}`), 'link', NUM_FMT.pln2, 'right');
    }
    setFormula(wsAlloc, clRow, clYearCol, `SUM(E${clRow}:${clLastMColLtr}${clRow})`, 'subtotal', NUM_FMT.pln2, 'right');

    const allocRow = reg.allocLine[cl.code];
    spec.departments.forEach((_d, di) => {
      const weightCol = colLetter(6 + di);
      const helperCol = allocMeta.helperStartCol + di;
      setFormula(wsAlloc, allocRow, helperCol, `${weightCol}${allocRow}*$${clYearColLtr}$${clRow}`, 'formula', NUM_FMT.pln2, 'right');
    });
  }

  const clStart = reg.ranges.costLinesStart;
  const clEnd = reg.ranges.costLinesEnd;
  const clTotRow = reg.ranges.costLinesTotalRow;
  for (let m = 1; m <= P + 1; m++) {
    const col = colLetter(4 + m);
    setFormula(wsAlloc, clTotRow, 4 + m, `SUM(${col}${clStart}:${col}${clEnd})`, 'total', NUM_FMT.pln2, 'right');
  }

  const allocStart = reg.ranges.allocStart;
  const allocEnd = reg.ranges.allocEnd;
  const dcStart = reg.ranges.deptCostsStart;
  const dcEnd = reg.ranges.deptCostsEnd;
  const dcAllocSumRow = dcEnd + 1;
  const dcRzisSumRow = dcEnd + 2;
  const dcDiffRow = reg.ranges.allocDiffRow;
  const dcYearCol = 3 + P;
  const dcYearColLtr = colLetter(dcYearCol);
  const dcLastMColLtr = colLetter(2 + P);
  const dcShareCol = dcYearCol + 1;
  const dcShareColLtr = colLetter(dcShareCol);

  spec.departments.forEach((d, di) => {
    const r = reg.deptCostRow[d.code];
    const wCol = colLetter(6 + di);
    for (let m = 1; m <= P; m++) {
      const clCol = colLetter(4 + m);
      setFormula(
        wsAlloc,
        r,
        2 + m,
        `SUMPRODUCT(${wCol}$${allocStart}:${wCol}$${allocEnd},${clCol}$${clStart}:${clCol}$${clEnd})`,
        'formula',
        NUM_FMT.pln2,
        'right',
      );
    }
    setFormula(wsAlloc, r, dcYearCol, `SUM(C${r}:${dcLastMColLtr}${r})`, 'subtotal', NUM_FMT.pln2, 'right');
    setFormula(wsAlloc, r, dcShareCol, `IF($${dcYearColLtr}$${dcAllocSumRow}=0,0,${dcYearColLtr}${r}/$${dcYearColLtr}$${dcAllocSumRow})`, 'pct', NUM_FMT.pct1, 'right');
  });

  for (let m = 1; m <= P + 1; m++) {
    const dcCol = colLetter(2 + m);
    const plCol = colLetter(5 + m);
    setFormula(wsAlloc, dcAllocSumRow, 2 + m, `SUM(${dcCol}${dcStart}:${dcCol}${dcEnd})`, 'total', NUM_FMT.pln2, 'right');
    setFormula(
      wsAlloc,
      dcRzisSumRow,
      2 + m,
      `${qRef(SHEET_NAMES.PL, `${plCol}${reg.pl.PL_VAR_TOTAL}`)}+${qRef(SHEET_NAMES.PL, `${plCol}${reg.pl.PL_FIX_TOTAL}`)}+${qRef(SHEET_NAMES.PL, `${plCol}${reg.pl.PL_DEPR}`)}+${qRef(SHEET_NAMES.PL, `${plCol}${reg.pl.PL_FIN_TOTAL}`)}`,
      'link',
      NUM_FMT.pln2,
      'right',
    );
    setFormula(wsAlloc, dcDiffRow, 2 + m, `${dcCol}${dcAllocSumRow}-${dcCol}${dcRzisSumRow}`, 'check', NUM_FMT.pln2, 'right');
    if (m === P + 1) {
      setFormula(wsAlloc, dcAllocSumRow, dcShareCol, `SUM(${dcShareColLtr}${dcStart}:${dcShareColLtr}${dcEnd})`, 'total', NUM_FMT.pct1, 'right');
    }
  }
}

export function buildReportingWorkbook(spec: ReportingModelSpec): {
  wb: ExcelJS.Workbook;
  formulaCount: number;
} {
  if (spec.departments.length === 0) {
    throw new Error('Model sprawozdawczy wymaga co najmniej 1 działu.');
  }
  if (spec.revenueLines.length === 0) {
    spec.revenueLines.push({
      code: 'REV_MAIN',
      name: 'Przychody ze sprzedaży',
      monthlyAmounts: Array.from({ length: spec.metadata.periodHeaders.length }, () => 0),
    });
  }
  if (spec.costLines.length === 0) {
    spec.costLines.push({
      code: 'COST_MAIN',
      name: 'Pozostałe koszty operacyjne',
      catCode: spec.categories[0]?.code ?? 'ADM',
      behavior: 'FIXED',
      calcMode: 'MONTHLY_FIXED',
      amount: 0,
      monthlyAmounts: Array.from({ length: spec.metadata.periodHeaders.length }, () => 0),
      allocMode: 'DIRECT',
      weights: { [spec.departments[0].code]: 1 },
      hasOwnSlider: false,
    });
  }

  const wb = new ExcelJS.Workbook();
  wb.creator = 'FinPulse Smart Import Builder';
  wb.created = new Date();
  wb.properties.date1904 = false;
  wb.calcProperties = { fullCalcOnLoad: true };

  const reg: RepRowRegistry = {
    op: {},
    pl: {},
    bs: {},
    cf: {},
    rt: {},
    srcRev: {},
    srcCost: {},
    srcGrantRow: 0,
    srcCapexRow: 0,
    allocDept: {},
    allocLine: {},
    costLineRow: {},
    deptCostRow: {},
    ranges: {
      deptStart: 0,
      deptEnd: 0,
      allocStart: 0,
      allocEnd: 0,
      costLinesStart: 0,
      costLinesEnd: 0,
      deptCostsStart: 0,
      deptCostsEnd: 0,
      costLinesTotalRow: 0,
      allocDiffRow: 0,
    },
  };

  const lineToPl: Record<string, string> = {};
  const { headcountRow } = buildRep01Assumptions(wb, reg, spec);
  const allocMeta = buildRep02AllocationStructure(wb, reg, spec);
  buildRep03Operations(wb, reg, spec);
  buildRep04PL(wb, reg, spec, lineToPl);
  buildRep05BS(wb, reg, spec);
  buildRep06CF(wb, reg, spec);
  buildRep07RatiosAndChecks(wb, reg, spec);
  wireRepLinks(wb, reg, headcountRow, allocMeta, spec, lineToPl);
  buildRep00UI(wb, spec);

  const { formulaCount } = evaluateAndCacheWorkbookFormulas(wb);
  return { wb, formulaCount };
}
