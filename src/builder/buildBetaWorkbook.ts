import ExcelJS from 'exceljs';
import { SHEET_NAMES } from '@/types/contract';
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
  BetaModelSpec,
  SpecCustomCostLine,
} from './modelSpec';

interface RowRegistry {
  op: Record<string, number>;
  pl: Record<string, number>;
  bs: Record<string, number>;
  cf: Record<string, number>;
  rt: Record<string, number>;
  allocDept: Record<string, number>;
  allocLine: Record<string, number>;
  costLineRow: Record<string, number>;
  deptCostRow: Record<string, number>;
  custSeriesRow: Record<string, number>;
  ranges: {
    rawPricesQ: { start: number; end: number };
    productsStart: number;
    productsEnd: number;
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

export function customLineSlug(code: string): string {
  const cleaned = code
    .trim()
    .toUpperCase()
    .replace(/^COST_(CUST_)?/, '')
    .replace(/[^A-Z0-9_]/g, '_');
  return cleaned || 'ITEM';
}

function getEffectiveSliders(spec: BetaModelSpec) {
  const sliders = spec.sliders.map((s) => ({ ...s }));
  const existingTargets = new Set(sliders.map((s) => s.targetRef));
  let sortIdx = 0;
  for (const cl of spec.customCostLines) {
    if (!cl.hasOwnSlider) continue;
    const slug = customLineSlug(cl.code);
    const targetRef = `SIM_CUST_${slug}_DELTA`;
    if (existingTargets.has(targetRef)) continue;
    existingTargets.add(targetRef);
    sortIdx++;
    sliders.push({
      sliderId: `cust_${slug.toLowerCase()}`,
      group: cl.behavior === 'VARIABLE' ? 'Koszty zmienne' : 'Koszty stałe',
      label: cl.name,
      targetRef,
      mode: 'DELTA_PCT',
      format: 'percent_signed',
      min: -0.5,
      max: 0.5,
      step: 0.01,
      quickBar: false,
      sortOrder: 90 + sortIdx,
      unit: '%',
      tooltip: `Zmiana pozycji kosztowej: ${cl.name}`,
    });
  }
  return sliders;
}

function build00UI(wb: ExcelJS.Workbook, spec: BetaModelSpec): void {
  const ws = wb.addWorksheet(SHEET_NAMES.UI);
  ws.views = [{ state: 'frozen', ySplit: 0 }];

  setVal(
    ws,
    1,
    1,
    'FinPulse / BETA — Konfiguracja interfejsu i kontraktu modelu (v1.0)',
    'title',
    undefined,
    'left',
  );
  setVal(
    ws,
    2,
    1,
    'Zakładka techniczna sterująca panelem suwaków i presetów w aplikacji FinPulse. Podczas standardowego budżetowania nie wymaga edycji.',
    'subtitle',
    undefined,
    'left',
  );

  fillSectionRow(ws, 4, '1. METADANE MODELU', 1, 3);
  ['Klucz', 'Wartość', 'Opis'].forEach((h, idx) =>
    setVal(ws, 5, idx + 1, h, 'tableHeader', undefined, 'left'),
  );

  const metaRows: Array<[string, string | number, string, string?]> = [
    ['META_SCHEMA_VERSION', spec.metadata.schemaVersion || '1.0', 'Wersja kontraktu danych FinPulse'],
    ['META_COMPANY_NAME', spec.metadata.companyName, 'Nazwa spółki wyświetlana w nagłówku'],
    ['META_BUDGET_TITLE', spec.metadata.budgetTitle, 'Tytuł modelu i horyzontu budżetowego'],
    ['META_CURRENCY', spec.metadata.currency, 'Waluta bazowa sprawozdań'],
    ['META_UNIT_SCALE', spec.metadata.unitScale, 'Skala prezentacji tabel (1000 = tys.)', NUM_FMT.plainInt],
    ['META_ZERO_DATE', spec.metadata.zeroDate, 'Data bilansu otwarcia (Moment zero)'],
    ['META_DEFAULT_PERIOD', spec.metadata.defaultPeriod, 'Domyślny okres po uruchomieniu (1–12 lub 0 = cały rok)', NUM_FMT.plainInt],
  ];

  metaRows.forEach(([key, val, desc, fmt], idx) => {
    const r = 6 + idx;
    setVal(ws, r, 1, key, 'tech', undefined, 'left');
    setVal(ws, r, 2, val, 'input', fmt, typeof val === 'number' ? 'right' : 'left');
    setVal(ws, r, 3, desc, 'text', undefined, 'left');
    wb.definedNames.add(rangeRef(SHEET_NAMES.UI, 2, r), key);
  });

  // Sekcja 2: Tabela Suwaków
  fillSectionRow(ws, 14, '2. KONFIGURACJA SUWAKÓW SYMULACJI (WHAT-IF)', 1, 13);
  const sliderHeaders = [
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
  ];
  sliderHeaders.forEach((h, idx) =>
    setVal(ws, 15, idx + 1, h, 'tableHeader', undefined, idx >= 6 && idx <= 10 ? 'right' : 'left'),
  );

  const sliders = getEffectiveSliders(spec);
  sliders.forEach((s, idx) => {
    const r = 16 + idx;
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
      setVal(
        ws,
        r,
        c,
        val,
        role,
        fmt,
        typeof val === 'number' ? 'right' : c === 10 ? 'center' : 'left',
      );
    });
  });

  const sliderEndRow = 15 + sliders.length;
  wb.definedNames.add(rangeRef(SHEET_NAMES.UI, 1, 15, 13, sliderEndRow), 'TBL_UI_SLIDERS');

  // Sekcja 3: Presety
  const presetSecRow = sliderEndRow + 2;
  const presetHdrRow = presetSecRow + 1;
  fillSectionRow(ws, presetSecRow, '3. PREDEFINIOWANE SCENARIUSZE (PRESETY)', 1, 5);
  ['PresetID', 'PresetName', 'Description', 'SliderID', 'TargetValue'].forEach((h, idx) =>
    setVal(ws, presetHdrRow, idx + 1, h, 'tableHeader', undefined, idx === 4 ? 'right' : 'left'),
  );

  spec.presets.forEach((p, idx) => {
    const r = presetHdrRow + 1 + idx;
    setVal(ws, r, 1, p.presetId, 'tech', undefined, 'left');
    setVal(ws, r, 2, p.presetName, 'text', undefined, 'left');
    setVal(ws, r, 3, p.description, 'text', undefined, 'left');
    setVal(ws, r, 4, p.sliderId, 'tech', undefined, 'left');
    if (p.targetValue === null) {
      setVal(ws, r, 5, null, 'input', undefined, 'right');
    } else {
      const fmt = p.sliderId.startsWith('hc_auto') ? NUM_FMT.int : NUM_FMT.pct1;
      setVal(ws, r, 5, p.targetValue, 'input', fmt, 'right');
    }
  });

  const presetEndRow = presetHdrRow + spec.presets.length;
  wb.definedNames.add(rangeRef(SHEET_NAMES.UI, 1, presetHdrRow, 5, presetEndRow), 'TBL_UI_PRESETS');

  // Sekcja 4 (tylko jeśli istnieją własne pozycje kosztowe): metadane do round-trip
  if (spec.customCostLines.length > 0) {
    const metaSecRow = presetEndRow + 2;
    const metaHdrRow = metaSecRow + 1;
    fillSectionRow(ws, metaSecRow, '4. METADANE WŁASNYCH POZYCJI KOSZTÓW', 1, 5);
    ['LineCode', 'CalcMode', 'Amount', 'AllocMode', 'HasOwnSlider'].forEach((h, idx) =>
      setVal(ws, metaHdrRow, idx + 1, h, 'tableHeader', undefined, idx === 2 ? 'right' : 'left'),
    );
    spec.customCostLines.forEach((cl, idx) => {
      const r = metaHdrRow + 1 + idx;
      setVal(ws, r, 1, cl.code, 'tech', undefined, 'left');
      setVal(ws, r, 2, cl.calcMode, 'tech', undefined, 'left');
      setVal(
        ws,
        r,
        3,
        cl.amount,
        'input',
        cl.calcMode === 'PCT_OF_REVENUE' ? NUM_FMT.pct2 : NUM_FMT.pln2,
        'right',
      );
      setVal(ws, r, 4, cl.allocMode, 'tech', undefined, 'left');
      setVal(ws, r, 5, cl.hasOwnSlider, 'input', undefined, 'center');
    });
    const metaEndRow = metaHdrRow + spec.customCostLines.length;
    wb.definedNames.add(
      rangeRef(SHEET_NAMES.UI, 1, metaHdrRow, 5, metaEndRow),
      'TBL_CUSTOM_COST_META',
    );
  }

  ws.columns = [
    { width: 24 },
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

function build01Assumptions(
  wb: ExcelJS.Workbook,
  reg: RowRegistry,
  spec: BetaModelSpec,
): { headcountRow: number } {
  const ws = wb.addWorksheet(SHEET_NAMES.ASSUMPTIONS);
  ws.views = [{ state: 'frozen', ySplit: 5 }];
  const a = spec.assumptions;

  setVal(
    ws,
    1,
    1,
    `${spec.metadata.companyName} — Założenia do budżetu 12M (${spec.metadata.zeroDate})`,
    'title',
    undefined,
    'left',
  );
  setVal(
    ws,
    2,
    1,
    `Niebieskie: dane wejściowe i szoki symulacyjne; czarne: formuły; zielone: linki międzyarkuszowe. Wszystkie kwoty w ${spec.metadata.currency} netto.`,
    'subtitle',
    undefined,
    'left',
  );
  setVal(
    ws,
    3,
    1,
    'Nawigacja: edytuj wyłącznie komórki z niebieskim tekstem (żółte tło = szoki symulacyjne). Formuły (czarne) i linki (zielone) przeliczają się automatycznie. Zakładka 00_Konfiguracja_UI (na końcu) steruje suwakami FinPulse.',
    'infoBanner',
    undefined,
    'left',
  );
  for (let c = 2; c <= 5; c++) {
    styleCell(ws.getCell(3, c), 'infoBanner');
  }

  ['Kod (Named Range)', 'Założenie', 'Wartość', 'Jedn.', 'Uwagi'].forEach((h, idx) =>
    setVal(ws, 5, idx + 1, h, 'tableHeader', undefined, idx === 2 ? 'right' : 'left'),
  );

  let row = 6;
  const addSection = (title: string) => {
    fillSectionRow(ws, row, title, 1, 5);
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
    if (name) {
      wb.definedNames.add(rangeRef(SHEET_NAMES.ASSUMPTIONS, 3, r), name);
    }
    return r;
  };

  // Blok A: SIM_*
  addSection('A. MNOŻNIKI SYMULACJI WHAT-IF (DOMYŚLNIE 0% = BUDŻET BAZOWY)');
  const simParams: Array<[string, string, number, string]> = [
    ['SIM_VOL_DELTA', 'Szok wolumenu sprzedaży', a.simVolDelta, 'Zmiana procentowa wolumenu wszystkich produktów'],
    ['SIM_PRICE_DELTA', 'Szok cen sprzedaży', a.simPriceDelta, 'Zmiana procentowa cen netto wszystkich produktów'],
    ['SIM_RAW_PRICE_DELTA', 'Szok ceny surowca S', a.simRawPriceDelta, 'Przesunięcie krzywej cen surowca Q1–Q4'],
    ['SIM_PROC_DELTA', 'Szok kosztu przetworzenia', a.simProcDelta, 'Zmiana stawki przetworzenia i konfekcji'],
    ['SIM_LOG_DELTA', 'Szok stawek logistyki', a.simLogDelta, 'Zmiana stawek logistyki krajowej i eksportowej'],
    ['SIM_MKT_DELTA', 'Szok marketing performance', a.simMktDelta, 'Zmiana intensywności marketingu performance'],
    ['SIM_WAGE_DELTA', 'Szok stawki wynagrodzeń', a.simWageDelta, 'Zmiana średniego wynagrodzenia brutto'],
    ['SIM_RENT_DELTA', 'Szok kosztu najmu', a.simRentDelta, 'Zmiana miesięcznego kosztu najmu'],
    ['SIM_OTH_FIX_DELTA', 'Szok pozostałych kosztów stałych', a.simOthFixDelta, 'Zmiana pozostałych kosztów stałych'],
  ];
  for (const cl of spec.customCostLines) {
    if (cl.hasOwnSlider) {
      const slug = customLineSlug(cl.code);
      simParams.push([
        `SIM_CUST_${slug}_DELTA`,
        `Szok: ${cl.name}`,
        0,
        `Zmiana procentowa pozycji: ${cl.name}`,
      ]);
    }
  }
  for (const [nm, lbl, initVal, note] of simParams) {
    const r = addParam(nm, lbl, initVal, '%', note, NUM_FMT.pct1Zero, 'input');
    ws.getCell(r, 3).fill = FILLS.inputSoft;
  }

  // Blok B: CFG_*
  addSection('B.1 SPRZEDAŻ I KANAŁY');
  addParam('CFG_Q4_SHARE', 'Udział Q4 w sprzedaży rocznej', a.q4Share, '%', 'Pozostałe 60% rozłożone równo na Q1–Q3', NUM_FMT.pct1);
  addParam('CFG_ONLINE_SHARE', 'Udział sprzedaży online (marketplace + D2C)', a.onlineShare, '%', 'Pozostałe 25% to sprzedaż B2B / hurt', NUM_FMT.pct1);

  addSection('B.2 SUROWIEC S I ZAPASY');
  addParam('CFG_RAW_USAGE', 'Zużycie surowca na 1 kg produktu', a.rawUsage, 'kg/kg', 'Z uwzględnieniem ubytku', NUM_FMT.ratio);
  const q1Row = addParam(null, 'Cena surowca Q1', a.rawPricesQ[0], 'PLN/kg', 'TBL_RAW_PRICES_Q[1]', NUM_FMT.pln2);
  addParam(null, 'Cena surowca Q2', a.rawPricesQ[1], 'PLN/kg', 'TBL_RAW_PRICES_Q[2]', NUM_FMT.pln2);
  addParam(null, 'Cena surowca Q3', a.rawPricesQ[2], 'PLN/kg', 'TBL_RAW_PRICES_Q[3]', NUM_FMT.pln2);
  const q4Row = addParam(null, 'Cena surowca Q4', a.rawPricesQ[3], 'PLN/kg', 'TBL_RAW_PRICES_Q[4]', NUM_FMT.pln2);
  reg.ranges.rawPricesQ = { start: q1Row, end: q4Row };
  wb.definedNames.add(rangeRef(SHEET_NAMES.ASSUMPTIONS, 3, q1Row, 3, q4Row), 'TBL_RAW_PRICES_Q');
  addParam('CFG_RAW_PRICE_PREV', 'Cena surowca w Q4 roku poprzedniego', a.rawPricePrev, 'PLN/kg', 'Zakupy na sprzedaż w sty i lut', NUM_FMT.pln2);
  addParam('CFG_SAFETY_STOCK', 'Zapas bezpieczeństwa surowca (stały)', a.safetyStock, 'PLN', 'Niezależny od produkcji, stały w całym roku', NUM_FMT.pln);

  addSection('B.3 KOSZTY ZMIENNE');
  addParam('CFG_PROC_COST', 'Koszt przetworzenia i konfekcji', a.procCost, 'PLN/kg', '', NUM_FMT.pln2);
  addParam('CFG_EXPORT_SHARE', 'Udział wolumenu sprzedawanego za granicę', a.exportShare, '%', '', NUM_FMT.pct1);
  addParam('CFG_LOG_EXPORT', 'Logistyka – eksport', a.logExport, 'PLN/kg', '', NUM_FMT.pln2);
  addParam('CFG_LOG_DOMESTIC', 'Logistyka – kraj', a.logDomestic, 'PLN/kg', '', NUM_FMT.pln2);
  addParam('CFG_MKT_PERF_RATE', 'Marketing performance', a.mktPerfRate, '% przych.', 'Ponoszony w miesiącu sprzedaży', NUM_FMT.pct1);
  addParam('CFG_SUBCONTRACT_RATE', 'Podwykonawcy', a.subcontractRate, '% przych. rok', 'Rozłożone równomiernie 1/12 rocznej kwoty co miesiąc', NUM_FMT.pct1);

  addSection('B.4 KOSZTY STAŁE I PODATKI');
  const headcountRow = addParam(
    'CFG_HEADCOUNT_TOTAL',
    'Liczba pracowników (łączna z alokacji)',
    0,
    'osób',
    'Single Source of Truth: =SUM(COL_DEPT_HEADCOUNT)',
    NUM_FMT.int,
    'input',
  );
  addParam('CFG_AVG_WAGE', 'Średnie wynagrodzenie brutto', a.avgWage, 'PLN/mc/os.', '', NUM_FMT.pln);
  addParam('CFG_ZUS_RATE', 'Narzut ZUS (pracodawca)', a.zusRate, '% brutto', '', NUM_FMT.pct1);
  addParam('CFG_RENT_MONTHLY', 'Najem (zakład + magazyn + biuro)', a.rentMonthly, 'PLN/mc', '', NUM_FMT.pln);
  addParam('CFG_SALES_FIXED_MONTHLY', 'Koszty sprzedaży stałe', a.salesFixedMonthly, 'PLN/mc', '', NUM_FMT.pln);
  addParam('CFG_OTHER_FIXED_MONTHLY', 'Pozostałe koszty stałe', a.otherFixedMonthly, 'PLN/mc', '', NUM_FMT.pln);
  addParam('CFG_CIT', 'Stawka CIT', a.citRate, '%', 'Liczony od skumulowanego EBT bez aktywa ze straty', NUM_FMT.pct1);

  addSection('B.5 MAJĄTEK TRWAŁY I KREDYT INWESTYCYJNY');
  addParam('CFG_EXISTING_DEPR_ANNUAL', 'Amortyzacja roczna istniejących aktywów', a.existingDeprAnnual, 'PLN/rok', '', NUM_FMT.pln);
  addParam('CFG_CAPEX_AMOUNT', 'Nowa linia produkcyjna – nakład', a.capexAmount, 'PLN', '', NUM_FMT.pln);
  addParam('CFG_CAPEX_MONTH', 'Miesiąc zakupu linii i uruchomienia kredytu', a.capexMonth, 'nr mies.', '6 = Czerwiec', NUM_FMT.plainInt);
  addParam('CFG_NEW_LINE_DEPR_RATE', 'Stawka amortyzacji nowej linii', a.newLineDeprRate, '% rocznie', 'Liniowa od miesiąca następnego po zakupie', NUM_FMT.pct1);
  addParam('CFG_LOAN_AMOUNT', 'Kwota kredytu inwestycyjnego', a.loanAmount, 'PLN', 'Finansuje 100% nakładu', NUM_FMT.pln);
  addParam('CFG_LOAN_FEE_RATE', 'Prowizja przygotowawcza', a.loanFeeRate, '% kredytu', 'Koszt finansowy w miesiącu uruchomienia', NUM_FMT.pct2);
  addParam('CFG_LOAN_MARGIN', 'Marża kredytu', a.loanMargin, '%', '', NUM_FMT.pct2);
  addParam('CFG_WIBOR_3M', 'WIBOR 3M', a.wibor3m, '%', '', NUM_FMT.pct2);
  addParam('CFG_WIBOR_1M', 'WIBOR 1M', a.wibor1m, '%', '', NUM_FMT.pct2);
  addParam('CFG_LOAN_FIRST_REP_MONTH', 'Miesiąc pierwszej raty kapitałowej', a.loanFirstRepMonth, 'nr mies.', '9 = Wrzesień', NUM_FMT.plainInt);
  addParam('CFG_LOAN_REP_FREQ', 'Częstotliwość rat', a.loanRepFreq, 'mies.', 'Kwartalnie', NUM_FMT.plainInt);
  addParam('CFG_LOAN_INSTALLMENTS', 'Liczba rat kapitałowych', a.loanInstallments, 'rat', 'Okres 5 lat, równe raty kapitałowe', NUM_FMT.plainInt);

  addSection('B.6 TERMINY PŁATNOŚCI I DOTACJA UE');
  addParam('CFG_DSO_ONLINE', 'Sprzedaż online – dni do wpływu', a.dsoOnline, 'dni', '', NUM_FMT.plainInt);
  addParam('CFG_DSO_B2B', 'Sprzedaż B2B – efektywny termin', a.dsoB2b, 'dni', '60 + 30 dni opóźnienia (3 miesiące)', NUM_FMT.plainInt);
  addParam('CFG_DPO_RAW', 'Dostawcy surowca – termin płatności', a.dpoRaw, 'dni', 'Płatność w miesiącu następnym', NUM_FMT.plainInt);
  addParam('CFG_DAYS_IN_MONTH', 'Dni w miesiącu', a.daysInMonth, 'dni', '', NUM_FMT.plainInt);
  addParam('CFG_GRANT_MONTHLY', 'Miesięczne rozliczenie dotacji UE', a.grantMonthly, 'PLN/mc', 'Przychód bezgotówkowy w RZiS', NUM_FMT.pln);

  addSection('B.7 PŁYNNOŚĆ I FINANSOWANIE BIEŻĄCE');
  addParam('CFG_OV_LIMIT', 'Limit overdraftu', a.ovLimit, 'PLN', '', NUM_FMT.pln);
  addParam('CFG_OV_MARGIN', 'Marża overdraftu (ponad WIBOR 1M)', a.ovMargin, '%', 'Odsetki od salda na początek miesiąca', NUM_FMT.pct2);
  addParam('CFG_MIN_CASH', 'Minimalny stan gotówki', a.minCash, 'PLN', 'Nadwyżka spłaca overdraft / pożyczkę wspólników', NUM_FMT.pln);
  addParam('CFG_SH_LOAN_MARGIN', 'Marża pożyczki wspólników (ponad WIBOR 3M)', a.shLoanMargin, '%', 'Uruchamiana po wyczerpaniu limitu overdraftu', NUM_FMT.pct2);

  if (spec.customCostLines.length > 0) {
    addSection('B.8 DODATKOWE POZYCJE KOSZTÓW');
    for (const cl of spec.customCostLines) {
      const slug = customLineSlug(cl.code);
      const unit =
        cl.calcMode === 'PCT_OF_REVENUE'
          ? '% przych.'
          : cl.calcMode === 'ANNUAL_SPREAD'
            ? `${spec.metadata.currency}/rok`
            : cl.calcMode === 'MONTHLY_SERIES'
              ? `${spec.metadata.currency} (seria)`
              : `${spec.metadata.currency}/mc`;
      const fmt = cl.calcMode === 'PCT_OF_REVENUE' ? NUM_FMT.pct2 : NUM_FMT.pln2;
      const val =
        cl.calcMode === 'MONTHLY_SERIES'
          ? (cl.monthlyAmounts ?? []).reduce((s, x) => s + x, 0)
          : cl.amount;
      addParam(
        `CFG_CUST_${slug}`,
        cl.name,
        val,
        unit,
        `Kategoria: ${cl.catCode} · ${cl.behavior === 'FIXED' ? 'Koszt stały' : 'Koszt zmienny'}`,
        fmt,
      );
    }
  }

  // Blok C: Zamrożony Bilans Otwarcia (BO_*)
  addSection('C. BILANS OTWARCIA – MOMENT ZERO (31.12.2026, ZAMROŻONY)');
  addParam('BO_FA_NET', 'Aktywa trwałe netto (BO)', a.boFaNet, 'PLN', 'Stan na 31.12.2026', NUM_FMT.pln);
  addParam('BO_INV_SAFETY', 'Zapasy – zapas bezpieczeństwa (BO)', a.boInvSafety, 'PLN', 'Stan na 31.12.2026', NUM_FMT.pln);
  addParam('BO_INV_RAW', 'Zapasy – surowiec na sty i lut (BO)', a.boInvRaw, 'PLN', 'Stan na 31.12.2026', NUM_FMT.pln);
  addParam('BO_INV_OTHER', 'Zapasy – pozostałe zapasy stałe (BO)', a.boInvOther, 'PLN', 'Stan na 31.12.2026', NUM_FMT.pln);
  addParam('BO_INV_TOTAL', 'Zapasy razem (BO)', 'SUM(BO_INV_SAFETY,BO_INV_RAW,BO_INV_OTHER)', 'PLN', 'Suma zapasów otwarcia', NUM_FMT.pln, 'subtotal');
  addParam('BO_AR_ONLINE', 'Należności handlowe online (BO)', a.boArOnline, 'PLN', '14 dni sprzedaży grudnia 2026 (stan zamrożony)', NUM_FMT.pln);
  addParam('BO_AR_B2B', 'Należności handlowe B2B (BO)', a.boArB2b, 'PLN', 'Należności B2B z Q4 2026 (stan zamrożony)', NUM_FMT.pln);
  addParam('BO_AR_TOTAL', 'Należności handlowe razem (BO)', 'BO_AR_ONLINE+BO_AR_B2B', 'PLN', 'Suma należności handlowych otwarcia', NUM_FMT.pln, 'subtotal');
  addParam('BO_OTHER_AR', 'Pozostałe należności (BO)', a.boOtherAr, 'PLN', 'Poziom stały w całym roku', NUM_FMT.pln);
  addParam('BO_CASH', 'Środki pieniężne (BO)', a.boCash, 'PLN', 'Stan na 31.12.2026', NUM_FMT.pln);
  addParam('BO_ASSETS_TOTAL', 'AKTYWA RAZEM (BO)', 'BO_FA_NET+BO_INV_TOTAL+BO_AR_TOTAL+BO_OTHER_AR+BO_CASH', 'PLN', 'Suma bilansowa aktywów otwarcia', NUM_FMT.pln, 'total');

  addParam('BO_EQUITY', 'Kapitały własne (BO)', a.boEquity, 'PLN', 'Stan na 31.12.2026', NUM_FMT.pln);
  addParam('BO_AP_RAW', 'Zobowiązania wobec dostawców surowca (BO)', a.boApRaw, 'PLN', 'Zakup z grudnia 2026 (stan zamrożony)', NUM_FMT.pln);
  addParam('BO_AP_OTHER', 'Pozostałe zobowiązania handlowe (BO)', a.boApOther, 'PLN', 'Poziom stały w całym roku', NUM_FMT.pln);
  addParam('BO_AP_TOTAL', 'Zobowiązania handlowe razem (BO)', 'BO_AP_RAW+BO_AP_OTHER', 'PLN', 'Suma zobowiązań handlowych otwarcia', NUM_FMT.pln, 'subtotal');
  addParam('BO_DEFERRED_GRANT', 'Rozliczenia międzyokresowe bierne – dotacja UE (BO)', a.boDeferredGrant, 'PLN', 'Stan na 31.12.2026', NUM_FMT.pln);
  addParam('BO_LOAN', 'Kredyt inwestycyjny (BO)', a.boLoan, 'PLN', 'Stan na 31.12.2026', NUM_FMT.pln);
  addParam('BO_OVERDRAFT', 'Overdraft wykorzystany (BO)', a.boOverdraft, 'PLN', 'Stan na 31.12.2026', NUM_FMT.pln);
  addParam('BO_SH_LOAN', 'Pożyczka od wspólników (BO)', a.boShLoan, 'PLN', 'Stan na 31.12.2026', NUM_FMT.pln);
  addParam('BO_LIAB_TOTAL', 'PASYWA RAZEM (BO)', 'BO_EQUITY+BO_AP_TOTAL+BO_DEFERRED_GRANT+BO_LOAN+BO_OVERDRAFT+BO_SH_LOAN', 'PLN', 'Suma bilansowa pasywów otwarcia', NUM_FMT.pln, 'total');

  // Blok D: Tabela Produktów (TBL_PRODUCTS)
  row++;
  fillSectionRow(ws, row, 'D. TABELA PRODUKTÓW (TBL_PRODUCTS)', 1, 7);
  row++;
  const prodHdrRow = row++;
  ['ProductCode', 'ProductName', 'AnnualVolume', 'Unit', 'NetPrice', 'RawUsageFactor', 'ActiveFlag'].forEach(
    (h, idx) =>
      setVal(
        ws,
        prodHdrRow,
        idx + 1,
        h,
        'tableHeader',
        undefined,
        idx === 2 || idx === 4 || idx === 5 ? 'right' : idx === 3 || idx === 6 ? 'center' : 'left',
      ),
  );

  const prodStart = row;
  spec.products.forEach((p) => {
    const r = row++;
    setVal(ws, r, 1, p.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, p.name, 'text', undefined, 'left');
    setVal(ws, r, 3, p.annualVolume, 'input', NUM_FMT.int, 'right');
    setVal(ws, r, 4, p.unit, 'text', undefined, 'center');
    setVal(ws, r, 5, p.netPrice, 'input', NUM_FMT.pln2, 'right');
    setFormula(ws, r, 6, 'CFG_RAW_USAGE', 'formula', NUM_FMT.ratio, 'right');
    setVal(ws, r, 7, p.active, 'input', undefined, 'center');
  });
  const prodEnd = row - 1;

  reg.ranges.productsStart = prodStart;
  reg.ranges.productsEnd = prodEnd;

  wb.definedNames.add(rangeRef(SHEET_NAMES.ASSUMPTIONS, 1, prodHdrRow, 7, prodEnd), 'TBL_PRODUCTS');
  wb.definedNames.add(rangeRef(SHEET_NAMES.ASSUMPTIONS, 1, prodStart, 1, prodEnd), 'COL_PROD_CODE');
  wb.definedNames.add(rangeRef(SHEET_NAMES.ASSUMPTIONS, 3, prodStart, 3, prodEnd), 'COL_PROD_VOL');
  wb.definedNames.add(rangeRef(SHEET_NAMES.ASSUMPTIONS, 5, prodStart, 5, prodEnd), 'COL_PROD_PRICE');
  wb.definedNames.add(rangeRef(SHEET_NAMES.ASSUMPTIONS, 6, prodStart, 6, prodEnd), 'COL_PROD_RAW_USAGE');
  wb.definedNames.add(rangeRef(SHEET_NAMES.ASSUMPTIONS, 7, prodStart, 7, prodEnd), 'COL_PROD_ACTIVE');

  // Opcjonalnie Blok E: TBL_CUST_SERIES (gdy jakaś dodatkowa pozycja ma serię miesięczną)
  const seriesLines = spec.customCostLines.filter((c) => c.calcMode === 'MONTHLY_SERIES');
  if (seriesLines.length > 0) {
    row++;
    const periodLabels = spec.metadata.periodDisplayLabels;
    fillSectionRow(ws, row, 'E. SERIE MIESIĘCZNE DODATKOWYCH KOSZTÓW (TBL_CUST_SERIES)', 1, 2 + periodLabels.length);
    row++;
    const serHdrRow = row++;
    ['LineCode', 'LineName', ...periodLabels].forEach((h, idx) =>
      setVal(ws, serHdrRow, idx + 1, h, idx === 0 ? 'tech' : 'tableHeader', undefined, idx >= 2 ? 'right' : 'left'),
    );
    const serStart = row;
    seriesLines.forEach((cl) => {
      const r = row++;
      reg.custSeriesRow[cl.code] = r;
      setVal(ws, r, 1, cl.code, 'tech', undefined, 'left');
      setVal(ws, r, 2, cl.name, 'text', undefined, 'left');
      for (let m = 0; m < periodLabels.length; m++) {
        setVal(ws, r, 3 + m, cl.monthlyAmounts?.[m] ?? 0, 'input', NUM_FMT.pln2, 'right');
      }
    });
    const serEnd = row - 1;
    wb.definedNames.add(
      rangeRef(SHEET_NAMES.ASSUMPTIONS, 1, serHdrRow, 2 + periodLabels.length, serEnd),
      'TBL_CUST_SERIES',
    );
  }

  ws.columns = [
    { width: 26 },
    { width: 46 },
    { width: 16 },
    { width: 14 },
    { width: 52 },
    { width: 16 },
    { width: 14 },
    ...Array.from({ length: Math.max(0, spec.metadata.periodHeaders.length - 5) }, () => ({ width: 14 })),
  ];

  polishWorksheetAppearance(ws, { tabColor: 'FF1D4ED8' });

  return { headcountRow };
}

interface BuiltAllocLineDef {
  code: string;
  name: string;
  cat: string;
  behavior: 'VARIABLE' | 'FIXED';
  rule: string;
  mode: 'DIRECT' | 'HEADCOUNT' | 'RENT';
  weights?: Record<string, number>;
  plCode: string;
}

function buildAllocLinesList(spec: BetaModelSpec): BuiltAllocLineDef[] {
  const stdBase: Array<{
    code: string;
    name: string;
    cat: string;
    behavior: 'VARIABLE' | 'FIXED';
    defaultMode: 'DIRECT' | 'HEADCOUNT' | 'RENT';
    defaultWeights: Record<string, number>;
    plCode: string;
  }> = [
    { code: 'COST_RAW', name: 'Surowiec S', cat: 'MAT', behavior: 'VARIABLE', defaultMode: 'DIRECT', defaultWeights: { PROD: 1 }, plCode: 'PL_COGS_RAW' },
    { code: 'COST_PROC', name: 'Przetworzenie i konfekcja', cat: 'PRZ', behavior: 'VARIABLE', defaultMode: 'DIRECT', defaultWeights: { PROD: 1 }, plCode: 'PL_VAR_PROC' },
    { code: 'COST_SUB', name: 'Podwykonawcy', cat: 'PRZ', behavior: 'VARIABLE', defaultMode: 'DIRECT', defaultWeights: { PROD: 1 }, plCode: 'PL_VAR_SUB' },
    { code: 'COST_LOG', name: 'Logistyka / fulfillment', cat: 'LOG', behavior: 'VARIABLE', defaultMode: 'DIRECT', defaultWeights: { LOG: 1 }, plCode: 'PL_VAR_LOG' },
    { code: 'COST_MKT', name: 'Marketing performance', cat: 'MKS', behavior: 'VARIABLE', defaultMode: 'DIRECT', defaultWeights: { MKT: 1 }, plCode: 'PL_VAR_MKT' },
    { code: 'COST_SALES_FIX', name: 'Koszty sprzedaży stałe', cat: 'MKS', behavior: 'FIXED', defaultMode: 'DIRECT', defaultWeights: { SPRZ: 1 }, plCode: 'PL_FIX_SALES' },
    { code: 'COST_WAGES', name: 'Wynagrodzenia brutto', cat: 'PER', behavior: 'FIXED', defaultMode: 'HEADCOUNT', defaultWeights: {}, plCode: 'PL_FIX_WAGES' },
    { code: 'COST_ZUS', name: 'Składki ZUS pracodawcy', cat: 'PER', behavior: 'FIXED', defaultMode: 'HEADCOUNT', defaultWeights: {}, plCode: 'PL_FIX_ZUS' },
    { code: 'COST_RENT', name: 'Najem', cat: 'ADM', behavior: 'FIXED', defaultMode: 'RENT', defaultWeights: {}, plCode: 'PL_FIX_RENT' },
    { code: 'COST_OTH_FIX', name: 'Pozostałe koszty stałe', cat: 'ADM', behavior: 'FIXED', defaultMode: 'DIRECT', defaultWeights: { ADM: 1 }, plCode: 'PL_FIX_OTHER' },
    { code: 'COST_DEPR', name: 'Amortyzacja', cat: 'AMO', behavior: 'FIXED', defaultMode: 'DIRECT', defaultWeights: { PROD: 1 }, plCode: 'PL_DEPR' },
    { code: 'COST_FIN', name: 'Koszty finansowe', cat: 'FIN', behavior: 'FIXED', defaultMode: 'DIRECT', defaultWeights: { FIN: 1 }, plCode: 'PL_FIN_TOTAL' },
  ];

  const ruleText = (mode: 'DIRECT' | 'HEADCOUNT' | 'RENT') =>
    mode === 'HEADCOUNT'
      ? 'wg obsady (Klucze)'
      : mode === 'RENT'
        ? 'wg podziału najmu (Klucze)'
        : 'bezpośrednio do działu';

  const out: BuiltAllocLineDef[] = stdBase.map((s) => {
    const ov = spec.standardAllocOverrides[s.code];
    const mode = ov?.allocMode ?? s.defaultMode;
    const weights = ov?.weights ?? s.defaultWeights;
    return {
      code: s.code,
      name: s.name,
      cat: s.cat,
      behavior: s.behavior,
      rule: ruleText(mode),
      mode,
      weights,
      plCode: s.plCode,
    };
  });

  for (const cl of spec.customCostLines) {
    const slug = customLineSlug(cl.code);
    out.push({
      code: cl.code,
      name: cl.name,
      cat: cl.catCode,
      behavior: cl.behavior,
      rule: ruleText(cl.allocMode),
      mode: cl.allocMode,
      weights: cl.weights,
      plCode: cl.behavior === 'VARIABLE' ? `PL_VAR_CUST_${slug}` : `PL_FIX_CUST_${slug}`,
    });
  }

  return out;
}

function build02AllocationStructure(
  wb: ExcelJS.Workbook,
  reg: RowRegistry,
  spec: BetaModelSpec,
  allocLines: BuiltAllocLineDef[],
): {
  deptHdrRow: number;
  allocHdrRow: number;
  costLinesHdrRow: number;
  deptCostsHdrRow: number;
  matrixCatStartCol: number;
  deptXCatHdrRow: number;
  helperStartCol: number;
  periodCount: number;
} {
  const ws = wb.addWorksheet(SHEET_NAMES.ALLOCATION);
  ws.views = [{ state: 'frozen', ySplit: 0 }];

  const depts = spec.departments;
  const cats = [...spec.categories].sort((a, b) => a.sortOrder - b.sortOrder);
  const periods = spec.metadata.periodDisplayLabels;
  const periodCount = periods.length;

  setVal(
    ws,
    1,
    2,
    `${spec.metadata.companyName} — Alokacja kosztów na działy i kategorie (v1.0)`,
    'title',
    undefined,
    'left',
  );
  setVal(
    ws,
    2,
    2,
    'Obsada i wagi najmu sterują zarówno kluczami alokacji, jak i łącznymi kosztami kadr w modelu. Kolumny techniczne są ukryte.',
    'subtitle',
    undefined,
    'left',
  );

  // Sekcja 1: TBL_DEPARTMENTS
  fillSectionRow(ws, 4, '1. SŁOWNIK DZIAŁÓW I KLUCZE ALOKACJI (TBL_DEPARTMENTS)', 2, 10);
  const deptHdrRow = 5;
  [
    'DeptCode',
    'DeptName',
    'ColorHex',
    'HasHeadcount',
    'Headcount',
    'HeadcountShare',
    'HasRentWeight',
    'RentWeight',
    'RentShare',
    'Notes',
  ].forEach((h, idx) =>
    setVal(
      ws,
      deptHdrRow,
      idx + 1,
      h,
      'tableHeader',
      undefined,
      idx >= 4 && idx <= 8 && idx !== 6 ? 'right' : idx === 3 || idx === 6 ? 'center' : 'left',
    ),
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
    setFormula(
      ws,
      r,
      6,
      `IF(SUM(COL_DEPT_HEADCOUNT)=0,0,E${r}/SUM(COL_DEPT_HEADCOUNT))`,
      'formula',
      NUM_FMT.pct1,
      'right',
    );
    setVal(ws, r, 7, d.hasRentWeight, 'input', undefined, 'center');
    setVal(ws, r, 8, d.rentWeight, 'input', NUM_FMT.int, 'right');
    ws.getCell(r, 8).fill = FILLS.inputSoft;
    setFormula(
      ws,
      r,
      9,
      `IF(SUM(COL_DEPT_RENT_WEIGHT)=0,0,H${r}/SUM(COL_DEPT_RENT_WEIGHT))`,
      'formula',
      NUM_FMT.pct1,
      'right',
    );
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

  // Sekcja 2: TBL_COST_CATEGORIES
  const catSecRow = deptTotalRow + 2;
  const catHdrRow = catSecRow + 1;
  fillSectionRow(ws, catSecRow, '2. SŁOWNIK KATEGORII KOSZTÓW (TBL_COST_CATEGORIES)', 2, 4);
  ['CatCode', 'CatName', 'ShortName', 'SortOrder'].forEach((h, idx) =>
    setVal(ws, catHdrRow, idx + 1, h, 'tableHeader', undefined, idx === 3 ? 'right' : 'left'),
  );

  const catStart = catHdrRow + 1;
  cats.forEach((cat, idx) => {
    const r = catStart + idx;
    setVal(ws, r, 1, cat.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, cat.name, 'text', undefined, 'left');
    setVal(ws, r, 3, cat.shortName, 'text', undefined, 'left');
    setVal(ws, r, 4, cat.sortOrder, 'input', NUM_FMT.plainInt, 'right');
  });
  const catEnd = catStart + cats.length - 1;
  wb.definedNames.add(rangeRef(SHEET_NAMES.ALLOCATION, 1, catHdrRow, 4, catEnd), 'TBL_COST_CATEGORIES');

  // Sekcja 3: TBL_ALLOC_MATRIX
  const allocSecRow = catEnd + 2;
  const allocLabelRow = allocSecRow + 1;
  const allocHdrRow = allocLabelRow + 1;
  const rowSumCol = 6 + depts.length; // 12 przy D=6
  const rowCheckCol = rowSumCol + 1; // 13 przy D=6
  const clYearCol = 5 + periodCount; // 17 przy P=12
  const helperStartCol = Math.max(19, Math.max(rowCheckCol, clYearCol) + 2); // 19 przy D=6, P=12

  fillSectionRow(
    ws,
    allocSecRow,
    '3. MACIERZ ALOKACJI: POZYCJA KOSZTOWA → DZIAŁ (TBL_ALLOC_MATRIX)',
    2,
    rowCheckCol,
  );

  const allocHumanLabels = [
    'Kod',
    'Pozycja kosztowa',
    'Kategoria',
    'Typ',
    'Zasada alokacji',
    ...depts.map((d) => d.name),
    'Suma',
    'Kontrola',
  ];
  allocHumanLabels.forEach((h, idx) =>
    setVal(
      ws,
      allocLabelRow,
      idx + 1,
      h,
      'tableHeader',
      undefined,
      idx >= 5 && idx <= 5 + depts.length ? 'right' : idx === 6 + depts.length ? 'center' : 'left',
    ),
  );

  const allocHeaders = [
    'LineCode',
    'LineName',
    'CatCode',
    'CostBehavior',
    'AllocRule',
    ...depts.map((d) => d.code),
    'RowSum',
    'RowCheck',
  ];
  allocHeaders.forEach((h, idx) =>
    setVal(
      ws,
      allocHdrRow,
      idx + 1,
      h,
      'tech',
      undefined,
      idx >= 5 && idx <= 5 + depts.length ? 'right' : idx === 6 + depts.length ? 'center' : 'left',
    ),
  );

  setVal(ws, allocSecRow, helperStartCol, 'POMOCNICZE: ALOKACJA ROCZNA (PLN) DLA SUMIF', 'section', undefined, 'left');
  for (let c = helperStartCol + 1; c < helperStartCol + depts.length; c++) {
    styleCell(ws.getCell(allocSecRow, c), 'section');
  }
  depts.forEach((d, idx) =>
    setVal(ws, allocHdrRow, helperStartCol + idx, `${d.code}_PLN_ROK`, 'tech', undefined, 'right'),
  );

  const allocStart = allocHdrRow + 1;
  const allocEnd = allocStart + allocLines.length - 1;
  reg.ranges.allocStart = allocStart;
  reg.ranges.allocEnd = allocEnd;

  const lastDeptColLetter = colLetter(5 + depts.length);
  const rowSumColLetter = colLetter(rowSumCol);

  allocLines.forEach((line, idx) => {
    const r = allocStart + idx;
    reg.allocLine[line.code] = r;
    setVal(ws, r, 1, line.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, line.name, 'text', undefined, 'left');
    setVal(ws, r, 3, line.cat, 'tech', undefined, 'left');
    setVal(ws, r, 4, line.behavior, 'tech', undefined, 'left');
    setVal(ws, r, 5, line.rule, 'text', undefined, 'left');

    depts.forEach((d, di) => {
      const c = 6 + di;
      const cl = colLetter(c);
      if (line.mode === 'HEADCOUNT') {
        setFormula(
          ws,
          r,
          c,
          `INDEX($F$${deptStart}:$F$${deptEnd},MATCH(${cl}$${allocHdrRow},$A$${deptStart}:$A$${deptEnd},0))`,
          'formula',
          NUM_FMT.pct1,
          'right',
        );
      } else if (line.mode === 'RENT') {
        setFormula(
          ws,
          r,
          c,
          `INDEX($I$${deptStart}:$I$${deptEnd},MATCH(${cl}$${allocHdrRow},$A$${deptStart}:$A$${deptEnd},0))`,
          'formula',
          NUM_FMT.pct1,
          'right',
        );
      } else {
        setVal(ws, r, c, line.weights?.[d.code] ?? 0, 'input', NUM_FMT.pct1, 'right');
      }
    });

    setFormula(ws, r, rowSumCol, `SUM(F${r}:${lastDeptColLetter}${r})`, 'formula', NUM_FMT.pct1, 'right');
    setFormula(ws, r, rowCheckCol, `IF(ABS(${rowSumColLetter}${r}-1)<=0.0001,"OK","BLAD")`, 'check', undefined, 'center');
  });

  wb.definedNames.add(rangeRef(SHEET_NAMES.ALLOCATION, 1, allocHdrRow, rowCheckCol, allocEnd), 'TBL_ALLOC_MATRIX');
  wb.definedNames.add(rangeRef(SHEET_NAMES.ALLOCATION, rowSumCol, allocStart, rowSumCol, allocEnd), 'COL_ALLOC_ROW_SUMS');

  // Sekcja 4: TBL_COST_LINES_MONTHLY
  const clSecRow = allocEnd + 2;
  const clHdrRow = clSecRow + 1;
  fillSectionRow(ws, clSecRow, '4. KOSZTY MIESIĘCZNE WG LINII Z RZIS (TBL_COST_LINES_MONTHLY)', 2, clYearCol);
  ['LineCode', 'LineName', 'CatCode', 'CostBehavior', ...periods, 'Rok'].forEach((h, idx) =>
    setVal(ws, clHdrRow, idx + 1, h, 'tableHeader', undefined, idx >= 4 ? 'right' : 'left'),
  );
  const clStart = clHdrRow + 1;
  const clEnd = clStart + allocLines.length - 1;
  const clTotalRow = clEnd + 1;
  reg.ranges.costLinesStart = clStart;
  reg.ranges.costLinesEnd = clEnd;
  reg.ranges.costLinesTotalRow = clTotalRow;

  allocLines.forEach((line, idx) => {
    const r = clStart + idx;
    reg.costLineRow[line.code] = r;
    setVal(ws, r, 1, line.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, line.name, 'text', undefined, 'left');
    setVal(ws, r, 3, line.cat, 'tech', undefined, 'left');
    setVal(ws, r, 4, line.behavior, 'tech', undefined, 'left');
  });
  setVal(ws, clTotalRow, 2, 'Koszty razem (przed CIT)', 'total', undefined, 'left');
  wb.definedNames.add(rangeRef(SHEET_NAMES.ALLOCATION, 1, clHdrRow, clYearCol, clEnd), 'TBL_COST_LINES_MONTHLY');

  // Sekcja 5: TBL_DEPT_COSTS_MONTHLY
  const dcSecRow = clTotalRow + 2;
  const dcHdrRow = dcSecRow + 1;
  const dcYearCol = 3 + periodCount; // 15
  const dcShareCol = dcYearCol + 1; // 16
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

  // Sekcja 6: TBL_DEPT_X_CAT_YEAR
  const matSecRow = dcDiffRow + 2;
  const matLabelRow = matSecRow + 1;
  const matHdrRow = matLabelRow + 1;
  const matrixCatStartCol = 3;
  const matLastCatCol = matrixCatStartCol + cats.length - 1;
  const matTotalCol = matLastCatCol + 1;
  const matLastCatColLetter = colLetter(matLastCatCol);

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
      const col = matrixCatStartCol + ci;
      const cl = colLetter(col);
      const helperColLetter = colLetter(helperStartCol + di);
      setFormula(
        ws,
        r,
        col,
        `SUMIF($C$${allocStart}:$C$${allocEnd},${cl}$${matHdrRow},$${helperColLetter}$${allocStart}:$${helperColLetter}$${allocEnd})`,
        'formula',
        NUM_FMT.pln,
        'right',
      );
    });
    setFormula(ws, r, matTotalCol, `SUM(C${r}:${matLastCatColLetter}${r})`, 'subtotal', NUM_FMT.pln, 'right');
  });
  setVal(ws, matTotalRow, 2, 'Razem', 'total', undefined, 'left');
  for (let col = matrixCatStartCol; col <= matTotalCol; col++) {
    const cl = colLetter(col);
    setFormula(ws, matTotalRow, col, `SUM(${cl}${matStart}:${cl}${matEnd})`, 'total', NUM_FMT.pln, 'right');
  }

  wb.definedNames.add(rangeRef(SHEET_NAMES.ALLOCATION, 1, matHdrRow, matTotalCol, matEnd), 'TBL_DEPT_X_CAT_YEAR');

  const maxNeededCol = Math.max(helperStartCol + depts.length - 1, 24);
  const baseWidths = [16, 34, 16, 14, 26, 16, 14, 14, 14, 14, 14, 14, 14, 14, 14, 15, 15, 6];
  const colWidths = Array.from({ length: maxNeededCol }, (_, i) => ({
    width: i < baseWidths.length ? baseWidths[i] : 15,
  }));
  ws.columns = colWidths;

  const hiddenCols = [1];
  for (let i = 0; i < depts.length; i++) {
    hiddenCols.push(helperStartCol + i);
  }

  polishWorksheetAppearance(ws, {
    tabColor: 'FF0284C7',
    hiddenCols,
  });

  return {
    deptHdrRow,
    allocHdrRow,
    costLinesHdrRow: clHdrRow,
    deptCostsHdrRow: dcHdrRow,
    matrixCatStartCol,
    deptXCatHdrRow: matHdrRow,
    helperStartCol,
    periodCount,
  };
}

function build03Operations(
  wb: ExcelJS.Workbook,
  reg: RowRegistry,
  spec: BetaModelSpec,
): ExcelJS.Worksheet {
  const ws = wb.addWorksheet(SHEET_NAMES.OPERATIONS);
  ws.views = [{ state: 'frozen', xSplit: 2, ySplit: 5 }];
  const periodIso = spec.metadata.periodHeaders;

  setVal(
    ws,
    1,
    2,
    `${spec.metadata.companyName} — Model operacyjny (12 miesięcy, graf acykliczny DAG)`,
    'title',
    undefined,
    'left',
  );
  setVal(
    ws,
    2,
    2,
    'Wszystkie kalkulacje operacyjne, kapitał obrotowy i kaskada płynności (kolumna A z kodami jest ukryta).',
    'subtitle',
    undefined,
    'left',
  );

  ['LINE_CODE', 'Pozycja', 'Moment zero', ...periodIso, 'Rok'].forEach((h, idx) => {
    const col = idx + 1;
    setVal(ws, 3, col, h, col === 1 ? 'tech' : 'tableHeader', undefined, col <= 2 ? 'left' : 'right');
  });
  wb.definedNames.add(rangeRef(SHEET_NAMES.OPERATIONS, 4, 3, 15, 3), 'META_PERIOD_HEADERS');

  setVal(ws, 4, 1, 'META_MONTH_NO', 'tech', undefined, 'left');
  setVal(ws, 4, 2, 'Nr miesiąca', 'text', undefined, 'left');
  setVal(ws, 5, 1, 'META_QUARTER_NO', 'tech', undefined, 'left');
  setVal(ws, 5, 2, 'Kwartał', 'text', undefined, 'left');
  for (let m = 1; m <= 12; m++) {
    const col = 3 + m;
    setVal(ws, 4, col, m, 'input', NUM_FMT.plainInt, 'right');
    setVal(ws, 5, col, Math.ceil(m / 3), 'input', NUM_FMT.plainInt, 'right');
  }

  let row = 7;
  const opSec = (title: string) => {
    fillSectionRow(ws, row, title, 2, 16);
    row++;
  };

  interface OpRowOpts {
    code: string;
    label: string;
    fmt: string;
    role?: CellRole;
    zeroFormula?: string;
    monthFormula: (m: number, col: string, prevCol: string, r: number) => string;
    yearFormula?: (r: number) => string | null;
  }

  const addOpRow = (opts: OpRowOpts): number => {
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
    for (let m = 1; m <= 12; m++) {
      const col = colLetter(3 + m);
      const prevCol = colLetter(2 + m);
      setFormula(ws, r, 3 + m, opts.monthFormula(m, col, prevCol, r), role, opts.fmt, 'right');
    }
    const yf = opts.yearFormula ? opts.yearFormula(r) : `SUM(D${r}:O${r})`;
    if (yf) {
      setFormula(ws, r, 16, yf, role === 'total' ? 'total' : 'subtotal', opts.fmt, 'right');
    } else {
      styleCell(ws.getCell(r, 16), 'text', undefined, 'right');
    }
    return r;
  };

  // 1. SPRZEDAŻ (dynamicznie po spec.products, przy PROD_X/Y/Z identyczne kody jak w oryginale)
  opSec('1. SPRZEDAŻ');
  const rShare = addOpRow({
    code: 'OP_SEASON_SHARE',
    label: 'Udział miesiąca w sprzedaży rocznej',
    fmt: NUM_FMT.pct2,
    monthFormula: (_m, col) => `IF(${col}$5=4,CFG_Q4_SHARE/3,(1-CFG_Q4_SHARE)/9)`,
  });

  const prodVolRows: Array<{ code: string; opVolRow: number; suffix: string }> = [];
  for (const prod of spec.products) {
    const suffix = prod.code.startsWith('PROD_') ? prod.code.slice(5) : prod.code;
    const volCode = `OP_VOL_${suffix}`;
    const rVol = addOpRow({
      code: volCode,
      label: `Wolumen ${suffix} (${prod.unit})`,
      fmt: NUM_FMT.int,
      monthFormula: (_m, col) =>
        `IF(INDEX(COL_PROD_ACTIVE,MATCH("${prod.code}",COL_PROD_CODE,0)),INDEX(COL_PROD_VOL,MATCH("${prod.code}",COL_PROD_CODE,0))*${col}$${rShare}*(1+SIM_VOL_DELTA),0)`,
    });
    prodVolRows.push({ code: prod.code, opVolRow: rVol, suffix });
  }

  const rVolTot = addOpRow({
    code: 'OP_VOL_TOTAL',
    label: 'Wolumen razem (kg)',
    fmt: NUM_FMT.int,
    role: 'subtotal',
    monthFormula: (_m, col) => prodVolRows.map((p) => `${col}${p.opVolRow}`).join('+'),
  });

  const prodRevRows: number[] = [];
  for (const pv of prodVolRows) {
    const revCode = `OP_REV_${pv.suffix}`;
    const rRev = addOpRow({
      code: revCode,
      label: `Przychód ${pv.suffix}`,
      fmt: NUM_FMT.pln,
      monthFormula: (_m, col) =>
        `${col}${pv.opVolRow}*INDEX(COL_PROD_PRICE,MATCH("${pv.code}",COL_PROD_CODE,0))*(1+SIM_PRICE_DELTA)`,
    });
    prodRevRows.push(rRev);
  }

  const rRevTot = addOpRow({
    code: 'OP_REV_TOTAL',
    label: 'Przychody razem',
    fmt: NUM_FMT.pln,
    role: 'total',
    monthFormula: (_m, col) => prodRevRows.map((rr) => `${col}${rr}`).join('+'),
  });
  const rRevOnl = addOpRow({
    code: 'OP_REV_ONLINE',
    label: 'w tym online',
    fmt: NUM_FMT.pln,
    monthFormula: (_m, col) => `${col}${rRevTot}*CFG_ONLINE_SHARE`,
  });
  const rRevB2b = addOpRow({
    code: 'OP_REV_B2B',
    label: 'w tym B2B / hurt',
    fmt: NUM_FMT.pln,
    monthFormula: (_m, col) => `${col}${rRevTot}*(1-CFG_ONLINE_SHARE)`,
  });

  // 2. SUROWIEC S I ZAPASY
  row++;
  opSec('2. SUROWIEC S I ZAPASY');
  const rRawPrice = addOpRow({
    code: 'OP_RAW_PURCH_PRICE',
    label: 'Cena surowca w miesiącu zakupu (PLN/kg)',
    fmt: NUM_FMT.pln2,
    monthFormula: (_m, col) => `INDEX(TBL_RAW_PRICES_Q,${col}$5,1)*(1+SIM_RAW_PRICE_DELTA)`,
    yearFormula: () => null,
  });
  const rVolPlus2 = addOpRow({
    code: 'OP_VOL_PLUS_2M',
    label: 'Wolumen sprzedaży za 2 miesiące (kg)',
    fmt: NUM_FMT.int,
    monthFormula: (_m, col) => `INDEX($D$${rVolTot}:$O$${rVolTot},1,MOD(${col}$4+1,12)+1)`,
    yearFormula: () => null,
  });
  const rRawPurchKg = addOpRow({
    code: 'OP_RAW_PURCH_KG',
    label: 'Zakup surowca (kg)',
    fmt: NUM_FMT.int,
    monthFormula: (_m, col) => `${col}${rVolPlus2}*CFG_RAW_USAGE`,
  });
  const rRawPurchVal = addOpRow({
    code: 'OP_RAW_PURCH_VAL',
    label: 'Zakup surowca (wartość)',
    fmt: NUM_FMT.pln,
    zeroFormula: 'BO_AP_RAW',
    monthFormula: (_m, col) => `${col}${rRawPurchKg}*${col}${rRawPrice}`,
  });
  const rRawBatchPrice = addOpRow({
    code: 'OP_RAW_BATCH_PRICE',
    label: 'Cena zakupu partii sprzedawanej w miesiącu (t-2)',
    fmt: NUM_FMT.pln2,
    monthFormula: (m) =>
      m <= 2 ? 'CFG_RAW_PRICE_PREV' : `${colLetter(3 + m - 2)}${rRawPrice}`,
    yearFormula: () => null,
  });
  const rRawUseKg = addOpRow({
    code: 'OP_RAW_USE_KG',
    label: 'Zużycie surowca w sprzedaży (kg)',
    fmt: NUM_FMT.int,
    monthFormula: (_m, col) => `${col}${rVolTot}*CFG_RAW_USAGE`,
  });
  const rRawCogs = addOpRow({
    code: 'OP_RAW_COGS',
    label: 'Koszt surowca sprzedanych produktów',
    fmt: NUM_FMT.pln,
    role: 'subtotal',
    monthFormula: (_m, col) => `${col}${rRawUseKg}*${col}${rRawBatchPrice}`,
  });
  const rInvSafety = addOpRow({
    code: 'OP_INV_SAFETY',
    label: 'Zapas bezpieczeństwa surowca',
    fmt: NUM_FMT.pln,
    zeroFormula: 'BO_INV_SAFETY',
    monthFormula: () => 'CFG_SAFETY_STOCK',
    yearFormula: () => null,
  });
  const rInvRaw = addOpRow({
    code: 'OP_INV_RAW',
    label: 'Surowiec zakupiony, jeszcze niesprzedany',
    fmt: NUM_FMT.pln,
    zeroFormula: 'BO_INV_RAW',
    monthFormula: (_m, col, prevCol, r) => `${prevCol}${r}+${col}${rRawPurchVal}-${col}${rRawCogs}`,
    yearFormula: () => null,
  });
  const rInvOther = addOpRow({
    code: 'OP_INV_OTHER',
    label: 'Pozostałe zapasy (stałe)',
    fmt: NUM_FMT.pln,
    zeroFormula: 'BO_INV_OTHER',
    monthFormula: (_m, _col, prevCol, r) => `${prevCol}${r}`,
    yearFormula: () => null,
  });
  addOpRow({
    code: 'OP_INV_TOTAL',
    label: 'Zapasy razem',
    fmt: NUM_FMT.pln,
    role: 'total',
    zeroFormula: 'BO_INV_TOTAL',
    monthFormula: (_m, col) => `${col}${rInvSafety}+${col}${rInvRaw}+${col}${rInvOther}`,
    yearFormula: () => null,
  });

  // 3. KOSZTY OPERACYJNE I DOTACJA
  row++;
  opSec('3. KOSZTY OPERACYJNE I DOTACJA UE');
  addOpRow({
    code: 'OP_COST_PROC',
    label: 'Koszt przetworzenia i konfekcji',
    fmt: NUM_FMT.pln,
    monthFormula: (_m, col) => `${col}${rVolTot}*CFG_PROC_COST*(1+SIM_PROC_DELTA)`,
  });
  addOpRow({
    code: 'OP_COST_LOG',
    label: 'Logistyka / fulfillment',
    fmt: NUM_FMT.pln,
    monthFormula: (_m, col) =>
      `${col}${rVolTot}*(CFG_EXPORT_SHARE*CFG_LOG_EXPORT+(1-CFG_EXPORT_SHARE)*CFG_LOG_DOMESTIC)*(1+SIM_LOG_DELTA)`,
  });
  addOpRow({
    code: 'OP_COST_MKT',
    label: 'Marketing performance',
    fmt: NUM_FMT.pln,
    monthFormula: (_m, col) => `${col}${rRevTot}*CFG_MKT_PERF_RATE*(1+SIM_MKT_DELTA)`,
  });
  addOpRow({
    code: 'OP_COST_SUB',
    label: 'Podwykonawcy',
    fmt: NUM_FMT.pln,
    monthFormula: () => `$P$${rRevTot}*CFG_SUBCONTRACT_RATE/12`,
  });
  const rWages = addOpRow({
    code: 'OP_COST_WAGES',
    label: 'Wynagrodzenia brutto',
    fmt: NUM_FMT.pln,
    monthFormula: () => 'CFG_HEADCOUNT_TOTAL*CFG_AVG_WAGE*(1+SIM_WAGE_DELTA)',
  });
  addOpRow({
    code: 'OP_COST_ZUS',
    label: 'Składki ZUS pracodawcy',
    fmt: NUM_FMT.pln,
    monthFormula: (_m, col) => `${col}${rWages}*CFG_ZUS_RATE`,
  });
  addOpRow({
    code: 'OP_COST_RENT',
    label: 'Najem',
    fmt: NUM_FMT.pln,
    monthFormula: () => 'CFG_RENT_MONTHLY*(1+SIM_RENT_DELTA)',
  });
  addOpRow({
    code: 'OP_COST_SALES_FIX',
    label: 'Koszty sprzedaży stałe',
    fmt: NUM_FMT.pln,
    monthFormula: () => 'CFG_SALES_FIXED_MONTHLY',
  });
  addOpRow({
    code: 'OP_COST_OTH_FIX',
    label: 'Pozostałe koszty stałe',
    fmt: NUM_FMT.pln,
    monthFormula: () => 'CFG_OTHER_FIXED_MONTHLY*(1+SIM_OTH_FIX_DELTA)',
  });

  for (const cl of spec.customCostLines) {
    const slug = customLineSlug(cl.code);
    const shockExpr = cl.hasOwnSlider ? `*(1+SIM_CUST_${slug}_DELTA)` : '';
    addOpRow({
      code: `OP_CUST_${slug}`,
      label: cl.name,
      fmt: NUM_FMT.pln2,
      monthFormula: (m, col) => {
        if (cl.calcMode === 'MONTHLY_SERIES') {
          const serRow = reg.custSeriesRow[cl.code];
          const serCol = colLetter(2 + m); // C..N w TBL_CUST_SERIES
          return `${qRef(SHEET_NAMES.ASSUMPTIONS, `${serCol}${serRow}`)}${shockExpr}`;
        }
        if (cl.calcMode === 'ANNUAL_SPREAD') {
          return `(CFG_CUST_${slug}/12)${shockExpr}`;
        }
        if (cl.calcMode === 'PCT_OF_REVENUE') {
          return `${col}${rRevTot}*CFG_CUST_${slug}${shockExpr}`;
        }
        return `CFG_CUST_${slug}${shockExpr}`;
      },
    });
  }

  const rGrant = addOpRow({
    code: 'OP_GRANT_RELEASE',
    label: 'Rozliczenie dotacji UE (przychód)',
    fmt: NUM_FMT.pln,
    monthFormula: () => 'CFG_GRANT_MONTHLY',
  });

  // 4. ŚRODKI TRWAŁE
  row++;
  opSec('4. ŚRODKI TRWAŁE');
  const rCapex = addOpRow({
    code: 'OP_CAPEX',
    label: 'Nakłady inwestycyjne',
    fmt: NUM_FMT.pln,
    monthFormula: (_m, col) => `IF(${col}$4=CFG_CAPEX_MONTH,CFG_CAPEX_AMOUNT,0)`,
  });
  const rDepOld = addOpRow({
    code: 'OP_DEPR_OLD',
    label: 'Amortyzacja – istniejące aktywa',
    fmt: NUM_FMT.pln,
    monthFormula: () => 'CFG_EXISTING_DEPR_ANNUAL/12',
  });
  const rDepNew = addOpRow({
    code: 'OP_DEPR_NEW',
    label: 'Amortyzacja – nowa linia',
    fmt: NUM_FMT.pln,
    monthFormula: (_m, col) =>
      `IF(${col}$4>CFG_CAPEX_MONTH,CFG_CAPEX_AMOUNT*CFG_NEW_LINE_DEPR_RATE/12,0)`,
  });
  const rDepTot = addOpRow({
    code: 'OP_DEPR_TOTAL',
    label: 'Amortyzacja razem',
    fmt: NUM_FMT.pln,
    role: 'subtotal',
    monthFormula: (_m, col) => `${col}${rDepOld}+${col}${rDepNew}`,
  });
  addOpRow({
    code: 'OP_FA_NET',
    label: 'Aktywa trwałe netto',
    fmt: NUM_FMT.pln,
    role: 'total',
    zeroFormula: 'BO_FA_NET',
    monthFormula: (_m, col, prevCol, r) => `${prevCol}${r}+${col}${rCapex}-${col}${rDepTot}`,
    yearFormula: () => null,
  });

  // 5. KREDYT INWESTYCYJNY
  row++;
  opSec('5. KREDYT INWESTYCYJNY');
  const rLoanOpen = addOpRow({
    code: 'OP_LOAN_OPEN',
    label: 'Saldo na początek',
    fmt: NUM_FMT.pln,
    monthFormula: () => '0',
    yearFormula: () => null,
  });
  const rLoanDisb = addOpRow({
    code: 'OP_LOAN_DISB',
    label: 'Uruchomienie',
    fmt: NUM_FMT.pln,
    monthFormula: (_m, col) => `IF(${col}$4=CFG_CAPEX_MONTH,CFG_LOAN_AMOUNT,0)`,
  });
  const rLoanRep = addOpRow({
    code: 'OP_LOAN_REP',
    label: 'Spłata kapitału',
    fmt: NUM_FMT.pln,
    monthFormula: (_m, col) =>
      `IF(CFG_LOAN_INSTALLMENTS<=0,0,IF(AND(${col}$4>=CFG_LOAN_FIRST_REP_MONTH,MOD(${col}$4-CFG_LOAN_FIRST_REP_MONTH,CFG_LOAN_REP_FREQ)=0),MIN(${col}${rLoanOpen}+${col}${rLoanDisb},CFG_LOAN_AMOUNT/CFG_LOAN_INSTALLMENTS),0))`,
  });
  const rLoanEnd = addOpRow({
    code: 'OP_LOAN_END',
    label: 'Saldo na koniec',
    fmt: NUM_FMT.pln,
    role: 'total',
    zeroFormula: 'BO_LOAN',
    monthFormula: (_m, col) => `${col}${rLoanOpen}+${col}${rLoanDisb}-${col}${rLoanRep}`,
    yearFormula: () => null,
  });
  for (let m = 1; m <= 12; m++) {
    setFormula(ws, rLoanOpen, 3 + m, `${colLetter(2 + m)}${rLoanEnd}`, 'formula', NUM_FMT.pln, 'right');
  }
  const rLoanRate = addOpRow({
    code: 'OP_LOAN_RATE',
    label: 'Oprocentowanie roczne (WIBOR 3M + marża)',
    fmt: NUM_FMT.pct2,
    monthFormula: () => 'CFG_WIBOR_3M+CFG_LOAN_MARGIN',
    yearFormula: () => null,
  });
  addOpRow({
    code: 'OP_LOAN_INT',
    label: 'Odsetki od kredytu inwestycyjnego',
    fmt: NUM_FMT.pln2,
    monthFormula: (_m, col) => `${col}${rLoanOpen}*${col}${rLoanRate}/12`,
  });
  addOpRow({
    code: 'OP_LOAN_FEE',
    label: 'Prowizja przygotowawcza',
    fmt: NUM_FMT.pln,
    monthFormula: (_m, col) => `IF(${col}$4=CFG_CAPEX_MONTH,CFG_LOAN_AMOUNT*CFG_LOAN_FEE_RATE,0)`,
  });

  // 6. KAPITAŁ OBROTOWY
  row++;
  opSec('6. KAPITAŁ OBROTOWY');
  const rArOnl = addOpRow({
    code: 'OP_AR_ONLINE',
    label: 'Należności online',
    fmt: NUM_FMT.pln,
    zeroFormula: 'BO_AR_ONLINE',
    monthFormula: (_m, col) => `${col}${rRevOnl}*CFG_DSO_ONLINE/CFG_DAYS_IN_MONTH`,
    yearFormula: () => null,
  });
  const rArB2b = addOpRow({
    code: 'OP_AR_B2B',
    label: 'Należności B2B / hurt',
    fmt: NUM_FMT.pln,
    zeroFormula: 'BO_AR_B2B',
    monthFormula: (m, col, _prevCol, r) => {
      if (m === 1) return `${col}${rRevB2b}+2*$C$${r}/3`;
      if (m === 2) return `${col}${rRevB2b}+${colLetter(3 + m - 1)}${rRevB2b}+$C$${r}/3`;
      return `${col}${rRevB2b}+${colLetter(3 + m - 1)}${rRevB2b}+${colLetter(3 + m - 2)}${rRevB2b}`;
    },
    yearFormula: () => null,
  });
  addOpRow({
    code: 'OP_AR_TOTAL',
    label: 'Należności handlowe razem',
    fmt: NUM_FMT.pln,
    role: 'subtotal',
    zeroFormula: 'BO_AR_TOTAL',
    monthFormula: (_m, col) => `${col}${rArOnl}+${col}${rArB2b}`,
    yearFormula: () => null,
  });
  addOpRow({
    code: 'OP_OTHER_AR',
    label: 'Pozostałe należności',
    fmt: NUM_FMT.pln,
    zeroFormula: 'BO_OTHER_AR',
    monthFormula: (_m, _col, prevCol, r) => `${prevCol}${r}`,
    yearFormula: () => null,
  });
  const rApRaw = addOpRow({
    code: 'OP_AP_RAW',
    label: 'Zobowiązania wobec dostawców surowca',
    fmt: NUM_FMT.pln,
    zeroFormula: 'BO_AP_RAW',
    monthFormula: (_m, col) => `${col}${rRawPurchVal}`,
    yearFormula: () => null,
  });
  const rApOth = addOpRow({
    code: 'OP_AP_OTHER',
    label: 'Pozostałe zobowiązania handlowe (stałe)',
    fmt: NUM_FMT.pln,
    zeroFormula: 'BO_AP_OTHER',
    monthFormula: (_m, _col, prevCol, r) => `${prevCol}${r}`,
    yearFormula: () => null,
  });
  addOpRow({
    code: 'OP_AP_TOTAL',
    label: 'Zobowiązania handlowe razem',
    fmt: NUM_FMT.pln,
    role: 'subtotal',
    zeroFormula: 'BO_AP_TOTAL',
    monthFormula: (_m, col) => `${col}${rApRaw}+${col}${rApOth}`,
    yearFormula: () => null,
  });
  addOpRow({
    code: 'OP_DEFERRED_GRANT',
    label: 'Rozliczenia międzyokresowe bierne (dotacja)',
    fmt: NUM_FMT.pln,
    zeroFormula: 'BO_DEFERRED_GRANT',
    monthFormula: (_m, col, prevCol, r) => `MAX(0,${prevCol}${r}-${col}${rGrant})`,
    yearFormula: () => null,
  });

  // 7. PŁYNNOŚĆ I FINANSOWANIE (KASKADA DAG)
  row++;
  opSec('7. PŁYNNOŚĆ I FINANSOWANIE BIEŻĄCE (CASH SWEEP)');
  const rOvOpen = addOpRow({
    code: 'OP_OV_OPEN',
    label: 'Overdraft – saldo na początek',
    fmt: NUM_FMT.pln2,
    monthFormula: () => '0',
    yearFormula: () => null,
  });
  const rSlOpen = addOpRow({
    code: 'OP_SL_OPEN',
    label: 'Pożyczka wspólników – saldo na początek',
    fmt: NUM_FMT.pln2,
    monthFormula: () => '0',
    yearFormula: () => null,
  });
  addOpRow({
    code: 'OP_OV_INT',
    label: 'Odsetki od overdraftu',
    fmt: NUM_FMT.pln2,
    monthFormula: (_m, col) => `${col}${rOvOpen}*(CFG_WIBOR_1M+CFG_OV_MARGIN)/12`,
  });
  addOpRow({
    code: 'OP_SL_INT',
    label: 'Odsetki od pożyczki wspólników',
    fmt: NUM_FMT.pln2,
    monthFormula: (_m, col) => `${col}${rSlOpen}*(CFG_WIBOR_3M+CFG_SH_LOAN_MARGIN)/12`,
  });
  const rCashOpen = addOpRow({
    code: 'OP_CASH_OPEN',
    label: 'Gotówka na początek miesiąca',
    fmt: NUM_FMT.pln2,
    monthFormula: () => '0',
    yearFormula: () => null,
  });
  addOpRow({
    code: 'OP_CFO_LINK',
    label: 'Przepływy operacyjne (z CF)',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: () => '0',
    yearFormula: () => null,
  });
  addOpRow({
    code: 'OP_CFI_LINK',
    label: 'Przepływy inwestycyjne (z CF)',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: () => '0',
    yearFormula: () => null,
  });
  const rLoanNet = addOpRow({
    code: 'OP_LOAN_NET',
    label: 'Kredyt inwestycyjny netto (uruchomienie – spłata)',
    fmt: NUM_FMT.pln2,
    monthFormula: (_m, col) => `${col}${rLoanDisb}-${col}${rLoanRep}`,
    yearFormula: () => null,
  });
  const rCashBefore = addOpRow({
    code: 'OP_CASH_BEFORE',
    label: 'Gotówka przed finansowaniem bieżącym',
    fmt: NUM_FMT.pln2,
    role: 'subtotal',
    monthFormula: (_m, col) => `${col}${rCashOpen}+${col}${reg.op.OP_CFO_LINK}+${col}${reg.op.OP_CFI_LINK}+${col}${rLoanNet}`,
    yearFormula: () => null,
  });
  const rOvEnd = addOpRow({
    code: 'OP_OV_END',
    label: 'Overdraft – saldo na koniec (limit i min. gotówka)',
    fmt: NUM_FMT.pln2,
    role: 'subtotal',
    zeroFormula: 'BO_OVERDRAFT',
    monthFormula: (_m, col) =>
      `MIN(MAX(${col}${rOvOpen}+CFG_MIN_CASH-${col}${rCashBefore},0),CFG_OV_LIMIT)`,
    yearFormula: () => null,
  });
  addOpRow({
    code: 'OP_OV_DELTA',
    label: 'Zmiana overdraftu',
    fmt: NUM_FMT.pln2,
    monthFormula: (_m, col) => `${col}${rOvEnd}-${col}${rOvOpen}`,
    yearFormula: () => null,
  });
  const rCashAfterOv = addOpRow({
    code: 'OP_CASH_AFTER_OV',
    label: 'Gotówka po overdrafcie',
    fmt: NUM_FMT.pln2,
    monthFormula: (_m, col) => `${col}${rCashBefore}+(${col}${rOvEnd}-${col}${rOvOpen})`,
    yearFormula: () => null,
  });
  const rShortage = addOpRow({
    code: 'OP_CASH_SHORTAGE',
    label: 'Niedobór gotówki po wyczerpaniu limitu overdraftu',
    fmt: NUM_FMT.pln2,
    monthFormula: (_m, col) => `MAX(0,CFG_MIN_CASH-${col}${rCashAfterOv})`,
    yearFormula: () => null,
  });
  const rSlDisb = addOpRow({
    code: 'OP_SL_DISB',
    label: 'Pożyczka wspólników – uruchomienie',
    fmt: NUM_FMT.pln2,
    monthFormula: (_m, col) => `${col}${rShortage}`,
  });
  const rSlRep = addOpRow({
    code: 'OP_SL_REP',
    label: 'Pożyczka wspólników – spłata',
    fmt: NUM_FMT.pln2,
    monthFormula: (_m, col) => `MIN(${col}${rSlOpen},MAX(0,${col}${rCashAfterOv}-CFG_MIN_CASH))`,
  });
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
    code: 'OP_OV_FREE_LIMIT',
    label: 'Wolny limit overdraftu',
    fmt: NUM_FMT.pln2,
    zeroFormula: 'CFG_OV_LIMIT-BO_OVERDRAFT',
    monthFormula: (_m, col) => `CFG_OV_LIMIT-${col}${rOvEnd}`,
    yearFormula: () => null,
  });

  for (let m = 1; m <= 12; m++) {
    const prev = colLetter(2 + m);
    setFormula(ws, rOvOpen, 3 + m, `${prev}${rOvEnd}`, 'formula', NUM_FMT.pln2, 'right');
    setFormula(ws, rSlOpen, 3 + m, `${prev}${rSlEnd}`, 'formula', NUM_FMT.pln2, 'right');
    setFormula(ws, rCashOpen, 3 + m, `${prev}${rCashEnd}`, 'formula', NUM_FMT.pln2, 'right');
  }

  wb.definedNames.add(rangeRef(SHEET_NAMES.OPERATIONS, 4, rOvEnd, 15, rOvEnd), 'ROW_OV_END');
  wb.definedNames.add(rangeRef(SHEET_NAMES.OPERATIONS, 4, rSlEnd, 15, rSlEnd), 'ROW_SL_END');

  ws.columns = [
    { width: 22 },
    { width: 46 },
    { width: 15 },
    ...Array.from({ length: 12 }, () => ({ width: 14 })),
    { width: 16 },
  ];

  polishWorksheetAppearance(ws, { tabColor: 'FF475569', hiddenCols: [1] });

  return ws;
}

function build04PL(wb: ExcelJS.Workbook, reg: RowRegistry, spec: BetaModelSpec): ExcelJS.Worksheet {
  const ws = wb.addWorksheet(SHEET_NAMES.PL);
  ws.views = [{ state: 'frozen', xSplit: 5, ySplit: 4 }];
  const monthsPl = spec.metadata.periodDisplayLabels;

  setVal(ws, 1, 5, `${spec.metadata.companyName} — Rachunek zysków i strat (${spec.metadata.currency} netto)`, 'title', undefined, 'left');
  setVal(ws, 2, 5, 'Koszty prezentowane jako wartości dodatnie; kolumny A:D stanowią metadane kontraktu UI.', 'subtitle', undefined, 'left');

  const hdrRow = 4;
  ['LINE_CODE', 'ROW_TYPE', 'AGG_MODE', 'WF_ROLE', 'Pozycja', ...monthsPl, 'Rok'].forEach((h, idx) =>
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
    setVal(
      ws,
      r,
      5,
      opts.label,
      opts.role === 'subtotal' || opts.role === 'total' || opts.role === 'pct' ? opts.role : 'text',
      undefined,
      'left',
    );
    for (let m = 1; m <= 12; m++) {
      const col = colLetter(5 + m);
      setFormula(ws, r, 5 + m, opts.monthFormula(m, col), opts.role, opts.fmt, 'right');
    }
    const yf = opts.yearFormula ? opts.yearFormula(r) : `SUM(F${r}:Q${r})`;
    setFormula(
      ws,
      r,
      18,
      yf,
      opts.role === 'total' ? 'total' : opts.role === 'pct' ? 'pct' : 'subtotal',
      opts.fmt,
      'right',
    );
    return r;
  };

  const opLink = (opCode: string, plCol: string) => {
    const mIdx = plCol.charCodeAt(0) - 'F'.charCodeAt(0);
    const opCol = colLetter(4 + mIdx);
    return qRef(SHEET_NAMES.OPERATIONS, `${opCol}${reg.op[opCode]}`);
  };

  let firstRevRow = 0;
  let lastRevRow = 0;
  spec.products.forEach((prod, idx) => {
    const suffix = prod.code.startsWith('PROD_') ? prod.code.slice(5) : prod.code;
    const plCode = prod.code.startsWith('PROD_') ? `PL_REV_${prod.code}` : `PL_REV_${suffix}`;
    const opCode = `OP_REV_${suffix}`;
    const rProd = addPlRow({
      code: plCode,
      rowType: 'DETAIL',
      aggMode: 'SUM',
      wfRole: 'NONE',
      label: `Przychody – ${prod.name.replace(/^Produkt\s+/i, 'produkt ')}`,
      fmt: NUM_FMT.pln,
      role: 'link',
      monthFormula: (_m, col) => opLink(opCode, col),
    });
    if (idx === 0) firstRevRow = rProd;
    lastRevRow = rProd;
  });
  // Zachowaj dokładne etykiety BETA dla PROD_X/Y/Z
  if (spec.products.length === 3 && spec.products[0].code === 'PROD_X') {
    setVal(ws, firstRevRow, 5, 'Przychody – produkt X', 'text', undefined, 'left');
    setVal(ws, firstRevRow + 1, 5, 'Przychody – produkt Y', 'text', undefined, 'left');
    setVal(ws, firstRevRow + 2, 5, 'Przychody – produkt Z', 'text', undefined, 'left');
  }

  const rRev = addPlRow({
    code: 'PL_REV_TOTAL',
    rowType: 'SUBTOTAL',
    aggMode: 'SUM',
    wfRole: 'START',
    label: 'Przychody ze sprzedaży',
    fmt: NUM_FMT.pln,
    role: 'subtotal',
    monthFormula: (_m, col) => `SUM(${col}${firstRevRow}:${col}${lastRevRow})`,
  });

  const rRaw = addPlRow({
    code: 'PL_COGS_RAW',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    wfRole: 'DELTA_NEG',
    label: 'Koszt surowca S',
    fmt: NUM_FMT.pln,
    role: 'link',
    monthFormula: (_m, col) => opLink('OP_RAW_COGS', col),
  });
  addPlRow({
    code: 'PL_VAR_PROC',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    wfRole: 'DELTA_NEG',
    label: 'Koszt przetworzenia i konfekcji',
    fmt: NUM_FMT.pln,
    role: 'link',
    monthFormula: (_m, col) => opLink('OP_COST_PROC', col),
  });
  addPlRow({
    code: 'PL_VAR_LOG',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    wfRole: 'DELTA_NEG',
    label: 'Logistyka / fulfillment',
    fmt: NUM_FMT.pln,
    role: 'link',
    monthFormula: (_m, col) => opLink('OP_COST_LOG', col),
  });
  addPlRow({
    code: 'PL_VAR_MKT',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    wfRole: 'DELTA_NEG',
    label: 'Marketing performance',
    fmt: NUM_FMT.pln,
    role: 'link',
    monthFormula: (_m, col) => opLink('OP_COST_MKT', col),
  });
  let lastVarRow = addPlRow({
    code: 'PL_VAR_SUB',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    wfRole: 'DELTA_NEG',
    label: 'Podwykonawcy',
    fmt: NUM_FMT.pln,
    role: 'link',
    monthFormula: (_m, col) => opLink('OP_COST_SUB', col),
  });
  for (const cl of spec.customCostLines.filter((c) => c.behavior === 'VARIABLE')) {
    const slug = customLineSlug(cl.code);
    lastVarRow = addPlRow({
      code: `PL_VAR_CUST_${slug}`,
      rowType: 'DETAIL',
      aggMode: 'SUM',
      wfRole: 'DELTA_NEG',
      label: cl.name,
      fmt: NUM_FMT.pln2,
      role: 'link',
      monthFormula: (_m, col) => opLink(`OP_CUST_${slug}`, col),
    });
  }

  const rVarTot = addPlRow({
    code: 'PL_VAR_TOTAL',
    rowType: 'SUBTOTAL',
    aggMode: 'SUM',
    wfRole: 'NONE',
    label: 'Koszty zmienne razem',
    fmt: NUM_FMT.pln,
    role: 'subtotal',
    monthFormula: (_m, col) => `SUM(${col}${rRaw}:${col}${lastVarRow})`,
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
    yearFormula: () => `IF(R${rRev}=0,0,R${rCm}/R${rRev})`,
  });

  const rWages = addPlRow({
    code: 'PL_FIX_WAGES',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    wfRole: 'DELTA_NEG',
    label: 'Wynagrodzenia brutto',
    fmt: NUM_FMT.pln,
    role: 'link',
    monthFormula: (_m, col) => opLink('OP_COST_WAGES', col),
  });
  addPlRow({
    code: 'PL_FIX_ZUS',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    wfRole: 'DELTA_NEG',
    label: 'Składki ZUS pracodawcy',
    fmt: NUM_FMT.pln,
    role: 'link',
    monthFormula: (_m, col) => opLink('OP_COST_ZUS', col),
  });
  addPlRow({
    code: 'PL_FIX_RENT',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    wfRole: 'DELTA_NEG',
    label: 'Najem',
    fmt: NUM_FMT.pln,
    role: 'link',
    monthFormula: (_m, col) => opLink('OP_COST_RENT', col),
  });
  addPlRow({
    code: 'PL_FIX_SALES',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    wfRole: 'DELTA_NEG',
    label: 'Koszty sprzedaży stałe',
    fmt: NUM_FMT.pln,
    role: 'link',
    monthFormula: (_m, col) => opLink('OP_COST_SALES_FIX', col),
  });
  let lastFixRow = addPlRow({
    code: 'PL_FIX_OTHER',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    wfRole: 'DELTA_NEG',
    label: 'Pozostałe koszty stałe',
    fmt: NUM_FMT.pln,
    role: 'link',
    monthFormula: (_m, col) => opLink('OP_COST_OTH_FIX', col),
  });
  for (const cl of spec.customCostLines.filter((c) => c.behavior === 'FIXED')) {
    const slug = customLineSlug(cl.code);
    lastFixRow = addPlRow({
      code: `PL_FIX_CUST_${slug}`,
      rowType: 'DETAIL',
      aggMode: 'SUM',
      wfRole: 'DELTA_NEG',
      label: cl.name,
      fmt: NUM_FMT.pln2,
      role: 'link',
      monthFormula: (_m, col) => opLink(`OP_CUST_${slug}`, col),
    });
  }

  const rFixTot = addPlRow({
    code: 'PL_FIX_TOTAL',
    rowType: 'SUBTOTAL',
    aggMode: 'SUM',
    wfRole: 'NONE',
    label: 'Koszty stałe razem',
    fmt: NUM_FMT.pln,
    role: 'subtotal',
    monthFormula: (_m, col) => `SUM(${col}${rWages}:${col}${lastFixRow})`,
  });
  const rGrant = addPlRow({
    code: 'PL_GRANT_RELEASE',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    wfRole: 'DELTA_POS',
    label: 'Rozliczenie dotacji UE',
    fmt: NUM_FMT.pln,
    role: 'link',
    monthFormula: (_m, col) => opLink('OP_GRANT_RELEASE', col),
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
    yearFormula: () => `IF(R${rRev}=0,0,R${rEbitda}/R${rRev})`,
  });

  const rDepr = addPlRow({
    code: 'PL_DEPR',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    wfRole: 'DELTA_NEG',
    label: 'Amortyzacja',
    fmt: NUM_FMT.pln,
    role: 'link',
    monthFormula: (_m, col) => opLink('OP_DEPR_TOTAL', col),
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

  const rIntLoan = addPlRow({
    code: 'PL_FIN_INT_LOAN',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    wfRole: 'NONE',
    label: 'Odsetki od kredytu inwestycyjnego',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: (_m, col) => opLink('OP_LOAN_INT', col),
  });
  addPlRow({
    code: 'PL_FIN_FEE',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    wfRole: 'NONE',
    label: 'Prowizja przygotowawcza',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: (_m, col) => opLink('OP_LOAN_FEE', col),
  });
  addPlRow({
    code: 'PL_FIN_INT_OV',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    wfRole: 'NONE',
    label: 'Odsetki od overdraftu',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: (_m, col) => opLink('OP_OV_INT', col),
  });
  const rIntSl = addPlRow({
    code: 'PL_FIN_INT_SH_LOAN',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    wfRole: 'NONE',
    label: 'Odsetki od pożyczki wspólników',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: (_m, col) => opLink('OP_SL_INT', col),
  });
  const rFinTot = addPlRow({
    code: 'PL_FIN_TOTAL',
    rowType: 'SUBTOTAL',
    aggMode: 'SUM',
    wfRole: 'DELTA_NEG',
    label: 'Koszty finansowe razem',
    fmt: NUM_FMT.pln2,
    role: 'subtotal',
    monthFormula: (_m, col) => `SUM(${col}${rIntLoan}:${col}${rIntSl})`,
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
    yearFormula: () => `IF(R${rRev}=0,0,R${rNet}/R${rRev})`,
  });

  const endRow = row - 1;
  wb.definedNames.add(rangeRef(SHEET_NAMES.PL, 1, hdrRow, 18, endRow), 'STMT_PL');

  ws.columns = [
    { width: 20 },
    { width: 11 },
    { width: 11 },
    { width: 11 },
    { width: 34 },
    ...Array.from({ length: 12 }, () => ({ width: 13 })),
    { width: 15 },
  ];

  polishWorksheetAppearance(ws, { tabColor: 'FF0F766E', hiddenCols: [1, 2, 3, 4] });

  return ws;
}

function build05BS(wb: ExcelJS.Workbook, reg: RowRegistry, spec: BetaModelSpec): ExcelJS.Worksheet {
  const ws = wb.addWorksheet(SHEET_NAMES.BS);
  ws.views = [{ state: 'frozen', xSplit: 6, ySplit: 4 }];
  const monthsPl = spec.metadata.periodDisplayLabels;

  setVal(ws, 1, 5, `${spec.metadata.companyName} — Bilans (stan na koniec okresu, ${spec.metadata.currency} netto)`, 'title', undefined, 'left');
  setVal(ws, 2, 5, `Kolumna Moment zero (${spec.metadata.zeroDate}) pobiera wyłącznie zamrożone pozycje BO_*.`, 'subtitle', undefined, 'left');

  const hdrRow = 4;
  ['LINE_CODE', 'ROW_TYPE', 'AGG_MODE', 'WF_ROLE', 'Pozycja', 'Moment zero', ...monthsPl].forEach(
    (h, idx) =>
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
    fillSectionRow(ws, r, label, 5, 18);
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
    setVal(
      ws,
      r,
      5,
      opts.label,
      opts.role === 'total' || opts.role === 'check' ? opts.role : 'text',
      undefined,
      'left',
    );
    setFormula(ws, r, 6, opts.zeroFormula, 'link', opts.fmt, 'right');
    ws.getCell(r, 6).fill = opts.role === 'total' ? FILLS.total : FILLS.zeroCol;
    for (let m = 1; m <= 12; m++) {
      const col = colLetter(6 + m);
      const prevCol = colLetter(5 + m);
      setFormula(ws, r, 6 + m, opts.monthFormula(m, col, prevCol), opts.role, opts.fmt, 'right');
    }
    return r;
  };

  const opColForBs = (bsCol: string) => {
    const mIdx = bsCol.charCodeAt(0) - 'G'.charCodeAt(0);
    return colLetter(4 + mIdx);
  };
  const plColForBs = (bsCol: string) => {
    const mIdx = bsCol.charCodeAt(0) - 'G'.charCodeAt(0);
    return colLetter(6 + mIdx);
  };

  addSection('BS_SEC_ASSETS', 'AKTYWA');
  const rFa = addBsRow({
    code: 'BS_FA_NET',
    rowType: 'DETAIL',
    label: 'Aktywa trwałe netto',
    fmt: NUM_FMT.pln2,
    role: 'link',
    zeroFormula: 'BO_FA_NET',
    monthFormula: (_m, col) => qRef(SHEET_NAMES.OPERATIONS, `${opColForBs(col)}${reg.op.OP_FA_NET}`),
  });
  addBsRow({
    code: 'BS_INVENTORY',
    rowType: 'DETAIL',
    label: 'Zapasy',
    fmt: NUM_FMT.pln2,
    role: 'link',
    zeroFormula: 'BO_INV_TOTAL',
    monthFormula: (_m, col) => qRef(SHEET_NAMES.OPERATIONS, `${opColForBs(col)}${reg.op.OP_INV_TOTAL}`),
  });
  addBsRow({
    code: 'BS_AR_TRADE',
    rowType: 'DETAIL',
    label: 'Należności handlowe',
    fmt: NUM_FMT.pln2,
    role: 'link',
    zeroFormula: 'BO_AR_TOTAL',
    monthFormula: (_m, col) => qRef(SHEET_NAMES.OPERATIONS, `${opColForBs(col)}${reg.op.OP_AR_TOTAL}`),
  });
  addBsRow({
    code: 'BS_AR_OTHER',
    rowType: 'DETAIL',
    label: 'Pozostałe należności',
    fmt: NUM_FMT.pln2,
    role: 'link',
    zeroFormula: 'BO_OTHER_AR',
    monthFormula: (_m, col) => qRef(SHEET_NAMES.OPERATIONS, `${opColForBs(col)}${reg.op.OP_OTHER_AR}`),
  });
  const rCash = addBsRow({
    code: 'BS_CASH',
    rowType: 'DETAIL',
    label: 'Środki pieniężne',
    fmt: NUM_FMT.pln2,
    role: 'link',
    zeroFormula: 'BO_CASH',
    monthFormula: (_m, col) => qRef(SHEET_NAMES.OPERATIONS, `${opColForBs(col)}${reg.op.OP_CASH_END}`),
  });
  const rAssets = addBsRow({
    code: 'BS_ASSETS_TOTAL',
    rowType: 'TOTAL',
    label: 'AKTYWA RAZEM',
    fmt: NUM_FMT.pln2,
    role: 'total',
    zeroFormula: `SUM(F${rFa}:F${rCash})`,
    monthFormula: (_m, col) => `SUM(${col}${rFa}:${col}${rCash})`,
  });

  addSection('BS_SEC_LIAB', 'PASYWA');
  const rEq = addBsRow({
    code: 'BS_EQUITY',
    rowType: 'DETAIL',
    label: 'Kapitały własne (w tym wynik bieżący)',
    fmt: NUM_FMT.pln2,
    role: 'formula',
    zeroFormula: 'BO_EQUITY',
    monthFormula: (_m, col, prevCol) =>
      `${prevCol}${reg.bs.BS_EQUITY}+${qRef(SHEET_NAMES.PL, `${plColForBs(col)}${reg.pl.PL_NET_INCOME}`)}`,
  });
  addBsRow({
    code: 'BS_AP_TRADE',
    rowType: 'DETAIL',
    label: 'Zobowiązania handlowe',
    fmt: NUM_FMT.pln2,
    role: 'link',
    zeroFormula: 'BO_AP_TOTAL',
    monthFormula: (_m, col) => qRef(SHEET_NAMES.OPERATIONS, `${opColForBs(col)}${reg.op.OP_AP_TOTAL}`),
  });
  addBsRow({
    code: 'BS_DEFERRED_GRANT',
    rowType: 'DETAIL',
    label: 'Rozliczenia międzyokresowe bierne (dotacja UE)',
    fmt: NUM_FMT.pln2,
    role: 'link',
    zeroFormula: 'BO_DEFERRED_GRANT',
    monthFormula: (_m, col) => qRef(SHEET_NAMES.OPERATIONS, `${opColForBs(col)}${reg.op.OP_DEFERRED_GRANT}`),
  });
  addBsRow({
    code: 'BS_LOAN',
    rowType: 'DETAIL',
    label: 'Kredyt inwestycyjny',
    fmt: NUM_FMT.pln2,
    role: 'link',
    zeroFormula: 'BO_LOAN',
    monthFormula: (_m, col) => qRef(SHEET_NAMES.OPERATIONS, `${opColForBs(col)}${reg.op.OP_LOAN_END}`),
  });
  addBsRow({
    code: 'BS_OVERDRAFT',
    rowType: 'DETAIL',
    label: 'Overdraft',
    fmt: NUM_FMT.pln2,
    role: 'link',
    zeroFormula: 'BO_OVERDRAFT',
    monthFormula: (_m, col) => qRef(SHEET_NAMES.OPERATIONS, `${opColForBs(col)}${reg.op.OP_OV_END}`),
  });
  const rSl = addBsRow({
    code: 'BS_SH_LOAN',
    rowType: 'DETAIL',
    label: 'Pożyczka od wspólników',
    fmt: NUM_FMT.pln2,
    role: 'link',
    zeroFormula: 'BO_SH_LOAN',
    monthFormula: (_m, col) => qRef(SHEET_NAMES.OPERATIONS, `${opColForBs(col)}${reg.op.OP_SL_END}`),
  });
  const rLiab = addBsRow({
    code: 'BS_LIAB_TOTAL',
    rowType: 'TOTAL',
    label: 'PASYWA RAZEM',
    fmt: NUM_FMT.pln2,
    role: 'total',
    zeroFormula: `SUM(F${rEq}:F${rSl})`,
    monthFormula: (_m, col) => `SUM(${col}${rEq}:${col}${rSl})`,
  });
  const rChk = addBsRow({
    code: 'BS_CHECK_BALANCE',
    rowType: 'CHECK',
    label: 'Kontrola: Aktywa − Pasywa (powinno być 0)',
    fmt: NUM_FMT.pln2,
    role: 'check',
    zeroFormula: `F${rAssets}-F${rLiab}`,
    monthFormula: (_m, col) => `${col}${rAssets}-${col}${rLiab}`,
  });

  wb.definedNames.add(rangeRef(SHEET_NAMES.BS, 1, hdrRow, 18, rChk), 'STMT_BS');
  wb.definedNames.add(rangeRef(SHEET_NAMES.BS, 6, rChk, 18, rChk), 'ROW_BS_CHECK');

  ws.columns = [
    { width: 20 },
    { width: 11 },
    { width: 11 },
    { width: 11 },
    { width: 42 },
    { width: 15 },
    ...Array.from({ length: 12 }, () => ({ width: 14 })),
  ];

  polishWorksheetAppearance(ws, { tabColor: 'FF0F766E', hiddenCols: [1, 2, 3, 4] });

  return ws;
}

function build06CF(wb: ExcelJS.Workbook, reg: RowRegistry, spec: BetaModelSpec): ExcelJS.Worksheet {
  const ws = wb.addWorksheet(SHEET_NAMES.CF);
  ws.views = [{ state: 'frozen', xSplit: 5, ySplit: 4 }];
  const monthsPl = spec.metadata.periodDisplayLabels;

  setVal(ws, 1, 5, `${spec.metadata.companyName} — Rachunek przepływów pieniężnych (metoda pośrednia, ${spec.metadata.currency} netto)`, 'title', undefined, 'left');
  setVal(ws, 2, 5, 'Uzgodnienie zmian kapitału obrotowego i finansowania z bilansem.', 'subtitle', undefined, 'left');

  const hdrRow = 4;
  ['LINE_CODE', 'ROW_TYPE', 'AGG_MODE', 'WF_ROLE', 'Pozycja', ...monthsPl, 'Rok'].forEach((h, idx) =>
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
    fillSectionRow(ws, r, label, 5, 18);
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
    setVal(
      ws,
      r,
      5,
      opts.label,
      opts.role === 'total' || opts.role === 'subtotal' || opts.role === 'check' ? opts.role : 'text',
      undefined,
      'left',
    );
    for (let m = 1; m <= 12; m++) {
      const col = colLetter(5 + m);
      setFormula(ws, r, 5 + m, opts.monthFormula(m, col), opts.role, opts.fmt, 'right');
    }
    const yf = opts.yearFormula ? opts.yearFormula(r) : `SUM(F${r}:Q${r})`;
    setFormula(
      ws,
      r,
      18,
      yf,
      opts.role === 'total' ? 'total' : opts.role === 'check' ? 'check' : 'subtotal',
      opts.fmt,
      'right',
    );
    return r;
  };

  const opColForCf = (m: number) => colLetter(3 + m);
  const opPrevColForCf = (m: number) => colLetter(2 + m);
  const plColForCf = (m: number) => colLetter(5 + m);
  const bsColForCf = (m: number) => colLetter(6 + m);

  addSection('CF_SEC_OP', 'DZIAŁALNOŚĆ OPERACYJNA');
  const rNet = addCfRow({
    code: 'CF_NET_INCOME',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    label: 'Wynik netto',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: (m) => qRef(SHEET_NAMES.PL, `${plColForCf(m)}${reg.pl.PL_NET_INCOME}`),
  });
  addCfRow({
    code: 'CF_DEPR',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    label: 'Amortyzacja',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: (m) => qRef(SHEET_NAMES.PL, `${plColForCf(m)}${reg.pl.PL_DEPR}`),
  });
  addCfRow({
    code: 'CF_GRANT_NONCASH',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    label: 'Rozliczenie dotacji UE (bez wpływu pieniężnego)',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: (m) => `-${qRef(SHEET_NAMES.PL, `${plColForCf(m)}${reg.pl.PL_GRANT_RELEASE}`)}`,
  });
  addCfRow({
    code: 'CF_DELTA_AR',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    label: 'Zmiana należności handlowych',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: (m) =>
      `-(${qRef(SHEET_NAMES.OPERATIONS, `${opColForCf(m)}${reg.op.OP_AR_TOTAL}`)}-${qRef(SHEET_NAMES.OPERATIONS, `${opPrevColForCf(m)}${reg.op.OP_AR_TOTAL}`)})`,
  });
  addCfRow({
    code: 'CF_DELTA_OTHER_AR',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    label: 'Zmiana pozostałych należności',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: (m) =>
      `-(${qRef(SHEET_NAMES.OPERATIONS, `${opColForCf(m)}${reg.op.OP_OTHER_AR}`)}-${qRef(SHEET_NAMES.OPERATIONS, `${opPrevColForCf(m)}${reg.op.OP_OTHER_AR}`)})`,
  });
  addCfRow({
    code: 'CF_DELTA_INV',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    label: 'Zmiana zapasów',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: (m) =>
      `-(${qRef(SHEET_NAMES.OPERATIONS, `${opColForCf(m)}${reg.op.OP_INV_TOTAL}`)}-${qRef(SHEET_NAMES.OPERATIONS, `${opPrevColForCf(m)}${reg.op.OP_INV_TOTAL}`)})`,
  });
  const rDAp = addCfRow({
    code: 'CF_DELTA_AP',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    label: 'Zmiana zobowiązań handlowych',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: (m) =>
      `${qRef(SHEET_NAMES.OPERATIONS, `${opColForCf(m)}${reg.op.OP_AP_TOTAL}`)}-${qRef(SHEET_NAMES.OPERATIONS, `${opPrevColForCf(m)}${reg.op.OP_AP_TOTAL}`)}`,
  });
  const rCfo = addCfRow({
    code: 'CF_CFO',
    rowType: 'TOTAL',
    aggMode: 'SUM',
    label: 'Przepływy z działalności operacyjnej',
    fmt: NUM_FMT.pln2,
    role: 'total',
    monthFormula: (_m, col) => `SUM(${col}${rNet}:${col}${rDAp})`,
  });

  addSection('CF_SEC_INV', 'DZIAŁALNOŚĆ INWESTYCYJNA');
  const rCapex = addCfRow({
    code: 'CF_CAPEX',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    label: 'Zakup nowej linii produkcyjnej (CapEx)',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: (m) => `-${qRef(SHEET_NAMES.OPERATIONS, `${opColForCf(m)}${reg.op.OP_CAPEX}`)}`,
  });
  const rCfi = addCfRow({
    code: 'CF_CFI',
    rowType: 'TOTAL',
    aggMode: 'SUM',
    label: 'Przepływy z działalności inwestycyjnej',
    fmt: NUM_FMT.pln2,
    role: 'total',
    monthFormula: (_m, col) => `${col}${rCapex}`,
  });

  addSection('CF_SEC_FIN', 'DZIAŁALNOŚĆ FINANSOWA');
  const rLoanDisb = addCfRow({
    code: 'CF_LOAN_DISB',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    label: 'Uruchomienie kredytu inwestycyjnego',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: (m) => qRef(SHEET_NAMES.OPERATIONS, `${opColForCf(m)}${reg.op.OP_LOAN_DISB}`),
  });
  addCfRow({
    code: 'CF_LOAN_REP',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    label: 'Spłata kapitału kredytu',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: (m) => `-${qRef(SHEET_NAMES.OPERATIONS, `${opColForCf(m)}${reg.op.OP_LOAN_REP}`)}`,
  });
  addCfRow({
    code: 'CF_DELTA_OV',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    label: 'Zmiana overdraftu',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: (m) => qRef(SHEET_NAMES.OPERATIONS, `${opColForCf(m)}${reg.op.OP_OV_DELTA}`),
  });
  addCfRow({
    code: 'CF_SH_LOAN_DISB',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    label: 'Pożyczka od wspólników – uruchomienie',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: (m) => qRef(SHEET_NAMES.OPERATIONS, `${opColForCf(m)}${reg.op.OP_SL_DISB}`),
  });
  const rSlRep = addCfRow({
    code: 'CF_SH_LOAN_REP',
    rowType: 'DETAIL',
    aggMode: 'SUM',
    label: 'Pożyczka od wspólników – spłata',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: (m) => `-${qRef(SHEET_NAMES.OPERATIONS, `${opColForCf(m)}${reg.op.OP_SL_REP}`)}`,
  });
  const rCff = addCfRow({
    code: 'CF_CFF',
    rowType: 'TOTAL',
    aggMode: 'SUM',
    label: 'Przepływy z działalności finansowej',
    fmt: NUM_FMT.pln2,
    role: 'total',
    monthFormula: (_m, col) => `SUM(${col}${rLoanDisb}:${col}${rSlRep})`,
  });

  addSection('CF_SEC_CASH', 'STAN ŚRODKÓW PIENIĘŻNYCH');
  const rDeltaCash = addCfRow({
    code: 'CF_NET_CASH_CHANGE',
    rowType: 'SUBTOTAL',
    aggMode: 'SUM',
    label: 'Zmiana stanu środków pieniężnych',
    fmt: NUM_FMT.pln2,
    role: 'subtotal',
    monthFormula: (_m, col) => `${col}${rCfo}+${col}${rCfi}+${col}${rCff}`,
  });
  const rCashOpen = addCfRow({
    code: 'CF_CASH_OPEN',
    rowType: 'DETAIL',
    aggMode: 'FIRST',
    label: 'Środki pieniężne na początek',
    fmt: NUM_FMT.pln2,
    role: 'link',
    monthFormula: (m) => qRef(SHEET_NAMES.OPERATIONS, `${opColForCf(m)}${reg.op.OP_CASH_OPEN}`),
    yearFormula: (r) => `F${r}`,
  });
  const rCashEnd = addCfRow({
    code: 'CF_CASH_END',
    rowType: 'TOTAL',
    aggMode: 'LAST',
    label: 'Środki pieniężne na koniec',
    fmt: NUM_FMT.pln2,
    role: 'total',
    monthFormula: (_m, col) => `${col}${rCashOpen}+${col}${rDeltaCash}`,
    yearFormula: (r) => `Q${r}`,
  });
  const rChk = addCfRow({
    code: 'CF_CHECK_VS_BS',
    rowType: 'CHECK',
    aggMode: 'LAST',
    label: 'Kontrola: CF – Bilans (powinno być 0)',
    fmt: NUM_FMT.pln2,
    role: 'check',
    monthFormula: (m, col) =>
      `${col}${rCashEnd}-${qRef(SHEET_NAMES.BS, `${bsColForCf(m)}${reg.bs.BS_CASH}`)}`,
    yearFormula: () => `R${rCashEnd}-${qRef(SHEET_NAMES.BS, `R${reg.bs.BS_CASH}`)}`,
  });

  wb.definedNames.add(rangeRef(SHEET_NAMES.CF, 1, hdrRow, 18, rChk), 'STMT_CF');
  wb.definedNames.add(rangeRef(SHEET_NAMES.CF, 6, rChk, 18, rChk), 'ROW_CF_CHECK');

  ws.columns = [
    { width: 22 },
    { width: 11 },
    { width: 11 },
    { width: 11 },
    { width: 44 },
    ...Array.from({ length: 12 }, () => ({ width: 14 })),
    { width: 15 },
  ];

  polishWorksheetAppearance(ws, { tabColor: 'FF0F766E', hiddenCols: [1, 2, 3, 4] });

  return ws;
}

function build07RatiosAndChecks(
  wb: ExcelJS.Workbook,
  reg: RowRegistry,
  spec: BetaModelSpec,
): ExcelJS.Worksheet {
  const ws = wb.addWorksheet(SHEET_NAMES.RATIOS);
  ws.views = [{ state: 'frozen', xSplit: 5, ySplit: 4 }];
  const monthsPl = spec.metadata.periodDisplayLabels;

  setVal(ws, 1, 5, `${spec.metadata.companyName} — Wskaźniki finansowe i Audytor Integralności (v1.0)`, 'title', undefined, 'left');
  setVal(ws, 2, 5, 'Rentowność, płynność, kapitał obrotowy (trailing 3M) oraz bramki kontrolne.', 'subtitle', undefined, 'left');

  const hdrRow = 4;
  ['LINE_CODE', 'ROW_TYPE', 'AGG_MODE', 'WF_ROLE', 'Wskaźnik', ...monthsPl, 'Rok / Koniec'].forEach(
    (h, idx) =>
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
    fillSectionRow(ws, r, label, 5, 18);
  };

  const addRtRow = (opts: {
    code: string;
    rowType: string;
    aggMode: string;
    label: string;
    fmt: string;
    monthFormula: (m: number, col: string) => string;
    yearFormula: (r: number) => string;
  }): number => {
    const r = row++;
    reg.rt[opts.code] = r;
    setVal(ws, r, 1, opts.code, 'tech', undefined, 'left');
    setVal(ws, r, 2, opts.rowType, 'tech', undefined, 'left');
    setVal(ws, r, 3, opts.aggMode, 'tech', undefined, 'left');
    setVal(ws, r, 4, 'NONE', 'tech', undefined, 'left');
    setVal(ws, r, 5, opts.label, 'text', undefined, 'left');
    for (let m = 1; m <= 12; m++) {
      const col = colLetter(5 + m);
      setFormula(ws, r, 5 + m, opts.monthFormula(m, col), 'formula', opts.fmt, 'right');
    }
    setFormula(ws, r, 18, opts.yearFormula(r), 'subtotal', opts.fmt, 'right');
    return r;
  };

  const plCell = (code: string, m: number) => qRef(SHEET_NAMES.PL, `${colLetter(5 + m)}${reg.pl[code]}`);
  const bsCell = (code: string, m: number) => qRef(SHEET_NAMES.BS, `${colLetter(6 + m)}${reg.bs[code]}`);

  addSection('RT_SEC_PROF', 'RENTOWNOŚĆ');
  addRtRow({
    code: 'RT_CM_PCT',
    rowType: 'PCT',
    aggMode: 'RATIO_REF',
    label: 'Marża po kosztach zmiennych (%)',
    fmt: NUM_FMT.pct1,
    monthFormula: (m) => `IF(${plCell('PL_REV_TOTAL', m)}=0,0,${plCell('PL_CONTRIB_MARGIN', m)}/${plCell('PL_REV_TOTAL', m)})`,
    yearFormula: () => `IF(${qRef(SHEET_NAMES.PL, `R${reg.pl.PL_REV_TOTAL}`)}=0,0,${qRef(SHEET_NAMES.PL, `R${reg.pl.PL_CONTRIB_MARGIN}`)}/${qRef(SHEET_NAMES.PL, `R${reg.pl.PL_REV_TOTAL}`)})`,
  });
  addRtRow({
    code: 'RT_EBITDA_PCT',
    rowType: 'PCT',
    aggMode: 'RATIO_REF',
    label: 'Marża EBITDA (%)',
    fmt: NUM_FMT.pct1,
    monthFormula: (m) => `IF(${plCell('PL_REV_TOTAL', m)}=0,0,${plCell('PL_EBITDA', m)}/${plCell('PL_REV_TOTAL', m)})`,
    yearFormula: () => `IF(${qRef(SHEET_NAMES.PL, `R${reg.pl.PL_REV_TOTAL}`)}=0,0,${qRef(SHEET_NAMES.PL, `R${reg.pl.PL_EBITDA}`)}/${qRef(SHEET_NAMES.PL, `R${reg.pl.PL_REV_TOTAL}`)})`,
  });
  addRtRow({
    code: 'RT_EBIT_PCT',
    rowType: 'PCT',
    aggMode: 'RATIO_REF',
    label: 'Marża EBIT (%)',
    fmt: NUM_FMT.pct1,
    monthFormula: (m) => `IF(${plCell('PL_REV_TOTAL', m)}=0,0,${plCell('PL_EBIT', m)}/${plCell('PL_REV_TOTAL', m)})`,
    yearFormula: () => `IF(${qRef(SHEET_NAMES.PL, `R${reg.pl.PL_REV_TOTAL}`)}=0,0,${qRef(SHEET_NAMES.PL, `R${reg.pl.PL_EBIT}`)}/${qRef(SHEET_NAMES.PL, `R${reg.pl.PL_REV_TOTAL}`)})`,
  });
  addRtRow({
    code: 'RT_NET_PCT',
    rowType: 'PCT',
    aggMode: 'RATIO_REF',
    label: 'Marża netto (%)',
    fmt: NUM_FMT.pct1,
    monthFormula: (m) => `IF(${plCell('PL_REV_TOTAL', m)}=0,0,${plCell('PL_NET_INCOME', m)}/${plCell('PL_REV_TOTAL', m)})`,
    yearFormula: () => `IF(${qRef(SHEET_NAMES.PL, `R${reg.pl.PL_REV_TOTAL}`)}=0,0,${qRef(SHEET_NAMES.PL, `R${reg.pl.PL_NET_INCOME}`)}/${qRef(SHEET_NAMES.PL, `R${reg.pl.PL_REV_TOTAL}`)})`,
  });

  addSection('RT_SEC_LIQ', 'PŁYNNOŚĆ I ZADŁUŻENIE');
  addRtRow({
    code: 'RT_CURRENT_RATIO',
    rowType: 'RATIO',
    aggMode: 'LAST',
    label: 'Płynność bieżąca (Current Ratio)',
    fmt: NUM_FMT.ratio,
    monthFormula: (m) =>
      `IF((${bsCell('BS_AP_TRADE', m)}+${bsCell('BS_OVERDRAFT', m)})=0,0,(${bsCell('BS_INVENTORY', m)}+${bsCell('BS_AR_TRADE', m)}+${bsCell('BS_AR_OTHER', m)}+${bsCell('BS_CASH', m)})/(${bsCell('BS_AP_TRADE', m)}+${bsCell('BS_OVERDRAFT', m)}))`,
    yearFormula: (r) => `Q${r}`,
  });
  addRtRow({
    code: 'RT_QUICK_RATIO',
    rowType: 'RATIO',
    aggMode: 'LAST',
    label: 'Płynność szybka (Quick Ratio)',
    fmt: NUM_FMT.ratio,
    monthFormula: (m) =>
      `IF((${bsCell('BS_AP_TRADE', m)}+${bsCell('BS_OVERDRAFT', m)})=0,0,(${bsCell('BS_AR_TRADE', m)}+${bsCell('BS_AR_OTHER', m)}+${bsCell('BS_CASH', m)})/(${bsCell('BS_AP_TRADE', m)}+${bsCell('BS_OVERDRAFT', m)}))`,
    yearFormula: (r) => `Q${r}`,
  });
  addRtRow({
    code: 'RT_NET_DEBT',
    rowType: 'DETAIL',
    aggMode: 'LAST',
    label: 'Dług netto (PLN)',
    fmt: NUM_FMT.pln,
    monthFormula: (m) =>
      `${bsCell('BS_OVERDRAFT', m)}+${bsCell('BS_SH_LOAN', m)}+${bsCell('BS_LOAN', m)}-${bsCell('BS_CASH', m)}`,
    yearFormula: (r) => `Q${r}`,
  });
  addRtRow({
    code: 'RT_OV_UTIL',
    rowType: 'PCT',
    aggMode: 'LAST',
    label: 'Wykorzystanie limitu overdraftu',
    fmt: NUM_FMT.pct1,
    monthFormula: (m) => `IF(CFG_OV_LIMIT=0,0,${bsCell('BS_OVERDRAFT', m)}/CFG_OV_LIMIT)`,
    yearFormula: (r) => `Q${r}`,
  });
  addRtRow({
    code: 'RT_EQUITY_RATIO',
    rowType: 'PCT',
    aggMode: 'LAST',
    label: 'Kapitał własny / aktywa',
    fmt: NUM_FMT.pct1,
    monthFormula: (m) =>
      `IF(${bsCell('BS_ASSETS_TOTAL', m)}=0,0,${bsCell('BS_EQUITY', m)}/${bsCell('BS_ASSETS_TOTAL', m)})`,
    yearFormula: (r) => `Q${r}`,
  });

  addSection('RT_SEC_WC', 'KAPITAŁ OBROTOWY');
  addRtRow({
    code: 'RT_DSO',
    rowType: 'DAYS',
    aggMode: 'LAST',
    label: 'DSO: dni należności (trailing 3M)',
    fmt: NUM_FMT.days,
    monthFormula: (m) => {
      const startM = Math.max(1, m - 2);
      const revRange = qRef(
        SHEET_NAMES.PL,
        `${colLetter(5 + startM)}${reg.pl.PL_REV_TOTAL}:${colLetter(5 + m)}${reg.pl.PL_REV_TOTAL}`,
      );
      return `IF(AVERAGE(${revRange})<=0,0,${bsCell('BS_AR_TRADE', m)}/(AVERAGE(${revRange})/CFG_DAYS_IN_MONTH))`;
    },
    yearFormula: (r) => `Q${r}`,
  });
  addRtRow({
    code: 'RT_DIO',
    rowType: 'DAYS',
    aggMode: 'LAST',
    label: 'DIO: dni zapasów (wg kosztu surowca, trailing 3M)',
    fmt: NUM_FMT.days,
    monthFormula: (m) => {
      const startM = Math.max(1, m - 2);
      const cogsRange = qRef(
        SHEET_NAMES.PL,
        `${colLetter(5 + startM)}${reg.pl.PL_COGS_RAW}:${colLetter(5 + m)}${reg.pl.PL_COGS_RAW}`,
      );
      return `IF(AVERAGE(${cogsRange})<=0,0,${bsCell('BS_INVENTORY', m)}/(AVERAGE(${cogsRange})/CFG_DAYS_IN_MONTH))`;
    },
    yearFormula: (r) => `Q${r}`,
  });
  const rNwc = addRtRow({
    code: 'RT_NWC',
    rowType: 'DETAIL',
    aggMode: 'LAST',
    label: 'Kapitał obrotowy netto (PLN)',
    fmt: NUM_FMT.pln,
    monthFormula: (m) =>
      `${bsCell('BS_INVENTORY', m)}+${bsCell('BS_AR_TRADE', m)}+${bsCell('BS_AR_OTHER', m)}-${bsCell('BS_AP_TRADE', m)}`,
    yearFormula: (r) => `Q${r}`,
  });

  wb.definedNames.add(rangeRef(SHEET_NAMES.RATIOS, 1, hdrRow, 18, rNwc), 'STMT_RATIOS');

  // Tabela 2: TBL_AUDIT_CHECKS
  const chkSecRow = rNwc + 2;
  const chkHdrRow = chkSecRow + 1;
  fillSectionRow(ws, chkSecRow, 'AUDYTOR SPÓJNOŚCI MODELU (TBL_AUDIT_CHECKS)', 5, 9);
  ['CheckCode', 'CheckName', 'Severity', 'ActualValue', 'Tolerance', 'Status'].forEach((h, idx) =>
    setVal(
      ws,
      chkHdrRow,
      4 + idx,
      h,
      idx === 0 ? 'tech' : 'tableHeader',
      undefined,
      idx === 3 || idx === 4 ? 'right' : idx === 5 || idx === 2 ? 'center' : 'left',
    ),
  );

  const checks: Array<[string, string, 'CRITICAL' | 'WARNING', string, number, string]> = [
    ['CHK_BS_BALANCE', 'Równowaga bilansu (Aktywa = Pasywa w BO i M1–M12)', 'CRITICAL', 'MAX(ABS(MAX(ROW_BS_CHECK)),ABS(MIN(ROW_BS_CHECK)))', 0.01, NUM_FMT.pln2],
    ['CHK_CF_VS_BS', 'Uzgodnienie gotówki CF vs Bilans', 'CRITICAL', 'MAX(ABS(MAX(ROW_CF_CHECK)),ABS(MIN(ROW_CF_CHECK)))', 0.01, NUM_FMT.pln2],
    ['CHK_ALLOC_VS_PL', 'Uzgodnienie kosztów działów vs RZiS (przed CIT)', 'CRITICAL', 'MAX(ABS(MAX(ROW_ALLOC_DIFF)),ABS(MIN(ROW_ALLOC_DIFF)))', 0.01, NUM_FMT.pln2],
    ['CHK_ALLOC_MATRIX_100', 'Każda linia kosztowa alokowana w 100%', 'CRITICAL', 'MAX(ABS(MAX(COL_ALLOC_ROW_SUMS)-1),ABS(MIN(COL_ALLOC_ROW_SUMS)-1))', 0.0001, NUM_FMT.pct2],
    ['CHK_RENT_SHARE_100', 'Suma udziałów najmu równa 100%', 'CRITICAL', 'ABS(SUM(COL_DEPT_RENT_SHARE)-1)', 0.0001, NUM_FMT.pct2],
    ['CHK_HEADCOUNT_SYNC', 'Spójność etatu łącznego (CFG_HEADCOUNT_TOTAL = SUM działów)', 'CRITICAL', 'ABS(CFG_HEADCOUNT_TOTAL-SUM(COL_DEPT_HEADCOUNT))', 0.0001, NUM_FMT.ratio],
    ['CHK_OV_LIMIT_BREACH', 'Respektowanie limitu overdraftu', 'CRITICAL', 'MAX(0,MAX(ROW_OV_END)-CFG_OV_LIMIT)', 0.01, NUM_FMT.pln2],
    ['CHK_SH_LOAN_TRIGGERED', 'Uruchomienie awaryjnej pożyczki wspólników (ostrzeżenie)', 'WARNING', 'MAX(ROW_SL_END)', 0.01, NUM_FMT.pln2],
  ];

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
  const chkEnd = chkStart + checks.length - 1;
  wb.definedNames.add(rangeRef(SHEET_NAMES.RATIOS, 4, chkHdrRow, 9, chkEnd), 'TBL_AUDIT_CHECKS');

  ws.columns = [
    { width: 20 },
    { width: 11 },
    { width: 11 },
    { width: 24 },
    { width: 46 },
    { width: 14 },
    { width: 14 },
    { width: 14 },
    { width: 14 },
    ...Array.from({ length: 8 }, () => ({ width: 14 })),
    { width: 16 },
  ];

  polishWorksheetAppearance(ws, { tabColor: 'FF7C3AED', hiddenCols: [1, 2, 3, 4] });

  return ws;
}

function wireCrossSheetLinks(
  wb: ExcelJS.Workbook,
  reg: RowRegistry,
  headcountRow: number,
  allocMeta: ReturnType<typeof build02AllocationStructure>,
  spec: BetaModelSpec,
  allocLines: BuiltAllocLineDef[],
): void {
  const wsAsm = wb.getWorksheet(SHEET_NAMES.ASSUMPTIONS)!;
  const wsAlloc = wb.getWorksheet(SHEET_NAMES.ALLOCATION)!;
  const wsOp = wb.getWorksheet(SHEET_NAMES.OPERATIONS)!;

  setFormula(wsAsm, headcountRow, 3, 'SUM(COL_DEPT_HEADCOUNT)', 'link', NUM_FMT.int, 'right');

  for (let m = 1; m <= 12; m++) {
    const cfCol = colLetter(5 + m);
    setFormula(wsOp, reg.op.OP_CFO_LINK, 3 + m, qRef(SHEET_NAMES.CF, `${cfCol}${reg.cf.CF_CFO}`), 'link', NUM_FMT.pln2, 'right');
    setFormula(wsOp, reg.op.OP_CFI_LINK, 3 + m, qRef(SHEET_NAMES.CF, `${cfCol}${reg.cf.CF_CFI}`), 'link', NUM_FMT.pln2, 'right');
  }

  const depts = spec.departments;

  for (const line of allocLines) {
    const clRow = reg.costLineRow[line.code];
    const plRow = reg.pl[line.plCode];
    for (let m = 1; m <= 12; m++) {
      const plCol = colLetter(5 + m);
      setFormula(wsAlloc, clRow, 4 + m, qRef(SHEET_NAMES.PL, `${plCol}${plRow}`), 'link', NUM_FMT.pln2, 'right');
    }
    setFormula(wsAlloc, clRow, 17, `SUM(E${clRow}:P${clRow})`, 'subtotal', NUM_FMT.pln2, 'right');

    const allocRow = reg.allocLine[line.code];
    depts.forEach((_d, di) => {
      const weightCol = colLetter(6 + di);
      const helperCol = allocMeta.helperStartCol + di;
      setFormula(wsAlloc, allocRow, helperCol, `${weightCol}${allocRow}*$Q$${clRow}`, 'formula', NUM_FMT.pln2, 'right');
    });
  }

  const clStart = reg.ranges.costLinesStart;
  const clEnd = reg.ranges.costLinesEnd;
  const clTotRow = reg.ranges.costLinesTotalRow;
  for (let m = 1; m <= 13; m++) {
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

  depts.forEach((d, di) => {
    const r = reg.deptCostRow[d.code];
    const wCol = colLetter(6 + di);
    for (let m = 1; m <= 12; m++) {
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
    setFormula(wsAlloc, r, 15, `SUM(C${r}:N${r})`, 'subtotal', NUM_FMT.pln2, 'right');
    setFormula(wsAlloc, r, 16, `IF($O$${dcAllocSumRow}=0,0,O${r}/$O$${dcAllocSumRow})`, 'pct', NUM_FMT.pct1, 'right');
  });

  for (let m = 1; m <= 13; m++) {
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
    if (m === 13) {
      setFormula(wsAlloc, dcAllocSumRow, 16, `SUM(P${dcStart}:P${dcEnd})`, 'total', NUM_FMT.pct1, 'right');
    }
  }
}

export function buildBetaWorkbook(spec: BetaModelSpec): {
  wb: ExcelJS.Workbook;
  formulaCount: number;
} {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'FinPulse Template Builder';
  wb.created = new Date('2026-11-20T00:00:00Z');
  wb.properties.date1904 = false;
  wb.calcProperties = { fullCalcOnLoad: true };

  const reg: RowRegistry = {
    op: {},
    pl: {},
    bs: {},
    cf: {},
    rt: {},
    allocDept: {},
    allocLine: {},
    costLineRow: {},
    deptCostRow: {},
    custSeriesRow: {},
    ranges: {
      rawPricesQ: { start: 0, end: 0 },
      productsStart: 0,
      productsEnd: 0,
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

  const allocLines = buildAllocLinesList(spec);
  const { headcountRow } = build01Assumptions(wb, reg, spec);
  const allocMeta = build02AllocationStructure(wb, reg, spec, allocLines);
  build03Operations(wb, reg, spec);
  build04PL(wb, reg, spec);
  build05BS(wb, reg, spec);
  build06CF(wb, reg, spec);
  build07RatiosAndChecks(wb, reg, spec);
  wireCrossSheetLinks(wb, reg, headcountRow, allocMeta, spec, allocLines);
  build00UI(wb, spec);

  const { formulaCount } = evaluateAndCacheWorkbookFormulas(wb);
  return { wb, formulaCount };
}
