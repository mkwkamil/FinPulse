import ExcelJS from 'exceljs';
import { colLetter } from '@/builder/excelStyles';
import type {
  AiWorkbookProfile,
  MagnitudeBucket,
  ProfiledRowSummary,
  ProfiledSheetSummary,
  SignPattern,
} from '@/types/ai';

export interface LocalSheetRowData {
  rowNumber: number;
  label: string;
  secondaryLabel?: string;
  accountCode?: string;
  valuesByCol: Record<number, number>;
  signPattern: SignPattern;
  magnitudeBucket: MagnitudeBucket;
  nonZeroCount: number;
  isLikelySumOfAbove: boolean;
}

export interface LocalSheetData {
  sheetName: string;
  rowCount: number;
  periodColumns: Array<{
    colIndex: number;
    colLetter: string;
    headerText: string;
    normalizedIso?: string;
  }>;
  detectedUnitHint: 'PLN' | 'K_PLN' | 'UNKNOWN';
  rows: LocalSheetRowData[];
}

export interface LocalWorkbookAnalysis {
  fileName: string;
  sheets: LocalSheetData[];
  profile: AiWorkbookProfile;
}

const MONTH_ALIASES: Array<[RegExp, number]> = [
  [/\b(sty|stycze[nń]|jan|january)\b/i, 1],
  [/\b(lut|luty|feb|february)\b/i, 2],
  [/\b(mar|marzec|march)\b/i, 3],
  [/\b(kwi|kwiecie[nń]|apr|april)\b/i, 4],
  [/\b(maj|may)\b/i, 5],
  [/\b(cze|czerwiec|jun|june)\b/i, 6],
  [/\b(lip|lipiec|jul|july)\b/i, 7],
  [/\b(sie|sierpie[nń]|aug|august)\b/i, 8],
  [/\b(wrz|wrzesie[nń]|sep|sept|september)\b/i, 9],
  [/\b(pa[zź]|pa[zź]dziernik|oct|october)\b/i, 10],
  [/\b(lis|listopad|nov|november)\b/i, 11],
  [/\b(gru|grudzie[nń]|dec|december)\b/i, 12],
];

export function parseFlexibleNumber(raw: unknown): number | null {
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? raw : null;
  }
  if (typeof raw !== 'string') return null;
  let s = raw.trim();
  if (!s || s === '-' || s === '—' || s === '–') return null;

  let neg = false;
  if (s.startsWith('(') && s.endsWith(')')) {
    neg = true;
    s = s.slice(1, -1).trim();
  }
  // Usuń waluty i spacje nierozdzielające
  s = s.replace(/[\s\u00A0\u202F]/g, '').replace(/(PLN|EUR|USD|zł|tys\.?)$/i, '');
  if (!s) return null;

  // Obsługa zarówno 12.345,67 jak 12,345.67 oraz 12345,67
  const hasComma = s.includes(',');
  const hasDot = s.includes('.');
  if (hasComma && hasDot) {
    if (s.lastIndexOf(',') > s.lastIndexOf('.')) {
      s = s.replace(/\./g, '').replace(',', '.');
    } else {
      s = s.replace(/,/g, '');
    }
  } else if (hasComma) {
    const parts = s.split(',');
    if (parts.length === 2 && parts[1].length <= 4) {
      s = `${parts[0]}.${parts[1]}`;
    } else {
      s = s.replace(/,/g, '');
    }
  }

  const num = Number(s);
  if (!Number.isFinite(num)) return null;
  return neg ? -num : num;
}

function parseCsvLine(line: string, sep: string): string[] {
  const out: string[] = [];
  let cur = '';
  let inQuotes = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"') {
      if (inQuotes && line[i + 1] === '"') {
        cur += '"';
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (ch === sep && !inQuotes) {
      out.push(cur);
      cur = '';
    } else {
      cur += ch;
    }
  }
  out.push(cur);
  return out;
}

export async function loadRawWorkbookOrCsv(
  buffer: ArrayBuffer | Uint8Array,
  fileName: string,
): Promise<ExcelJS.Workbook> {
  const wb = new ExcelJS.Workbook();
  const u8 = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);

  if (/\.csv$/i.test(fileName.trim())) {
    let text = new TextDecoder('utf-8', { fatal: false }).decode(u8);
    if (text.charCodeAt(0) === 0xfeff) {
      text = text.slice(1);
    }
    const lines = text.split(/\r?\n/).filter((l) => l.trim().length > 0);
    const sample = lines.slice(0, 5).join('\n');
    const semiCount = (sample.match(/;/g) ?? []).length;
    const tabCount = (sample.match(/\t/g) ?? []).length;
    const commaCount = (sample.match(/,/g) ?? []).length;
    const sep = tabCount > semiCount && tabCount > commaCount ? '\t' : semiCount >= commaCount ? ';' : ',';

    const ws = wb.addWorksheet('Dane_CSV');
    lines.forEach((line, rIdx) => {
      const cols = parseCsvLine(line, sep);
      cols.forEach((val, cIdx) => {
        const trimmed = val.trim();
        const num = parseFlexibleNumber(trimmed);
        ws.getCell(rIdx + 1, cIdx + 1).value = num !== null ? num : trimmed;
      });
    });
    return wb;
  }

  await wb.xlsx.load(u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength) as ArrayBuffer);
  return wb;
}

function readCellTextOrNum(cell: ExcelJS.Cell): string | number | Date | null {
  if (cell.type === ExcelJS.ValueType.Formula) {
    const res = cell.result;
    if (typeof res === 'number' || typeof res === 'string') return res;
    if (res instanceof Date) return res;
    return null;
  }
  const v = cell.value;
  if (v === null || v === undefined) return null;
  if (v instanceof Date) return v;
  if (typeof v === 'number' || typeof v === 'string') return v;
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'object' && 'richText' in v && Array.isArray(v.richText)) {
    return v.richText.map((r) => r.text).join('');
  }
  if (typeof v === 'object' && 'text' in v && typeof v.text === 'string') {
    return v.text;
  }
  return String(v);
}

function tryNormalizePeriodHeader(raw: string | number | Date | null): {
  headerText: string;
  normalizedIso?: string;
} | null {
  if (raw === null) return null;
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    const iso = raw.toISOString().slice(0, 7);
    return { headerText: iso, normalizedIso: iso };
  }
  if (typeof raw === 'number' && raw > 35000 && raw < 75000) {
    const d = new Date(Date.UTC(1899, 11, 30) + Math.round(raw) * 86_400_000);
    const iso = d.toISOString().slice(0, 7);
    return { headerText: iso, normalizedIso: iso };
  }
  const s = String(raw).trim();
  if (!s) return null;

  const isoM = /^(\d{4})[-/.](\d{1,2})(?:[-/.]\d{1,2})?$/.exec(s);
  if (isoM) {
    return {
      headerText: s,
      normalizedIso: `${isoM[1]}-${isoM[2].padStart(2, '0')}`,
    };
  }
  const plM = /^(\d{1,2})[./-](\d{4})$/.exec(s);
  if (plM) {
    return {
      headerText: s,
      normalizedIso: `${plM[2]}-${plM[1].padStart(2, '0')}`,
    };
  }

  for (const [re, monthNum] of MONTH_ALIASES) {
    if (re.test(s)) {
      const yMatch = /\b(20\d{2})\b/.exec(s);
      const year = yMatch ? yMatch[1] : '2027';
      return {
        headerText: s,
        normalizedIso: `${year}-${String(monthNum).padStart(2, '0')}`,
      };
    }
  }

  const mCode = /^M(0?[1-9]|1[0-2])$/i.exec(s);
  if (mCode) {
    return {
      headerText: s,
      normalizedIso: `2027-${mCode[1].padStart(2, '0')}`,
    };
  }

  return null;
}

function classifyMagnitude(values: number[]): {
  signPattern: SignPattern;
  magnitudeBucket: MagnitudeBucket;
  nonZeroCount: number;
} {
  const nonZero = values.filter((v) => Math.abs(v) > 1e-6);
  if (nonZero.length === 0) {
    return { signPattern: 'ZERO', magnitudeBucket: 'ZERO', nonZeroCount: 0 };
  }
  const hasPos = nonZero.some((v) => v > 0);
  const hasNeg = nonZero.some((v) => v < 0);
  const signPattern: SignPattern =
    hasPos && hasNeg ? 'MIXED' : hasNeg ? 'NEGATIVE' : 'POSITIVE';
  const maxAbs = nonZero.reduce((mx, v) => Math.max(mx, Math.abs(v)), 0);
  const magnitudeBucket: MagnitudeBucket =
    maxAbs < 1_000
      ? 'LT_1K'
      : maxAbs < 10_000
        ? '1K_10K'
        : maxAbs < 100_000
          ? '10K_100K'
          : maxAbs < 1_000_000
            ? '100K_1M'
            : 'GT_1M';
  return { signPattern, magnitudeBucket, nonZeroCount: nonZero.length };
}

function detectSumOfAbove(
  prevRows: LocalSheetRowData[],
  currentVec: number[],
  colIndices: number[],
): boolean {
  if (prevRows.length < 2 || colIndices.length === 0) return false;
  const nonZeroCols = colIndices.filter((_, i) => Math.abs(currentVec[i]) > 1e-4);
  if (nonZeroCols.length === 0) return false;

  // Sprawdź czy bieżący wiersz = suma N ostatnich wierszy (dla k=2..min(20, prevRows.length)), pomijając już wykryte sumy
  const candidates = prevRows.slice(-20);
  for (let start = candidates.length - 2; start >= 0; start--) {
    const slice = candidates.slice(start).filter((r) => !r.isLikelySumOfAbove);
    if (slice.length < 2) continue;

    let matchCount = 0;
    for (let ci = 0; ci < colIndices.length; ci++) {
      const cIdx = colIndices[ci];
      const cur = currentVec[ci];
      const sum = slice.reduce((acc, r) => acc + (r.valuesByCol[cIdx] ?? 0), 0);
      const tol = Math.max(0.5, Math.abs(cur) * 0.005);
      if (Math.abs(cur - sum) <= tol) {
        matchCount++;
      }
    }
    if (matchCount >= Math.max(1, Math.floor(colIndices.length * 0.8))) {
      return true;
    }
  }
  return false;
}

export function profileWorkbookLocally(
  wb: ExcelJS.Workbook,
  fileName: string,
  opts: { maxSheets?: number; maxRowsPerSheet?: number } = {},
): LocalWorkbookAnalysis {
  const maxSheets = opts.maxSheets ?? 10;
  const maxRowsPerSheet = opts.maxRowsPerSheet ?? 280;

  const localSheets: LocalSheetData[] = [];
  const profileSheets: ProfiledSheetSummary[] = [];

  for (const ws of wb.worksheets.slice(0, maxSheets)) {
    const rowCount = Math.min(ws.rowCount, maxRowsPerSheet);
    const colCount = Math.min(ws.columnCount, 40);
    if (rowCount === 0 || colCount === 0) continue;

    // 1. Wykryj wiersz nagłówków okresów i podpowiedź jednostki
    let detectedUnitHint: 'PLN' | 'K_PLN' | 'UNKNOWN' = 'UNKNOWN';
    let bestPeriodCols: Array<{
      colIndex: number;
      colLetter: string;
      headerText: string;
      normalizedIso?: string;
    }> = [];

    for (let r = 1; r <= Math.min(10, rowCount); r++) {
      const found: typeof bestPeriodCols = [];
      for (let c = 1; c <= colCount; c++) {
        const raw = readCellTextOrNum(ws.getCell(r, c));
        if (typeof raw === 'string') {
          if (/tys\.|k\s*pln|in\s+thousands/i.test(raw)) {
            detectedUnitHint = 'K_PLN';
          } else if (/\bpln\b|w\s*zł/i.test(raw) && detectedUnitHint === 'UNKNOWN') {
            detectedUnitHint = 'PLN';
          }
        }
        const norm = tryNormalizePeriodHeader(raw);
        if (norm) {
          found.push({
            colIndex: c,
            colLetter: colLetter(c),
            headerText: norm.headerText,
            normalizedIso: norm.normalizedIso,
          });
        }
      }
      if (found.length > bestPeriodCols.length) {
        bestPeriodCols = found;
      }
    }

    // Fallback: jeśli brak rozpoznanych nazw miesięcy, weź kolumny z największą liczbą wartości numerycznych
    if (bestPeriodCols.length === 0) {
      const numericCols: typeof bestPeriodCols = [];
      for (let c = 2; c <= colCount; c++) {
        let numHits = 0;
        let header = '';
        for (let r = 1; r <= Math.min(30, rowCount); r++) {
          const val = readCellTextOrNum(ws.getCell(r, c));
          if (r <= 4 && typeof val === 'string' && !header && val.trim()) {
            header = val.trim();
          }
          if (parseFlexibleNumber(val) !== null) numHits++;
        }
        if (numHits >= 2 && !/^(razem|suma|total|rok|udzia[łl]|%)$/i.test(header)) {
          numericCols.push({
            colIndex: c,
            colLetter: colLetter(c),
            headerText: header || colLetter(c),
          });
        }
      }
      bestPeriodCols = numericCols.slice(0, 18);
    }

    const periodColSet = new Set(bestPeriodCols.map((p) => p.colIndex));
    const periodColIndices = bestPeriodCols.map((p) => p.colIndex);

    // 2. Zbierz wiersze z etykietami i wartościami
    const localRows: LocalSheetRowData[] = [];
    const profileRows: ProfiledRowSummary[] = [];

    for (let r = 1; r <= rowCount; r++) {
      const texts: Array<{ col: number; text: string }> = [];
      for (let c = 1; c <= Math.min(6, colCount); c++) {
        if (periodColSet.has(c)) continue;
        const val = readCellTextOrNum(ws.getCell(r, c));
        if (typeof val === 'string' && val.trim()) {
          texts.push({ col: c, text: val.trim() });
        }
      }

      if (texts.length === 0) continue;

      let accountCode: string | undefined;
      let label = '';
      let secondaryLabel: string | undefined;

      for (const t of texts) {
        if (!accountCode && /^(\d{3}(?:-\d+)?|[A-Z]{2,6}_[A-Z0-9_]+)$/.test(t.text)) {
          accountCode = t.text;
        } else if (!label) {
          label = t.text;
        } else if (!secondaryLabel && t.text !== label) {
          secondaryLabel = t.text;
        }
      }
      if (!label && accountCode) {
        label = accountCode;
      }
      if (!label) continue;

      const valuesByCol: Record<number, number> = {};
      const vec: number[] = [];
      for (const cIdx of periodColIndices) {
        const raw = readCellTextOrNum(ws.getCell(r, cIdx));
        const num = parseFlexibleNumber(raw) ?? 0;
        valuesByCol[cIdx] = num;
        vec.push(num);
      }

      const stats = classifyMagnitude(vec);
      if (stats.nonZeroCount === 0 && !accountCode && texts.length === 1) {
        // Pomiń czyste wiersze tytułów bez danych liczbowych poza sekcjami
        continue;
      }

      const isLikelySumOfAbove =
        stats.nonZeroCount > 0 &&
        detectSumOfAbove(localRows, vec, periodColIndices);

      const localRow: LocalSheetRowData = {
        rowNumber: r,
        label,
        secondaryLabel,
        accountCode,
        valuesByCol,
        signPattern: stats.signPattern,
        magnitudeBucket: stats.magnitudeBucket,
        nonZeroCount: stats.nonZeroCount,
        isLikelySumOfAbove,
      };
      localRows.push(localRow);

      // Profil do AI zawiera WYŁĄCZNIE metadane (zero surowych liczb!)
      profileRows.push({
        rowNumber: r,
        label,
        secondaryLabel,
        accountCode,
        signPattern: stats.signPattern,
        magnitudeBucket: stats.magnitudeBucket,
        nonZeroCount: stats.nonZeroCount,
        isLikelySumOfAbove,
      });
    }

    localSheets.push({
      sheetName: ws.name,
      rowCount: ws.rowCount,
      periodColumns: bestPeriodCols,
      detectedUnitHint,
      rows: localRows,
    });

    profileSheets.push({
      sheetName: ws.name,
      rowCount: ws.rowCount,
      periodColumns: bestPeriodCols,
      detectedUnitHint,
      rows: profileRows,
    });
  }

  return {
    fileName,
    sheets: localSheets,
    profile: {
      fileName,
      sheetCount: wb.worksheets.length,
      sheets: profileSheets,
    },
  };
}
