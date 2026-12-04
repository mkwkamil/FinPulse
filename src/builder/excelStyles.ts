import ExcelJS from 'exceljs';
import { DetailedCellError, HyperFormula } from 'hyperformula';

export type CellRole =
  | 'title'
  | 'subtitle'
  | 'infoBanner'
  | 'section'
  | 'tableHeader'
  | 'input'
  | 'formula'
  | 'link'
  | 'subtotal'
  | 'total'
  | 'pct'
  | 'check'
  | 'tech'
  | 'text';

export const NUM_FMT = {
  plainInt: '#,##0',
  int: '#,##0;-#,##0;"-"',
  pln: '#,##0;-#,##0;"-"',
  pln2: '#,##0.00;-#,##0.00;"-"',
  pct1: '0.0%;-0.0%;"-"',
  pct1Zero: '0.0%',
  pct2: '0.00%;-0.00%;"-"',
  ratio: '0.00;-0.00;"-"',
  days: '#,##0.0;-#,##0.0;"-"',
} as const;

export const FILLS = {
  headerDark: {
    type: 'pattern' as const,
    pattern: 'solid' as const,
    fgColor: { argb: 'FF0F172A' },
  },
  sectionBar: {
    type: 'pattern' as const,
    pattern: 'solid' as const,
    fgColor: { argb: 'FF1E293B' },
  },
  infoBg: {
    type: 'pattern' as const,
    pattern: 'solid' as const,
    fgColor: { argb: 'FFEFF6FF' },
  },
  subtotal: {
    type: 'pattern' as const,
    pattern: 'solid' as const,
    fgColor: { argb: 'FFF1F5F9' },
  },
  total: {
    type: 'pattern' as const,
    pattern: 'solid' as const,
    fgColor: { argb: 'FFE2E8F0' },
  },
  inputSoft: {
    type: 'pattern' as const,
    pattern: 'solid' as const,
    fgColor: { argb: 'FFFEF9C3' },
  },
  techBg: {
    type: 'pattern' as const,
    pattern: 'solid' as const,
    fgColor: { argb: 'FFF8FAFC' },
  },
  zeroCol: {
    type: 'pattern' as const,
    pattern: 'solid' as const,
    fgColor: { argb: 'FFEFF6FF' },
  },
};

export const FONTS = {
  title: { name: 'Calibri', size: 14, bold: true, color: { argb: 'FF0F172A' } },
  subtitle: { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF475569' } },
  infoBanner: { name: 'Calibri', size: 10, bold: false, color: { argb: 'FF1E3A8A' } },
  section: { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } },
  tableHeader: { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } },
  input: { name: 'Calibri', size: 10, bold: false, color: { argb: 'FF1D4ED8' } },
  formula: { name: 'Calibri', size: 10, bold: false, color: { argb: 'FF0F172A' } },
  link: { name: 'Calibri', size: 10, bold: false, color: { argb: 'FF15803D' } },
  subtotal: { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } },
  total: { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } },
  pct: { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF475569' } },
  check: { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0369A1' } },
  tech: { name: 'Consolas', size: 9, color: { argb: 'FF64748B' } },
};

export const BORDERS = {
  thin: {
    top: { style: 'thin' as const, color: { argb: 'FFE2E8F0' } },
    bottom: { style: 'thin' as const, color: { argb: 'FFE2E8F0' } },
  },
  subtotal: {
    top: { style: 'thin' as const, color: { argb: 'FF94A3B8' } },
    bottom: { style: 'thin' as const, color: { argb: 'FF94A3B8' } },
  },
  total: {
    top: { style: 'thin' as const, color: { argb: 'FF334155' } },
    bottom: { style: 'double' as const, color: { argb: 'FF334155' } },
  },
};

export function colLetter(col1: number): string {
  let n = col1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

export function cellRef(
  col1: number,
  row1: number,
  absCol = false,
  absRow = false,
): string {
  return `${absCol ? '$' : ''}${colLetter(col1)}${absRow ? '$' : ''}${row1}`;
}

export function rangeRef(
  sheetName: string,
  c1: number,
  r1: number,
  c2?: number,
  r2?: number,
): string {
  const start = cellRef(c1, r1, true, true);
  if (c2 === undefined || r2 === undefined || (c1 === c2 && r1 === r2)) {
    return `'${sheetName}'!${start}`;
  }
  const end = cellRef(c2, r2, true, true);
  return `'${sheetName}'!${start}:${end}`;
}

export function qRef(sheetName: string, ref: string): string {
  return `'${sheetName}'!${ref}`;
}

export function setRowHeightByRole(
  ws: ExcelJS.Worksheet,
  rowNum: number,
  role: CellRole,
): void {
  const row = ws.getRow(rowNum);
  const desired: Record<CellRole, number> = {
    title: 26,
    subtitle: 20,
    infoBanner: 30,
    section: 23,
    tableHeader: 28,
    total: 22,
    subtotal: 20,
    input: 19,
    formula: 19,
    link: 19,
    pct: 19,
    check: 19,
    text: 19,
    tech: 17,
  };
  const nextH = desired[role] ?? 19;
  if (!row.height || nextH > row.height) {
    row.height = nextH;
  }
}

export function styleCell(
  cell: ExcelJS.Cell,
  role: CellRole,
  numFmt?: string,
  align?: 'left' | 'right' | 'center',
): void {
  switch (role) {
    case 'title':
      cell.font = FONTS.title;
      break;
    case 'subtitle':
      cell.font = FONTS.subtitle;
      break;
    case 'infoBanner':
      cell.font = FONTS.infoBanner;
      cell.fill = FILLS.infoBg;
      cell.border = BORDERS.subtotal;
      break;
    case 'section':
      cell.font = FONTS.section;
      cell.fill = FILLS.sectionBar;
      break;
    case 'tableHeader':
      cell.font = FONTS.tableHeader;
      cell.fill = FILLS.headerDark;
      break;
    case 'input':
      cell.font = FONTS.input;
      cell.border = BORDERS.thin;
      break;
    case 'formula':
      cell.font = FONTS.formula;
      cell.border = BORDERS.thin;
      break;
    case 'link':
      cell.font = FONTS.link;
      cell.border = BORDERS.thin;
      break;
    case 'subtotal':
      cell.font = FONTS.subtotal;
      cell.fill = FILLS.subtotal;
      cell.border = BORDERS.subtotal;
      break;
    case 'total':
      cell.font = FONTS.total;
      cell.fill = FILLS.total;
      cell.border = BORDERS.total;
      break;
    case 'pct':
      cell.font = FONTS.pct;
      cell.border = BORDERS.thin;
      break;
    case 'check':
      cell.font = FONTS.check;
      cell.border = BORDERS.thin;
      break;
    case 'tech':
      cell.font = FONTS.tech;
      cell.fill = FILLS.techBg;
      cell.border = BORDERS.thin;
      break;
    case 'text':
      cell.font = FONTS.formula;
      cell.border = BORDERS.thin;
      break;
  }
  if (numFmt) {
    cell.numFmt = numFmt;
  }
  const wrapText = role === 'tableHeader' || role === 'infoBanner';
  if (
    align ||
    role === 'tableHeader' ||
    role === 'section' ||
    role === 'subtitle' ||
    role === 'infoBanner'
  ) {
    cell.alignment = {
      horizontal: align ?? 'left',
      vertical: 'middle',
      ...(wrapText ? { wrapText: true } : {}),
    };
  }
  setRowHeightByRole(cell.worksheet, Number(cell.row), role);
}

export function polishWorksheetAppearance(
  ws: ExcelJS.Worksheet,
  opts: { tabColor: string; hiddenCols?: number[] },
): void {
  ws.properties.tabColor = { argb: opts.tabColor };
  if (opts.hiddenCols) {
    for (const c of opts.hiddenCols) {
      ws.getColumn(c).hidden = true;
    }
  }
}

export function setFormula(
  ws: ExcelJS.Worksheet,
  row: number,
  col: number,
  formula: string,
  role: CellRole = 'formula',
  numFmt?: string,
  align: 'left' | 'right' | 'center' = 'right',
): ExcelJS.Cell {
  const cell = ws.getCell(row, col);
  cell.value = { formula };
  styleCell(cell, role, numFmt, align);
  return cell;
}

export function setVal(
  ws: ExcelJS.Worksheet,
  row: number,
  col: number,
  value: string | number | boolean | null,
  role: CellRole = 'input',
  numFmt?: string,
  align?: 'left' | 'right' | 'center',
): ExcelJS.Cell {
  const cell = ws.getCell(row, col);
  cell.value = value;
  const effectiveAlign = align ?? (typeof value === 'number' ? 'right' : 'left');
  styleCell(cell, role, numFmt, effectiveAlign);
  return cell;
}

export function fillSectionRow(
  ws: ExcelJS.Worksheet,
  row: number,
  title: string,
  fromCol: number,
  toCol: number,
): void {
  setVal(ws, row, fromCol, title, 'section', undefined, 'left');
  for (let c = fromCol + 1; c <= toCol; c++) {
    styleCell(ws.getCell(row, c), 'section');
  }
}

export function evaluateAndCacheWorkbookFormulas(wb: ExcelJS.Workbook): {
  formulaCount: number;
} {
  const sheetsData: Record<string, (string | number | boolean | null)[][]> = {};

  wb.eachSheet((ws) => {
    const maxRow = ws.rowCount;
    const maxCol = ws.columnCount;
    const matrix: (string | number | boolean | null)[][] = [];
    for (let r = 1; r <= maxRow; r++) {
      const rowArr: (string | number | boolean | null)[] = [];
      for (let c = 1; c <= maxCol; c++) {
        const cell = ws.getCell(r, c);
        const v = cell.value;
        if (v === null || v === undefined) {
          rowArr.push(null);
        } else if (typeof v === 'object' && 'formula' in v && v.formula) {
          rowArr.push(`=${v.formula}`);
        } else if (
          typeof v === 'string' ||
          typeof v === 'number' ||
          typeof v === 'boolean'
        ) {
          rowArr.push(v);
        } else {
          rowArr.push(String(v));
        }
      }
      matrix.push(rowArr);
    }
    sheetsData[ws.name] = matrix;
  });

  const hf = HyperFormula.buildFromSheets(sheetsData, {
    licenseKey: 'gpl-v3',
    leapYear1900: true,
    nullDate: { year: 1899, month: 12, day: 30 },
  });

  try {
    const definedModel = wb.definedNames.model as Array<{
      name: string;
      ranges: string[];
    }>;
    for (const def of definedModel) {
      if (def.name.startsWith('_xlnm.')) continue;
      if (!def.ranges || def.ranges.length === 0) continue;
      hf.addNamedExpression(def.name, `=${def.ranges[0]}`);
    }

    const sheetIdMap = new Map<string, number>();
    for (const name of hf.getSheetNames()) {
      const id = hf.getSheetId(name);
      if (id !== undefined) sheetIdMap.set(name, id);
    }

    let formulaCount = 0;
    const errors: string[] = [];

    wb.eachSheet((ws) => {
      const sheetId = sheetIdMap.get(ws.name);
      if (sheetId === undefined) return;
      ws.eachRow({ includeEmpty: false }, (row, rIdx) => {
        row.eachCell({ includeEmpty: false }, (cell, cIdx) => {
          const v = cell.value;
          if (v && typeof v === 'object' && 'formula' in v && v.formula) {
            formulaCount++;
            const val = hf.getCellValue({
              sheet: sheetId,
              row: rIdx - 1,
              col: cIdx - 1,
            });
            if (val instanceof DetailedCellError) {
              errors.push(
                `${ws.name}!${cell.address} [=${v.formula}] -> ${val.value} (${val.message})`,
              );
              return;
            }
            if (
              typeof val === 'number' ||
              typeof val === 'string' ||
              typeof val === 'boolean'
            ) {
              cell.value = { formula: v.formula, result: val };
            } else {
              errors.push(
                `${ws.name}!${cell.address} [=${v.formula}] -> unexpected result: ${String(val)}`,
              );
            }
          }
        });
      });
    });

    if (errors.length > 0) {
      throw new Error(
        `HyperFormula evaluation errors (${errors.length}):\n${errors.slice(0, 20).join('\n')}`,
      );
    }

    return { formulaCount };
  } finally {
    hf.destroy();
  }
}

export async function workbookToUint8Array(
  wb: ExcelJS.Workbook,
): Promise<Uint8Array> {
  const buf = await wb.xlsx.writeBuffer();
  return new Uint8Array(buf);
}

const SHORT_MONTHS_PL = [
  'sty',
  'lut',
  'mar',
  'kwi',
  'maj',
  'cze',
  'lip',
  'sie',
  'wrz',
  'paź',
  'lis',
  'gru',
] as const;

export function formatPeriodDisplayLabel(isoOrRaw: string): string {
  const m = /^(\d{4})-(\d{2})$/.exec(isoOrRaw.trim());
  if (!m) return isoOrRaw;
  const year = m[1];
  const monthIdx = Number(m[2]) - 1;
  const short = SHORT_MONTHS_PL[monthIdx];
  return short ? `${short} ${year}` : isoOrRaw;
}
