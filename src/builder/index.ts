import type ExcelJS from 'exceljs';
import { buildBetaWorkbook } from './buildBetaWorkbook';
import { buildReportingWorkbook } from './buildReportingWorkbook';
import { workbookToUint8Array } from './excelStyles';
import type { AnyModelSpec } from './modelSpec';

export * from './modelSpec';
export * from './specOps';
export * from './specFromWorkbook';
export * from './buildBetaWorkbook';
export * from './buildReportingWorkbook';
export * from './excelStyles';

export async function buildWorkbookBytesFromSpec(spec: AnyModelSpec): Promise<{
  wb: ExcelJS.Workbook;
  bytes: Uint8Array;
  formulaCount: number;
}> {
  const { wb, formulaCount } =
    spec.kind === 'BETA'
      ? buildBetaWorkbook(spec)
      : buildReportingWorkbook(spec);
  const bytes = await workbookToUint8Array(wb);
  return { wb, bytes, formulaCount };
}
