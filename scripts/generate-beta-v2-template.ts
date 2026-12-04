import fs from 'node:fs/promises';
import path from 'node:path';
import { buildBetaWorkbook } from '../src/builder/buildBetaWorkbook';
import { DEFAULT_BETA_SPEC } from '../src/builder/modelSpec';

const OUTPUT_PATH = path.resolve(
  process.cwd(),
  'public/templates/Budzet_BETA_v2_Standard.xlsx',
);

async function main(): Promise<void> {
  const { wb, formulaCount } = buildBetaWorkbook(DEFAULT_BETA_SPEC);

  await fs.mkdir(path.dirname(OUTPUT_PATH), { recursive: true });
  await wb.xlsx.writeFile(OUTPUT_PATH);

  const stats = await fs.stat(OUTPUT_PATH);
  const defCount = (wb.definedNames.model as unknown[]).length;
  console.log(
    `Generated ${OUTPUT_PATH} (${(stats.size / 1024).toFixed(1)} KB, ${wb.worksheets.length} sheets, ${defCount} named ranges, ${formulaCount} formula cells cached)`,
  );
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
