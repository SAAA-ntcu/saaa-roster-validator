import path from 'node:path';
import ExcelJS from 'exceljs';
import type {
  LeadingZeroFixCandidate,
  TaskProgress,
  ValidationResult,
} from '../shared/types';
import { buildAnnotatedSheetSpec, buildOverviewSheetSpec } from './excelExporterCore';
import { readWorkbookData } from './excelReader';
import {
  type FastSheetSpec,
  formatFileLockMessage,
  isFileLockError,
  writeFastXlsxSafe,
} from './fastXlsxWriter';

export async function exportHighlightedWorkbook(
  sourcePath: string,
  outputPath: string,
  result: ValidationResult,
  autoRenameOnLock = false
): Promise<string> {
  const parsed = await readWorkbookData(sourcePath, result.configUsed);
  const sheets: FastSheetSpec[] = [buildOverviewSheetSpec(result)];

  if (parsed.rosterSheet.exists) {
    const rosterIssues = result.issues.filter((i) => i.sheetName === parsed.rosterSheet.name);
    sheets.push(buildAnnotatedSheetSpec(parsed.rosterSheet, rosterIssues));
  }

  if (parsed.emailSheet.exists) {
    const emailIssues = result.issues.filter((i) => i.sheetName === parsed.emailSheet.name);
    sheets.push(buildAnnotatedSheetSpec(parsed.emailSheet, emailIssues));
  }

  return writeFastXlsxSafe(outputPath, sheets, autoRenameOnLock);
}

function sanitizeWorkbookForWrite(wb: ExcelJS.Workbook) {
  for (const ws of wb.worksheets) {
    const dvModel = (
      ws as unknown as { dataValidations?: { model?: Record<string, { formulae?: string[] }> } }
    ).dataValidations?.model;
    if (dvModel) {
      for (const [addr, rule] of Object.entries(dvModel)) {
        if (rule?.formulae?.some((f) => typeof f === 'string' && /\b(GTE|LTE|EQ)\s*\(/i.test(f))) {
          delete dvModel[addr];
        }
      }
    }
  }
}

export async function applyLeadingZeroFixes(
  sourcePath: string,
  outputPath: string,
  fixes: LeadingZeroFixCandidate[]
): Promise<number> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(sourcePath);

  sanitizeWorkbookForWrite(wb);

  let applied = 0;
  for (const fix of fixes) {
    const ws = wb.getWorksheet(fix.sheetName);
    if (!ws) continue;
    const cell = ws.getRow(fix.row).getCell(fix.col);
    if (fix.fieldKind === 'clear_special_keep_gifted') {
      cell.value = null;
    } else {
      cell.value = fix.suggestedValue;
      cell.numFmt = '@';
    }
    applied++;
  }

  try {
    await wb.xlsx.writeFile(outputPath);
  } catch (err) {
    if (isFileLockError(err)) {
      throw new Error(formatFileLockMessage(outputPath));
    }
    throw err;
  }
  return applied;
}

export async function exportBatchHighlightedWorkbooks(
  items: { sourcePath: string; result: ValidationResult }[],
  outputDir: string,
  onProgress?: (progress: TaskProgress) => void
): Promise<number> {
  const usedNames = new Set<string>();
  let count = 0;

  for (let idx = 0; idx < items.length; idx++) {
    const item = items[idx];
    const baseName = path.parse(item.sourcePath).name;
    let candidate = `${baseName}_檢核標色退件版.xlsx`;
    let suffix = 2;
    while (usedNames.has(candidate.toLowerCase())) {
      candidate = `${baseName}_檢核標色退件版_${suffix}.xlsx`;
      suffix++;
    }
    usedNames.add(candidate.toLowerCase());

    onProgress?.({
      phase: '批次匯出標色退件版',
      current: idx + 1,
      total: items.length,
      fileName: candidate,
    });

    await exportHighlightedWorkbook(
      item.sourcePath,
      path.join(outputDir, candidate),
      item.result,
      true
    );
    count++;
  }

  return count;
}
