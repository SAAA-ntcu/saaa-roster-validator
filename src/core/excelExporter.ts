import path from 'node:path';
import ExcelJS from 'exceljs';
import type {
  LeadingZeroFixCandidate,
  Severity,
  TaskProgress,
  ValidationIssue,
  ValidationResult,
} from '../shared/types';
import { columnIndexToLetter, ParsedSheet, readWorkbookData } from './excelReader';
import {
  FastCellSpec,
  FastRowSpec,
  FastSheetSpec,
  formatFileLockMessage,
  isFileLockError,
  STYLE_ID,
  writeFastXlsxSafe,
} from './fastXlsxWriter';

function buildOverviewSheetSpec(result: ValidationResult): FastSheetSpec {
  const rows: FastRowSpec[] = [];
  const merges: string[] = ['A1:K1'];

  const modeLabel =
    result.mode === 'roster'
      ? '學生名冊獨立檢核'
      : result.mode === 'email'
        ? '校管理者 Email 獨立檢核'
        : '名冊 ↔ Email 跨檔核對';

  rows.push({
    rowNumber: 1,
    height: 30,
    cells: [
      {
        col: 1,
        value: `學力檢測檢核報告（${result.configUsed.year} 年度 · ${modeLabel}）`,
        style: STYLE_ID.TITLE,
      },
    ],
  });

  const metaRows: [string, string | number, string, string | number][] = [
    [
      '主要檔案',
      result.secondaryFileName ? `${result.fileName} ＋ ${result.secondaryFileName}` : result.fileName,
      '檢核時間',
      result.checkedAt.replace('T', ' ').slice(0, 19),
    ],
    [
      '允許年級',
      result.configUsed.allowedGrades.join('、'),
      '允許科目',
      result.configUsed.allowedSubjects.join('、'),
    ],
    ['名冊筆數', result.rosterRowCount, '校管理者筆數', result.emailRowCount],
    ['必改錯誤 (ERROR)', result.errorCount, '警示複核 (WARNING)', result.warningCount],
    [
      '教育部學校代碼表',
      result.moeLoadedCount > 0 ? `已載入 ${result.moeLoadedCount} 校` : '未載入',
      '檢核結論',
      result.errorCount === 0 ? '通過（可進一步確認警告項）' : '需退件修正',
    ],
  ];

  let rIdx = 3;
  for (const [k1, v1, k2, v2] of metaRows) {
    merges.push(`B${rIdx}:D${rIdx}`, `F${rIdx}:H${rIdx}`);
    rows.push({
      rowNumber: rIdx,
      cells: [
        { col: 1, value: k1, style: STYLE_ID.META_LABEL },
        {
          col: 2,
          value: v1,
          style: k1.includes('ERROR') && result.errorCount > 0 ? STYLE_ID.ERROR : STYLE_ID.TEXT,
          isNumber: typeof v1 === 'number',
        },
        { col: 5, value: k2, style: STYLE_ID.META_LABEL },
        {
          col: 6,
          value: v2,
          style: k2.includes('WARNING') && result.warningCount > 0 ? STYLE_ID.WARNING : STYLE_ID.TEXT,
          isNumber: typeof v2 === 'number',
        },
      ],
    });
    rIdx++;
  }

  rIdx += 1;
  rows.push({
    rowNumber: rIdx,
    cells: [{ col: 1, value: '各校檢核統計', style: STYLE_ID.META_LABEL }],
  });
  rIdx++;

  const schoolHeaders = ['學校代碼', '學校名稱', '名冊學生數', '錯誤數 (ERROR)', '警告數 (WARNING)'];
  rows.push({
    rowNumber: rIdx,
    height: 24,
    cells: schoolHeaders.map((h, idx) => ({ col: idx + 1, value: h, style: STYLE_ID.HEADER })),
  });
  rIdx++;

  for (const stat of result.schoolStats) {
    rows.push({
      rowNumber: rIdx,
      cells: [
        { col: 1, value: stat.schoolCode, style: STYLE_ID.TEXT },
        { col: 2, value: stat.schoolName, style: STYLE_ID.TEXT },
        { col: 3, value: stat.rosterCount, style: STYLE_ID.DEFAULT, isNumber: true },
        {
          col: 4,
          value: stat.errorCount,
          style: stat.errorCount > 0 ? STYLE_ID.ERROR : STYLE_ID.DEFAULT,
          isNumber: true,
        },
        {
          col: 5,
          value: stat.warningCount,
          style: stat.warningCount > 0 ? STYLE_ID.WARNING : STYLE_ID.DEFAULT,
          isNumber: true,
        },
      ],
    });
    rIdx++;
  }

  rIdx += 1;
  rows.push({
    rowNumber: rIdx,
    cells: [{ col: 1, value: `問題明細（共 ${result.issues.length} 筆）`, style: STYLE_ID.META_LABEL }],
  });
  rIdx++;

  const detailHeaderRowIdx = rIdx;
  const issueHeaders = [
    '工作表',
    '列號',
    '儲存格',
    '學校代碼',
    '學校名稱',
    '等級',
    '規則代碼',
    '欄位',
    '目前值',
    '問題說明',
    '修正建議',
  ];
  rows.push({
    rowNumber: detailHeaderRowIdx,
    height: 24,
    cells: issueHeaders.map((h, idx) => ({ col: idx + 1, value: h, style: STYLE_ID.HEADER })),
  });
  rIdx++;

  for (const iss of result.issues) {
    rows.push({
      rowNumber: rIdx,
      cells: [
        { col: 1, value: iss.sheetName, style: STYLE_ID.TEXT },
        {
          col: 2,
          value: iss.row ?? '-',
          style: STYLE_ID.TEXT,
          isNumber: iss.row !== null,
        },
        { col: 3, value: iss.cellRef ?? '-', style: STYLE_ID.TEXT },
        { col: 4, value: iss.schoolCode || '-', style: STYLE_ID.TEXT },
        { col: 5, value: iss.schoolName || '-', style: STYLE_ID.TEXT },
        {
          col: 6,
          value: iss.severity === 'ERROR' ? '錯誤' : '警告',
          style: iss.severity === 'ERROR' ? STYLE_ID.ERROR : STYLE_ID.WARNING,
        },
        { col: 7, value: iss.ruleCode, style: STYLE_ID.TEXT },
        { col: 8, value: iss.columnLabel, style: STYLE_ID.TEXT },
        { col: 9, value: iss.currentValue, style: STYLE_ID.TEXT },
        { col: 10, value: iss.message, style: STYLE_ID.WRAP_TEXT },
        { col: 11, value: iss.suggestion, style: STYLE_ID.WRAP_TEXT },
      ],
    });
    rIdx++;
  }

  const lastDetailRow = Math.max(detailHeaderRowIdx, rIdx - 1);
  return {
    name: '檢核總覽',
    colWidths: [20, 18, 14, 16, 26, 12, 26, 22, 24, 48, 44],
    rows,
    merges,
    autoFilter: `A${detailHeaderRowIdx}:${columnIndexToLetter(issueHeaders.length)}${lastDetailRow}`,
  };
}

function buildAnnotatedSheetSpec(
  sheet: ParsedSheet,
  sheetIssues: ValidationIssue[]
): FastSheetSpec {
  const statusCol = sheet.lastCol + 1;
  const descCol = sheet.lastCol + 2;

  const cellWorstSeverity = new Map<string, Severity>();
  const rowIssues = new Map<number, ValidationIssue[]>();

  for (const iss of sheetIssues) {
    if (iss.row === null) continue;
    const rList = rowIssues.get(iss.row) ?? [];
    rList.push(iss);
    rowIssues.set(iss.row, rList);

    if (iss.col !== null) {
      const key = `${iss.row}:${iss.col}`;
      const existing = cellWorstSeverity.get(key);
      if (!existing || (existing === 'WARNING' && iss.severity === 'ERROR')) {
        cellWorstSeverity.set(key, iss.severity);
      }
    }
  }

  const rows: FastRowSpec[] = [];

  // Header row (row 1)
  const headerCells: FastCellSpec[] = [];
  for (let c = 1; c <= sheet.lastCol; c++) {
    const hVal = sheet.headers.get(c) ?? '';
    if (hVal !== '') {
      headerCells.push({ col: c, value: hVal, style: STYLE_ID.HEADER });
    }
  }
  headerCells.push({ col: statusCol, value: '檢核狀態', style: STYLE_ID.HEADER });
  headerCells.push({ col: descCol, value: '檢核說明', style: STYLE_ID.HEADER });
  rows.push({ rowNumber: 1, height: 28, cells: headerCells });

  // Data rows
  for (const parsedRow of sheet.rows) {
    const rIssues = rowIssues.get(parsedRow.rowNumber);
    const cells: FastCellSpec[] = [];
    const seenCols = new Set<number>();

    for (const [col, meta] of parsedRow.cells) {
      seenCols.add(col);
      const sev = cellWorstSeverity.get(`${parsedRow.rowNumber}:${col}`);
      const style =
        sev === 'ERROR'
          ? STYLE_ID.ERROR
          : sev === 'WARNING'
            ? STYLE_ID.WARNING
            : STYLE_ID.TEXT;
      cells.push({ col, value: meta.text, style });
    }

    // Also ensure empty cells that were flagged with ERROR/WARNING get highlighted!
    if (rIssues) {
      for (const iss of rIssues) {
        if (iss.col !== null && !seenCols.has(iss.col)) {
          seenCols.add(iss.col);
          const sev = cellWorstSeverity.get(`${parsedRow.rowNumber}:${iss.col}`);
          if (sev) {
            cells.push({
              col: iss.col,
              value: '',
              style: sev === 'ERROR' ? STYLE_ID.ERROR : STYLE_ID.WARNING,
            });
          }
        }
      }
    }

    let height: number | undefined;
    if (rIssues && rIssues.length > 0) {
      const hasError = rIssues.some((i) => i.severity === 'ERROR');
      const lines = rIssues.map(
        (i) =>
          `[${i.severity === 'ERROR' ? '錯誤' : '警告'}][${i.columnLabel}] ${i.message}（建議：${i.suggestion}）`
      );
      cells.push({
        col: statusCol,
        value: hasError ? '錯誤' : '警告',
        style: hasError ? STYLE_ID.ERROR : STYLE_ID.WARNING,
      });
      cells.push({
        col: descCol,
        value: lines.join('\n'),
        style: hasError ? STYLE_ID.ERROR_WRAP : STYLE_ID.WARNING_WRAP,
      });
      const estimatedLines = lines.reduce(
        (acc, line) => acc + Math.max(1, Math.ceil(line.length / 40)),
        0
      );
      height = Math.max(22, Math.min(260, estimatedLines * 16 + 6));
    }

    rows.push({ rowNumber: parsedRow.rowNumber, height, cells });
  }

  const colWidths: number[] = [];
  for (let c = 1; c <= sheet.lastCol; c++) {
    colWidths.push(c === 4 || c === 16 || c === 21 ? 22 : 14);
  }
  colWidths.push(12); // statusCol
  colWidths.push(56); // descCol

  return {
    name: sheet.name,
    colWidths,
    rows,
  };
}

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
