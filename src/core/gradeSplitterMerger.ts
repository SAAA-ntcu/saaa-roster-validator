import path from 'node:path';
import type {
  GradeBucketSummary,
  GradeExportOptions,
  GradeExportOutputFile,
  GradeInspectResult,
  TaskProgress,
  ValidationConfig,
} from '../shared/types';
import { ParsedRow, ParsedWorkbook, readWorkbookData } from './excelReader';
import { FastRowSpec, STYLE_ID, writeFastXlsxSafe } from './fastXlsxWriter';

export const STANDARD_ROSTER_HEADERS = [
  '縣市',
  '學校所屬區域(鄉鎮區)',
  '學校代碼',
  '學校名稱',
  '分校註記',
  '測驗科目代碼',
  '年級',
  '班級代碼',
  '班級名稱',
  '座號',
  '學生姓名',
  '性別代碼',
  '身分證\n字號',
  '導師姓名',
  '資賦優異',
  '特殊生（成績不列入平均）',
  '原住民子女',
  '新住民子女',
  '藝才班學生',
  '體育班學生',
  '非學校型態實驗教育者(在家教育)',
];

export const STANDARD_EMAIL_HEADERS = [
  '學校代碼',
  '學校名稱(含所屬鄉鎮區)',
  '校管理者職稱',
  '校管理者姓名',
  '校管理Email',
];

const ROSTER_COL_WIDTHS = [
  10, 18, 12, 22, 10, 12, 8, 10, 14, 8, 14, 10, 14, 12, 10, 22, 12, 12, 12, 12, 28, 24,
];

const EMAIL_COL_WIDTHS = [12, 26, 16, 16, 32];

function toHalfWidthDigits(s: string): string {
  return s.replace(/[０-９]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0));
}

export function normalizeGradeBucket(raw: string): { gradeKey: string; label: string } {
  const norm = toHalfWidthDigits(raw).trim();
  if (/^[1-9]$/.test(norm)) {
    return { gradeKey: norm, label: `${norm}年級` };
  }
  return { gradeKey: 'UNKNOWN', label: '未填或異常年級' };
}

function sortBuckets<T extends { gradeKey: string }>(list: T[]): T[] {
  return list.sort((a, b) => {
    if (a.gradeKey === 'UNKNOWN' && b.gradeKey !== 'UNKNOWN') return 1;
    if (b.gradeKey === 'UNKNOWN' && a.gradeKey !== 'UNKNOWN') return -1;
    return Number(a.gradeKey) - Number(b.gradeKey);
  });
}

function getRowCellTrimmed(row: ParsedRow, col: number): string {
  return row.cells.get(col)?.trimmed ?? '';
}

function sanitizeFilePrefix(raw: string): string {
  const cleaned = raw.replace(/[<>:"/\\|?*]/g, '_').trim();
  return cleaned || '學力檢測名冊';
}

export async function inspectFilesByGrade(
  filePaths: string[],
  config: ValidationConfig,
  onProgress?: (progress: TaskProgress) => void,
  outWorkbookCache?: Map<string, ParsedWorkbook>
): Promise<GradeInspectResult> {
  const bucketMap = new Map<
    string,
    { label: string; rowCount: number; schools: Set<string>; files: Set<string> }
  >();
  const fileErrors: { filePath: string; fileName: string; error: string }[] = [];
  let totalRows = 0;
  let hiddenRowCount = 0;
  let emailRowCount = 0;

  for (let idx = 0; idx < filePaths.length; idx++) {
    const fp = filePaths[idx];
    const fileName = path.basename(fp);
    onProgress?.({
      phase: '掃描年級分布',
      current: idx + 1,
      total: filePaths.length,
      fileName,
    });

    try {
      const parsed = await readWorkbookData(fp, config);
      outWorkbookCache?.set(fp, parsed);

      const { rosterSheet, emailSheet } = parsed;

      if (emailSheet.exists) {
        emailRowCount += emailSheet.rows.length;
      }

      if (!rosterSheet.exists) {
        if (!emailSheet.exists || emailSheet.rows.length === 0) {
          fileErrors.push({
            filePath: fp,
            fileName,
            error: `找不到工作表「${config.rosterSheetName}」或符合學生名冊格式的資料`,
          });
        }
        continue;
      }

      for (const row of rosterSheet.rows) {
        totalRows++;
        if (row.hidden) hiddenRowCount++;

        const gradeRaw = getRowCellTrimmed(row, 7);
        const { gradeKey, label } = normalizeGradeBucket(gradeRaw);
        const schoolCode = getRowCellTrimmed(row, 3);

        let entry = bucketMap.get(gradeKey);
        if (!entry) {
          entry = {
            label,
            rowCount: 0,
            schools: new Set(),
            files: new Set(),
          };
          bucketMap.set(gradeKey, entry);
        }
        entry.rowCount++;
        if (schoolCode) entry.schools.add(schoolCode);
        entry.files.add(fileName);
      }
    } catch (err) {
      fileErrors.push({
        filePath: fp,
        fileName,
        error: err instanceof Error ? err.message : '無法讀取檔案',
      });
    }
  }

  const buckets: GradeBucketSummary[] = sortBuckets(
    [...bucketMap.entries()].map(([gradeKey, info]) => ({
      gradeKey,
      label: info.label,
      rowCount: info.rowCount,
      schoolCount: info.schools.size,
      sourceFiles: [...info.files],
    }))
  );

  return {
    filePaths,
    totalRows,
    hiddenRowCount,
    emailRowCount,
    buckets,
    fileErrors,
  };
}

interface CollectedRosterItem {
  values: string[];
  sourceFileName: string;
}

export async function exportFilesByGrade(
  options: GradeExportOptions,
  outputDir: string,
  config: ValidationConfig,
  onProgress?: (progress: TaskProgress) => void,
  preloadedWorkbooks?: Map<string, ParsedWorkbook>
): Promise<{ files: GradeExportOutputFile[]; emailOutputPath?: string }> {
  const selectedSet = new Set(options.selectedGrades);
  const bucketRows = new Map<string, { label: string; items: CollectedRosterItem[] }>();
  const emailRecords: { key: string; values: string[] }[] = [];
  const seenEmailKeys = new Set<string>();

  for (let idx = 0; idx < options.filePaths.length; idx++) {
    const fp = options.filePaths[idx];
    const fileName = path.basename(fp);
    const cached = preloadedWorkbooks?.get(fp);

    if (!cached) {
      onProgress?.({
        phase: '讀取來源名冊',
        current: idx + 1,
        total: options.filePaths.length,
        fileName,
      });
    }

    try {
      const { rosterSheet, emailSheet } = cached ?? (await readWorkbookData(fp, config));

      if (rosterSheet.exists) {
        for (const row of rosterSheet.rows) {
          if (options.skipHiddenRows && row.hidden) continue;
          const { gradeKey, label } = normalizeGradeBucket(getRowCellTrimmed(row, 7));
          if (!selectedSet.has(gradeKey)) continue;

          const values: string[] = [];
          for (let c = 1; c <= 21; c++) {
            values.push(getRowCellTrimmed(row, c));
          }
          if (options.includeSourceColumn) {
            values.push(fileName);
          }

          const targetKey = options.mergeIntoSingleFile ? 'ALL' : gradeKey;
          const targetLabel = options.mergeIntoSingleFile ? '合併總表' : label;

          let bucket = bucketRows.get(targetKey);
          if (!bucket) {
            bucket = { label: targetLabel, items: [] };
            bucketRows.set(targetKey, bucket);
          }
          bucket.items.push({ values, sourceFileName: fileName });
        }
      }

      if (options.alsoMergeEmails && emailSheet.exists) {
        for (const row of emailSheet.rows) {
          if (options.skipHiddenRows && row.hidden) continue;
          const values = [1, 2, 3, 4, 5].map((c) => getRowCellTrimmed(row, c));
          const dedupKey = `${values[0]}|${values[4].toLowerCase()}`;
          if (!seenEmailKeys.has(dedupKey)) {
            seenEmailKeys.add(dedupKey);
            emailRecords.push({ key: dedupKey, values });
          }
        }
      }
    } catch {
      // Skip unreadable file
    }
  }

  const safePrefix = sanitizeFilePrefix(options.filePrefix);
  const sortedBucketEntries = (
    options.mergeIntoSingleFile
      ? [...bucketRows.entries()].map(([gradeKey, info]) => ({ gradeKey, ...info }))
      : sortBuckets([...bucketRows.entries()].map(([gradeKey, info]) => ({ gradeKey, ...info })))
  ).filter((b) => b.items.length > 0);

  const outputFiles: GradeExportOutputFile[] = [];

  for (let outIdx = 0; outIdx < sortedBucketEntries.length; outIdx++) {
    const bucket = sortedBucketEntries[outIdx];
    const outName = options.mergeIntoSingleFile
      ? `${safePrefix}.xlsx`
      : `${safePrefix}_${bucket.label}.xlsx`;
    const outPath = path.join(outputDir, outName);

    onProgress?.({
      phase: options.mergeIntoSingleFile ? '寫出合併總表' : '寫出年級檔案',
      current: outIdx + 1,
      total: sortedBucketEntries.length,
      fileName: outName,
    });

    if (options.sortRows) {
      bucket.items.sort((a, b) => {
        const av = a.values;
        const bv = b.values;
        return (
          (options.mergeIntoSingleFile ? av[6].localeCompare(bv[6]) : 0) ||
          av[2].localeCompare(bv[2]) ||
          (Number(av[4]) || 0) - (Number(bv[4]) || 0) ||
          av[5].localeCompare(bv[5]) ||
          av[7].localeCompare(bv[7]) ||
          (Number(av[9]) || 0) - (Number(bv[9]) || 0) ||
          av[10].localeCompare(bv[10])
        );
      });
    }

    const headers = options.includeSourceColumn
      ? [...STANDARD_ROSTER_HEADERS, '來源檔案']
      : STANDARD_ROSTER_HEADERS;

    const rows: FastRowSpec[] = [
      {
        rowNumber: 1,
        height: 28,
        cells: headers.map((h, idx) => ({
          col: idx + 1,
          value: h,
          style: STYLE_ID.HEADER,
        })),
      },
    ];

    for (let rIdx = 0; rIdx < bucket.items.length; rIdx++) {
      const vals = bucket.items[rIdx].values;
      rows.push({
        rowNumber: rIdx + 2,
        cells: vals.map((v, cIdx) => ({
          col: cIdx + 1,
          value: v,
          style: STYLE_ID.TEXT,
        })),
      });
    }

    const actualOutPath = await writeFastXlsxSafe(
      outPath,
      [
        {
          name: config.rosterSheetName || '學生名冊',
          colWidths: headers.map((_h, idx) => ROSTER_COL_WIDTHS[idx] ?? 16),
          rows,
        },
      ],
      true
    );

    outputFiles.push({
      gradeKey: bucket.gradeKey,
      label: bucket.label,
      filePath: actualOutPath,
      fileName: path.basename(actualOutPath),
      rowCount: bucket.items.length,
    });
  }

  let emailOutputPath: string | undefined;
  if (options.alsoMergeEmails && emailRecords.length > 0) {
    if (options.sortRows) {
      emailRecords.sort((a, b) => a.values[0].localeCompare(b.values[0]));
    }

    const desiredEmailPath = path.join(outputDir, `${safePrefix}_校管理者Email彙整.xlsx`);
    const emailRows: FastRowSpec[] = [
      {
        rowNumber: 1,
        height: 26,
        cells: STANDARD_EMAIL_HEADERS.map((h, idx) => ({
          col: idx + 1,
          value: h,
          style: STYLE_ID.HEADER,
        })),
      },
    ];

    for (let rIdx = 0; rIdx < emailRecords.length; rIdx++) {
      const vals = emailRecords[rIdx].values;
      emailRows.push({
        rowNumber: rIdx + 2,
        cells: vals.map((v, cIdx) => ({
          col: cIdx + 1,
          value: v,
          style: STYLE_ID.TEXT,
        })),
      });
    }

    emailOutputPath = await writeFastXlsxSafe(
      desiredEmailPath,
      [
        {
          name: config.emailSheetName || '校管理者Email列表',
          colWidths: EMAIL_COL_WIDTHS,
          rows: emailRows,
        },
      ],
      true
    );
  }

  return { files: outputFiles, emailOutputPath };
}
