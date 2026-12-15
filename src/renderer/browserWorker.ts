import JSZip from 'jszip';
import {
  applyFixesToParsedWorkbookBytes,
  buildHighlightedWorkbookBytes,
} from '../core/excelExporterCore';
import { type ParsedWorkbook, readWorkbookDataFromBuffer } from '../core/excelReaderCore';
import {
  exportBuffersByGrade,
  inspectBuffersByGrade,
} from '../core/gradeSplitterMergerCore';
import { loadMoeSchoolsFromBuffer } from '../core/moeCore';
import {
  validateCrossBuffers,
  validateEmailBuffer,
  validateRosterBuffer,
  validateWorkbookBuffer,
} from '../core/validatorCore';
import { getBaseName, getStemName } from '../shared/pathUtils';
import type {
  BatchValidationItem,
  GradeExportOptions,
  GradeExportOutputFile,
  LeadingZeroFixCandidate,
  MoeInspectResponse,
  MoeSchoolRecord,
  TaskProgress,
  ValidationConfig,
  ValidationResult,
} from '../shared/types';

export interface BrowserFilePayload {
  filePath: string;
  data: Uint8Array;
}

export interface BrowserWorkerRequest {
  id: number;
  action: string;
  payload: unknown;
}

export type BrowserWorkerResponse =
  | { type: 'progress'; id: number; progress: TaskProgress }
  | { type: 'result'; id: number; result: unknown }
  | { type: 'error'; id: number; error: string };

let cachedMoeKey: string | null = null;
let cachedMoeMap: Map<string, MoeSchoolRecord> | undefined = undefined;
let lastGradeInspectCache: { key: string; workbooks: Map<string, ParsedWorkbook> } | null = null;

async function resolveMoeMap(
  moeFilePath: string | null,
  moeFile?: BrowserFilePayload
): Promise<Map<string, MoeSchoolRecord> | undefined> {
  if (!moeFilePath) {
    cachedMoeKey = null;
    cachedMoeMap = undefined;
    return undefined;
  }
  if (cachedMoeKey === moeFilePath && cachedMoeMap) {
    return cachedMoeMap;
  }
  if (!moeFile) {
    return undefined;
  }
  const map = await loadMoeSchoolsFromBuffer(moeFile.filePath, moeFile.data);
  cachedMoeKey = moeFile.filePath;
  cachedMoeMap = map;
  return map;
}

async function handleRequest(req: BrowserWorkerRequest): Promise<unknown> {
  const sendProgress = (progress: TaskProgress) => {
    self.postMessage({ type: 'progress', id: req.id, progress } satisfies BrowserWorkerResponse);
  };

  switch (req.action) {
    case 'inspectMoe': {
      const { filePath, data } = req.payload as BrowserFilePayload;
      try {
        const map = await loadMoeSchoolsFromBuffer(filePath, data);
        cachedMoeKey = filePath;
        cachedMoeMap = map;
        return {
          ok: true,
          count: map.size,
          sample: [...map.values()].slice(0, 5),
        } satisfies MoeInspectResponse;
      } catch (err) {
        return {
          ok: false,
          count: 0,
          sample: [],
          error: err instanceof Error ? err.message : '無法載入學校代碼表',
        } satisfies MoeInspectResponse;
      }
    }

    case 'runValidation': {
      const { filePath, data, config, moeFile } = req.payload as {
        filePath: string;
        data: Uint8Array;
        config: ValidationConfig;
        moeFile?: BrowserFilePayload;
      };
      const moeMap = await resolveMoeMap(config.moeSchoolFilePath, moeFile);
      return validateWorkbookBuffer(data, filePath, config, moeMap);
    }

    case 'runRoster': {
      const { filePath, data, config, moeFile } = req.payload as {
        filePath: string;
        data: Uint8Array;
        config: ValidationConfig;
        moeFile?: BrowserFilePayload;
      };
      const moeMap = await resolveMoeMap(config.moeSchoolFilePath, moeFile);
      return validateRosterBuffer(data, filePath, config, moeMap);
    }

    case 'runEmail': {
      const { filePath, data, config, moeFile } = req.payload as {
        filePath: string;
        data: Uint8Array;
        config: ValidationConfig;
        moeFile?: BrowserFilePayload;
      };
      const moeMap = await resolveMoeMap(config.moeSchoolFilePath, moeFile);
      return validateEmailBuffer(data, filePath, config, moeMap);
    }

    case 'runCross': {
      const { rosterPath, rosterData, emailPath, emailData, config, moeFile } = req.payload as {
        rosterPath: string;
        rosterData: Uint8Array;
        emailPath: string;
        emailData: Uint8Array;
        config: ValidationConfig;
        moeFile?: BrowserFilePayload;
      };
      const moeMap = await resolveMoeMap(config.moeSchoolFilePath, moeFile);
      return validateCrossBuffers(rosterData, rosterPath, emailData, emailPath, config, moeMap);
    }

    case 'runBatch': {
      const { items, mode, config, moeFile } = req.payload as {
        items: BrowserFilePayload[];
        mode: 'roster' | 'email';
        config: ValidationConfig;
        moeFile?: BrowserFilePayload;
      };
      const moeMap = await resolveMoeMap(config.moeSchoolFilePath, moeFile);
      const out: BatchValidationItem[] = [];
      for (let i = 0; i < items.length; i++) {
        const item = items[i];
        const fileName = getBaseName(item.filePath);
        sendProgress({
          phase: mode === 'roster' ? '批次檢核學生名冊' : '批次檢核校管理者 Email',
          current: i + 1,
          total: items.length,
          fileName,
        });
        try {
          const result =
            mode === 'roster'
              ? await validateRosterBuffer(item.data, item.filePath, config, moeMap)
              : await validateEmailBuffer(item.data, item.filePath, config, moeMap);
          out.push({ filePath: item.filePath, fileName, result });
        } catch (err) {
          out.push({
            filePath: item.filePath,
            fileName,
            error: err instanceof Error ? err.message : '檢核過程發生未知錯誤',
          });
        }
      }
      return out;
    }

    case 'exportHighlighted': {
      const { sourcePath, data, result } = req.payload as {
        sourcePath: string;
        data: Uint8Array;
        result: ValidationResult;
      };
      const parsed = await readWorkbookDataFromBuffer(data, sourcePath, result.configUsed);
      const bytes = await buildHighlightedWorkbookBytes(parsed, result);
      return {
        fileName: `${getStemName(sourcePath)}_檢核標色退件版.xlsx`,
        bytes,
      };
    }

    case 'applyFixes': {
      const { sourcePath, data, fixes, config } = req.payload as {
        sourcePath: string;
        data: Uint8Array;
        fixes: LeadingZeroFixCandidate[];
        config: ValidationConfig;
      };
      const parsed = await readWorkbookDataFromBuffer(data, sourcePath, config);
      const { bytes, applied } = await applyFixesToParsedWorkbookBytes(parsed, fixes, config);
      return {
        fileName: `${getStemName(sourcePath)}_已修正版.xlsx`,
        bytes,
        appliedCount: applied,
      };
    }

    case 'exportBatchHighlighted': {
      const { items } = req.payload as {
        items: { sourcePath: string; data: Uint8Array; result: ValidationResult }[];
      };
      const zip = new JSZip();
      const usedNames = new Set<string>();
      let count = 0;

      for (let idx = 0; idx < items.length; idx++) {
        const item = items[idx];
        const stem = getStemName(item.sourcePath);
        let candidate = `${stem}_檢核標色退件版.xlsx`;
        let suffix = 2;
        while (usedNames.has(candidate.toLowerCase())) {
          candidate = `${stem}_檢核標色退件版_${suffix}.xlsx`;
          suffix++;
        }
        usedNames.add(candidate.toLowerCase());

        sendProgress({
          phase: '批次打包標色退件版',
          current: idx + 1,
          total: items.length,
          fileName: candidate,
        });

        const parsed = await readWorkbookDataFromBuffer(
          item.data,
          item.sourcePath,
          item.result.configUsed
        );
        const bytes = await buildHighlightedWorkbookBytes(parsed, item.result);
        zip.file(candidate, bytes);
        count++;
      }

      const zipBytes = await zip.generateAsync({
        type: 'uint8array',
        compression: 'DEFLATE',
        compressionOptions: { level: 1 },
      });

      return {
        fileName: '學力檢測_批次檢核標色退件版.zip',
        bytes: zipBytes,
        exportedCount: count,
      };
    }

    case 'inspectByGrade': {
      const { files, config } = req.payload as {
        files: BrowserFilePayload[];
        config: ValidationConfig;
      };
      const workbooks = new Map<string, ParsedWorkbook>();
      const res = await inspectBuffersByGrade(files, config, sendProgress, workbooks);
      lastGradeInspectCache = {
        key: `${files.map((f) => f.filePath).join('|')}::${config.rosterSheetName}::${config.emailSheetName}`,
        workbooks,
      };
      return res;
    }

    case 'exportByGrade': {
      const { options, files, config } = req.payload as {
        options: GradeExportOptions;
        files: BrowserFilePayload[];
        config: ValidationConfig;
      };
      const filesMap = new Map<string, Uint8Array>();
      for (const f of files) {
        filesMap.set(f.filePath, f.data);
      }
      const cacheKey = `${options.filePaths.join('|')}::${config.rosterSheetName}::${config.emailSheetName}`;
      const preloaded =
        lastGradeInspectCache && lastGradeInspectCache.key === cacheKey
          ? lastGradeInspectCache.workbooks
          : undefined;

      const exported = await exportBuffersByGrade(options, filesMap, config, sendProgress, preloaded);

      const totalFilesCount = exported.files.length + (exported.emailFile ? 1 : 0);
      if (totalFilesCount === 0) {
        return {
          downloadFileName: '',
          downloadBytes: new Uint8Array(),
          files: [] as (GradeExportOutputFile & { bytes: Uint8Array })[],
          emailFileName: undefined as string | undefined,
        };
      }

      if (exported.files.length === 1 && !exported.emailFile) {
        return {
          downloadFileName: exported.files[0].fileName,
          downloadBytes: exported.files[0].bytes,
          files: exported.files,
          emailFileName: undefined as string | undefined,
        };
      }

      const zip = new JSZip();
      for (const f of exported.files) {
        zip.file(f.fileName, f.bytes);
      }
      if (exported.emailFile) {
        zip.file(exported.emailFile.fileName, exported.emailFile.bytes);
      }

      const zipBytes = await zip.generateAsync({
        type: 'uint8array',
        compression: 'DEFLATE',
        compressionOptions: { level: 1 },
      });

      const safePrefix = (options.filePrefix || '學力檢測名冊').replace(/[<>:"/\\|?*]/g, '_').trim();
      return {
        downloadFileName: `${safePrefix || '學力檢測名冊'}_匯出結果.zip`,
        downloadBytes: zipBytes,
        files: exported.files,
        emailFileName: exported.emailFile?.fileName,
      };
    }

    default:
      throw new Error(`Unknown browser worker action: ${req.action}`);
  }
}

self.onmessage = async (event: MessageEvent<BrowserWorkerRequest>) => {
  const req = event.data;
  try {
    const result = await handleRequest(req);
    self.postMessage({ type: 'result', id: req.id, result } satisfies BrowserWorkerResponse);
  } catch (err) {
    self.postMessage({
      type: 'error',
      id: req.id,
      error: err instanceof Error ? err.message : String(err),
    } satisfies BrowserWorkerResponse);
  }
};
