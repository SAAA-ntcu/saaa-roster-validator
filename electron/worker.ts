import path from 'node:path';
import { parentPort } from 'node:worker_threads';
import {
  applyLeadingZeroFixes,
  exportBatchHighlightedWorkbooks,
  exportHighlightedWorkbook,
} from '../src/core/excelExporter';
import type { ParsedWorkbook } from '../src/core/excelReader';
import { exportFilesByGrade, inspectFilesByGrade } from '../src/core/gradeSplitterMerger';
import { loadMoeSchools } from '../src/core/moeLoader';
import {
  validateCrossFiles,
  validateEmailFile,
  validateRosterFile,
  validateWorkbook,
} from '../src/core/validator';
import type {
  BatchValidationItem,
  GradeExportOptions,
  LeadingZeroFixCandidate,
  MoeInspectResponse,
  MoeSchoolRecord,
  TaskProgress,
  ValidationConfig,
  ValidationResult,
} from '../src/shared/types';

if (!parentPort) {
  throw new Error('electron/worker.ts must run inside a Node worker_thread');
}

const port = parentPort;
let cachedMoePath: string | null = null;
let cachedMoeMap: Map<string, MoeSchoolRecord> | undefined = undefined;
let lastGradeInspectCache: { key: string; workbooks: Map<string, ParsedWorkbook> } | null = null;

async function resolveMoeMap(filePath: string | null): Promise<Map<string, MoeSchoolRecord> | undefined> {
  if (!filePath) {
    cachedMoePath = null;
    cachedMoeMap = undefined;
    return undefined;
  }
  if (cachedMoePath === filePath && cachedMoeMap) {
    return cachedMoeMap;
  }
  const map = await loadMoeSchools(filePath);
  cachedMoePath = filePath;
  cachedMoeMap = map;
  return map;
}

export interface WorkerRequest {
  id: number;
  method: string;
  args: unknown[];
}

export type WorkerResponse =
  | { type: 'progress'; id: number; progress: TaskProgress }
  | { type: 'result'; id: number; result: unknown }
  | { type: 'error'; id: number; error: string };

async function handleRequest(req: WorkerRequest): Promise<unknown> {
  const sendProgress = (progress: TaskProgress) => {
    port.postMessage({ type: 'progress', id: req.id, progress } satisfies WorkerResponse);
  };

  switch (req.method) {
    case 'moe:inspect': {
      const [filePath] = req.args as [string];
      try {
        const map = await loadMoeSchools(filePath);
        cachedMoePath = filePath;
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

    case 'validator:run': {
      const [filePath, config] = req.args as [string, ValidationConfig];
      const moeMap = await resolveMoeMap(config.moeSchoolFilePath);
      return validateWorkbook(filePath, config, moeMap);
    }

    case 'validator:runRoster': {
      const [filePath, config] = req.args as [string, ValidationConfig];
      const moeMap = await resolveMoeMap(config.moeSchoolFilePath);
      return validateRosterFile(filePath, config, moeMap);
    }

    case 'validator:runEmail': {
      const [filePath, config] = req.args as [string, ValidationConfig];
      const moeMap = await resolveMoeMap(config.moeSchoolFilePath);
      return validateEmailFile(filePath, config, moeMap);
    }

    case 'validator:runCross': {
      const [rosterPath, emailPath, config] = req.args as [string, string, ValidationConfig];
      const moeMap = await resolveMoeMap(config.moeSchoolFilePath);
      return validateCrossFiles(rosterPath, emailPath, config, moeMap);
    }

    case 'validator:runBatch': {
      const [filePaths, mode, config] = req.args as [
        string[],
        'roster' | 'email',
        ValidationConfig,
      ];
      const moeMap = await resolveMoeMap(config.moeSchoolFilePath);
      const out: BatchValidationItem[] = [];
      for (let i = 0; i < filePaths.length; i++) {
        const fp = filePaths[i];
        const fileName = path.basename(fp);
        sendProgress({
          phase: mode === 'roster' ? '批次檢核學生名冊' : '批次檢核校管理者 Email',
          current: i + 1,
          total: filePaths.length,
          fileName,
        });
        try {
          const result =
            mode === 'roster'
              ? await validateRosterFile(fp, config, moeMap)
              : await validateEmailFile(fp, config, moeMap);
          out.push({ filePath: fp, fileName, result });
        } catch (err) {
          out.push({
            filePath: fp,
            fileName,
            error: err instanceof Error ? err.message : '檢核過程發生未知錯誤',
          });
        }
      }
      return out;
    }

    case 'gradeTool:inspect': {
      const [filePaths, config] = req.args as [string[], ValidationConfig];
      const workbooks = new Map<string, ParsedWorkbook>();
      const res = await inspectFilesByGrade(filePaths, config, sendProgress, workbooks);
      lastGradeInspectCache = {
        key: `${filePaths.join('|')}::${config.rosterSheetName}::${config.emailSheetName}`,
        workbooks,
      };
      return res;
    }

    case 'gradeTool:export': {
      const [options, outputDir, config] = req.args as [
        GradeExportOptions,
        string,
        ValidationConfig,
      ];
      const cacheKey = `${options.filePaths.join('|')}::${config.rosterSheetName}::${config.emailSheetName}`;
      const preloaded =
        lastGradeInspectCache && lastGradeInspectCache.key === cacheKey
          ? lastGradeInspectCache.workbooks
          : undefined;
      return exportFilesByGrade(options, outputDir, config, sendProgress, preloaded);
    }

    case 'exporter:exportHighlighted': {
      const [sourcePath, outputPath, result] = req.args as [string, string, ValidationResult];
      await exportHighlightedWorkbook(sourcePath, outputPath, result);
      return true;
    }

    case 'exporter:applyLeadingZeroFixes': {
      const [sourcePath, outputPath, fixes] = req.args as [
        string,
        string,
        LeadingZeroFixCandidate[],
      ];
      return applyLeadingZeroFixes(sourcePath, outputPath, fixes);
    }

    case 'exporter:exportBatchHighlighted': {
      const [items, outputDir] = req.args as [
        { sourcePath: string; result: ValidationResult }[],
        string,
      ];
      return exportBatchHighlightedWorkbooks(items, outputDir, sendProgress);
    }

    default:
      throw new Error(`Unknown worker method: ${req.method}`);
  }
}

port.on('message', async (req: WorkerRequest) => {
  try {
    const result = await handleRequest(req);
    port.postMessage({ type: 'result', id: req.id, result } satisfies WorkerResponse);
  } catch (err) {
    port.postMessage({
      type: 'error',
      id: req.id,
      error: err instanceof Error ? err.message : String(err),
    } satisfies WorkerResponse);
  }
});
