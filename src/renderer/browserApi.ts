import type { DesktopApi } from '../../electron/preload';
import { DEFAULT_CONFIG } from '../shared/defaultConfig';
import type {
  BatchExportResponse,
  BatchValidationItem,
  ExportResponse,
  FixApplyResponse,
  GradeExportOptions,
  GradeExportOutputFile,
  GradeExportResponse,
  GradeInspectResult,
  MoeInspectResponse,
  TaskProgress,
  ValidationConfig,
  ValidationResult,
} from '../shared/types';
import type { BrowserFilePayload, BrowserWorkerResponse } from './browserWorker';

const CONFIG_STORAGE_KEY = 'saaa-roster-validator:config:v1';

const virtualFiles = new Map<string, File>();
let fileSeq = 0;

function registerVirtualFile(file: File): string {
  fileSeq++;
  const key = `browser://${fileSeq}/${file.name}`;
  virtualFiles.set(key, file);
  return key;
}

async function readVirtualFileBytes(filePath: string): Promise<Uint8Array> {
  const file = virtualFiles.get(filePath);
  if (!file) {
    throw new Error(`找不到瀏覽器快取檔案「${filePath.split(/[\\/]/).pop()}」，請重新選取檔案後再試。`);
  }
  const buf = await file.arrayBuffer();
  return new Uint8Array(buf);
}

async function resolveOptionalMoeFile(
  moePath: string | null
): Promise<BrowserFilePayload | undefined> {
  if (!moePath) return undefined;
  const file = virtualFiles.get(moePath);
  if (!file) return undefined;
  return {
    filePath: moePath,
    data: new Uint8Array(await file.arrayBuffer()),
  };
}

function triggerDownload(bytes: Uint8Array, fileName: string, mimeType?: string): void {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy], {
    type:
      mimeType ??
      (fileName.endsWith('.zip')
        ? 'application/zip'
        : fileName.endsWith('.json')
          ? 'application/json;charset=utf-8'
          : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'),
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.style.display = 'none';
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }, 1000);
}

function pickFilesViaInput(accept: string, multiple: boolean): Promise<File[]> {
  return new Promise((resolve) => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = accept;
    input.multiple = multiple;
    input.style.display = 'none';
    document.body.appendChild(input);

    let settled = false;
    const cleanup = (files: File[]) => {
      if (settled) return;
      settled = true;
      window.removeEventListener('focus', onWindowFocus);
      if (input.parentNode) input.parentNode.removeChild(input);
      resolve(files);
    };

    const onWindowFocus = () => {
      setTimeout(() => {
        if (!settled) {
          const picked = input.files ? Array.from(input.files) : [];
          cleanup(picked);
        }
      }, 350);
    };

    input.addEventListener('change', () => {
      cleanup(input.files ? Array.from(input.files) : []);
    });

    input.addEventListener('cancel', () => {
      cleanup([]);
    });

    window.addEventListener('focus', onWindowFocus);
    input.click();
  });
}

let workerInstance: Worker | null = null;
let workerReqSeq = 0;
const pendingRequests = new Map<
  number,
  { resolve: (value: unknown) => void; reject: (reason?: unknown) => void }
>();
const progressListeners = new Set<(progress: TaskProgress) => void>();

function getWorker(): Worker {
  if (!workerInstance) {
    workerInstance = new Worker(new URL('./browserWorker.ts', import.meta.url), {
      type: 'module',
    });
    workerInstance.onmessage = (event: MessageEvent<BrowserWorkerResponse>) => {
      const msg = event.data;
      if (msg.type === 'progress') {
        for (const listener of progressListeners) {
          listener(msg.progress);
        }
        return;
      }
      const pending = pendingRequests.get(msg.id);
      if (!pending) return;
      pendingRequests.delete(msg.id);
      if (msg.type === 'result') {
        pending.resolve(msg.result);
      } else {
        pending.reject(new Error(msg.error));
      }
    };
    workerInstance.onerror = (err) => {
      for (const [, pending] of pendingRequests) {
        pending.reject(new Error(err.message || '瀏覽器背景執行緒發生錯誤'));
      }
      pendingRequests.clear();
    };
  }
  return workerInstance;
}

function callWorker<T>(action: string, payload: unknown): Promise<T> {
  return new Promise((resolve, reject) => {
    const id = ++workerReqSeq;
    pendingRequests.set(id, {
      resolve: (val) => resolve(val as T),
      reject,
    });
    getWorker().postMessage({ id, action, payload });
  });
}

function loadBrowserConfig(): ValidationConfig {
  try {
    const raw = localStorage.getItem(CONFIG_STORAGE_KEY);
    if (!raw) return DEFAULT_CONFIG;
    const parsed = JSON.parse(raw) as Partial<ValidationConfig>;
    const merged: ValidationConfig = { ...DEFAULT_CONFIG, ...parsed };
    // Virtual browser:// MOE paths do not survive page reloads
    if (merged.moeSchoolFilePath && !virtualFiles.has(merged.moeSchoolFilePath)) {
      merged.moeSchoolFilePath = null;
    }
    return merged;
  } catch {
    return DEFAULT_CONFIG;
  }
}

function saveBrowserConfig(config: ValidationConfig): ValidationConfig {
  try {
    const persistable: ValidationConfig = {
      ...config,
      moeSchoolFilePath: null,
    };
    localStorage.setItem(CONFIG_STORAGE_KEY, JSON.stringify(persistable));
  } catch {
    // Ignore storage quota errors
  }
  return config;
}

export function createBrowserDesktopApi(): DesktopApi {
  let latestConfig = loadBrowserConfig();

  return {
    isWebMode: true,

    getPathForFile: (file: File) => registerVirtualFile(file),

    loadConfig: async () => loadBrowserConfig(),

    saveConfig: async (config: ValidationConfig) => {
      latestConfig = saveBrowserConfig(config);
      return latestConfig;
    },

    exportConfigJson: async (config: ValidationConfig) => {
      const json = JSON.stringify(config, null, 2);
      const bytes = new TextEncoder().encode(json);
      const fileName = `學力檢測設定_${config.year}.json`;
      triggerDownload(bytes, fileName, 'application/json;charset=utf-8');
      return { canceled: false, outputPath: fileName };
    },

    importConfigJson: async () => {
      const files = await pickFilesViaInput('.json', false);
      if (files.length === 0) return { canceled: true };
      try {
        const text = await files[0].text();
        const imported = JSON.parse(text) as Partial<ValidationConfig>;
        const merged = { ...DEFAULT_CONFIG, ...imported, moeSchoolFilePath: null };
        saveBrowserConfig(merged);
        latestConfig = merged;
        return { canceled: false, config: merged };
      } catch (err) {
        return {
          canceled: false,
          error: err instanceof Error ? err.message : '無法讀取設定檔',
        };
      }
    },

    openExcelDialog: async () => {
      const files = await pickFilesViaInput('.xlsx,.xls', false);
      if (files.length === 0) return null;
      return registerVirtualFile(files[0]);
    },

    openExcelFilesDialog: async () => {
      const files = await pickFilesViaInput('.xlsx,.xls', true);
      return files.map(registerVirtualFile);
    },

    openMoeDialog: async () => {
      const files = await pickFilesViaInput('.csv,.xlsx', false);
      if (files.length === 0) return null;
      return registerVirtualFile(files[0]);
    },

    inspectMoeFile: async (filePath: string) => {
      try {
        const data = await readVirtualFileBytes(filePath);
        return await callWorker<MoeInspectResponse>('inspectMoe', { filePath, data });
      } catch (err) {
        return {
          ok: false,
          count: 0,
          sample: [],
          error: err instanceof Error ? err.message : '無法讀取學校代碼表',
        };
      }
    },

    runValidation: async (filePath: string, config: ValidationConfig) => {
      latestConfig = config;
      const [data, moeFile] = await Promise.all([
        readVirtualFileBytes(filePath),
        resolveOptionalMoeFile(config.moeSchoolFilePath),
      ]);
      return callWorker<ValidationResult>('runValidation', { filePath, data, config, moeFile });
    },

    runRosterValidation: async (filePath: string, config: ValidationConfig) => {
      latestConfig = config;
      const [data, moeFile] = await Promise.all([
        readVirtualFileBytes(filePath),
        resolveOptionalMoeFile(config.moeSchoolFilePath),
      ]);
      return callWorker<ValidationResult>('runRoster', { filePath, data, config, moeFile });
    },

    runEmailValidation: async (filePath: string, config: ValidationConfig) => {
      latestConfig = config;
      const [data, moeFile] = await Promise.all([
        readVirtualFileBytes(filePath),
        resolveOptionalMoeFile(config.moeSchoolFilePath),
      ]);
      return callWorker<ValidationResult>('runEmail', { filePath, data, config, moeFile });
    },

    runCrossValidation: async (
      rosterPath: string,
      emailPath: string,
      config: ValidationConfig
    ) => {
      latestConfig = config;
      const [rosterData, emailData, moeFile] = await Promise.all([
        readVirtualFileBytes(rosterPath),
        readVirtualFileBytes(emailPath),
        resolveOptionalMoeFile(config.moeSchoolFilePath),
      ]);
      return callWorker<ValidationResult>('runCross', {
        rosterPath,
        rosterData,
        emailPath,
        emailData,
        config,
        moeFile,
      });
    },

    runBatchValidation: async (
      filePaths: string[],
      mode: 'roster' | 'email',
      config: ValidationConfig
    ) => {
      latestConfig = config;
      const [items, moeFile] = await Promise.all([
        Promise.all(
          filePaths.map(async (fp) => ({
            filePath: fp,
            data: await readVirtualFileBytes(fp),
          }))
        ),
        resolveOptionalMoeFile(config.moeSchoolFilePath),
      ]);
      return callWorker<BatchValidationItem[]>('runBatch', { items, mode, config, moeFile });
    },

    exportHighlighted: async (result: ValidationResult, targetSourcePath?: string) => {
      const sourcePath = targetSourcePath ?? result.filePath;
      try {
        const data = await readVirtualFileBytes(sourcePath);
        const res = await callWorker<{ fileName: string; bytes: Uint8Array }>(
          'exportHighlighted',
          { sourcePath, data, result }
        );
        triggerDownload(res.bytes, res.fileName);
        return { canceled: false, outputPath: res.fileName } satisfies ExportResponse;
      } catch (err) {
        return {
          canceled: false,
          error: err instanceof Error ? err.message : '匯出失敗',
        } satisfies ExportResponse;
      }
    },

    applyLeadingZeroFixes: async (sourcePath, fixes) => {
      try {
        const data = await readVirtualFileBytes(sourcePath);
        const res = await callWorker<{
          fileName: string;
          bytes: Uint8Array;
          appliedCount: number;
        }>('applyFixes', { sourcePath, data, fixes, config: latestConfig });

        triggerDownload(res.bytes, res.fileName);
        const fixedCopy = new Uint8Array(res.bytes.byteLength);
        fixedCopy.set(res.bytes);
        const fixedFile = new File([fixedCopy], res.fileName, {
          type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        });
        const virtualKey = registerVirtualFile(fixedFile);

        return {
          canceled: false,
          outputPath: virtualKey,
          fixedCount: res.appliedCount,
        } satisfies FixApplyResponse;
      } catch (err) {
        return {
          canceled: false,
          error: err instanceof Error ? err.message : '寫入失敗',
        } satisfies FixApplyResponse;
      }
    },

    exportBatchHighlighted: async (items) => {
      try {
        const payloadItems = await Promise.all(
          items.map(async (it) => ({
            sourcePath: it.sourcePath,
            data: await readVirtualFileBytes(it.sourcePath),
            result: it.result,
          }))
        );
        const res = await callWorker<{
          fileName: string;
          bytes: Uint8Array;
          exportedCount: number;
        }>('exportBatchHighlighted', { items: payloadItems });

        triggerDownload(res.bytes, res.fileName, 'application/zip');
        return {
          canceled: false,
          exportedCount: res.exportedCount,
          outputDir: res.fileName,
        } satisfies BatchExportResponse;
      } catch (err) {
        return {
          canceled: false,
          error: err instanceof Error ? err.message : '批次匯出失敗',
        } satisfies BatchExportResponse;
      }
    },

    inspectFilesByGrade: async (filePaths: string[], config: ValidationConfig) => {
      latestConfig = config;
      const files = await Promise.all(
        filePaths.map(async (fp) => ({
          filePath: fp,
          data: await readVirtualFileBytes(fp),
        }))
      );
      return callWorker<GradeInspectResult>('inspectByGrade', { files, config });
    },

    exportFilesByGrade: async (options: GradeExportOptions, config: ValidationConfig) => {
      latestConfig = config;
      try {
        const files = await Promise.all(
          options.filePaths.map(async (fp) => ({
            filePath: fp,
            data: await readVirtualFileBytes(fp),
          }))
        );
        const res = await callWorker<{
          downloadFileName: string;
          downloadBytes: Uint8Array;
          files: (GradeExportOutputFile & { bytes: Uint8Array })[];
          emailFileName?: string;
        }>('exportByGrade', { options, files, config });

        if (!res.downloadFileName || res.files.length === 0) {
          return {
            canceled: false,
            error: '沒有符合條件的資料列可匯出',
          } satisfies GradeExportResponse;
        }

        triggerDownload(res.downloadBytes, res.downloadFileName);

        const registeredFiles: GradeExportOutputFile[] = res.files.map((f) => {
          const copy = new Uint8Array(f.bytes.byteLength);
          copy.set(f.bytes);
          const fileObj = new File([copy], f.fileName, {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          });
          const virtualPath = registerVirtualFile(fileObj);
          return {
            gradeKey: f.gradeKey,
            label: f.label,
            filePath: virtualPath,
            fileName: f.fileName,
            rowCount: f.rowCount,
          };
        });

        return {
          canceled: false,
          files: registeredFiles,
          emailOutputPath: res.emailFileName,
        } satisfies GradeExportResponse;
      } catch (err) {
        return {
          canceled: false,
          error: err instanceof Error ? err.message : '匯出失敗',
        } satisfies GradeExportResponse;
      }
    },

    onTaskProgress: (callback: (progress: TaskProgress) => void) => {
      progressListeners.add(callback);
      return () => {
        progressListeners.delete(callback);
      };
    },

    showItemInFolder: async () => {
      // No-op in browser mode
    },
  };
}

export function installBrowserApiIfNeeded(): void {
  if (typeof window !== 'undefined' && !window.api) {
    (window as unknown as { api: DesktopApi }).api = createBrowserDesktopApi();
  }
}
