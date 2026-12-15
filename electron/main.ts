import fs from 'node:fs';
import path from 'node:path';
import { Worker } from 'node:worker_threads';
import { app, BrowserWindow, dialog, ipcMain, shell } from 'electron';
import { DEFAULT_CONFIG } from '../src/shared/defaultConfig';
import type {
  BatchExportResponse,
  BatchValidationItem,
  ExportResponse,
  FixApplyResponse,
  GradeExportOptions,
  GradeExportOutputFile,
  GradeExportResponse,
  GradeInspectResult,
  LeadingZeroFixCandidate,
  MoeInspectResponse,
  ValidationConfig,
  ValidationResult,
} from '../src/shared/types';
import type { WorkerRequest, WorkerResponse } from './worker';

let mainWindow: BrowserWindow | null = null;
let worker: Worker | null = null;
let nextJobId = 1;
const pendingJobs = new Map<
  number,
  { resolve: (val: unknown) => void; reject: (err: Error) => void }
>();

function ensureWorker(): Worker {
  if (worker) return worker;

  const w = new Worker(path.join(__dirname, 'worker.cjs'));
  w.on('message', (msg: WorkerResponse) => {
    if (msg.type === 'progress') {
      mainWindow?.webContents.send('task:progress', msg.progress);
      return;
    }
    const job = pendingJobs.get(msg.id);
    if (!job) return;
    pendingJobs.delete(msg.id);
    if (msg.type === 'result') {
      job.resolve(msg.result);
    } else {
      job.reject(new Error(msg.error));
    }
  });
  w.on('error', (err) => {
    for (const job of pendingJobs.values()) {
      job.reject(err instanceof Error ? err : new Error(String(err)));
    }
    pendingJobs.clear();
    worker = null;
  });
  w.on('exit', () => {
    for (const job of pendingJobs.values()) {
      job.reject(new Error('背景工作執行緒意外結束'));
    }
    pendingJobs.clear();
    worker = null;
  });

  worker = w;
  return w;
}

function runInWorker<T>(method: string, ...args: unknown[]): Promise<T> {
  const w = ensureWorker();
  const id = nextJobId++;
  return new Promise<T>((resolve, reject) => {
    pendingJobs.set(id, {
      resolve: (val) => resolve(val as T),
      reject,
    });
    const req: WorkerRequest = { id, method, args };
    w.postMessage(req);
  });
}

function getConfigPath(): string {
  return path.join(app.getPath('userData'), 'config.json');
}

function readStoredConfig(): ValidationConfig {
  try {
    const raw = fs.readFileSync(getConfigPath(), 'utf-8');
    const parsed = JSON.parse(raw) as Partial<ValidationConfig>;
    return { ...DEFAULT_CONFIG, ...parsed };
  } catch {
    return { ...DEFAULT_CONFIG };
  }
}

function writeStoredConfig(config: ValidationConfig): void {
  const dir = path.dirname(getConfigPath());
  fs.mkdirSync(dir, { recursive: true });
  fs.writeFileSync(getConfigPath(), JSON.stringify(config, null, 2), 'utf-8');
}

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1280,
    height: 860,
    minWidth: 1024,
    minHeight: 700,
    title: '學力檢測名冊檢核工具',
    backgroundColor: '#f8fafc',
    webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
    },
  });

  const devUrl = process.env.VITE_DEV_SERVER_URL;
  if (devUrl) {
    void mainWindow.loadURL(devUrl);
  } else {
    void mainWindow.loadFile(path.join(__dirname, '../dist-renderer/index.html'));
  }

  mainWindow.on('closed', () => {
    mainWindow = null;
  });
}

function registerIpcHandlers() {
  ipcMain.handle('config:load', () => {
    return readStoredConfig();
  });

  ipcMain.handle('config:save', (_event, config: ValidationConfig) => {
    writeStoredConfig(config);
    return config;
  });

  ipcMain.handle('config:exportJson', async (_event, config: ValidationConfig) => {
    const res = await dialog.showSaveDialog({
      title: '匯出檢核設定檔',
      defaultPath: `學力檢測檢核設定_${config.year}年.json`,
      filters: [{ name: 'JSON 設定檔', extensions: ['json'] }],
    });
    if (res.canceled || !res.filePath) {
      return { canceled: true };
    }
    fs.writeFileSync(res.filePath, JSON.stringify(config, null, 2), 'utf-8');
    return { canceled: false, outputPath: res.filePath };
  });

  ipcMain.handle('config:importJson', async () => {
    const res = await dialog.showOpenDialog({
      title: '匯入檢核設定檔',
      properties: ['openFile'],
      filters: [{ name: 'JSON 設定檔', extensions: ['json'] }],
    });
    if (res.canceled || res.filePaths.length === 0) {
      return { canceled: true };
    }
    try {
      const raw = fs.readFileSync(res.filePaths[0], 'utf-8');
      const parsed = JSON.parse(raw) as Partial<ValidationConfig>;
      const merged: ValidationConfig = { ...DEFAULT_CONFIG, ...parsed };
      writeStoredConfig(merged);
      return { canceled: false, config: merged };
    } catch (err) {
      return {
        canceled: false,
        error: err instanceof Error ? err.message : '無法讀取設定檔',
      };
    }
  });

  ipcMain.handle('dialog:openExcel', async () => {
    const res = await dialog.showOpenDialog({
      title: '選擇 Excel 檔案',
      properties: ['openFile'],
      filters: [{ name: 'Excel 活頁簿', extensions: ['xlsx', 'xls'] }],
    });
    if (res.canceled || res.filePaths.length === 0) return null;
    return res.filePaths[0];
  });

  ipcMain.handle('dialog:openExcelFiles', async () => {
    const res = await dialog.showOpenDialog({
      title: '選擇一個或多個 Excel 檔案（可複選批次檢核）',
      properties: ['openFile', 'multiSelections'],
      filters: [{ name: 'Excel 活頁簿', extensions: ['xlsx', 'xls'] }],
    });
    if (res.canceled) return [];
    return res.filePaths;
  });

  ipcMain.handle('dialog:openMoeFile', async () => {
    const res = await dialog.showOpenDialog({
      title: '選擇教育部學校代碼表 (.xlsx / .csv)',
      properties: ['openFile'],
      filters: [{ name: '學校代碼表', extensions: ['xlsx', 'csv'] }],
    });
    if (res.canceled || res.filePaths.length === 0) return null;
    return res.filePaths[0];
  });

  ipcMain.handle('moe:inspect', (_event, filePath: string) => {
    return runInWorker<MoeInspectResponse>('moe:inspect', filePath);
  });

  ipcMain.handle('validator:run', (_event, filePath: string, config: ValidationConfig) => {
    return runInWorker<ValidationResult>('validator:run', filePath, config);
  });

  ipcMain.handle('validator:runRoster', (_event, filePath: string, config: ValidationConfig) => {
    return runInWorker<ValidationResult>('validator:runRoster', filePath, config);
  });

  ipcMain.handle('validator:runEmail', (_event, filePath: string, config: ValidationConfig) => {
    return runInWorker<ValidationResult>('validator:runEmail', filePath, config);
  });

  ipcMain.handle(
    'validator:runCross',
    (_event, rosterPath: string, emailPath: string, config: ValidationConfig) => {
      return runInWorker<ValidationResult>('validator:runCross', rosterPath, emailPath, config);
    }
  );

  ipcMain.handle(
    'validator:runBatch',
    (_event, filePaths: string[], mode: 'roster' | 'email', config: ValidationConfig) => {
      return runInWorker<BatchValidationItem[]>('validator:runBatch', filePaths, mode, config);
    }
  );

  ipcMain.handle(
    'exporter:exportHighlighted',
    async (
      _event,
      result: ValidationResult,
      targetSourcePath?: string
    ): Promise<ExportResponse> => {
      const sourcePath = targetSourcePath ?? result.filePath;
      const parsed = path.parse(sourcePath);
      const defaultPath = path.join(parsed.dir, `${parsed.name}_檢核標色退件版.xlsx`);
      const saveRes = await dialog.showSaveDialog({
        title: '儲存原檔標色退件版 Excel',
        defaultPath,
        filters: [{ name: 'Excel 活頁簿', extensions: ['xlsx'] }],
      });

      if (saveRes.canceled || !saveRes.filePath) {
        return { canceled: true };
      }

      try {
        await runInWorker<boolean>('exporter:exportHighlighted', sourcePath, saveRes.filePath, result);
        return { canceled: false, outputPath: saveRes.filePath };
      } catch (err) {
        return {
          canceled: false,
          error: err instanceof Error ? err.message : '匯出失敗',
        };
      }
    }
  );

  ipcMain.handle(
    'exporter:applyLeadingZeroFixes',
    async (
      _event,
      sourcePath: string,
      fixes: LeadingZeroFixCandidate[]
    ): Promise<FixApplyResponse> => {
      const parsed = path.parse(sourcePath);
      const defaultPath = path.join(parsed.dir, `${parsed.name}_已補零修正版.xlsx`);
      const saveRes = await dialog.showSaveDialog({
        title: '另存已修正的 Excel 檔案',
        defaultPath,
        filters: [{ name: 'Excel 活頁簿', extensions: ['xlsx'] }],
      });

      if (saveRes.canceled || !saveRes.filePath) {
        return { canceled: true };
      }

      try {
        const fixedCount = await runInWorker<number>(
          'exporter:applyLeadingZeroFixes',
          sourcePath,
          saveRes.filePath,
          fixes
        );
        return { canceled: false, outputPath: saveRes.filePath, fixedCount };
      } catch (err) {
        return {
          canceled: false,
          error: err instanceof Error ? err.message : '修正存檔失敗',
        };
      }
    }
  );

  ipcMain.handle(
    'exporter:exportBatchHighlighted',
    async (
      _event,
      items: { sourcePath: string; result: ValidationResult }[]
    ): Promise<BatchExportResponse> => {
      const folderRes = await dialog.showOpenDialog({
        title: '選擇批次匯出標色退件版的目標資料夾',
        properties: ['openDirectory', 'createDirectory'],
      });
      if (folderRes.canceled || folderRes.filePaths.length === 0) {
        return { canceled: true };
      }
      try {
        const outputDir = folderRes.filePaths[0];
        const exportedCount = await runInWorker<number>(
          'exporter:exportBatchHighlighted',
          items,
          outputDir
        );
        return { canceled: false, outputDir, exportedCount };
      } catch (err) {
        return {
          canceled: false,
          error: err instanceof Error ? err.message : '批次匯出失敗',
        };
      }
    }
  );

  ipcMain.handle(
    'gradeTool:inspect',
    (_event, filePaths: string[], config: ValidationConfig) => {
      return runInWorker<GradeInspectResult>('gradeTool:inspect', filePaths, config);
    }
  );

  ipcMain.handle(
    'gradeTool:export',
    async (
      _event,
      options: GradeExportOptions,
      config: ValidationConfig
    ): Promise<GradeExportResponse> => {
      const folderRes = await dialog.showOpenDialog({
        title: '選擇輸出各年級 Excel 檔案的目標資料夾',
        properties: ['openDirectory', 'createDirectory'],
      });
      if (folderRes.canceled || folderRes.filePaths.length === 0) {
        return { canceled: true };
      }
      try {
        const outputDir = folderRes.filePaths[0];
        const res = await runInWorker<{ files: GradeExportOutputFile[]; emailOutputPath?: string }>(
          'gradeTool:export',
          options,
          outputDir,
          config
        );
        return {
          canceled: false,
          outputDir,
          files: res.files,
          emailOutputPath: res.emailOutputPath,
        };
      } catch (err) {
        return {
          canceled: false,
          error: err instanceof Error ? err.message : '切割／合併匯出失敗',
        };
      }
    }
  );

  ipcMain.handle('shell:showItemInFolder', (_event, targetPath: string) => {
    try {
      if (fs.existsSync(targetPath) && fs.statSync(targetPath).isDirectory()) {
        void shell.openPath(targetPath);
        return;
      }
    } catch {
      // Fallback to showItemInFolder
    }
    shell.showItemInFolder(targetPath);
  });
}

void app.whenReady().then(() => {
  registerIpcHandlers();
  createWindow();

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) {
      createWindow();
    }
  });
});

app.on('window-all-closed', () => {
  if (worker) {
    void worker.terminate();
    worker = null;
  }
  if (process.platform !== 'darwin') {
    app.quit();
  }
});
