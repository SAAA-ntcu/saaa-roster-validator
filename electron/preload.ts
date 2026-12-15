import { contextBridge, ipcRenderer, webUtils } from 'electron';
import type {
  BatchExportResponse,
  BatchValidationItem,
  ExportResponse,
  FixApplyResponse,
  GradeExportOptions,
  GradeExportResponse,
  GradeInspectResult,
  LeadingZeroFixCandidate,
  MoeInspectResponse,
  TaskProgress,
  ValidationConfig,
  ValidationResult,
} from '../src/shared/types';

export interface DesktopApi {
  isWebMode?: boolean;
  getPathForFile: (file: File) => string;
  loadConfig: () => Promise<ValidationConfig>;
  saveConfig: (config: ValidationConfig) => Promise<ValidationConfig>;
  exportConfigJson: (config: ValidationConfig) => Promise<{ canceled: boolean; outputPath?: string }>;
  importConfigJson: () => Promise<{ canceled: boolean; config?: ValidationConfig; error?: string }>;
  openExcelDialog: () => Promise<string | null>;
  openExcelFilesDialog: () => Promise<string[]>;
  openMoeDialog: () => Promise<string | null>;
  inspectMoeFile: (filePath: string) => Promise<MoeInspectResponse>;
  runValidation: (filePath: string, config: ValidationConfig) => Promise<ValidationResult>;
  runRosterValidation: (filePath: string, config: ValidationConfig) => Promise<ValidationResult>;
  runEmailValidation: (filePath: string, config: ValidationConfig) => Promise<ValidationResult>;
  runCrossValidation: (
    rosterPath: string,
    emailPath: string,
    config: ValidationConfig
  ) => Promise<ValidationResult>;
  runBatchValidation: (
    filePaths: string[],
    mode: 'roster' | 'email',
    config: ValidationConfig
  ) => Promise<BatchValidationItem[]>;
  exportHighlighted: (result: ValidationResult, targetSourcePath?: string) => Promise<ExportResponse>;
  applyLeadingZeroFixes: (
    sourcePath: string,
    fixes: LeadingZeroFixCandidate[]
  ) => Promise<FixApplyResponse>;
  exportBatchHighlighted: (
    items: { sourcePath: string; result: ValidationResult }[]
  ) => Promise<BatchExportResponse>;
  inspectFilesByGrade: (
    filePaths: string[],
    config: ValidationConfig
  ) => Promise<GradeInspectResult>;
  exportFilesByGrade: (
    options: GradeExportOptions,
    config: ValidationConfig
  ) => Promise<GradeExportResponse>;
  onTaskProgress: (callback: (progress: TaskProgress) => void) => () => void;
  showItemInFolder: (targetPath: string) => Promise<void>;
}

const api: DesktopApi = {
  getPathForFile: (file) => webUtils.getPathForFile(file),
  loadConfig: () => ipcRenderer.invoke('config:load'),
  saveConfig: (config) => ipcRenderer.invoke('config:save', config),
  exportConfigJson: (config) => ipcRenderer.invoke('config:exportJson', config),
  importConfigJson: () => ipcRenderer.invoke('config:importJson'),
  openExcelDialog: () => ipcRenderer.invoke('dialog:openExcel'),
  openExcelFilesDialog: () => ipcRenderer.invoke('dialog:openExcelFiles'),
  openMoeDialog: () => ipcRenderer.invoke('dialog:openMoeFile'),
  inspectMoeFile: (filePath) => ipcRenderer.invoke('moe:inspect', filePath),
  runValidation: (filePath, config) => ipcRenderer.invoke('validator:run', filePath, config),
  runRosterValidation: (filePath, config) => ipcRenderer.invoke('validator:runRoster', filePath, config),
  runEmailValidation: (filePath, config) => ipcRenderer.invoke('validator:runEmail', filePath, config),
  runCrossValidation: (rosterPath, emailPath, config) =>
    ipcRenderer.invoke('validator:runCross', rosterPath, emailPath, config),
  runBatchValidation: (filePaths, mode, config) =>
    ipcRenderer.invoke('validator:runBatch', filePaths, mode, config),
  exportHighlighted: (result, targetSourcePath) =>
    ipcRenderer.invoke('exporter:exportHighlighted', result, targetSourcePath),
  applyLeadingZeroFixes: (sourcePath, fixes) =>
    ipcRenderer.invoke('exporter:applyLeadingZeroFixes', sourcePath, fixes),
  exportBatchHighlighted: (items) =>
    ipcRenderer.invoke('exporter:exportBatchHighlighted', items),
  inspectFilesByGrade: (filePaths, config) =>
    ipcRenderer.invoke('gradeTool:inspect', filePaths, config),
  exportFilesByGrade: (options, config) =>
    ipcRenderer.invoke('gradeTool:export', options, config),
  onTaskProgress: (callback) => {
    const listener = (_event: Electron.IpcRendererEvent, progress: TaskProgress) => {
      callback(progress);
    };
    ipcRenderer.on('task:progress', listener);
    return () => {
      ipcRenderer.removeListener('task:progress', listener);
    };
  },
  showItemInFolder: (targetPath) => ipcRenderer.invoke('shell:showItemInFolder', targetPath),
};

contextBridge.exposeInMainWorld('api', api);
