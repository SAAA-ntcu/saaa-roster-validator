import React, { useEffect, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Download,
  FileDown,
  FolderOpen,
  GitCompare,
  Layers,
  Mail,
  Scissors,
  ShieldCheck,
  SlidersHorizontal,
  Users,
  XCircle,
} from 'lucide-react';
import { DEFAULT_CONFIG } from '../shared/defaultConfig';
import type {
  MoeInspectResponse,
  TaskProgress,
  ValidationConfig,
  ValidationMode,
  ValidationResult,
} from '../shared/types';
import { ConfigPanel } from './components/ConfigPanel';
import { DropZone } from './components/DropZone';
import { ExportBar } from './components/ExportBar';
import { GradeMergePanel } from './components/GradeMergePanel';
import { GradeSplitPanel } from './components/GradeSplitPanel';
import { IssueTable } from './components/IssueTable';
import { LeadingZeroFixBanner } from './components/LeadingZeroFixBanner';
import { SummaryCards } from './components/SummaryCards';

interface BatchEntry {
  filePath: string;
  fileName: string;
  result?: ValidationResult;
  error?: string;
}

const MODE_TABS: { id: ValidationMode; label: string; desc: string; icon: React.ReactNode }[] = [
  {
    id: 'roster',
    label: '學生名冊檢核',
    desc: '獨立檢核學生名冊 (A–U 欄)，支援多檔批次掃描',
    icon: <Users className="w-4 h-4" />,
  },
  {
    id: 'email',
    label: '校管理者 Email 檢核',
    desc: '獨立檢核管理者名單 (A–E 欄＋公務網域)，支援多檔批次',
    icon: <Mail className="w-4 h-4" />,
  },
  {
    id: 'cross',
    label: '名冊 ↔ Email 跨檔核對',
    desc: '比對名冊與管理者（分開兩檔或同檔）',
    icon: <GitCompare className="w-4 h-4" />,
  },
  {
    id: 'grade_split',
    label: '依年級分割',
    desc: '混年級單檔依年級拆成多份 Excel',
    icon: <Scissors className="w-4 h-4" />,
  },
  {
    id: 'grade_merge',
    label: '多校檔案合併',
    desc: '多校檔案依年級或全部彙整成總表',
    icon: <Layers className="w-4 h-4" />,
  },
];

export default function App() {
  const [config, setConfig] = useState<ValidationConfig>(DEFAULT_CONFIG);
  const [showConfig, setShowConfig] = useState(true);
  const [mode, setMode] = useState<ValidationMode>('roster');
  const [moeStatus, setMoeStatus] = useState<MoeInspectResponse | null>(null);

  const [rosterPath, setRosterPath] = useState<string | null>(null);
  const [emailPath, setEmailPath] = useState<string | null>(null);

  const [batchEntries, setBatchEntries] = useState<BatchEntry[]>([]);
  const [activeBatchIdx, setActiveBatchIdx] = useState<number>(0);
  const [batchExportMsg, setBatchExportMsg] = useState<string | null>(null);
  const [batchExportDir, setBatchExportDir] = useState<string | null>(null);

  const [isValidating, setIsValidating] = useState(false);
  const [progress, setProgress] = useState<TaskProgress | null>(null);
  const [validationError, setValidationError] = useState<string | null>(null);
  const [result, setResult] = useState<ValidationResult | null>(null);
  const [isExporting, setIsExporting] = useState(false);
  const [lastExportPath, setLastExportPath] = useState<string | null>(null);
  const [exportError, setExportError] = useState<string | null>(null);

  const isWebMode = Boolean(window.api.isWebMode);

  useEffect(() => {
    void (async () => {
      const loaded = await window.api.loadConfig();
      setConfig(loaded);
      if (loaded.moeSchoolFilePath) {
        const status = await window.api.inspectMoeFile(loaded.moeSchoolFilePath);
        setMoeStatus(status);
      }
    })();
    const unsub = window.api.onTaskProgress((p) => {
      setProgress(p);
    });
    return unsub;
  }, []);

  const updateConfig = async (next: ValidationConfig) => {
    setConfig(next);
    await window.api.saveConfig(next);
  };

  const runBatchSingleMode = async (
    paths: string[],
    targetMode: 'roster' | 'email',
    activeConfig: ValidationConfig
  ) => {
    if (paths.length === 0) return;
    setIsValidating(true);
    setProgress(null);
    setValidationError(null);
    setLastExportPath(null);
    setExportError(null);
    setBatchExportMsg(null);
    setBatchExportDir(null);

    if (targetMode === 'roster') setRosterPath(paths[0]);
    else setEmailPath(paths[0]);

    try {
      const entries = await window.api.runBatchValidation(paths, targetMode, activeConfig);
      setBatchEntries(entries);
      setActiveBatchIdx(0);

      const first = entries[0];
      if (first?.result) {
        setResult(first.result);
        setValidationError(null);
      } else if (first?.error) {
        setResult(null);
        setValidationError(first.error);
      }
    } catch (err) {
      setValidationError(err instanceof Error ? err.message : '批次檢核過程發生未知錯誤');
      setResult(null);
    } finally {
      setIsValidating(false);
      setProgress(null);
    }
  };

  const runCross = async (
    rPath: string,
    ePath: string,
    activeConfig: ValidationConfig
  ) => {
    setIsValidating(true);
    setValidationError(null);
    setLastExportPath(null);
    setExportError(null);
    setBatchEntries([]);
    try {
      const res = await window.api.runCrossValidation(rPath, ePath, activeConfig);
      setResult(res);
    } catch (err) {
      setValidationError(err instanceof Error ? err.message : '跨檔檢核過程發生未知錯誤');
      setResult(null);
    } finally {
      setIsValidating(false);
    }
  };

  const handleModeSwitch = (nextMode: ValidationMode) => {
    setMode(nextMode);
    setValidationError(null);
    setLastExportPath(null);
    setExportError(null);
    setBatchEntries([]);
    setBatchExportMsg(null);
    setBatchExportDir(null);
    setResult(null);
  };

  const handleSelectBatchItem = (idx: number) => {
    setActiveBatchIdx(idx);
    setLastExportPath(null);
    setExportError(null);
    const entry = batchEntries[idx];
    if (entry?.result) {
      setResult(entry.result);
      setValidationError(null);
    } else {
      setResult(null);
      setValidationError(entry?.error ?? '檢核失敗');
    }
  };

  const handleBatchExportAbnormal = async () => {
    const targets = batchEntries
      .filter((e): e is BatchEntry & { result: ValidationResult } =>
        Boolean(e.result && (e.result.errorCount > 0 || e.result.warningCount > 0))
      )
      .map((e) => ({ sourcePath: e.filePath, result: e.result }));

    if (targets.length === 0) return;

    setIsExporting(true);
    setProgress(null);
    setBatchExportMsg(null);
    setBatchExportDir(null);
    try {
      const res = await window.api.exportBatchHighlighted(targets);
      if (!res.canceled) {
        if (res.error) {
          setBatchExportMsg(`批次匯出失敗：${res.error}`);
        } else if (res.outputDir) {
          setBatchExportDir(res.outputDir);
          setBatchExportMsg(
            isWebMode
              ? `已批次打包下載 ${res.exportedCount ?? targets.length} 份標色退件版（${res.outputDir}）`
              : `已批次匯出 ${res.exportedCount ?? targets.length} 份標色退件版`
          );
        }
      }
    } finally {
      setIsExporting(false);
      setProgress(null);
    }
  };

  const handleSelectMoeFile = async () => {
    const filePath = await window.api.openMoeDialog();
    if (!filePath) return;
    const status = await window.api.inspectMoeFile(filePath);
    setMoeStatus(status);
    await updateConfig({ ...config, moeSchoolFilePath: filePath });
  };

  const handleClearMoeFile = async () => {
    setMoeStatus(null);
    await updateConfig({ ...config, moeSchoolFilePath: null });
  };

  const handleExport = async (targetSourcePath?: string) => {
    if (!result) return;
    setIsExporting(true);
    setExportError(null);
    try {
      const res = await window.api.exportHighlighted(result, targetSourcePath);
      if (!res.canceled) {
        if (res.error) {
          setExportError(res.error);
        } else if (res.outputPath) {
          setLastExportPath(res.outputPath);
        }
      }
    } finally {
      setIsExporting(false);
    }
  };

  const handleImportConfig = async () => {
    const res = await window.api.importConfigJson();
    if (res.canceled) return;
    if (res.error) {
      alert(`匯入設定檔失敗：${res.error}`);
      return;
    }
    if (res.config) {
      setConfig(res.config);
      if (res.config.moeSchoolFilePath) {
        const status = await window.api.inspectMoeFile(res.config.moeSchoolFilePath);
        setMoeStatus(status);
      } else {
        setMoeStatus(null);
      }
    }
  };

  const handleReloadFixedFile = (fixedPath: string, target: 'primary' | 'secondary') => {
    if (mode === 'roster' || mode === 'email') {
      void runBatchSingleMode([fixedPath], mode, config);
    } else {
      const nextR = target === 'primary' ? fixedPath : rosterPath;
      const nextE = target === 'secondary' ? fixedPath : emailPath;
      if (target === 'primary') setRosterPath(fixedPath);
      if (target === 'secondary') setEmailPath(fixedPath);
      if (nextR && nextE) {
        void runCross(nextR, nextE, config);
      }
    }
  };

  const abnormalBatchCount = batchEntries.filter(
    (e) => e.result && (e.result.errorCount > 0 || e.result.warningCount > 0)
  ).length;
  const passedBatchCount = batchEntries.filter((e) => e.result && e.result.errorCount === 0).length;

  return (
    <div className="h-screen flex flex-col bg-slate-100 text-slate-900">
      {/* Header */}
      <header className="h-14 shrink-0 bg-white border-b border-slate-200 px-5 flex items-center justify-between">
        <div className="flex items-center gap-3">
          <div className="w-8 h-8 rounded-lg bg-indigo-600 text-white flex items-center justify-center">
            <ShieldCheck className="w-5 h-5" />
          </div>
          <div>
            <div className="flex items-center gap-2">
              <h1 className="text-sm font-bold text-slate-900">學力檢測名冊檢核工具</h1>
              <span className="px-2 py-0.5 rounded-full text-[11px] font-semibold bg-indigo-50 text-indigo-700 border border-indigo-200">
                {config.year} 年度設定
              </span>
            </div>
            <p className="text-[11px] text-slate-500">
              {isWebMode
                ? '網頁離線版 · 100% 瀏覽器本地運算，名冊檔案絕不上傳伺服器'
                : '離線桌面版 · 支援學生名冊與校管理者 Email 分離／批次檢核、一鍵修正與標色退件匯出'}
            </p>
          </div>
        </div>

        <div className="flex items-center gap-2">
          {isWebMode && (
            <a
              href="https://github.com/SAAA-ntcu/saaa-roster-validator/releases/latest"
              target="_blank"
              rel="noreferrer"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold border border-emerald-200 bg-emerald-50 text-emerald-800 hover:bg-emerald-100 transition"
            >
              <Download className="w-3.5 h-3.5" />
              Windows 免安裝版
            </a>
          )}
          <button
            type="button"
            onClick={() => setShowConfig((v) => !v)}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold border transition cursor-pointer ${
              showConfig
                ? 'bg-indigo-50 text-indigo-700 border-indigo-200'
                : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
            }`}
          >
            <SlidersHorizontal className="w-3.5 h-3.5" />
            {showConfig ? '隱藏檢核設定' : '開啟檢核設定'}
          </button>
        </div>
      </header>

      {/* Body */}
      <div className="flex-1 flex min-h-0">
        {showConfig && (
          <ConfigPanel
            config={config}
            moeStatus={moeStatus}
            onChange={(next) => void updateConfig(next)}
            onSelectMoeFile={() => void handleSelectMoeFile()}
            onClearMoeFile={() => void handleClearMoeFile()}
            onExportConfig={() => void window.api.exportConfigJson(config)}
            onImportConfig={() => void handleImportConfig()}
          />
        )}

        <main className="flex-1 overflow-y-auto p-5 space-y-4">
          {/* Mode Tabs */}
          <div className="grid grid-cols-2 md:grid-cols-3 xl:grid-cols-5 gap-2">
            {MODE_TABS.map((tab) => {
              const active = mode === tab.id;
              return (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => handleModeSwitch(tab.id)}
                  className={`text-left px-4 py-3 rounded-xl border transition cursor-pointer ${
                    active
                      ? 'bg-indigo-600 text-white border-indigo-600 shadow-xs'
                      : 'bg-white text-slate-700 border-slate-200 hover:border-indigo-300'
                  }`}
                >
                  <div className="flex items-center gap-2 text-xs font-bold">
                    {tab.icon}
                    <span>{tab.label}</span>
                  </div>
                  <div
                    className={`text-[11px] mt-1 ${
                      active ? 'text-indigo-100' : 'text-slate-500'
                    }`}
                  >
                    {tab.desc}
                  </div>
                </button>
              );
            })}
          </div>

          {/* Drop zones by mode */}
          {mode === 'roster' && (
            <DropZone
              multiple
              title={rosterPath ? '學生名冊檔案' : '拖曳「學生名冊」Excel 至此處（可一次多檔），或點擊選擇'}
              subtitle="只檢核學生名冊工作表（A–U 欄），支援單校多檔批次掃描"
              selectedFilePath={batchEntries.length === 1 ? batchEntries[0].filePath : rosterPath}
              selectedCount={batchEntries.length}
              isValidating={isValidating}
              onPickFile={() =>
                void window.api.openExcelFilesDialog().then((fps) => {
                  if (fps.length > 0) void runBatchSingleMode(fps, 'roster', config);
                })
              }
              onFileDropped={(fp) => void runBatchSingleMode([fp], 'roster', config)}
              onFilesDropped={(fps) => void runBatchSingleMode(fps, 'roster', config)}
              onRevalidate={() => {
                const fps = batchEntries.length > 0 ? batchEntries.map((e) => e.filePath) : rosterPath ? [rosterPath] : [];
                if (fps.length > 0) void runBatchSingleMode(fps, 'roster', config);
              }}
              onClear={() => {
                setRosterPath(null);
                setBatchEntries([]);
                setActiveBatchIdx(0);
                setResult(null);
                setValidationError(null);
                setLastExportPath(null);
                setExportError(null);
                setBatchExportMsg(null);
                setBatchExportDir(null);
              }}
            />
          )}

          {mode === 'email' && (
            <DropZone
              multiple
              title={emailPath ? '校管理者 Email 檔案' : '拖曳「校管理者 Email 列表」Excel 至此處（可一次多檔），或點擊選擇'}
              subtitle="檢核校碼、職稱、姓名與信箱網域（含各縣市教育網域與共用信箱檢查）"
              selectedFilePath={batchEntries.length === 1 ? batchEntries[0].filePath : emailPath}
              selectedCount={batchEntries.length}
              isValidating={isValidating}
              onPickFile={() =>
                void window.api.openExcelFilesDialog().then((fps) => {
                  if (fps.length > 0) void runBatchSingleMode(fps, 'email', config);
                })
              }
              onFileDropped={(fp) => void runBatchSingleMode([fp], 'email', config)}
              onFilesDropped={(fps) => void runBatchSingleMode(fps, 'email', config)}
              onRevalidate={() => {
                const fps = batchEntries.length > 0 ? batchEntries.map((e) => e.filePath) : emailPath ? [emailPath] : [];
                if (fps.length > 0) void runBatchSingleMode(fps, 'email', config);
              }}
              onClear={() => {
                setEmailPath(null);
                setBatchEntries([]);
                setActiveBatchIdx(0);
                setResult(null);
                setValidationError(null);
                setLastExportPath(null);
                setExportError(null);
                setBatchExportMsg(null);
                setBatchExportDir(null);
              }}
            />
          )}

          {mode === 'cross' && (
            <div className="space-y-3">
              <div className="grid grid-cols-1 lg:grid-cols-2 gap-3">
                <DropZone
                  compact
                  title={rosterPath ? '① 學生名冊檔案' : '① 選擇「學生名冊」Excel'}
                  subtitle="拖曳或選擇含有學生名冊的 .xlsx"
                  selectedFilePath={rosterPath}
                  isValidating={isValidating}
                  onPickFile={() =>
                    void window.api.openExcelDialog().then((fp) => {
                      if (!fp) return;
                      setRosterPath(fp);
                      if (emailPath) void runCross(fp, emailPath, config);
                    })
                  }
                  onFileDropped={(fp) => {
                    setRosterPath(fp);
                    if (emailPath) void runCross(fp, emailPath, config);
                  }}
                  onClear={() => {
                    setRosterPath(null);
                    setResult(null);
                    setValidationError(null);
                    setLastExportPath(null);
                    setExportError(null);
                  }}
                />
                <DropZone
                  compact
                  title={emailPath ? '② 校管理者 Email 檔案' : '② 選擇「校管理者 Email」Excel'}
                  subtitle="可選另一份檔案，或選同一份含兩表的活頁簿"
                  selectedFilePath={emailPath}
                  isValidating={isValidating}
                  onPickFile={() =>
                    void window.api.openExcelDialog().then((fp) => {
                      if (!fp) return;
                      setEmailPath(fp);
                      if (rosterPath) void runCross(rosterPath, fp, config);
                    })
                  }
                  onFileDropped={(fp) => {
                    setEmailPath(fp);
                    if (rosterPath) void runCross(rosterPath, fp, config);
                  }}
                  onClear={() => {
                    setEmailPath(null);
                    setResult(null);
                    setValidationError(null);
                    setLastExportPath(null);
                    setExportError(null);
                  }}
                />
              </div>
              {rosterPath && emailPath && (
                <div className="flex justify-end">
                  <button
                    type="button"
                    disabled={isValidating}
                    onClick={() => void runCross(rosterPath, emailPath, config)}
                    className="px-4 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-700 disabled:opacity-50 text-white text-xs font-semibold shadow-xs transition cursor-pointer"
                  >
                    {isValidating ? '跨檔檢核中...' : '依目前設定重新跨檔核對'}
                  </button>
                </div>
              )}
            </div>
          )}

          {mode === 'grade_split' && (
            <GradeSplitPanel
              config={config}
              onSendToRosterValidation={(paths) => {
                setMode('roster');
                void runBatchSingleMode(paths, 'roster', config);
              }}
            />
          )}

          {mode === 'grade_merge' && (
            <GradeMergePanel
              config={config}
              onSendToRosterValidation={(paths) => {
                setMode('roster');
                void runBatchSingleMode(paths, 'roster', config);
              }}
            />
          )}

          {mode !== 'grade_split' && mode !== 'grade_merge' && (isValidating || isExporting) && progress && (
            <div className="rounded-xl border border-indigo-200 bg-indigo-50/70 px-4 py-3 space-y-1.5">
              <div className="flex items-center justify-between text-xs font-semibold text-indigo-900">
                <span>
                  {progress.phase}：{progress.current} / {progress.total}
                  {progress.fileName ? `（${progress.fileName}）` : ''}
                </span>
                <span>{Math.round((progress.current / Math.max(1, progress.total)) * 100)}%</span>
              </div>
              <div className="w-full h-2 rounded-full bg-indigo-100 overflow-hidden">
                <div
                  className="h-full bg-indigo-600 transition-all duration-150"
                  style={{
                    width: `${Math.round((progress.current / Math.max(1, progress.total)) * 100)}%`,
                  }}
                />
              </div>
            </div>
          )}

          {/* Batch Summary Panel when >= 2 files checked */}
          {batchEntries.length >= 2 && (
            <div className="rounded-xl border border-slate-200 bg-white p-4 space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div className="flex items-center gap-3">
                  <span className="text-sm font-bold text-slate-900">
                    批次檢核結果（共 {batchEntries.length} 檔）
                  </span>
                  <span className="px-2 py-0.5 rounded-full text-xs font-semibold bg-emerald-50 text-emerald-700 border border-emerald-200">
                    無錯誤 {passedBatchCount} 檔
                  </span>
                  <span className="px-2 py-0.5 rounded-full text-xs font-semibold bg-rose-50 text-rose-700 border border-rose-200">
                    含錯誤/警告 {abnormalBatchCount} 檔
                  </span>
                </div>

                {abnormalBatchCount > 0 && (
                  <button
                    type="button"
                    disabled={isExporting}
                    onClick={() => void handleBatchExportAbnormal()}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 text-white text-xs font-semibold shadow-xs transition cursor-pointer"
                  >
                    <FileDown className="w-4 h-4" />
                    {isExporting ? '批次匯出中...' : `一鍵匯出全部異常檔之標色退件版 (${abnormalBatchCount} 檔)`}
                  </button>
                )}
              </div>

              {batchExportMsg && (
                <div className="rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-2 flex items-center justify-between gap-2 text-xs text-emerald-800 font-medium">
                  <span>{batchExportMsg}</span>
                  {batchExportDir && !isWebMode && (
                    <button
                      type="button"
                      onClick={() => void window.api.showItemInFolder(batchExportDir)}
                      className="inline-flex items-center gap-1 px-2.5 py-1 rounded bg-white border border-emerald-200 hover:bg-emerald-100 font-semibold cursor-pointer"
                    >
                      <FolderOpen className="w-3.5 h-3.5" />
                      開啟輸出資料夾
                    </button>
                  )}
                </div>
              )}

              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2 max-h-48 overflow-y-auto">
                {batchEntries.map((entry, idx) => {
                  const active = idx === activeBatchIdx;
                  const errs = entry.result?.errorCount ?? 0;
                  const warns = entry.result?.warningCount ?? 0;
                  return (
                    <button
                      key={`${entry.filePath}-${idx}`}
                      type="button"
                      onClick={() => handleSelectBatchItem(idx)}
                      className={`text-left px-3 py-2 rounded-lg border text-xs transition cursor-pointer flex items-center justify-between gap-2 ${
                        active
                          ? 'border-indigo-500 bg-indigo-50/70 ring-1 ring-indigo-500'
                          : 'border-slate-200 bg-slate-50/50 hover:bg-slate-100/70'
                      }`}
                    >
                      <span className="font-medium text-slate-800 truncate" title={entry.fileName}>
                        {entry.fileName}
                      </span>
                      {entry.error ? (
                        <span className="shrink-0 inline-flex items-center gap-1 text-rose-700 font-bold">
                          <XCircle className="w-3.5 h-3.5" /> 讀檔失敗
                        </span>
                      ) : errs > 0 ? (
                        <span className="shrink-0 inline-flex items-center gap-1 text-rose-700 font-bold">
                          <XCircle className="w-3.5 h-3.5" /> {errs}錯 {warns > 0 ? `${warns}警` : ''}
                        </span>
                      ) : warns > 0 ? (
                        <span className="shrink-0 inline-flex items-center gap-1 text-amber-700 font-bold">
                          <AlertTriangle className="w-3.5 h-3.5" /> {warns}警
                        </span>
                      ) : (
                        <span className="shrink-0 inline-flex items-center gap-1 text-emerald-700 font-bold">
                          <CheckCircle2 className="w-3.5 h-3.5" /> 通過
                        </span>
                      )}
                    </button>
                  );
                })}
              </div>
            </div>
          )}

          {validationError && (
            <div className="rounded-xl border border-rose-200 bg-rose-50 px-4 py-3 text-xs text-rose-800 font-medium">
              無法讀取或檢核該 Excel 檔案：{validationError}
            </div>
          )}

          {result && (
            <>
              <SummaryCards result={result} />
              <LeadingZeroFixBanner
                result={result}
                onReloadFixedFile={handleReloadFixedFile}
              />
              <ExportBar
                result={result}
                isExporting={isExporting}
                lastExportPath={lastExportPath}
                exportError={exportError}
                onExport={(target) => void handleExport(target)}
                onOpenFolder={(p) => void window.api.showItemInFolder(p)}
              />
              <IssueTable result={result} />
            </>
          )}
        </main>
      </div>
    </div>
  );
}
