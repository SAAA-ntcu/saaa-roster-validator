import React, { useEffect, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  FileDown,
  FolderOpen,
  Layers,
  Play,
  Plus,
  X,
} from 'lucide-react';
import type {
  GradeExportResponse,
  GradeInspectResult,
  TaskProgress,
  ValidationConfig,
} from '../../shared/types';
import { DropZone } from './DropZone';

interface GradeMergePanelProps {
  config: ValidationConfig;
  onSendToRosterValidation: (filePaths: string[]) => void;
}

export const GradeMergePanel: React.FC<GradeMergePanelProps> = ({
  config,
  onSendToRosterValidation,
}) => {
  const [filePaths, setFilePaths] = useState<string[]>([]);
  const [showFileList, setShowFileList] = useState(false);
  const [isInspecting, setIsInspecting] = useState(false);
  const [inspectResult, setInspectResult] = useState<GradeInspectResult | null>(null);
  const [selectedGrades, setSelectedGrades] = useState<Set<string>>(new Set());

  const [mergeIntoSingleFile, setMergeIntoSingleFile] = useState(false);
  const [filePrefix, setFilePrefix] = useState(`${config.year}年學力檢測合併名冊`);
  const [sortRows, setSortRows] = useState(true);
  const [skipHiddenRows, setSkipHiddenRows] = useState(false);
  const [includeSourceColumn, setIncludeSourceColumn] = useState(false);
  const [alsoMergeEmails, setAlsoMergeEmails] = useState(true);

  const [isExporting, setIsExporting] = useState(false);
  const [exportResponse, setExportResponse] = useState<GradeExportResponse | null>(null);
  const [progress, setProgress] = useState<TaskProgress | null>(null);

  useEffect(() => {
    const unsub = window.api.onTaskProgress((p) => {
      setProgress(p);
    });
    return unsub;
  }, []);

  const runInspect = async (paths: string[]) => {
    if (paths.length === 0) {
      setFilePaths([]);
      setInspectResult(null);
      setSelectedGrades(new Set());
      setExportResponse(null);
      return;
    }

    setFilePaths(paths);
    setIsInspecting(true);
    setProgress(null);
    setExportResponse(null);

    try {
      const res = await window.api.inspectFilesByGrade(paths, config);
      setInspectResult(res);
      setSelectedGrades(new Set(res.buckets.map((b) => b.gradeKey)));
    } finally {
      setIsInspecting(false);
      setProgress(null);
    }
  };

  const appendFiles = (incoming: string[]) => {
    if (incoming.length === 0) return;
    const seen = new Set(filePaths);
    const merged = [...filePaths];
    for (const p of incoming) {
      if (!seen.has(p)) {
        seen.add(p);
        merged.push(p);
      }
    }
    void runInspect(merged);
  };

  const removeFile = (targetPath: string) => {
    const next = filePaths.filter((p) => p !== targetPath);
    void runInspect(next);
  };

  const toggleGrade = (gradeKey: string) => {
    setSelectedGrades((prev) => {
      const next = new Set(prev);
      if (next.has(gradeKey)) next.delete(gradeKey);
      else next.add(gradeKey);
      return next;
    });
  };

  const handleExport = async () => {
    if (!inspectResult || selectedGrades.size === 0) return;
    setIsExporting(true);
    setProgress(null);
    try {
      const res = await window.api.exportFilesByGrade(
        {
          filePaths: inspectResult.filePaths,
          selectedGrades: [...selectedGrades],
          filePrefix,
          sortRows,
          skipHiddenRows,
          includeSourceColumn,
          alsoMergeEmails,
          mergeIntoSingleFile,
        },
        config
      );
      if (!res.canceled) {
        setExportResponse(res);
      }
    } finally {
      setIsExporting(false);
      setProgress(null);
    }
  };

  return (
    <div className="space-y-4">
      <DropZone
        multiple
        title={
          filePaths.length > 0
            ? `已載入 ${filePaths.length} 個學校檔案準備合併`
            : '拖曳多個學校 Excel 檔案至此處進行合併，或點擊複選'
        }
        subtitle="支援依年級分別彙整或全部合成單一總檔，自動排序並強制文字格式保留前導 0"
        selectedFilePath={filePaths.length === 1 ? filePaths[0] : null}
        selectedCount={filePaths.length}
        isValidating={isInspecting}
        onPickFile={() =>
          void window.api.openExcelFilesDialog().then((fps) => {
            if (fps.length > 0) void runInspect(fps);
          })
        }
        onFileDropped={(fp) => void runInspect([fp])}
        onFilesDropped={(fps) => void runInspect(fps)}
        onRevalidate={() => {
          if (filePaths.length > 0) void runInspect(filePaths);
        }}
        onClear={() => {
          setFilePaths([]);
          setInspectResult(null);
          setSelectedGrades(new Set());
          setExportResponse(null);
          setProgress(null);
          setShowFileList(false);
          setFilePrefix(`${config.year}年學力檢測合併名冊`);
        }}
      />

      {filePaths.length > 0 && (
        <div className="rounded-xl border border-slate-200 bg-white px-4 py-2.5 space-y-2">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <button
              type="button"
              onClick={() => setShowFileList((v) => !v)}
              className="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-700 hover:text-indigo-700 cursor-pointer"
            >
              {showFileList ? (
                <ChevronUp className="w-3.5 h-3.5" />
              ) : (
                <ChevronDown className="w-3.5 h-3.5" />
              )}
              已載入檔案清單（{filePaths.length} 檔）
            </button>
            <button
              type="button"
              disabled={isInspecting || isExporting}
              onClick={() =>
                void window.api.openExcelFilesDialog().then((fps) => {
                  if (fps.length > 0) appendFiles(fps);
                })
              }
              className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg border border-indigo-200 bg-indigo-50/70 hover:bg-indigo-100 text-indigo-700 text-xs font-semibold disabled:opacity-50 cursor-pointer"
            >
              <Plus className="w-3.5 h-3.5" />
              追加更多學校檔案
            </button>
          </div>

          {showFileList && (
            <div className="flex flex-wrap gap-1.5 pt-1 max-h-40 overflow-y-auto">
              {filePaths.map((fp) => {
                const name = fp.split(/[\\/]/).pop() ?? fp;
                return (
                  <span
                    key={fp}
                    className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-md border border-slate-200 bg-slate-50 text-xs text-slate-700"
                    title={fp}
                  >
                    <span className="truncate max-w-[200px]">{name}</span>
                    <button
                      type="button"
                      onClick={() => removeFile(fp)}
                      className="text-slate-400 hover:text-rose-600 cursor-pointer"
                      title="移除此檔案"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  </span>
                );
              })}
            </div>
          )}
        </div>
      )}

      {(isInspecting || isExporting) && progress && (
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

      {inspectResult && (
        <>
          <div className="rounded-xl border border-slate-200 bg-white p-4 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="flex items-center gap-2">
                <Layers className="w-4 h-4 text-indigo-600" />
                <span className="text-sm font-bold text-slate-900">多校彙整年級分布</span>
                <span className="text-xs text-slate-500">
                  （共 {inspectResult.filePaths.length} 檔 ·{' '}
                  {inspectResult.totalRows.toLocaleString()} 筆學生列 ·{' '}
                  {inspectResult.buckets.length} 個年級群組）
                </span>
              </div>
              {inspectResult.hiddenRowCount > 0 && (
                <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-xs font-semibold bg-amber-50 text-amber-800 border border-amber-200">
                  <AlertTriangle className="w-3.5 h-3.5" />
                  含 {inspectResult.hiddenRowCount} 列隱藏列
                </span>
              )}
            </div>

            {inspectResult.fileErrors.length > 0 && (
              <div className="rounded-lg border border-rose-200 bg-rose-50 p-3 space-y-1">
                <div className="text-xs font-bold text-rose-800">
                  以下檔案無法讀取，合併時將略過：
                </div>
                {inspectResult.fileErrors.map((fe) => (
                  <div key={fe.filePath} className="text-xs text-rose-700">
                    • {fe.fileName}：{fe.error}
                  </div>
                ))}
              </div>
            )}

            {inspectResult.buckets.length === 0 ? (
              <div className="text-xs text-slate-500 py-4 text-center">
                未偵測到可合併的學生名冊資料列
              </div>
            ) : (
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2.5">
                {inspectResult.buckets.map((bucket) => {
                  const checked = selectedGrades.has(bucket.gradeKey);
                  const isUnknown = bucket.gradeKey === 'UNKNOWN';
                  return (
                    <label
                      key={bucket.gradeKey}
                      className={`rounded-xl border p-3 cursor-pointer transition flex items-start gap-2.5 ${
                        checked
                          ? isUnknown
                            ? 'border-amber-400 bg-amber-50/70'
                            : 'border-indigo-400 bg-indigo-50/60'
                          : 'border-slate-200 bg-white opacity-70'
                      }`}
                    >
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={() => toggleGrade(bucket.gradeKey)}
                        className="mt-0.5 rounded border-slate-300 text-indigo-600"
                      />
                      <div className="min-w-0 flex-1">
                        <div className="flex items-center justify-between gap-2">
                          <span className="text-sm font-bold text-slate-900">{bucket.label}</span>
                          <span className="text-xs font-mono font-semibold text-indigo-700">
                            {bucket.rowCount.toLocaleString()} 筆
                          </span>
                        </div>
                        <div className="text-[11px] text-slate-600 mt-0.5">
                          {bucket.schoolCount} 所學校 · 來自 {bucket.sourceFiles.length} 個檔案
                        </div>
                      </div>
                    </label>
                  );
                })}
              </div>
            )}

            {inspectResult.buckets.length > 0 && (
              <div className="pt-3 border-t border-slate-100 grid grid-cols-1 lg:grid-cols-2 gap-4 items-end">
                <div className="space-y-3">
                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1.5">
                      合併輸出方式
                    </label>
                    <div className="inline-flex rounded-lg border border-slate-200 bg-slate-50 p-0.5 text-xs">
                      <button
                        type="button"
                        onClick={() => setMergeIntoSingleFile(false)}
                        className={`px-3 py-1.5 rounded-md font-semibold transition cursor-pointer ${
                          !mergeIntoSingleFile
                            ? 'bg-indigo-600 text-white shadow-xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        依年級分別合併（各年級 1 檔）
                      </button>
                      <button
                        type="button"
                        onClick={() => setMergeIntoSingleFile(true)}
                        className={`px-3 py-1.5 rounded-md font-semibold transition cursor-pointer ${
                          mergeIntoSingleFile
                            ? 'bg-indigo-600 text-white shadow-xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        全部合併成單一總檔
                      </button>
                    </div>
                  </div>

                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      {mergeIntoSingleFile
                        ? '輸出總檔檔名（.xlsx）'
                        : '輸出檔名前綴（將自動加上「_3年級.xlsx」等後綴）'}
                    </label>
                    <input
                      type="text"
                      value={filePrefix}
                      onChange={(e) => setFilePrefix(e.target.value)}
                      className="w-full px-3 py-1.5 text-xs rounded-lg border border-slate-300 focus:outline-none focus:ring-2 focus:ring-indigo-500"
                    />
                  </div>

                  <div className="space-y-1.5 text-xs text-slate-700">
                    <label className="flex items-center gap-2 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={sortRows}
                        onChange={() => setSortRows((v) => !v)}
                        className="rounded border-slate-300 text-indigo-600"
                      />
                      <span>依「學校代碼 → 分校 → 科目 → 班級代碼 → 座號」自動排序</span>
                    </label>
                    <label className="flex items-center gap-2 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={skipHiddenRows}
                        onChange={() => setSkipHiddenRows((v) => !v)}
                        className="rounded border-slate-300 text-indigo-600"
                      />
                      <span>
                        略過 Excel 隱藏列
                        {inspectResult.hiddenRowCount > 0
                          ? `（將排除 ${inspectResult.hiddenRowCount} 筆隱藏資料）`
                          : ''}
                      </span>
                    </label>
                    <label className="flex items-center gap-2 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={includeSourceColumn}
                        onChange={() => setIncludeSourceColumn((v) => !v)}
                        className="rounded border-slate-300 text-indigo-600"
                      />
                      <span>在 V 欄加附「來源檔案」欄位（方便回溯原始檔名）</span>
                    </label>
                    {inspectResult.emailRowCount > 0 && (
                      <label className="flex items-center gap-2 cursor-pointer">
                        <input
                          type="checkbox"
                          checked={alsoMergeEmails}
                          onChange={() => setAlsoMergeEmails((v) => !v)}
                          className="rounded border-slate-300 text-indigo-600"
                        />
                        <span>
                          同步彙整去重「校管理者 Email 列表」（偵測到 {inspectResult.emailRowCount} 筆）
                        </span>
                      </label>
                    )}
                  </div>
                </div>

                <div className="flex lg:justify-end">
                  <button
                    type="button"
                    disabled={isExporting || selectedGrades.size === 0}
                    onClick={() => void handleExport()}
                    className="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 text-white text-xs font-bold shadow-xs transition cursor-pointer"
                  >
                    <FileDown className="w-4 h-4" />
                    {isExporting
                      ? '正在合併...'
                      : mergeIntoSingleFile
                        ? '選擇輸出資料夾並合併成單一總檔'
                        : `選擇輸出資料夾並依年級合併 (${selectedGrades.size} 份)`}
                  </button>
                </div>
              </div>
            )}
          </div>

          {exportResponse && !exportResponse.canceled && (
            <div
              className={`rounded-xl border p-4 space-y-3 ${
                exportResponse.error
                  ? 'border-rose-200 bg-rose-50'
                  : 'border-emerald-200 bg-emerald-50/70'
              }`}
            >
              {exportResponse.error ? (
                <div className="text-xs font-medium text-rose-700">
                  合併失敗：{exportResponse.error}
                </div>
              ) : (
                <>
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex items-center gap-2 text-sm font-bold text-emerald-900">
                      <CheckCircle2 className="w-4 h-4 text-emerald-600" />
                      <span>
                        已成功合併產生 {exportResponse.files?.length ?? 0} 份名冊
                        {exportResponse.emailOutputPath ? ' ＋ 1 份校管理者 Email 彙整檔' : ''}
                      </span>
                    </div>
                    <div className="flex flex-wrap items-center gap-2">
                      {exportResponse.outputDir && !window.api.isWebMode && (
                        <button
                          type="button"
                          onClick={() => void window.api.showItemInFolder(exportResponse.outputDir!)}
                          className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg bg-white border border-emerald-200 hover:bg-emerald-100 text-emerald-900 text-xs font-semibold cursor-pointer"
                        >
                          <FolderOpen className="w-3.5 h-3.5" />
                          開啟輸出資料夾
                        </button>
                      )}
                      {exportResponse.files && exportResponse.files.length > 0 && (
                        <button
                          type="button"
                          onClick={() =>
                            onSendToRosterValidation(exportResponse.files!.map((f) => f.filePath))
                          }
                          className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold cursor-pointer"
                        >
                          <Play className="w-3.5 h-3.5" />
                          直接送去名冊檢核
                        </button>
                      )}
                    </div>
                  </div>

                  <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2">
                    {exportResponse.files?.map((f) => (
                      <div
                        key={f.filePath}
                        className="rounded-lg border border-emerald-200 bg-white px-3 py-2 text-xs flex items-center justify-between gap-2"
                      >
                        <span className="font-medium text-slate-800 truncate" title={f.fileName}>
                          {f.fileName}
                        </span>
                        <span className="shrink-0 font-mono text-emerald-700 font-semibold">
                          {f.rowCount.toLocaleString()} 筆
                        </span>
                      </div>
                    ))}
                    {exportResponse.emailOutputPath && (
                      <div className="rounded-lg border border-teal-200 bg-white px-3 py-2 text-xs flex items-center justify-between gap-2">
                        <span
                          className="font-medium text-teal-900 truncate"
                          title={exportResponse.emailOutputPath}
                        >
                          {exportResponse.emailOutputPath.split(/[\\/]/).pop()}
                        </span>
                        <span className="shrink-0 text-teal-700 font-semibold">Email 彙整</span>
                      </div>
                    )}
                  </div>
                </>
              )}
            </div>
          )}
        </>
      )}
    </div>
  );
};
