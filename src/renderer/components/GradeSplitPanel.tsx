import React, { useEffect, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  FolderOpen,
  Play,
  Scissors,
} from 'lucide-react';
import type {
  GradeExportResponse,
  GradeInspectResult,
  TaskProgress,
  ValidationConfig,
} from '../../shared/types';
import { DropZone } from './DropZone';

interface GradeSplitPanelProps {
  config: ValidationConfig;
  onSendToRosterValidation: (filePaths: string[]) => void;
}

export const GradeSplitPanel: React.FC<GradeSplitPanelProps> = ({
  config,
  onSendToRosterValidation,
}) => {
  const [filePath, setFilePath] = useState<string | null>(null);
  const [isInspecting, setIsInspecting] = useState(false);
  const [inspectResult, setInspectResult] = useState<GradeInspectResult | null>(null);
  const [selectedGrades, setSelectedGrades] = useState<Set<string>>(new Set());

  const [filePrefix, setFilePrefix] = useState(`${config.year}年學力檢測名冊`);
  const [sortRows, setSortRows] = useState(true);
  const [skipHiddenRows, setSkipHiddenRows] = useState(false);

  const [isExporting, setIsExporting] = useState(false);
  const [exportResponse, setExportResponse] = useState<GradeExportResponse | null>(null);
  const [progress, setProgress] = useState<TaskProgress | null>(null);

  useEffect(() => {
    const unsub = window.api.onTaskProgress((p) => {
      setProgress(p);
    });
    return unsub;
  }, []);

  const runInspect = async (fp: string) => {
    setFilePath(fp);
    setIsInspecting(true);
    setProgress(null);
    setExportResponse(null);

    const base = fp.split(/[\\/]/).pop()?.replace(/\.[^.]+$/, '') || `${config.year}年學力檢測名冊`;
    setFilePrefix(base);

    try {
      const res = await window.api.inspectFilesByGrade([fp], config);
      setInspectResult(res);
      setSelectedGrades(new Set(res.buckets.map((b) => b.gradeKey)));
    } finally {
      setIsInspecting(false);
      setProgress(null);
    }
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
          includeSourceColumn: false,
          alsoMergeEmails: false,
          mergeIntoSingleFile: false,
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
        multiple={false}
        title={filePath ? '待切割混年級檔案' : '拖曳 1 個「混年級」學生名冊 Excel 至此處，或點擊選擇'}
        subtitle="依 G 欄（年級）自動拆分成獨立的各年級 .xlsx 檔案，全程強制文字格式不掉前導 0"
        selectedFilePath={filePath}
        isValidating={isInspecting}
        onPickFile={() =>
          void window.api.openExcelDialog().then((fp) => {
            if (fp) void runInspect(fp);
          })
        }
        onFileDropped={(fp) => void runInspect(fp)}
        onRevalidate={() => {
          if (filePath) void runInspect(filePath);
        }}
        onClear={() => {
          setFilePath(null);
          setInspectResult(null);
          setSelectedGrades(new Set());
          setExportResponse(null);
          setProgress(null);
          setFilePrefix(`${config.year}年學力檢測名冊`);
        }}
      />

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
                <Scissors className="w-4 h-4 text-indigo-600" />
                <span className="text-sm font-bold text-slate-900">年級分布掃描結果</span>
                <span className="text-xs text-slate-500">
                  （共 {inspectResult.totalRows.toLocaleString()} 筆學生列 · {inspectResult.buckets.length} 個年級群組）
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
              <div className="rounded-lg border border-rose-200 bg-rose-50 p-3 text-xs text-rose-700">
                {inspectResult.fileErrors.map((fe) => (
                  <div key={fe.filePath}>
                    {fe.fileName}：{fe.error}
                  </div>
                ))}
              </div>
            )}

            {inspectResult.buckets.length === 0 ? (
              <div className="text-xs text-slate-500 py-4 text-center">
                未偵測到可切割的學生名冊資料列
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
                          涵蓋 {bucket.schoolCount} 所學校
                        </div>
                      </div>
                    </label>
                  );
                })}
              </div>
            )}

            {inspectResult.buckets.length > 0 && (
              <div className="pt-3 border-t border-slate-100 grid grid-cols-1 lg:grid-cols-2 gap-4 items-end">
                <div className="space-y-2.5">
                  <div>
                    <label className="block text-xs font-semibold text-slate-700 mb-1">
                      輸出檔名前綴（將自動加上「_3年級.xlsx」等後綴）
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
                  </div>
                </div>

                <div className="flex lg:justify-end">
                  <button
                    type="button"
                    disabled={isExporting || selectedGrades.size === 0}
                    onClick={() => void handleExport()}
                    className="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 text-white text-xs font-bold shadow-xs transition cursor-pointer"
                  >
                    <Scissors className="w-4 h-4" />
                    {isExporting
                      ? '正在切割...'
                      : `選擇輸出資料夾並切割成各年級 Excel (${selectedGrades.size} 份)`}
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
                  切割失敗：{exportResponse.error}
                </div>
              ) : (
                <>
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex items-center gap-2 text-sm font-bold text-emerald-900">
                      <CheckCircle2 className="w-4 h-4 text-emerald-600" />
                      <span>已成功切割出 {exportResponse.files?.length ?? 0} 份年級名冊</span>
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
