import React from 'react';
import { FileDown, FolderOpen } from 'lucide-react';
import type { ValidationResult } from '../../shared/types';

interface ExportBarProps {
  result: ValidationResult;
  isExporting: boolean;
  lastExportPath: string | null;
  exportError: string | null;
  onExport: (targetSourcePath?: string) => void;
  onOpenFolder: (targetPath: string) => void;
}

export const ExportBar: React.FC<ExportBarProps> = ({
  result,
  isExporting,
  lastExportPath,
  exportError,
  onExport,
  onOpenFolder,
}) => {
  const hasSeparateSecondary =
    Boolean(result.secondaryFilePath) && result.secondaryFilePath !== result.filePath;

  return (
    <div className="rounded-xl border border-slate-200 bg-white px-4 py-3 flex flex-wrap items-center justify-between gap-3">
      <div className="text-xs text-slate-600">
        {lastExportPath ? (
          <div className="flex items-center gap-2 text-emerald-700 font-medium">
            <span>已匯出標色退件版：{lastExportPath.split(/[\\/]/).pop()}</span>
            {!window.api.isWebMode && (
              <button
                type="button"
                onClick={() => onOpenFolder(lastExportPath)}
                className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-emerald-100 hover:bg-emerald-200 text-emerald-800 text-xs font-semibold transition cursor-pointer"
              >
                <FolderOpen className="w-3.5 h-3.5" />
                開啟檔案位置
              </button>
            )}
          </div>
        ) : exportError ? (
          <span className="text-rose-600 font-medium">匯出失敗：{exportError}</span>
        ) : (
          <span>
            匯出副本將保留原檔結構，並自動新增「檢核總覽」工作表、紅/黃標色儲存格與列尾錯誤說明欄。
          </span>
        )}
      </div>

      <div className="flex flex-wrap items-center gap-2">
        {hasSeparateSecondary ? (
          <>
            <button
              type="button"
              disabled={isExporting}
              onClick={() => onExport(result.filePath)}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 text-white text-xs font-semibold shadow-xs transition cursor-pointer"
            >
              <FileDown className="w-4 h-4" />
              {isExporting ? '產生中...' : '匯出標色版學生名冊'}
            </button>
            <button
              type="button"
              disabled={isExporting}
              onClick={() => onExport(result.secondaryFilePath)}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-teal-600 hover:bg-teal-700 disabled:opacity-50 text-white text-xs font-semibold shadow-xs transition cursor-pointer"
            >
              <FileDown className="w-4 h-4" />
              {isExporting ? '產生中...' : '匯出標色版校管理者 Email'}
            </button>
          </>
        ) : (
          <button
            type="button"
            disabled={isExporting}
            onClick={() => onExport()}
            className="inline-flex items-center gap-2 px-4 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 text-white text-xs font-semibold shadow-xs transition cursor-pointer"
          >
            <FileDown className="w-4 h-4" />
            {isExporting ? '正在產生標色檔...' : '匯出原檔標色退件版 Excel'}
          </button>
        )}
      </div>
    </div>
  );
};
