import React, { useState } from 'react';
import { FileSpreadsheet, RefreshCw, Trash2, UploadCloud } from 'lucide-react';

interface DropZoneProps {
  title: string;
  subtitle: string;
  selectedFilePath: string | null;
  selectedCount?: number;
  isValidating: boolean;
  multiple?: boolean;
  onPickFile: () => void;
  onFileDropped: (filePath: string) => void;
  onFilesDropped?: (filePaths: string[]) => void;
  onRevalidate?: () => void;
  onClear?: () => void;
  compact?: boolean;
}

export const DropZone: React.FC<DropZoneProps> = ({
  title,
  subtitle,
  selectedFilePath,
  selectedCount,
  isValidating,
  multiple = false,
  onPickFile,
  onFileDropped,
  onFilesDropped,
  onRevalidate,
  onClear,
  compact = false,
}) => {
  const [isDragging, setIsDragging] = useState(false);

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(true);
  };

  const handleDragLeave = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);

    const files = Array.from(e.dataTransfer.files ?? []);
    if (files.length === 0) return;

    const validFiles = files.filter((f) => /\.(xlsx|xls)$/i.test(f.name));
    if (validFiles.length === 0) {
      alert('請拖放副檔名為 .xlsx 的 Excel 檔案');
      return;
    }

    const paths = validFiles.map((f) => window.api.getPathForFile(f)).filter(Boolean);
    if (paths.length === 0) return;

    if (multiple && onFilesDropped) {
      onFilesDropped(paths);
    } else {
      onFileDropped(paths[0]);
    }
  };

  const fileName = selectedFilePath ? selectedFilePath.split(/[\\/]/).pop() : null;
  const hasMultipleSelected = (selectedCount ?? 0) > 1;

  return (
    <div
      onDragOver={handleDragOver}
      onDragLeave={handleDragLeave}
      onDrop={handleDrop}
      className={`rounded-xl border-2 border-dashed transition ${compact ? 'p-4' : 'p-5'} ${
        isDragging
          ? 'border-indigo-500 bg-indigo-50/70'
          : 'border-slate-300 bg-white hover:border-slate-400'
      }`}
    >
      <div className="flex flex-col sm:flex-row items-center justify-between gap-3">
        <div className="flex items-center gap-3.5 min-w-0">
          <div
            className={`w-11 h-11 rounded-xl flex items-center justify-center shrink-0 ${
              selectedFilePath || hasMultipleSelected
                ? 'bg-emerald-50 text-emerald-600'
                : 'bg-indigo-50 text-indigo-600'
            }`}
          >
            {selectedFilePath || hasMultipleSelected ? (
              <FileSpreadsheet className="w-5 h-5" />
            ) : (
              <UploadCloud className="w-5 h-5" />
            )}
          </div>
          <div className="min-w-0">
            {hasMultipleSelected ? (
              <>
                <div className="text-xs font-semibold text-indigo-700">{title}</div>
                <div className="text-sm font-bold text-slate-900">
                  已載入 {selectedCount} 個檔案進行批次檢核
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5">
                  可在下方批次總覽切換檢視各校明細，或一鍵匯出所有異常檔案
                </div>
              </>
            ) : fileName ? (
              <>
                <div className="text-xs font-semibold text-indigo-700">{title}</div>
                <div className="text-sm font-bold text-slate-900 truncate" title={fileName}>
                  {fileName}
                </div>
                <div className="text-[11px] text-slate-500 truncate" title={selectedFilePath ?? ''}>
                  {selectedFilePath?.startsWith('browser://')
                    ? '已載入本機瀏覽器記憶體（不上傳伺服器）'
                    : selectedFilePath}
                </div>
              </>
            ) : (
              <>
                <div className="text-sm font-bold text-slate-800">{title}</div>
                <div className="text-xs text-slate-500 mt-0.5">{subtitle}</div>
              </>
            )}
          </div>
        </div>

        <div className="flex items-center gap-2 shrink-0">
          {(selectedFilePath || hasMultipleSelected) && onClear && (
            <button
              type="button"
              disabled={isValidating}
              onClick={onClear}
              className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold rounded-lg border border-rose-200 bg-rose-50/70 text-rose-700 hover:bg-rose-100 disabled:opacity-50 transition cursor-pointer"
            >
              <Trash2 className="w-3.5 h-3.5" />
              清除檔案
            </button>
          )}
          {(selectedFilePath || hasMultipleSelected) && onRevalidate && (
            <button
              type="button"
              disabled={isValidating}
              onClick={onRevalidate}
              className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold rounded-lg border border-slate-300 bg-white text-slate-700 hover:bg-slate-50 disabled:opacity-50 transition cursor-pointer"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${isValidating ? 'animate-spin' : ''}`} />
              重檢
            </button>
          )}
          <button
            type="button"
            disabled={isValidating}
            onClick={onPickFile}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold rounded-lg bg-indigo-600 text-white hover:bg-indigo-700 disabled:opacity-50 transition shadow-xs cursor-pointer"
          >
            {isValidating
              ? '檢核中...'
              : selectedFilePath || hasMultipleSelected
                ? multiple
                  ? '更換 / 複選檔案'
                  : '更換檔案'
                : multiple
                  ? '選擇檔案（可複選）'
                  : '選擇 .xlsx'}
          </button>
        </div>
      </div>
    </div>
  );
};
