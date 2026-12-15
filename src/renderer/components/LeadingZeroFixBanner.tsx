import React, { useMemo, useState } from 'react';
import { CheckCircle2, ChevronDown, ChevronUp, FolderOpen, RefreshCw, Sparkles, Wand2 } from 'lucide-react';
import type { LeadingZeroFixCandidate, ValidationResult } from '../../shared/types';

interface LeadingZeroFixBannerProps {
  result: ValidationResult;
  onReloadFixedFile: (fixedPath: string, target: 'primary' | 'secondary') => void;
}

export const LeadingZeroFixBanner: React.FC<LeadingZeroFixBannerProps> = ({
  result,
  onReloadFixedFile,
}) => {
  const [expanded, setExpanded] = useState(true);
  const [selectedIds, setSelectedIds] = useState<Set<string>>(
    () => new Set(result.leadingZeroFixes.map((f) => f.id))
  );
  const [isApplying, setIsApplying] = useState(false);
  const [savedInfo, setSavedInfo] = useState<{
    outputPath: string;
    fixedCount: number;
    target: 'primary' | 'secondary';
  } | null>(null);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const fixIdsKey = useMemo(
    () => result.leadingZeroFixes.map((f) => f.id).join(','),
    [result.leadingZeroFixes]
  );
  React.useEffect(() => {
    setSelectedIds(new Set(result.leadingZeroFixes.map((f) => f.id)));
    setSavedInfo(null);
    setErrorMsg(null);
  }, [fixIdsKey, result.leadingZeroFixes]);

  if (result.leadingZeroFixes.length === 0) return null;

  const moeVerifiedCount = result.leadingZeroFixes.filter((f) => f.moeVerified).length;
  const giftedSpecialFixes = result.leadingZeroFixes.filter(
    (f) => f.fieldKind === 'clear_special_keep_gifted'
  );
  const isTwoSeparateFiles =
    Boolean(result.secondaryFilePath) && result.secondaryFilePath !== result.filePath;

  const primaryFixes = result.leadingZeroFixes.filter(
    (f) => !isTwoSeparateFiles || f.sheetName === result.actualRosterSheetName
  );
  const secondaryFixes = isTwoSeparateFiles
    ? result.leadingZeroFixes.filter((f) => f.sheetName === result.actualEmailSheetName)
    : [];

  const toggleId = (id: string) => {
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const toggleAll = () => {
    if (selectedIds.size === result.leadingZeroFixes.length) {
      setSelectedIds(new Set());
    } else {
      setSelectedIds(new Set(result.leadingZeroFixes.map((f) => f.id)));
    }
  };

  const handleApply = async (
    sourcePath: string,
    candidates: LeadingZeroFixCandidate[],
    target: 'primary' | 'secondary',
    ignoreSelection = false
  ) => {
    const chosen = ignoreSelection
      ? candidates
      : candidates.filter((c) => selectedIds.has(c.id));
    if (chosen.length === 0) return;

    setIsApplying(true);
    setErrorMsg(null);
    try {
      const res = await window.api.applyLeadingZeroFixes(sourcePath, chosen);
      if (!res.canceled) {
        if (res.error) {
          setErrorMsg(res.error);
        } else if (res.outputPath) {
          setSavedInfo({
            outputPath: res.outputPath,
            fixedCount: res.fixedCount ?? chosen.length,
            target,
          });
        }
      }
    } finally {
      setIsApplying(false);
    }
  };

  const renderDescription = (fix: LeadingZeroFixCandidate) => {
    if (fix.moeVerified) {
      return (
        <span className="inline-flex items-center gap-1 text-emerald-700 font-medium">
          ✓ 符合「{fix.moeSchoolName}」
        </span>
      );
    }
    switch (fix.fieldKind) {
      case 'school_code':
        return <span>{fix.rowSchoolName || '-'}（未掛載或查無教育部表）</span>;
      case 'subject_case':
        return <span>科目代碼統一轉半形大寫</span>;
      case 'strip_invisible':
        return <span>清除換行／隱形字元／全形空白</span>;
      case 'clear_special_keep_gifted':
        return <span className="text-amber-800 font-medium">保留資優（O=1），清空特殊生（P）</span>;
      case 'seat':
        return <span>座號自動補 2 碼</span>;
      default:
        return <span>自動轉文字格式並補齊</span>;
    }
  };

  return (
    <div className="rounded-xl border border-indigo-200 bg-indigo-50/70 p-4 space-y-3">
      <div className="flex flex-wrap items-start justify-between gap-3">
        <div className="flex items-start gap-2.5">
          <div className="w-8 h-8 rounded-lg bg-indigo-600 text-white flex items-center justify-center shrink-0 mt-0.5">
            <Sparkles className="w-4 h-4" />
          </div>
          <div>
            <div className="text-sm font-bold text-indigo-950">
              偵測到 {result.leadingZeroFixes.length} 筆可自動修正的項目（前導零／科目大小寫／隱形字元／資優特殊生衝突）
              {moeVerifiedCount > 0 && (
                <span className="ml-2 px-2 py-0.5 rounded-full text-[11px] bg-emerald-100 text-emerald-800 border border-emerald-200">
                  其中 {moeVerifiedCount} 筆校碼已比對教育部代碼表符合
                </span>
              )}
            </div>
            <p className="text-xs text-indigo-800/80 mt-0.5">
              勾選後可一鍵另存修正副本（不會覆蓋原始檔案）；若「資優(O=1)」誤勾成「特殊生(P=1)」，亦可直接點擊專屬鈕清除 P 欄。
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => setExpanded((v) => !v)}
            className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg text-xs font-medium text-indigo-800 bg-white border border-indigo-200 hover:bg-indigo-50 cursor-pointer"
          >
            {expanded ? <ChevronUp className="w-3.5 h-3.5" /> : <ChevronDown className="w-3.5 h-3.5" />}
            {expanded ? '收合明細' : '展開明細'}
          </button>

          {giftedSpecialFixes.length > 0 && (
            <button
              type="button"
              disabled={isApplying}
              onClick={() => void handleApply(result.filePath, giftedSpecialFixes, 'primary', true)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold bg-amber-600 hover:bg-amber-700 disabled:opacity-50 text-white shadow-xs transition cursor-pointer"
            >
              <Wand2 className="w-3.5 h-3.5" />
              一鍵改選資優並刪除特殊生 ({giftedSpecialFixes.length} 筆)
            </button>
          )}

          {!isTwoSeparateFiles ? (
            <button
              type="button"
              disabled={isApplying || selectedIds.size === 0}
              onClick={() => void handleApply(result.filePath, result.leadingZeroFixes, 'primary')}
              className="px-3.5 py-1.5 rounded-lg text-xs font-semibold bg-indigo-600 hover:bg-indigo-700 disabled:opacity-50 text-white shadow-xs transition cursor-pointer"
            >
              {isApplying
                ? '存檔中...'
                : `確認修正並另存新檔 (${selectedIds.size} 筆)`}
            </button>
          ) : (
            <>
              {primaryFixes.length > 0 && (
                <button
                  type="button"
                  disabled={
                    isApplying || primaryFixes.filter((f) => selectedIds.has(f.id)).length === 0
                  }
                  onClick={() => void handleApply(result.filePath, primaryFixes, 'primary')}
                  className="px-3 py-1.5 rounded-lg text-xs font-semibold bg-indigo-600 hover:bg-indigo-700 disabled:opacity-50 text-white shadow-xs transition cursor-pointer"
                >
                  修正並另存名冊檔 ({primaryFixes.filter((f) => selectedIds.has(f.id)).length})
                </button>
              )}
              {secondaryFixes.length > 0 && result.secondaryFilePath && (
                <button
                  type="button"
                  disabled={
                    isApplying || secondaryFixes.filter((f) => selectedIds.has(f.id)).length === 0
                  }
                  onClick={() =>
                    void handleApply(result.secondaryFilePath!, secondaryFixes, 'secondary')
                  }
                  className="px-3 py-1.5 rounded-lg text-xs font-semibold bg-indigo-600 hover:bg-indigo-700 disabled:opacity-50 text-white shadow-xs transition cursor-pointer"
                >
                  修正並另存 Email 檔 ({secondaryFixes.filter((f) => selectedIds.has(f.id)).length})
                </button>
              )}
            </>
          )}
        </div>
      </div>

      {savedInfo && (
        <div className="rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-2 flex flex-wrap items-center justify-between gap-2 text-xs text-emerald-800">
          <div className="flex items-center gap-1.5 font-medium">
            <CheckCircle2 className="w-4 h-4 text-emerald-600" />
            <span>
              已套用 {savedInfo.fixedCount} 筆修正並另存至：{savedInfo.outputPath.split(/[\\/]/).pop()}
            </span>
          </div>
          <div className="flex items-center gap-2">
            {!window.api.isWebMode && (
              <button
                type="button"
                onClick={() => void window.api.showItemInFolder(savedInfo.outputPath)}
                className="inline-flex items-center gap-1 px-2.5 py-1 rounded bg-white border border-emerald-200 hover:bg-emerald-100 font-semibold cursor-pointer"
              >
                <FolderOpen className="w-3.5 h-3.5" />
                開啟位置
              </button>
            )}
            <button
              type="button"
              onClick={() => onReloadFixedFile(savedInfo.outputPath, savedInfo.target)}
              className="inline-flex items-center gap-1 px-2.5 py-1 rounded bg-emerald-600 hover:bg-emerald-700 text-white font-semibold cursor-pointer"
            >
              <RefreshCw className="w-3.5 h-3.5" />
              載入修正版重檢
            </button>
          </div>
        </div>
      )}

      {errorMsg && (
        <div className="rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-xs text-rose-700 font-medium">
          修正存檔失敗：{errorMsg}
        </div>
      )}

      {expanded && (
        <div className="rounded-lg border border-indigo-200 bg-white overflow-x-auto max-h-52 overflow-y-auto">
          <table className="w-full text-left border-collapse text-xs">
            <thead className="bg-slate-50 text-slate-600 sticky top-0 border-b border-slate-200">
              <tr>
                <th className="py-2 px-3 w-10">
                  <input
                    type="checkbox"
                    checked={selectedIds.size === result.leadingZeroFixes.length}
                    onChange={toggleAll}
                    className="rounded border-slate-300 text-indigo-600"
                  />
                </th>
                <th className="py-2 px-3">工作表 / 儲存格</th>
                <th className="py-2 px-3">欄位</th>
                <th className="py-2 px-3">原值</th>
                <th className="py-2 px-3">修正後</th>
                <th className="py-2 px-3">修正說明 / 教育部代碼表比對</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {result.leadingZeroFixes.map((fix) => (
                <tr key={fix.id} className="hover:bg-slate-50">
                  <td className="py-1.5 px-3">
                    <input
                      type="checkbox"
                      checked={selectedIds.has(fix.id)}
                      onChange={() => toggleId(fix.id)}
                      className="rounded border-slate-300 text-indigo-600"
                    />
                  </td>
                  <td className="py-1.5 px-3 font-mono text-[11px] text-slate-700">
                    {fix.sheetName} · {fix.cellRef}
                  </td>
                  <td className="py-1.5 px-3 font-medium text-slate-800">{fix.columnLabel}</td>
                  <td className="py-1.5 px-3 font-mono text-rose-700">{fix.originalValue}</td>
                  <td className="py-1.5 px-3 font-mono font-bold text-emerald-700">
                    {fix.suggestedValue}
                  </td>
                  <td className="py-1.5 px-3 text-slate-600">{renderDescription(fix)}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
};
