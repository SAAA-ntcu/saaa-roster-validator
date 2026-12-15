import React, { useMemo, useState } from 'react';
import { CheckCircle2, Search } from 'lucide-react';
import type { Severity, ValidationResult } from '../../shared/types';

interface IssueTableProps {
  result: ValidationResult;
}

export const IssueTable: React.FC<IssueTableProps> = ({ result }) => {
  const [severityFilter, setSeverityFilter] = useState<'ALL' | Severity>('ALL');
  const [sheetFilter, setSheetFilter] = useState<string>('ALL');
  const [schoolFilter, setSchoolFilter] = useState<string>('ALL');
  const [query, setQuery] = useState('');

  const sheetNames = useMemo(() => {
    const set = new Set(result.issues.map((i) => i.sheetName));
    return [...set];
  }, [result.issues]);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    return result.issues.filter((iss) => {
      if (severityFilter !== 'ALL' && iss.severity !== severityFilter) return false;
      if (sheetFilter !== 'ALL' && iss.sheetName !== sheetFilter) return false;
      if (schoolFilter !== 'ALL' && (iss.schoolCode || '(工作表層級)') !== schoolFilter) return false;
      if (!q) return true;
      return (
        iss.message.toLowerCase().includes(q) ||
        iss.suggestion.toLowerCase().includes(q) ||
        iss.columnLabel.toLowerCase().includes(q) ||
        iss.ruleCode.toLowerCase().includes(q) ||
        iss.currentValue.toLowerCase().includes(q) ||
        iss.schoolCode.toLowerCase().includes(q) ||
        iss.schoolName.toLowerCase().includes(q) ||
        (iss.cellRef ?? '').toLowerCase().includes(q)
      );
    });
  }, [result.issues, severityFilter, sheetFilter, schoolFilter, query]);

  if (result.issues.length === 0) {
    return (
      <div className="rounded-xl border border-emerald-200 bg-emerald-50/40 p-10 text-center space-y-2">
        <CheckCircle2 className="w-10 h-10 text-emerald-600 mx-auto" />
        <div className="text-base font-bold text-emerald-800">恭喜！全數通過檢核，未發現格式或邏輯錯誤</div>
        <div className="text-xs text-emerald-700">
          名冊 {result.rosterRowCount} 筆與校管理者 {result.emailRowCount} 筆均符合目前設定規範。
        </div>
      </div>
    );
  }

  return (
    <div className="space-y-3">
      {/* Clickable per-school quick filter chips */}
      {result.schoolStats.length > 0 && (
        <div className="rounded-xl border border-slate-200 bg-white p-3">
          <div className="text-[11px] font-semibold text-slate-500 mb-2">
            依學校快速篩選（點擊切換）
          </div>
          <div className="flex flex-wrap gap-1.5 max-h-24 overflow-y-auto">
            <button
              type="button"
              onClick={() => setSchoolFilter('ALL')}
              className={`px-2.5 py-1 rounded-md text-xs font-medium border transition cursor-pointer ${
                schoolFilter === 'ALL'
                  ? 'bg-slate-800 text-white border-slate-800'
                  : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
              }`}
            >
              全部學校 ({result.issues.length})
            </button>
            {result.schoolStats
              .filter((s) => s.errorCount > 0 || s.warningCount > 0)
              .map((s) => {
                const active = schoolFilter === s.schoolCode;
                return (
                  <button
                    key={s.schoolCode}
                    type="button"
                    onClick={() => setSchoolFilter(active ? 'ALL' : s.schoolCode)}
                    className={`px-2.5 py-1 rounded-md text-xs font-medium border transition cursor-pointer ${
                      active
                        ? 'bg-indigo-600 text-white border-indigo-600'
                        : 'bg-white text-slate-700 border-slate-200 hover:border-indigo-300'
                    }`}
                  >
                    {s.schoolCode} {s.schoolName}
                    {s.errorCount > 0 && (
                      <span className={`ml-1.5 ${active ? 'text-rose-200' : 'text-rose-600 font-bold'}`}>
                        {s.errorCount}錯
                      </span>
                    )}
                    {s.warningCount > 0 && (
                      <span className={`ml-1 ${active ? 'text-amber-200' : 'text-amber-700'}`}>
                        {s.warningCount}警
                      </span>
                    )}
                  </button>
                );
              })}
          </div>
        </div>
      )}

      {/* Filter Toolbar */}
      <div className="rounded-xl border border-slate-200 bg-white overflow-hidden">
        <div className="p-3 border-b border-slate-200 bg-slate-50/70 flex flex-wrap items-center justify-between gap-2.5">
          <div className="flex flex-wrap items-center gap-2">
            <div className="inline-flex rounded-lg border border-slate-200 bg-white p-0.5">
              {(
                [
                  ['ALL', `全部 (${result.issues.length})`],
                  ['ERROR', `錯誤 (${result.errorCount})`],
                  ['WARNING', `警告 (${result.warningCount})`],
                ] as const
              ).map(([val, label]) => (
                <button
                  key={val}
                  type="button"
                  onClick={() => setSeverityFilter(val)}
                  className={`px-2.5 py-1 rounded-md text-xs font-semibold transition cursor-pointer ${
                    severityFilter === val
                      ? 'bg-indigo-600 text-white'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {label}
                </button>
              ))}
            </div>

            <select
              value={sheetFilter}
              onChange={(e) => setSheetFilter(e.target.value)}
              className="px-2.5 py-1.5 text-xs rounded-lg border border-slate-200 bg-white text-slate-700"
            >
              <option value="ALL">所有工作表</option>
              {sheetNames.map((name) => (
                <option key={name} value={name}>
                  {name}
                </option>
              ))}
            </select>
          </div>

          <div className="relative w-full sm:w-64">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="搜尋欄位、校名、原值或說明..."
              className="w-full pl-8 pr-3 py-1.5 text-xs rounded-lg border border-slate-200 bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
            />
          </div>
        </div>

        {/* Table */}
        <div className="overflow-x-auto max-h-[460px] overflow-y-auto">
          <table className="w-full text-left border-collapse text-xs">
            <thead className="bg-slate-100 text-slate-600 sticky top-0 z-10 border-b border-slate-200">
              <tr>
                <th className="py-2.5 px-3 font-semibold w-16">等級</th>
                <th className="py-2.5 px-3 font-semibold w-28">工作表 / 儲存格</th>
                <th className="py-2.5 px-3 font-semibold w-36">學校</th>
                <th className="py-2.5 px-3 font-semibold w-28">欄位</th>
                <th className="py-2.5 px-3 font-semibold w-28">目前值</th>
                <th className="py-2.5 px-3 font-semibold">問題說明與修正建議</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {filtered.slice(0, 500).map((iss) => (
                <tr key={iss.id} className="hover:bg-slate-50/80 align-top">
                  <td className="py-2.5 px-3">
                    <span
                      className={`inline-block px-2 py-0.5 rounded-full text-[11px] font-bold ${
                        iss.severity === 'ERROR'
                          ? 'bg-rose-100 text-rose-800'
                          : 'bg-amber-100 text-amber-800'
                      }`}
                    >
                      {iss.severity === 'ERROR' ? '錯誤' : '警告'}
                    </span>
                  </td>
                  <td className="py-2.5 px-3 text-slate-700">
                    <div className="font-medium truncate max-w-[110px]" title={iss.sheetName}>
                      {iss.sheetName}
                    </div>
                    <div className="text-[11px] text-slate-500 font-mono">
                      {iss.cellRef ? `${iss.cellRef} (第${iss.row}列)` : '全表層級'}
                    </div>
                  </td>
                  <td className="py-2.5 px-3 text-slate-700">
                    <div className="font-mono text-[11px] text-slate-500">{iss.schoolCode || '-'}</div>
                    <div className="truncate max-w-[130px]" title={iss.schoolName}>
                      {iss.schoolName || '-'}
                    </div>
                  </td>
                  <td className="py-2.5 px-3 font-medium text-slate-800">{iss.columnLabel}</td>
                  <td className="py-2.5 px-3">
                    <code className="px-1.5 py-0.5 rounded bg-slate-100 text-slate-800 break-all">
                      {iss.currentValue || '(空白)'}
                    </code>
                  </td>
                  <td className="py-2.5 px-3 space-y-0.5">
                    <div className="text-slate-900 font-medium">{iss.message}</div>
                    <div className="text-[11px] text-slate-500">建議：{iss.suggestion}</div>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
          {filtered.length > 500 && (
            <div className="p-3 text-center text-xs text-slate-500 bg-slate-50 border-t border-slate-200">
              畫面僅顯示前 500 筆（共 {filtered.length} 筆符合條件），完整明細請點擊上方「匯出原檔標色退件版 Excel」。
            </div>
          )}
          {filtered.length === 0 && (
            <div className="p-8 text-center text-xs text-slate-500">沒有符合目前篩選條件的項目</div>
          )}
        </div>
      </div>
    </div>
  );
};
