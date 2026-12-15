import React from 'react';
import { AlertTriangle, CheckCircle2, FileText, XCircle } from 'lucide-react';
import type { ValidationResult } from '../../shared/types';

interface SummaryCardsProps {
  result: ValidationResult;
}

export const SummaryCards: React.FC<SummaryCardsProps> = ({ result }) => {
  const passed = result.errorCount === 0;
  const isEmailOnly = result.mode === 'email';

  return (
    <div className="space-y-3">
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3.5">
        <div className="rounded-xl border border-slate-200 bg-white p-4">
          <div className="flex items-center justify-between text-xs font-medium text-slate-500">
            <span>{isEmailOnly ? '受檢校管理者筆數' : '受檢資料筆數'}</span>
            <FileText className="w-4 h-4 text-slate-400" />
          </div>
          <div className="mt-2 flex items-baseline gap-2">
            <span className="text-2xl font-bold text-slate-900">
              {(isEmailOnly ? result.emailRowCount : result.rosterRowCount).toLocaleString()}
            </span>
            <span className="text-xs text-slate-500">{isEmailOnly ? '校管理者列' : '名冊列'}</span>
          </div>
          <div className="mt-1 text-xs text-slate-500">
            {isEmailOnly
              ? `${result.schoolStats.length} 所學校`
              : result.mode === 'cross'
                ? `校管理者 ${result.emailRowCount.toLocaleString()} 筆 · ${result.schoolStats.length} 所學校`
                : `${result.schoolStats.length} 所學校`}
          </div>
        </div>

        <div
          className={`rounded-xl border p-4 ${
            result.errorCount > 0 ? 'border-rose-200 bg-rose-50/50' : 'border-slate-200 bg-white'
          }`}
        >
          <div className="flex items-center justify-between text-xs font-medium text-rose-700">
            <span>必改錯誤 (ERROR)</span>
            <XCircle className="w-4 h-4 text-rose-500" />
          </div>
          <div className="mt-2 text-2xl font-bold text-rose-700">
            {result.errorCount.toLocaleString()}
          </div>
          <div className="mt-1 text-xs text-rose-600/80">
            {result.errorCount > 0 ? '違反格式或邏輯規範，須退件補正' : '無必改錯誤'}
          </div>
        </div>

        <div
          className={`rounded-xl border p-4 ${
            result.warningCount > 0 ? 'border-amber-200 bg-amber-50/50' : 'border-slate-200 bg-white'
          }`}
        >
          <div className="flex items-center justify-between text-xs font-medium text-amber-800">
            <span>警示複核 (WARNING)</span>
            <AlertTriangle className="w-4 h-4 text-amber-500" />
          </div>
          <div className="mt-2 text-2xl font-bold text-amber-800">
            {result.warningCount.toLocaleString()}
          </div>
          <div className="mt-1 text-xs text-amber-700/80">
            {result.warningCount > 0 ? '疑似異常或格式風險，建議人工確認' : '無警示項目'}
          </div>
        </div>

        <div
          className={`rounded-xl border p-4 ${
            passed ? 'border-emerald-200 bg-emerald-50/60' : 'border-rose-200 bg-white'
          }`}
        >
          <div className="flex items-center justify-between text-xs font-medium text-slate-600">
            <span>檢核結論</span>
            {passed ? (
              <CheckCircle2 className="w-4 h-4 text-emerald-600" />
            ) : (
              <XCircle className="w-4 h-4 text-rose-600" />
            )}
          </div>
          <div
            className={`mt-2 text-lg font-bold ${passed ? 'text-emerald-700' : 'text-rose-700'}`}
          >
            {passed ? '通過基本檢核' : '需退件修正'}
          </div>
          <div className="mt-1 text-xs text-slate-500">
            {result.moeLoadedCount > 0
              ? `已比對教育部 ${result.moeLoadedCount.toLocaleString()} 校名錄`
              : '未掛載教育部校碼對照表'}
          </div>
        </div>
      </div>

      {/* Per-subject breakdown strip for roster & cross modes */}
      {!isEmailOnly && result.subjectStats.length > 0 && (
        <div className="rounded-xl border border-slate-200 bg-white px-4 py-2.5 flex flex-wrap items-center gap-2">
          <span className="text-xs font-semibold text-slate-500 mr-1">各科資料統計：</span>
          {result.subjectStats.map((s) => (
            <div
              key={s.code}
              className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg border text-xs ${
                s.errorCount > 0
                  ? 'border-rose-200 bg-rose-50/70 text-rose-900'
                  : s.count > 0
                    ? 'border-slate-200 bg-slate-50 text-slate-800'
                    : 'border-slate-100 bg-white text-slate-400'
              }`}
            >
              <span className="font-bold">{s.code}</span>
              <span>{s.label}</span>
              <span className="font-mono text-[11px] opacity-80">{s.count} 筆</span>
              {s.errorCount > 0 && (
                <span className="text-[11px] font-bold text-rose-700">({s.errorCount}錯)</span>
              )}
            </div>
          ))}
        </div>
      )}
    </div>
  );
};
