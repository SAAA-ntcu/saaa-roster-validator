import React from 'react';
import { Database, Download, RotateCcw, Trash2, Upload } from 'lucide-react';
import {
  ALL_GRADES,
  ALL_SUBJECTS,
  CONFIG_PRESETS,
  DEFAULT_CONFIG,
  SUBJECT_LABELS,
} from '../../shared/defaultConfig';
import type { MoeInspectResponse, ValidationConfig } from '../../shared/types';

interface ConfigPanelProps {
  config: ValidationConfig;
  moeStatus: MoeInspectResponse | null;
  onChange: (next: ValidationConfig) => void;
  onSelectMoeFile: () => void;
  onClearMoeFile: () => void;
  onExportConfig: () => void;
  onImportConfig: () => void;
}

export const ConfigPanel: React.FC<ConfigPanelProps> = ({
  config,
  moeStatus,
  onChange,
  onSelectMoeFile,
  onClearMoeFile,
  onExportConfig,
  onImportConfig,
}) => {
  const toggleGrade = (grade: number) => {
    const exists = config.allowedGrades.includes(grade);
    const next = exists
      ? config.allowedGrades.filter((g) => g !== grade)
      : [...config.allowedGrades, grade].sort((a, b) => a - b);
    if (next.length === 0) return;
    onChange({ ...config, allowedGrades: next });
  };

  const toggleSubject = (subj: string) => {
    const exists = config.allowedSubjects.includes(subj);
    const next = exists
      ? config.allowedSubjects.filter((s) => s !== subj)
      : [...config.allowedSubjects, subj];
    if (next.length === 0) return;
    onChange({ ...config, allowedSubjects: next });
  };

  const toggleBool = (key: keyof ValidationConfig) => {
    onChange({ ...config, [key]: !config[key] });
  };

  return (
    <aside className="w-80 shrink-0 border-r border-slate-200 bg-white overflow-y-auto p-5 space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-sm font-bold tracking-wide text-slate-800 uppercase">檢核參數設定</h2>
        <button
          type="button"
          onClick={() => onChange({ ...DEFAULT_CONFIG, moeSchoolFilePath: config.moeSchoolFilePath })}
          className="inline-flex items-center gap-1 text-xs text-slate-500 hover:text-slate-800 cursor-pointer"
          title="重設為 116 年度預設值"
        >
          <RotateCcw className="w-3.5 h-3.5" />
          重設預設
        </button>
      </div>

      {/* Presets */}
      <div className="space-y-1.5">
        <label className="block text-xs font-semibold text-slate-600">快速套用預設</label>
        <div className="grid grid-cols-1 gap-1.5">
          {CONFIG_PRESETS.map((preset) => (
            <button
              key={preset.id}
              type="button"
              onClick={() => onChange({ ...config, ...preset.patch })}
              className="text-left px-3 py-2 rounded-lg border border-slate-200 hover:border-indigo-300 hover:bg-indigo-50/50 transition cursor-pointer"
            >
              <div className="text-xs font-semibold text-slate-800">{preset.label}</div>
              <div className="text-[11px] text-slate-500 mt-0.5">{preset.description}</div>
            </button>
          ))}
        </div>
      </div>

      {/* Year & Sheet Names */}
      <div className="space-y-3 pt-2 border-t border-slate-100">
        <div>
          <label className="block text-xs font-semibold text-slate-600 mb-1">學力檢測年度</label>
          <input
            type="number"
            min={100}
            max={200}
            value={config.year}
            onChange={(e) => onChange({ ...config, year: Number(e.target.value) || 116 })}
            className="w-full px-3 py-1.5 text-sm rounded-lg border border-slate-300 focus:outline-none focus:ring-2 focus:ring-indigo-500"
          />
        </div>

        <div>
          <label className="block text-xs font-semibold text-slate-600 mb-1.5">允許施測年級</label>
          <div className="flex flex-wrap gap-1.5">
            {ALL_GRADES.map((g) => {
              const active = config.allowedGrades.includes(g);
              return (
                <button
                  key={g}
                  type="button"
                  onClick={() => toggleGrade(g)}
                  className={`px-2.5 py-1 rounded-md text-xs font-medium border transition cursor-pointer ${
                    active
                      ? 'bg-indigo-600 text-white border-indigo-600'
                      : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                  }`}
                >
                  {g} 年級
                </button>
              );
            })}
          </div>
        </div>

        <div>
          <label className="block text-xs font-semibold text-slate-600 mb-1.5">允許測驗科目代碼</label>
          <div className="flex flex-wrap gap-1.5">
            {ALL_SUBJECTS.map((s) => {
              const active = config.allowedSubjects.includes(s);
              return (
                <button
                  key={s}
                  type="button"
                  onClick={() => toggleSubject(s)}
                  className={`px-2.5 py-1 rounded-md text-xs font-medium border transition cursor-pointer ${
                    active
                      ? 'bg-indigo-600 text-white border-indigo-600'
                      : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                  }`}
                >
                  {s} {SUBJECT_LABELS[s]}
                </button>
              );
            })}
          </div>
        </div>
      </div>

      {/* Rule Toggles */}
      <div className="space-y-2 pt-2 border-t border-slate-100">
        <div className="text-xs font-semibold text-slate-600 mb-1">進階檢核開關</div>
        {(
          [
            ['checkTaiwanGeo', '縣市與鄉鎮市區合法性比對'],
            ['checkIdChecksum', '身分證 / 居留證檢核碼驗證'],
            ['checkSeatSequence', '跨班座號延續編排與跳號偵測'],
            ['checkCrossSubject', '同生跨科基本資料一致性比對'],
            ['checkTextFormat', '代碼欄非「文字」格式風險提醒'],
          ] as [keyof ValidationConfig, string][]
        ).map(([key, label]) => (
          <label key={key} className="flex items-start gap-2.5 text-xs text-slate-700 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={Boolean(config[key])}
              onChange={() => toggleBool(key)}
              className="mt-0.5 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
            />
            <span>{label}</span>
          </label>
        ))}
      </div>

      {/* MOE School Reference Table */}
      <div className="space-y-2 pt-2 border-t border-slate-100">
        <div className="flex items-center gap-1.5 text-xs font-semibold text-slate-600">
          <Database className="w-3.5 h-3.5 text-indigo-600" />
          教育部學校代碼對照表（選配）
        </div>
        <p className="text-[11px] text-slate-500 leading-relaxed">
          匯入教育部統計處學校名錄（.xlsx / .csv），即可自動核對校碼、校名、縣市與國中小學制是否一致。
        </p>

        {config.moeSchoolFilePath ? (
          <div className="rounded-lg border border-emerald-200 bg-emerald-50/70 p-2.5 space-y-1.5">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-semibold text-emerald-800 truncate" title={config.moeSchoolFilePath}>
                {config.moeSchoolFilePath.split(/[\\/]/).pop()}
              </span>
              <button
                type="button"
                onClick={onClearMoeFile}
                className="text-slate-400 hover:text-rose-600 cursor-pointer"
                title="移除對照表"
              >
                <Trash2 className="w-3.5 h-3.5" />
              </button>
            </div>
            {moeStatus && moeStatus.ok && (
              <div className="text-[11px] text-emerald-700">已載入 {moeStatus.count.toLocaleString()} 所學校資料</div>
            )}
            {moeStatus && !moeStatus.ok && (
              <div className="text-[11px] text-rose-700">載入失敗：{moeStatus.error}</div>
            )}
          </div>
        ) : (
          <button
            type="button"
            onClick={onSelectMoeFile}
            className="w-full py-2 px-3 rounded-lg border border-dashed border-slate-300 text-xs font-medium text-slate-700 hover:border-indigo-400 hover:bg-indigo-50/40 transition cursor-pointer"
          >
            選擇學校代碼表 (.xlsx / .csv)
          </button>
        )}
      </div>

      {/* Import / Export Config */}
      <div className="pt-2 border-t border-slate-100 flex gap-2">
        <button
          type="button"
          onClick={onImportConfig}
          className="flex-1 inline-flex items-center justify-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-lg transition cursor-pointer"
        >
          <Upload className="w-3.5 h-3.5" />
          匯入設定
        </button>
        <button
          type="button"
          onClick={onExportConfig}
          className="flex-1 inline-flex items-center justify-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-lg transition cursor-pointer"
        >
          <Download className="w-3.5 h-3.5" />
          匯出設定
        </button>
      </div>
    </aside>
  );
};
