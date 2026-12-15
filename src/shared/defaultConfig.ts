import type { ValidationConfig } from './types';

export const DEFAULT_CONFIG: ValidationConfig = {
  year: 116,
  rosterSheetName: '學生名冊',
  emailSheetName: '校管理者Email列表',
  allowedGrades: [3, 8],
  allowedSubjects: ['C', 'E', 'M', 'S', 'Q'],
  checkTaiwanGeo: true,
  checkIdChecksum: true,
  checkSeatSequence: true,
  checkCrossSubject: true,
  checkTextFormat: true,
  moeSchoolFilePath: null,
};

export interface ConfigPreset {
  id: string;
  label: string;
  description: string;
  patch: Partial<ValidationConfig>;
}

export const CONFIG_PRESETS: ConfigPreset[] = [
  {
    id: 'stage1-q-116',
    label: '116年度階段一：問卷名冊（僅 Q）',
    description: '3月底建置問卷系統名冊：3、8年級，科目僅開放 Q（問卷）',
    patch: {
      year: 116,
      allowedGrades: [3, 8],
      allowedSubjects: ['Q'],
    },
  },
  {
    id: 'stage2-all-116',
    label: '116年度階段二：施測名冊（五科全開）',
    description: '正式施測回傳名冊：3、8年級，開放 C / E / M / S / Q',
    patch: {
      year: 116,
      allowedGrades: [3, 8],
      allowedSubjects: ['C', 'E', 'M', 'S', 'Q'],
    },
  },
  {
    id: 'all-grades',
    label: '全學段通用（3–8年級，五科全開）',
    description: '開放國小3–6年級及國中7–8年級（適用跨年級施測縣市）',
    patch: {
      allowedGrades: [3, 4, 5, 6, 7, 8],
      allowedSubjects: ['C', 'E', 'M', 'S', 'Q'],
    },
  },
];

export const SUBJECT_LABELS: Record<string, string> = {
  C: '國文',
  E: '英文',
  M: '數學',
  S: '自然',
  Q: '問卷',
};

export const ALL_GRADES = [3, 4, 5, 6, 7, 8] as const;
export const ALL_SUBJECTS = ['C', 'E', 'M', 'S', 'Q'] as const;
