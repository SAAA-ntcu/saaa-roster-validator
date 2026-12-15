import { getBaseName } from '../shared/pathUtils';
import { ALL_SUBJECTS, SUBJECT_LABELS } from '../shared/defaultConfig';
import { analyzeEmailDomain } from '../shared/taiwanEmailDomains';
import { isValidCounty, isValidDistrict, normalizeTai } from '../shared/taiwanGeo';
import type {
  LeadingZeroFixCandidate,
  MoeSchoolRecord,
  SchoolStats,
  Severity,
  SubjectStats,
  ValidationConfig,
  ValidationIssue,
  ValidationMode,
  ValidationResult,
} from '../shared/types';
import {
  columnIndexToLetter,
  type ParsedRow,
  type ParsedSheet,
  readEmailSheetFromBuffer,
  readRosterSheetFromBuffer,
  readWorkbookDataFromBuffer,
} from './excelReaderCore';
import { normalizeSchoolName, stripBranchSuffix } from './moeCore';
import { validateTaiwanId } from './taiwanId';

const ROSTER_COLS = {
  COUNTY: 1,
  DISTRICT: 2,
  SCHOOL_CODE: 3,
  SCHOOL_NAME: 4,
  BRANCH: 5,
  SUBJECT: 6,
  GRADE: 7,
  CLASS_CODE: 8,
  CLASS_NAME: 9,
  SEAT: 10,
  STUDENT_NAME: 11,
  GENDER: 12,
  NATIONAL_ID: 13,
  TEACHER_NAME: 14,
  GIFTED: 15,
  SPECIAL: 16,
  INDIGENOUS: 17,
  NEW_IMMIGRANT: 18,
  ART_CLASS: 19,
  SPORTS_CLASS: 20,
  HOMESCHOOL: 21,
} as const;

const EMAIL_COLS = {
  SCHOOL_CODE: 1,
  SCHOOL_NAME: 2,
  TITLE: 3,
  NAME: 4,
  EMAIL: 5,
} as const;

const EXPECTED_ROSTER_HEADERS: Record<number, string[]> = {
  1: ['縣市'],
  2: ['學校所屬區域(鄉鎮區)'],
  3: ['學校代碼'],
  4: ['學校名稱'],
  5: ['分校註記'],
  6: ['測驗科目代碼'],
  7: ['年級'],
  8: ['班級代碼'],
  9: ['班級名稱'],
  10: ['座號'],
  11: ['學生姓名'],
  12: ['性別代碼'],
  13: ['身分證字號'],
  14: ['導師姓名'],
  15: ['資賦優異'],
  16: ['特殊生(成績不列入平均)'],
  17: ['原住民子女'],
  18: ['新住民子女'],
  19: ['藝才班學生'],
  20: ['體育班學生'],
  21: ['非學校型態實驗教育者(在家教育)'],
};

const EXPECTED_EMAIL_HEADERS: Record<number, string[]> = {
  1: ['學校代碼'],
  2: ['學校名稱(含所屬鄉鎮區)'],
  3: ['校管理者職稱'],
  4: ['校管理者姓名'],
  5: ['校管理Email', '校管理者Email'],
};

const ROSTER_LABELS: Record<number, string> = {
  1: 'A 縣市',
  2: 'B 鄉鎮區',
  3: 'C 學校代碼',
  4: 'D 學校名稱',
  5: 'E 分校註記',
  6: 'F 測驗科目代碼',
  7: 'G 年級',
  8: 'H 班級代碼',
  9: 'I 班級名稱',
  10: 'J 座號',
  11: 'K 學生姓名',
  12: 'L 性別代碼',
  13: 'M 身分證字號',
  14: 'N 導師姓名',
  15: 'O 資賦優異',
  16: 'P 特殊生',
  17: 'Q 原住民子女',
  18: 'R 新住民子女',
  19: 'S 藝才班學生',
  20: 'T 體育班學生',
  21: 'U 在家教育',
};

const EMAIL_LABELS: Record<number, string> = {
  1: 'A 學校代碼',
  2: 'B 學校名稱(含所屬鄉鎮區)',
  3: 'C 校管理者職稱',
  4: 'D 校管理者姓名',
  5: 'E 校管理Email',
};

const CHINESE_SUBJECT_MAP: Record<string, string> = {
  國文: 'C',
  國語: 'C',
  國語文: 'C',
  英文: 'E',
  英語: 'E',
  英語文: 'E',
  數學: 'M',
  自然: 'S',
  自然科學: 'S',
  問卷: 'Q',
  共同問卷: 'Q',
};

function normalizeHeader(s: string): string {
  return s
    .replace(/\s+/g, '')
    .replace(/（/g, '(')
    .replace(/）/g, ')')
    .trim();
}

function hasFullWidthDigitsOrLetters(s: string): boolean {
  return /[０-９Ａ-Ｚａ-ｚ]/.test(s);
}

function toHalfWidthAscii(s: string): string {
  return s.replace(/[０-９Ａ-Ｚａ-ｚ]/g, (ch) =>
    String.fromCharCode(ch.charCodeAt(0) - 0xfee0)
  );
}

function detectInvisibleIssue(s: string): { kind: string; cleaned: string } | null {
  const issues: string[] = [];
  if (/[\r\n]/.test(s)) issues.push('儲存格內換行符號');
  if (/[\u200B-\u200D\uFEFF]/.test(s)) issues.push('零寬隱形字元');
  if (/\u00A0/.test(s)) issues.push('不間斷空白（NBSP）');
  if (/\u3000/.test(s)) issues.push('全形空白（　）');
  if (issues.length === 0) return null;
  const cleaned = s
    .replace(/[\r\n]+/g, '')
    .replace(/[\u200B-\u200D\uFEFF]/g, '')
    .replace(/[\u00A0\u3000]/g, ' ')
    .trim();
  return { kind: issues.join('、'), cleaned };
}

function detectNameAnnotation(s: string): boolean {
  if (/[()（）[\]【】*＊]/.test(s)) return true;
  return /(轉出|轉入|請假|缺考|休學|特教|備註)/.test(s);
}

const SCHOOL_NAME_KEYWORD_RE =
  /(國民中小學|國民小學|國民中學|國小|國中|國中小|小學|中小學|中學|附小|附中|實小|實中|高中|女中|學校|分校|分班|學園)/;

function hasValidSchoolNameKeyword(name: string): boolean {
  const trimmed = name.trim();
  if (trimmed.length < 3) return false;
  if (!SCHOOL_NAME_KEYWORD_RE.test(trimmed)) return false;
  const stem = trimmed
    .replace(
      /(國民中小學|國民小學|國民中學|國小|國中|國中小|小學|中小學|中學|附小|附中|實小|實中|高中|女中|學校|分校|分班|學園)/g,
      ''
    )
    .replace(/\s+/g, '');
  return stem.length >= 1;
}

function detectGarbledText(s: string): string | null {
  if (/[\ufffd]/.test(s)) return '含亂碼替換字元（）';
  if (/[\uE000-\uF8FF]/.test(s)) return '含造字區私用字元（無法正常顯示）';
  if (/[?？]/.test(s)) return '含問號字元（常見於難字轉檔遺失）';
  if (/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/.test(s)) return '含不可見控制字元';
  if (/^[\d\s\-_.,!@#$%^&*()+=~`'"/\\|<>:;]+$/.test(s)) return '僅含數字或符號，非正常姓名';
  return null;
}

function charOverlapRatio(a: string, b: string): number {
  if (!a || !b) return 0;
  const setA = new Set(a.split(''));
  const setB = new Set(b.split(''));
  let inter = 0;
  for (const ch of setA) {
    if (setB.has(ch)) inter++;
  }
  const union = new Set([...setA, ...setB]).size;
  return union === 0 ? 0 : inter / union;
}

function parseExplicitGradeFromClassName(className: string): number | null {
  const match = className.trim().match(/^(?:國小|國中)?([1-9一二三四五六七八九])\s*(?:年|年級)/);
  if (!match) return null;
  const token = match[1];
  const map: Record<string, number> = {
    '1': 1, 一: 1,
    '2': 2, 二: 2,
    '3': 3, 三: 3,
    '4': 4, 四: 4,
    '5': 5, 五: 5,
    '6': 6, 六: 6,
    '7': 7, 七: 7,
    '8': 8, 八: 8,
    '9': 9, 九: 9,
  };
  return map[token] ?? null;
}

function val(row: ParsedRow, col: number): string {
  return row.cells.get(col)?.trimmed ?? '';
}

function cellRef(row: ParsedRow, col: number): string {
  return row.cells.get(col)?.cellRef ?? `${columnIndexToLetter(col)}${row.rowNumber}`;
}

interface ValidationContext {
  issues: ValidationIssue[];
  leadingZeroFixes: LeadingZeroFixCandidate[];
  pushIssue: (partial: Omit<ValidationIssue, 'id'>) => void;
  pushFix: (partial: Omit<LeadingZeroFixCandidate, 'id'>) => void;
}

function createContext(): ValidationContext {
  const issues: ValidationIssue[] = [];
  const leadingZeroFixes: LeadingZeroFixCandidate[] = [];
  let issueSeq = 0;
  let fixSeq = 0;

  return {
    issues,
    leadingZeroFixes,
    pushIssue: (partial) => {
      issueSeq++;
      issues.push({ id: `ISS-${issueSeq}`, ...partial });
    },
    pushFix: (partial) => {
      fixSeq++;
      leadingZeroFixes.push({ id: `FIX-${fixSeq}`, ...partial });
    },
  };
}

export async function validateRosterBuffer(
  data: Uint8Array | ArrayBuffer,
  filePath: string,
  config: ValidationConfig,
  moeMap?: Map<string, MoeSchoolRecord>
): Promise<ValidationResult> {
  const rosterSheet = await readRosterSheetFromBuffer(data, filePath, config);
  return runValidationPipeline({
    mode: 'roster',
    filePath,
    rosterSheet,
    emailSheet: undefined,
    config,
    moeMap,
  });
}

export async function validateEmailBuffer(
  data: Uint8Array | ArrayBuffer,
  filePath: string,
  config: ValidationConfig,
  moeMap?: Map<string, MoeSchoolRecord>
): Promise<ValidationResult> {
  const emailSheet = await readEmailSheetFromBuffer(data, filePath, config);
  return runValidationPipeline({
    mode: 'email',
    filePath,
    rosterSheet: undefined,
    emailSheet,
    config,
    moeMap,
  });
}

export async function validateCrossBuffers(
  rosterData: Uint8Array | ArrayBuffer,
  rosterFilePath: string,
  emailData: Uint8Array | ArrayBuffer,
  emailFilePath: string,
  config: ValidationConfig,
  moeMap?: Map<string, MoeSchoolRecord>
): Promise<ValidationResult> {
  if (rosterFilePath === emailFilePath) {
    const parsed = await readWorkbookDataFromBuffer(rosterData, rosterFilePath, config);
    return runValidationPipeline({
      mode: 'cross',
      filePath: rosterFilePath,
      rosterSheet: parsed.rosterSheet,
      emailSheet: parsed.emailSheet,
      config,
      moeMap,
    });
  }

  const [rosterSheet, emailSheet] = await Promise.all([
    readRosterSheetFromBuffer(rosterData, rosterFilePath, config),
    readEmailSheetFromBuffer(emailData, emailFilePath, config),
  ]);

  return runValidationPipeline({
    mode: 'cross',
    filePath: rosterFilePath,
    secondaryFilePath: emailFilePath,
    rosterSheet,
    emailSheet,
    config,
    moeMap,
  });
}

export async function validateWorkbookBuffer(
  data: Uint8Array | ArrayBuffer,
  filePath: string,
  config: ValidationConfig,
  moeMap?: Map<string, MoeSchoolRecord>
): Promise<ValidationResult> {
  return validateCrossBuffers(data, filePath, data, filePath, config, moeMap);
}

export function runValidationPipeline(params: {
  mode: ValidationMode;
  filePath: string;
  secondaryFilePath?: string;
  rosterSheet?: ParsedSheet;
  emailSheet?: ParsedSheet;
  config: ValidationConfig;
  moeMap?: Map<string, MoeSchoolRecord>;
}): ValidationResult {
  const { mode, filePath, secondaryFilePath, rosterSheet, emailSheet, config, moeMap } = params;
  const ctx = createContext();

  if (rosterSheet) {
    checkSheetStructure(rosterSheet, EXPECTED_ROSTER_HEADERS, ROSTER_LABELS, ctx.pushIssue);
  }
  if (emailSheet) {
    checkSheetStructure(emailSheet, EXPECTED_EMAIL_HEADERS, EMAIL_LABELS, ctx.pushIssue);
  }

  const rosterRows = rosterSheet?.exists ? rosterSheet.rows : [];
  const emailRows = emailSheet?.exists ? emailSheet.rows : [];

  const rosterCountyByCode = new Map<string, string>();
  if (rosterSheet?.exists) {
    validateRosterRows(rosterSheet, rosterRows, config, moeMap, rosterCountyByCode, ctx);
    runRosterGroupChecks(rosterRows, rosterSheet.name, config, ctx.pushIssue);
  }

  const emailCodeCounts = new Map<string, ParsedRow[]>();
  const emailSchoolNamesByCode = new Map<string, string>();
  if (emailSheet?.exists) {
    validateEmailRows(
      emailSheet,
      emailRows,
      config,
      moeMap,
      rosterCountyByCode,
      emailCodeCounts,
      emailSchoolNamesByCode,
      ctx
    );
  }

  // Cross-sheet checks (only in cross mode)
  if (mode === 'cross' && rosterSheet?.exists && emailSheet?.exists) {
    runCrossSheetChecks(
      rosterRows,
      rosterSheet.name,
      emailSheet.name,
      emailCodeCounts,
      emailSchoolNamesByCode,
      ctx.pushIssue
    );
  }

  // MOE checks for whichever sheets are present
  if (moeMap && moeMap.size > 0) {
    if (rosterSheet?.exists) {
      runRosterMoeChecks(rosterRows, rosterSheet.name, moeMap, ctx.pushIssue);
    }
    if (emailSheet?.exists) {
      runEmailMoeChecks(emailRows, emailSheet.name, moeMap, ctx.pushIssue);
    }
  }

  const schoolStats = buildSchoolStats(rosterRows, emailRows, ctx.issues);
  const subjectStats = rosterSheet ? buildSubjectStats(rosterRows, ctx.issues) : [];

  const errorCount = ctx.issues.filter((i) => i.severity === 'ERROR').length;
  const warningCount = ctx.issues.filter((i) => i.severity === 'WARNING').length;

  return {
    mode,
    filePath,
    fileName: getBaseName(filePath),
    secondaryFilePath,
    secondaryFileName: secondaryFilePath ? getBaseName(secondaryFilePath) : undefined,
    actualRosterSheetName: rosterSheet?.exists ? rosterSheet.name : undefined,
    actualEmailSheetName: emailSheet?.exists ? emailSheet.name : undefined,
    checkedAt: new Date().toISOString(),
    configUsed: config,
    moeLoadedCount: moeMap?.size ?? 0,
    rosterRowCount: rosterRows.length,
    emailRowCount: emailRows.length,
    errorCount,
    warningCount,
    issues: ctx.issues,
    schoolStats,
    subjectStats,
    leadingZeroFixes: ctx.leadingZeroFixes,
    rosterLastCol: rosterSheet?.lastCol ?? 21,
    emailLastCol: emailSheet?.lastCol ?? 5,
  };
}

function validateRosterRows(
  rosterSheet: ParsedSheet,
  rosterRows: ParsedRow[],
  config: ValidationConfig,
  moeMap: Map<string, MoeSchoolRecord> | undefined,
  rosterCountyByCode: Map<string, string>,
  ctx: ValidationContext
) {
  const allowedGradesSet = new Set(config.allowedGrades.map(String));
  const allowedSubjectsSet = new Set(config.allowedSubjects.map((s) => s.toUpperCase()));

  for (const row of rosterRows) {
    const sc = val(row, ROSTER_COLS.SCHOOL_CODE);
    const sn = val(row, ROSTER_COLS.SCHOOL_NAME);

    if (row.hidden) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.COUNTY,
        cellRef: cellRef(row, ROSTER_COLS.COUNTY),
        columnLabel: '整列狀態',
        schoolCode: sc,
        schoolName: sn,
        severity: 'WARNING',
        ruleCode: 'FMT_HIDDEN_ROW',
        currentValue: `第 ${row.rowNumber} 列（已隱藏）`,
        message: '此列在 Excel 中被設為「隱藏列」，程式仍會讀取此筆資料',
        suggestion: '若為轉出或未受測學生，請直接「刪除整列」，勿僅用隱藏列代替',
      });
    }

    for (let c = 1; c <= 21; c++) {
      const cell = row.cells.get(c);
      if (!cell) continue;
      const invis = detectInvisibleIssue(cell.text);
      if (invis) {
        ctx.pushFix({
          sheetName: rosterSheet.name,
          row: row.rowNumber,
          col: c,
          cellRef: cell.cellRef,
          columnLabel: ROSTER_LABELS[c],
          fieldKind: 'strip_invisible',
          originalValue: JSON.stringify(cell.text),
          suggestedValue: invis.cleaned,
          moeVerified: false,
          rowSchoolName: sn,
        });
        ctx.pushIssue({
          sheetName: rosterSheet.name,
          row: row.rowNumber,
          col: c,
          cellRef: cell.cellRef,
          columnLabel: ROSTER_LABELS[c],
          schoolCode: sc,
          schoolName: sn,
          severity: 'WARNING',
          ruleCode: 'FMT_INVISIBLE_CHAR',
          currentValue: JSON.stringify(cell.text),
          message: `儲存格含有${invis.kind}`,
          suggestion: '建議清除隱形字元或全形空白（可使用上方一鍵清理）',
        });
      } else if (cell.hasEdgeWhitespace) {
        ctx.pushIssue({
          sheetName: rosterSheet.name,
          row: row.rowNumber,
          col: c,
          cellRef: cell.cellRef,
          columnLabel: ROSTER_LABELS[c],
          schoolCode: sc,
          schoolName: sn,
          severity: 'WARNING',
          ruleCode: 'FMT_WHITESPACE',
          currentValue: JSON.stringify(cell.text),
          message: '儲存格前後含有多餘空白字元',
          suggestion: '移除文字前後的空白（避免比對或匯入失敗）',
        });
      }
    }

    // A: 縣市
    const county = val(row, ROSTER_COLS.COUNTY);
    if (!county) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.COUNTY,
        cellRef: cellRef(row, ROSTER_COLS.COUNTY),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.COUNTY],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_COUNTY_REQUIRED',
        currentValue: '',
        message: '縣市欄位不可為空',
        suggestion: '請填入學校所屬縣市名稱（例如：臺北市、彰化縣）',
      });
    } else if (config.checkTaiwanGeo && !isValidCounty(county)) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.COUNTY,
        cellRef: cellRef(row, ROSTER_COLS.COUNTY),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.COUNTY],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_COUNTY_INVALID',
        currentValue: county,
        message: `「${county}」不是有效的臺灣縣市名稱`,
        suggestion: '請填寫標準縣市名稱（例如：臺中市、新北市、屏東縣）',
      });
    }

    if (/^\d{6}$/.test(sc) && county && !rosterCountyByCode.has(sc)) {
      rosterCountyByCode.set(sc, county);
    }

    // B: 鄉鎮區
    const district = val(row, ROSTER_COLS.DISTRICT);
    if (!district) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.DISTRICT,
        cellRef: cellRef(row, ROSTER_COLS.DISTRICT),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.DISTRICT],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_DISTRICT_REQUIRED',
        currentValue: '',
        message: '學校所屬區域(鄉鎮區)不可為空',
        suggestion: '請填入鄉、鎮、市或區名稱（例如：銀河區、鹿港鎮）',
      });
    } else if (config.checkTaiwanGeo && county && isValidCounty(county) && !isValidDistrict(county, district)) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.DISTRICT,
        cellRef: cellRef(row, ROSTER_COLS.DISTRICT),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.DISTRICT],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_DISTRICT_INVALID',
        currentValue: district,
        message: `「${district}」不屬於「${county}」的合法鄉鎮市區`,
        suggestion: '請確認縣市與鄉鎮市區名稱是否正確（勿填學校地址）',
      });
    }

    // C: 學校代碼 (6-digit)
    checkFixedDigitCode({
      row,
      sheetName: rosterSheet.name,
      col: ROSTER_COLS.SCHOOL_CODE,
      columnLabel: ROSTER_LABELS[ROSTER_COLS.SCHOOL_CODE],
      expectedLen: 6,
      rulePrefix: 'ROSTER_SCHOOL_CODE',
      fieldKind: 'school_code',
      schoolCode: sc,
      schoolName: sn,
      checkTextFormat: config.checkTextFormat,
      moeMap,
      ctx,
    });

    // D: 學校名稱
    if (!sn) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.SCHOOL_NAME,
        cellRef: cellRef(row, ROSTER_COLS.SCHOOL_NAME),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.SCHOOL_NAME],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_SCHOOL_NAME_REQUIRED',
        currentValue: '',
        message: '學校名稱不可為空',
        suggestion: '請填寫完整學校名稱（若有分校請一併註記）',
      });
    } else {
      const garbled = detectGarbledText(sn);
      if (garbled) {
        ctx.pushIssue({
          sheetName: rosterSheet.name,
          row: row.rowNumber,
          col: ROSTER_COLS.SCHOOL_NAME,
          cellRef: cellRef(row, ROSTER_COLS.SCHOOL_NAME),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.SCHOOL_NAME],
          schoolCode: sc,
          schoolName: sn,
          severity: 'ERROR',
          ruleCode: 'ROSTER_SCHOOL_NAME_GARBLED',
          currentValue: sn,
          message: `學校名稱異常：${garbled}`,
          suggestion: '請重新輸入正確的學校名稱',
        });
      } else if (!hasValidSchoolNameKeyword(sn)) {
        ctx.pushIssue({
          sheetName: rosterSheet.name,
          row: row.rowNumber,
          col: ROSTER_COLS.SCHOOL_NAME,
          cellRef: cellRef(row, ROSTER_COLS.SCHOOL_NAME),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.SCHOOL_NAME],
          schoolCode: sc,
          schoolName: sn,
          severity: 'ERROR',
          ruleCode: 'ROSTER_SCHOOL_NAME_INVALID',
          currentValue: sn,
          message: `學校名稱「${sn}」缺少正式學校關鍵字（如國小、國民小學、國中、國民中學、附小、附中、實小、實中、中學、學校等）`,
          suggestion: '請填寫完整學校名稱（例如：月亮國小、銀河國中、政大附中），勿填入簡稱或非校名文字',
        });
      }
    }

    // E: 分校註記
    const branch = val(row, ROSTER_COLS.BRANCH);
    if (!branch) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.BRANCH,
        cellRef: cellRef(row, ROSTER_COLS.BRANCH),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.BRANCH],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_BRANCH_REQUIRED',
        currentValue: '',
        message: '分校註記不可為空',
        suggestion: '無分校請填「0」；有分校請依序填「1」、「2」、「3」...',
      });
    } else if (hasFullWidthDigitsOrLetters(branch)) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.BRANCH,
        cellRef: cellRef(row, ROSTER_COLS.BRANCH),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.BRANCH],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'FMT_FULLWIDTH',
        currentValue: branch,
        message: '分校註記不可使用全形數字',
        suggestion: '請改為半形數字（0、1、2...）',
      });
    } else if (!/^\d+$/.test(branch)) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.BRANCH,
        cellRef: cellRef(row, ROSTER_COLS.BRANCH),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.BRANCH],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_BRANCH_FORMAT',
        currentValue: branch,
        message: `分校註記「${branch}」格式錯誤`,
        suggestion: '請填寫半形非負整數（無分校填 0，有分校填 1、2、3...）',
      });
    }

    // F: 測驗科目代碼
    const subject = val(row, ROSTER_COLS.SUBJECT);
    const allowedSubjList = [...allowedSubjectsSet]
      .map((code) => `${code}(${SUBJECT_LABELS[code] ?? code})`)
      .join('、');
    if (!subject) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.SUBJECT,
        cellRef: cellRef(row, ROSTER_COLS.SUBJECT),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.SUBJECT],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_SUBJECT_REQUIRED',
        currentValue: '',
        message: '測驗科目代碼不可為空',
        suggestion: `請填入大寫英文代碼：${allowedSubjList}`,
      });
    } else if (hasFullWidthDigitsOrLetters(subject)) {
      const halfUpper = toHalfWidthAscii(subject).toUpperCase();
      const canFix = allowedSubjectsSet.has(halfUpper);
      if (canFix) {
        ctx.pushFix({
          sheetName: rosterSheet.name,
          row: row.rowNumber,
          col: ROSTER_COLS.SUBJECT,
          cellRef: cellRef(row, ROSTER_COLS.SUBJECT),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.SUBJECT],
          fieldKind: 'subject_case',
          originalValue: subject,
          suggestedValue: halfUpper,
          moeVerified: false,
          rowSchoolName: sn,
        });
      }
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.SUBJECT,
        cellRef: cellRef(row, ROSTER_COLS.SUBJECT),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.SUBJECT],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'FMT_FULLWIDTH',
        currentValue: subject,
        message: '測驗科目代碼不可使用全形英文字母',
        suggestion: canFix
          ? `可透過上方一鍵修正轉為半形大寫「${halfUpper}（${SUBJECT_LABELS[halfUpper] ?? halfUpper}）」`
          : `請改為半形大寫字母（${allowedSubjList}）`,
      });
    } else if (CHINESE_SUBJECT_MAP[subject]) {
      const mapped = CHINESE_SUBJECT_MAP[subject];
      if (allowedSubjectsSet.has(mapped)) {
        ctx.pushFix({
          sheetName: rosterSheet.name,
          row: row.rowNumber,
          col: ROSTER_COLS.SUBJECT,
          cellRef: cellRef(row, ROSTER_COLS.SUBJECT),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.SUBJECT],
          fieldKind: 'subject_case',
          originalValue: subject,
          suggestedValue: mapped,
          moeVerified: false,
          rowSchoolName: sn,
        });
      }
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.SUBJECT,
        cellRef: cellRef(row, ROSTER_COLS.SUBJECT),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.SUBJECT],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_SUBJECT_INVALID',
        currentValue: subject,
        message: `測驗科目代碼不可直接填中文「${subject}」`,
        suggestion: `請將「${subject}」改為大寫代碼「${mapped}（${SUBJECT_LABELS[mapped]}）」（可用上方一鍵修正）`,
      });
    } else if (subject !== subject.toUpperCase() && allowedSubjectsSet.has(subject.toUpperCase())) {
      const upper = subject.toUpperCase();
      ctx.pushFix({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.SUBJECT,
        cellRef: cellRef(row, ROSTER_COLS.SUBJECT),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.SUBJECT],
        fieldKind: 'subject_case',
        originalValue: subject,
        suggestedValue: upper,
        moeVerified: false,
        rowSchoolName: sn,
      });
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.SUBJECT,
        cellRef: cellRef(row, ROSTER_COLS.SUBJECT),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.SUBJECT],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_SUBJECT_CASE',
        currentValue: subject,
        message: `測驗科目代碼為小寫「${subject}」，依規定須為半形大寫「${upper}（${SUBJECT_LABELS[upper] ?? upper}）」`,
        suggestion: `可透過上方一鍵修正為大寫「${upper}」`,
      });
    } else if (!allowedSubjectsSet.has(subject.toUpperCase()) || subject !== subject.toUpperCase()) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.SUBJECT,
        cellRef: cellRef(row, ROSTER_COLS.SUBJECT),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.SUBJECT],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_SUBJECT_INVALID',
        currentValue: subject,
        message: `測驗科目代碼「${subject}」不在允許範圍`,
        suggestion: `請填入大寫代碼：${allowedSubjList}`,
      });
    }

    // G: 年級
    const grade = val(row, ROSTER_COLS.GRADE);
    if (!grade) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.GRADE,
        cellRef: cellRef(row, ROSTER_COLS.GRADE),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.GRADE],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_GRADE_REQUIRED',
        currentValue: '',
        message: '年級不可為空',
        suggestion: `請填入半形數字年級（本設定允許：${[...allowedGradesSet].join('、')}）`,
      });
    } else if (hasFullWidthDigitsOrLetters(grade)) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.GRADE,
        cellRef: cellRef(row, ROSTER_COLS.GRADE),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.GRADE],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'FMT_FULLWIDTH',
        currentValue: grade,
        message: '年級不可使用全形數字',
        suggestion: `請改為半形數字（${[...allowedGradesSet].join('、')}）`,
      });
    } else if (!allowedGradesSet.has(grade)) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.GRADE,
        cellRef: cellRef(row, ROSTER_COLS.GRADE),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.GRADE],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_GRADE_INVALID',
        currentValue: grade,
        message: `年級「${grade}」不符合目前允許的施測年級（${[...allowedGradesSet].join('、')}）`,
        suggestion: '請確認年級填報是否正確，或調整左側設定中的允許年級',
      });
    }

    // H: 班級代碼 (3-digit)
    const classCodeValid = checkFixedDigitCode({
      row,
      sheetName: rosterSheet.name,
      col: ROSTER_COLS.CLASS_CODE,
      columnLabel: ROSTER_LABELS[ROSTER_COLS.CLASS_CODE],
      expectedLen: 3,
      rulePrefix: 'ROSTER_CLASS_CODE',
      fieldKind: 'class_code',
      schoolCode: sc,
      schoolName: sn,
      checkTextFormat: config.checkTextFormat,
      moeMap,
      ctx,
    });

    // I: 班級名稱
    const className = val(row, ROSTER_COLS.CLASS_NAME);
    if (!className) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.CLASS_NAME,
        cellRef: cellRef(row, ROSTER_COLS.CLASS_NAME),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.CLASS_NAME],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_CLASS_NAME_REQUIRED',
        currentValue: '',
        message: '班級名稱不可為空',
        suggestion: '請填入班級原始名稱（如：三年甲班、8年1班）',
      });
    } else {
      const garbled = detectGarbledText(className);
      if (garbled) {
        ctx.pushIssue({
          sheetName: rosterSheet.name,
          row: row.rowNumber,
          col: ROSTER_COLS.CLASS_NAME,
          cellRef: cellRef(row, ROSTER_COLS.CLASS_NAME),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.CLASS_NAME],
          schoolCode: sc,
          schoolName: sn,
          severity: 'ERROR',
          ruleCode: 'ROSTER_CLASS_NAME_GARBLED',
          currentValue: className,
          message: `班級名稱異常：${garbled}`,
          suggestion: '請重新輸入正確班級名稱',
        });
      }
    }

    // J: 座號 (2-digit, 01-99)
    const seat = val(row, ROSTER_COLS.SEAT);
    const seatFormatOk = checkFixedDigitCode({
      row,
      sheetName: rosterSheet.name,
      col: ROSTER_COLS.SEAT,
      columnLabel: ROSTER_LABELS[ROSTER_COLS.SEAT],
      expectedLen: 2,
      rulePrefix: 'ROSTER_SEAT',
      fieldKind: 'seat',
      schoolCode: sc,
      schoolName: sn,
      checkTextFormat: config.checkTextFormat,
      moeMap,
      ctx,
    });
    if (seatFormatOk && seat === '00') {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.SEAT,
        cellRef: cellRef(row, ROSTER_COLS.SEAT),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.SEAT],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_SEAT_ZERO',
        currentValue: seat,
        message: '座號不可為 00',
        suggestion: '請填入 01 起的2碼班級座號',
      });
    }

    // K: 學生姓名
    const studentName = val(row, ROSTER_COLS.STUDENT_NAME);
    if (!studentName) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.STUDENT_NAME,
        cellRef: cellRef(row, ROSTER_COLS.STUDENT_NAME),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.STUDENT_NAME],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_STUDENT_NAME_REQUIRED',
        currentValue: '',
        message: '學生姓名不可為空',
        suggestion: '請補填學生姓名',
      });
    } else {
      const garbled = detectGarbledText(studentName);
      if (garbled) {
        ctx.pushIssue({
          sheetName: rosterSheet.name,
          row: row.rowNumber,
          col: ROSTER_COLS.STUDENT_NAME,
          cellRef: cellRef(row, ROSTER_COLS.STUDENT_NAME),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.STUDENT_NAME],
          schoolCode: sc,
          schoolName: sn,
          severity: 'ERROR',
          ruleCode: 'ROSTER_STUDENT_NAME_GARBLED',
          currentValue: studentName,
          message: `學生姓名異常：${garbled}`,
          suggestion: '請確認是否為難字造字亂碼並補正',
        });
      } else if (detectNameAnnotation(studentName)) {
        ctx.pushIssue({
          sheetName: rosterSheet.name,
          row: row.rowNumber,
          col: ROSTER_COLS.STUDENT_NAME,
          cellRef: cellRef(row, ROSTER_COLS.STUDENT_NAME),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.STUDENT_NAME],
          schoolCode: sc,
          schoolName: sn,
          severity: 'WARNING',
          ruleCode: 'ROSTER_NAME_ANNOTATION',
          currentValue: studentName,
          message: `學生姓名「${studentName}」疑似夾帶括號、星號或狀態備註`,
          suggestion: '姓名欄請僅保留純姓名，勿附註轉出／請假等說明',
        });
      }
    }

    // L: 性別代碼
    const gender = val(row, ROSTER_COLS.GENDER);
    if (!gender) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.GENDER,
        cellRef: cellRef(row, ROSTER_COLS.GENDER),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.GENDER],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_GENDER_REQUIRED',
        currentValue: '',
        message: '性別代碼不可為空',
        suggestion: '男生請填「1」、女生請填「2」',
      });
    } else if (hasFullWidthDigitsOrLetters(gender)) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.GENDER,
        cellRef: cellRef(row, ROSTER_COLS.GENDER),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.GENDER],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'FMT_FULLWIDTH',
        currentValue: gender,
        message: '性別代碼不可使用全形數字',
        suggestion: '請改為半形「1」（男）或「2」（女）',
      });
    } else if (gender !== '1' && gender !== '2') {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.GENDER,
        cellRef: cellRef(row, ROSTER_COLS.GENDER),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.GENDER],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_GENDER_INVALID',
        currentValue: gender,
        message: `性別代碼「${gender}」無效`,
        suggestion: '男生請填「1」、女生請填「2」',
      });
    }

    // M: 身分證字號 / 居留證 (optional)
    const nid = val(row, ROSTER_COLS.NATIONAL_ID);
    let parsedIdGender: '1' | '2' | null = null;
    if (nid) {
      if (hasFullWidthDigitsOrLetters(nid)) {
        ctx.pushIssue({
          sheetName: rosterSheet.name,
          row: row.rowNumber,
          col: ROSTER_COLS.NATIONAL_ID,
          cellRef: cellRef(row, ROSTER_COLS.NATIONAL_ID),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.NATIONAL_ID],
          schoolCode: sc,
          schoolName: sn,
          severity: 'ERROR',
          ruleCode: 'FMT_FULLWIDTH',
          currentValue: nid,
          message: '身分證/居留證字號含全形英數字',
          suggestion: '請改為大寫半形英文字母＋半形數字',
        });
      } else if (config.checkIdChecksum) {
        const idCheck = validateTaiwanId(nid);
        if (idCheck.kind === 'passport_like') {
          ctx.pushIssue({
            sheetName: rosterSheet.name,
            row: row.rowNumber,
            col: ROSTER_COLS.NATIONAL_ID,
            cellRef: cellRef(row, ROSTER_COLS.NATIONAL_ID),
            columnLabel: ROSTER_LABELS[ROSTER_COLS.NATIONAL_ID],
            schoolCode: sc,
            schoolName: sn,
            severity: 'WARNING',
            ruleCode: 'ROSTER_ID_PASSPORT_LIKE',
            currentValue: nid,
            message: `「${nid}」非臺灣身分證或新舊式居留證格式，疑似外籍生護照號碼`,
            suggestion: '若為外籍生護照號碼請人工確認無誤（或依規定免填留空）',
          });
        } else if (!idCheck.valid) {
          ctx.pushIssue({
            sheetName: rosterSheet.name,
            row: row.rowNumber,
            col: ROSTER_COLS.NATIONAL_ID,
            cellRef: cellRef(row, ROSTER_COLS.NATIONAL_ID),
            columnLabel: ROSTER_LABELS[ROSTER_COLS.NATIONAL_ID],
            schoolCode: sc,
            schoolName: sn,
            severity: 'ERROR',
            ruleCode: 'ROSTER_ID_INVALID',
            currentValue: nid,
            message: `證件字號無效（已含身分證及新/舊式居留證檢核）：${idCheck.reason}`,
            suggestion: '請確認字母大寫及數字是否有誤（若無資料可依規定免填留空）',
          });
        } else {
          parsedIdGender = idCheck.gender;
        }
      } else if (!/^[A-Z][1289A-D]\d{8}$/.test(nid)) {
        ctx.pushIssue({
          sheetName: rosterSheet.name,
          row: row.rowNumber,
          col: ROSTER_COLS.NATIONAL_ID,
          cellRef: cellRef(row, ROSTER_COLS.NATIONAL_ID),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.NATIONAL_ID],
          schoolCode: sc,
          schoolName: sn,
          severity: 'ERROR',
          ruleCode: 'ROSTER_ID_FORMAT',
          currentValue: nid,
          message: '身分證/居留證字號格式不符（需為大寫英文＋半形數字共10碼）',
          suggestion: '請修正為正確大寫半形格式，或免填留空',
        });
      }
    }

    // N: 導師姓名 (optional)
    const teacherName = val(row, ROSTER_COLS.TEACHER_NAME);
    if (teacherName) {
      const garbled = detectGarbledText(teacherName);
      if (garbled) {
        ctx.pushIssue({
          sheetName: rosterSheet.name,
          row: row.rowNumber,
          col: ROSTER_COLS.TEACHER_NAME,
          cellRef: cellRef(row, ROSTER_COLS.TEACHER_NAME),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.TEACHER_NAME],
          schoolCode: sc,
          schoolName: sn,
          severity: 'WARNING',
          ruleCode: 'ROSTER_TEACHER_GARBLED',
          currentValue: teacherName,
          message: `導師姓名疑有異常：${garbled}`,
          suggestion: '請確認導師姓名是否正確（可免填）',
        });
      } else if (teacherName.length > 20) {
        ctx.pushIssue({
          sheetName: rosterSheet.name,
          row: row.rowNumber,
          col: ROSTER_COLS.TEACHER_NAME,
          cellRef: cellRef(row, ROSTER_COLS.TEACHER_NAME),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.TEACHER_NAME],
          schoolCode: sc,
          schoolName: sn,
          severity: 'WARNING',
          ruleCode: 'ROSTER_TEACHER_TOO_LONG',
          currentValue: teacherName,
          message: `導師姓名長度超過 20 字元（目前 ${teacherName.length} 字）`,
          suggestion: '請確認是否誤貼入其他欄位資料',
        });
      } else if (detectNameAnnotation(teacherName)) {
        ctx.pushIssue({
          sheetName: rosterSheet.name,
          row: row.rowNumber,
          col: ROSTER_COLS.TEACHER_NAME,
          cellRef: cellRef(row, ROSTER_COLS.TEACHER_NAME),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.TEACHER_NAME],
          schoolCode: sc,
          schoolName: sn,
          severity: 'WARNING',
          ruleCode: 'ROSTER_NAME_ANNOTATION',
          currentValue: teacherName,
          message: `導師姓名「${teacherName}」疑似夾帶括號、星號或狀態備註`,
          suggestion: '姓名欄請僅保留純姓名',
        });
      }
    }

    // O, Q-U: 身分註記 (blank or '1')
    for (const c of [
      ROSTER_COLS.GIFTED,
      ROSTER_COLS.INDIGENOUS,
      ROSTER_COLS.NEW_IMMIGRANT,
      ROSTER_COLS.ART_CLASS,
      ROSTER_COLS.SPORTS_CLASS,
      ROSTER_COLS.HOMESCHOOL,
    ]) {
      const flag = val(row, c);
      if (flag !== '' && flag !== '1') {
        ctx.pushIssue({
          sheetName: rosterSheet.name,
          row: row.rowNumber,
          col: c,
          cellRef: cellRef(row, c),
          columnLabel: ROSTER_LABELS[c],
          schoolCode: sc,
          schoolName: sn,
          severity: 'ERROR',
          ruleCode: 'ROSTER_FLAG_INVALID',
          currentValue: flag,
          message: `身分註記欄不可填「${flag}」`,
          suggestion: '具該身分者請填「1」，無則請保持空白（勿填 0、否 或打勾）',
        });
      }
    }

    // P: 特殊生 (blank or '1'|'2'|'3')
    const special = val(row, ROSTER_COLS.SPECIAL);
    if (special !== '' && special !== '1' && special !== '2' && special !== '3') {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.SPECIAL,
        cellRef: cellRef(row, ROSTER_COLS.SPECIAL),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.SPECIAL],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'ROSTER_SPECIAL_INVALID',
        currentValue: special,
        message: `特殊生代號「${special}」無效`,
        suggestion: '身心障礙填「1」、疑似生填「2」、其他報備填「3」，無則留空',
      });
    }

    // U: 在家教育人工覆核提醒
    const homeschool = val(row, ROSTER_COLS.HOMESCHOOL);
    if (homeschool === '1') {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.HOMESCHOOL,
        cellRef: cellRef(row, ROSTER_COLS.HOMESCHOOL),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.HOMESCHOOL],
        schoolCode: sc,
        schoolName: sn,
        severity: 'WARNING',
        ruleCode: 'ROSTER_HOMESCHOOL_REVIEW',
        currentValue: '1',
        message: '此生標記為「非學校型態實驗教育者（在家教育）」',
        suggestion: '請人工覆核該生之班級代碼、座號與實際施測安排',
      });
    }

    // O=1 且 P=1/2/3 衝突提醒 + 一鍵改選資優並刪除特殊生
    const gifted = val(row, ROSTER_COLS.GIFTED);
    if (gifted === '1' && (special === '1' || special === '2' || special === '3')) {
      ctx.pushFix({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.SPECIAL,
        cellRef: cellRef(row, ROSTER_COLS.SPECIAL),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.SPECIAL],
        fieldKind: 'clear_special_keep_gifted',
        originalValue: `O=1 且 P=${special}`,
        suggestedValue: '(清空 P 欄)',
        moeVerified: false,
        rowSchoolName: sn,
      });
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.SPECIAL,
        cellRef: cellRef(row, ROSTER_COLS.SPECIAL),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.SPECIAL],
        schoolCode: sc,
        schoolName: sn,
        severity: 'WARNING',
        ruleCode: 'CROSS_GIFTED_SPECIAL_CONFLICT',
        currentValue: `資優=1, 特殊生=${special}`,
        message: `學生同時勾選「資賦優異（O=1）」與「特殊生（P=${special}，成績不列入平均）」`,
        suggestion: '常見為誤將資優生歸類特教生；若非雙重特殊需求學生，可用上方「一鍵改選資優並刪除特殊生」清除 P 欄',
      });
    }

    // Layer 2 (Row-level cross checks)
    if (classCodeValid && allowedGradesSet.has(grade)) {
      const classCode = val(row, ROSTER_COLS.CLASS_CODE);
      if (classCode[0] !== grade) {
        ctx.pushIssue({
          sheetName: rosterSheet.name,
          row: row.rowNumber,
          col: ROSTER_COLS.CLASS_CODE,
          cellRef: cellRef(row, ROSTER_COLS.CLASS_CODE),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.CLASS_CODE],
          schoolCode: sc,
          schoolName: sn,
          severity: 'ERROR',
          ruleCode: 'CROSS_GRADE_CLASS_CODE',
          currentValue: `${grade} / ${classCode}`,
          message: `班級代碼「${classCode}」首碼與年級「${grade}」不一致`,
          suggestion: `年級為 ${grade} 時，班級代碼應為 ${grade} 開頭的 3 碼數字（例如 ${grade}01）`,
        });
      }
    }

    if (className && /^\d$/.test(grade)) {
      const explicitGrade = parseExplicitGradeFromClassName(className);
      if (explicitGrade !== null) {
        const gNum = Number(grade);
        const validNums =
          gNum === 7 ? [7, 1] : gNum === 8 ? [8, 2] : gNum === 9 ? [9, 3] : [gNum];
        if (!validNums.includes(explicitGrade)) {
          ctx.pushIssue({
            sheetName: rosterSheet.name,
            row: row.rowNumber,
            col: ROSTER_COLS.CLASS_NAME,
            cellRef: cellRef(row, ROSTER_COLS.CLASS_NAME),
            columnLabel: ROSTER_LABELS[ROSTER_COLS.CLASS_NAME],
            schoolCode: sc,
            schoolName: sn,
            severity: 'WARNING',
            ruleCode: 'CROSS_GRADE_CLASS_NAME',
            currentValue: `年級=${grade}, 班名=${className}`,
            message: `班級名稱「${className}」所含年級與填報年級「${grade}」可能不相符`,
            suggestion: '請人工確認年級或班級名稱是否填錯',
          });
        }
      }
    }

    if (parsedIdGender && (gender === '1' || gender === '2') && parsedIdGender !== gender) {
      ctx.pushIssue({
        sheetName: rosterSheet.name,
        row: row.rowNumber,
        col: ROSTER_COLS.GENDER,
        cellRef: cellRef(row, ROSTER_COLS.GENDER),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.GENDER],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'CROSS_ID_GENDER',
        currentValue: `性別=${gender}, 證件=${nid}`,
        message: `性別代碼「${gender}」與證件字號性別碼「${parsedIdGender}」不一致`,
        suggestion: '請核對學生性別代碼與身分證/居留證字號是否填錯',
      });
    }
  }
}

function validateEmailRows(
  emailSheet: ParsedSheet,
  emailRows: ParsedRow[],
  config: ValidationConfig,
  moeMap: Map<string, MoeSchoolRecord> | undefined,
  rosterCountyByCode: Map<string, string>,
  emailCodeCounts: Map<string, ParsedRow[]>,
  emailSchoolNamesByCode: Map<string, string>,
  ctx: ValidationContext
) {
  const emailUsageMap = new Map<string, { codes: Set<string>; rows: ParsedRow[] }>();
  const emailNameToCodes = new Map<string, { codes: Set<string>; rows: ParsedRow[] }>();

  for (const row of emailRows) {
    const sc = val(row, EMAIL_COLS.SCHOOL_CODE);
    const sn = val(row, EMAIL_COLS.SCHOOL_NAME);

    if (row.hidden) {
      ctx.pushIssue({
        sheetName: emailSheet.name,
        row: row.rowNumber,
        col: EMAIL_COLS.SCHOOL_CODE,
        cellRef: cellRef(row, EMAIL_COLS.SCHOOL_CODE),
        columnLabel: '整列狀態',
        schoolCode: sc,
        schoolName: sn,
        severity: 'WARNING',
        ruleCode: 'FMT_HIDDEN_ROW',
        currentValue: `第 ${row.rowNumber} 列（已隱藏）`,
        message: '此列在 Excel 中被設為「隱藏列」，程式仍會讀取此筆資料',
        suggestion: '若為不需要的學校紀錄請直接「刪除整列」，勿僅隱藏列',
      });
    }

    for (let c = 1; c <= 5; c++) {
      const cell = row.cells.get(c);
      if (!cell) continue;
      const invis = detectInvisibleIssue(cell.text);
      if (invis) {
        ctx.pushFix({
          sheetName: emailSheet.name,
          row: row.rowNumber,
          col: c,
          cellRef: cell.cellRef,
          columnLabel: EMAIL_LABELS[c],
          fieldKind: 'strip_invisible',
          originalValue: JSON.stringify(cell.text),
          suggestedValue: invis.cleaned,
          moeVerified: false,
          rowSchoolName: sn,
        });
        ctx.pushIssue({
          sheetName: emailSheet.name,
          row: row.rowNumber,
          col: c,
          cellRef: cell.cellRef,
          columnLabel: EMAIL_LABELS[c],
          schoolCode: sc,
          schoolName: sn,
          severity: 'WARNING',
          ruleCode: 'FMT_INVISIBLE_CHAR',
          currentValue: JSON.stringify(cell.text),
          message: `儲存格含有${invis.kind}`,
          suggestion: '建議清除隱形字元或全形空白（可使用上方一鍵清理）',
        });
      } else if (cell.hasEdgeWhitespace) {
        ctx.pushIssue({
          sheetName: emailSheet.name,
          row: row.rowNumber,
          col: c,
          cellRef: cell.cellRef,
          columnLabel: EMAIL_LABELS[c],
          schoolCode: sc,
          schoolName: sn,
          severity: 'WARNING',
          ruleCode: 'FMT_WHITESPACE',
          currentValue: JSON.stringify(cell.text),
          message: '儲存格前後含有多餘空白字元',
          suggestion: '移除文字前後空白字元',
        });
      }
    }

    const codeOk = checkFixedDigitCode({
      row,
      sheetName: emailSheet.name,
      col: EMAIL_COLS.SCHOOL_CODE,
      columnLabel: EMAIL_LABELS[EMAIL_COLS.SCHOOL_CODE],
      expectedLen: 6,
      rulePrefix: 'EMAIL_SCHOOL_CODE',
      fieldKind: 'school_code',
      schoolCode: sc,
      schoolName: sn,
      checkTextFormat: config.checkTextFormat,
      moeMap,
      ctx,
    });

    if (codeOk && sc) {
      const list = emailCodeCounts.get(sc) ?? [];
      list.push(row);
      emailCodeCounts.set(sc, list);
      if (sn && !emailSchoolNamesByCode.has(sc)) {
        emailSchoolNamesByCode.set(sc, sn);
      }
    }

    if (!sn) {
      ctx.pushIssue({
        sheetName: emailSheet.name,
        row: row.rowNumber,
        col: EMAIL_COLS.SCHOOL_NAME,
        cellRef: cellRef(row, EMAIL_COLS.SCHOOL_NAME),
        columnLabel: EMAIL_LABELS[EMAIL_COLS.SCHOOL_NAME],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'EMAIL_SCHOOL_NAME_REQUIRED',
        currentValue: '',
        message: '學校名稱(含所屬鄉鎮區)不可為空',
        suggestion: '請填入學校名稱（例如：銀河區太陽國小）',
      });
    } else {
      const garbled = detectGarbledText(sn);
      if (garbled) {
        ctx.pushIssue({
          sheetName: emailSheet.name,
          row: row.rowNumber,
          col: EMAIL_COLS.SCHOOL_NAME,
          cellRef: cellRef(row, EMAIL_COLS.SCHOOL_NAME),
          columnLabel: EMAIL_LABELS[EMAIL_COLS.SCHOOL_NAME],
          schoolCode: sc,
          schoolName: sn,
          severity: 'ERROR',
          ruleCode: 'EMAIL_SCHOOL_NAME_GARBLED',
          currentValue: sn,
          message: `學校名稱異常：${garbled}`,
          suggestion: '請重新輸入正確的學校名稱',
        });
      } else if (!hasValidSchoolNameKeyword(sn)) {
        ctx.pushIssue({
          sheetName: emailSheet.name,
          row: row.rowNumber,
          col: EMAIL_COLS.SCHOOL_NAME,
          cellRef: cellRef(row, EMAIL_COLS.SCHOOL_NAME),
          columnLabel: EMAIL_LABELS[EMAIL_COLS.SCHOOL_NAME],
          schoolCode: sc,
          schoolName: sn,
          severity: 'ERROR',
          ruleCode: 'EMAIL_SCHOOL_NAME_INVALID',
          currentValue: sn,
          message: `學校名稱「${sn}」缺少正式學校關鍵字（如國小、國民小學、國中、國民中學、附小、附中、實小、實中、中學、學校等）`,
          suggestion: '請填寫完整學校名稱（例如：銀河區太陽國小、大安區國北教大實小）',
        });
      } else if (/^\d{6}$/.test(sc)) {
        const normSn = normalizeSchoolName(sn);
        if (normSn) {
          const entry = emailNameToCodes.get(normSn) ?? { codes: new Set<string>(), rows: [] };
          entry.codes.add(sc);
          entry.rows.push(row);
          emailNameToCodes.set(normSn, entry);
        }
      }
    }

    const title = val(row, EMAIL_COLS.TITLE);
    if (!title) {
      ctx.pushIssue({
        sheetName: emailSheet.name,
        row: row.rowNumber,
        col: EMAIL_COLS.TITLE,
        cellRef: cellRef(row, EMAIL_COLS.TITLE),
        columnLabel: EMAIL_LABELS[EMAIL_COLS.TITLE],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'EMAIL_TITLE_REQUIRED',
        currentValue: '',
        message: '校管理者職稱不可為空',
        suggestion: '請填入職稱（如：教務主任、教學組長）',
      });
    }

    const adminName = val(row, EMAIL_COLS.NAME);
    if (!adminName) {
      ctx.pushIssue({
        sheetName: emailSheet.name,
        row: row.rowNumber,
        col: EMAIL_COLS.NAME,
        cellRef: cellRef(row, EMAIL_COLS.NAME),
        columnLabel: EMAIL_LABELS[EMAIL_COLS.NAME],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'EMAIL_NAME_REQUIRED',
        currentValue: '',
        message: '校管理者姓名不可為空',
        suggestion: '請填入校管理者姓名',
      });
    } else {
      const garbled = detectGarbledText(adminName);
      if (garbled) {
        ctx.pushIssue({
          sheetName: emailSheet.name,
          row: row.rowNumber,
          col: EMAIL_COLS.NAME,
          cellRef: cellRef(row, EMAIL_COLS.NAME),
          columnLabel: EMAIL_LABELS[EMAIL_COLS.NAME],
          schoolCode: sc,
          schoolName: sn,
          severity: 'ERROR',
          ruleCode: 'EMAIL_NAME_GARBLED',
          currentValue: adminName,
          message: `校管理者姓名異常：${garbled}`,
          suggestion: '請確認並修正管理者姓名',
        });
      }
    }

    const email = val(row, EMAIL_COLS.EMAIL);
    if (!email) {
      ctx.pushIssue({
        sheetName: emailSheet.name,
        row: row.rowNumber,
        col: EMAIL_COLS.EMAIL,
        cellRef: cellRef(row, EMAIL_COLS.EMAIL),
        columnLabel: EMAIL_LABELS[EMAIL_COLS.EMAIL],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'EMAIL_ADDRESS_REQUIRED',
        currentValue: '',
        message: '校管理Email不可為空',
        suggestion: '請填入單一有效電子郵件信箱',
      });
    } else if (/[\s,;；，＠．]/.test(email) || !/^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$/.test(email)) {
      ctx.pushIssue({
        sheetName: emailSheet.name,
        row: row.rowNumber,
        col: EMAIL_COLS.EMAIL,
        cellRef: cellRef(row, EMAIL_COLS.EMAIL),
        columnLabel: EMAIL_LABELS[EMAIL_COLS.EMAIL],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'EMAIL_ADDRESS_INVALID',
        currentValue: email,
        message: `Email 格式無效或混填多個信箱：「${email}」`,
        suggestion: '請填寫單一半形有效 Email（不可含空白、全形符號或分號分隔多信箱）',
      });
    } else {
      const lowerEmail = email.toLowerCase();
      const usage = emailUsageMap.get(lowerEmail) ?? { codes: new Set<string>(), rows: [] };
      if (/^\d{6}$/.test(sc)) usage.codes.add(sc);
      usage.rows.push(row);
      emailUsageMap.set(lowerEmail, usage);

      const expectedCounty = rosterCountyByCode.get(sc) ?? moeMap?.get(sc)?.county;
      const analysis = analyzeEmailDomain(email, expectedCounty);
      if (analysis.status === 'typo') {
        ctx.pushIssue({
          sheetName: emailSheet.name,
          row: row.rowNumber,
          col: EMAIL_COLS.EMAIL,
          cellRef: cellRef(row, EMAIL_COLS.EMAIL),
          columnLabel: EMAIL_LABELS[EMAIL_COLS.EMAIL],
          schoolCode: sc,
          schoolName: sn,
          severity: 'ERROR',
          ruleCode: 'EMAIL_DOMAIN_TYPO',
          currentValue: email,
          message: `信箱網域「@${analysis.domain}」疑似拼字錯誤：${analysis.reason}`,
          suggestion: `請確認是否應為「@${analysis.suggestedDomain}」`,
        });
      } else if (analysis.status === 'county_mismatch') {
        ctx.pushIssue({
          sheetName: emailSheet.name,
          row: row.rowNumber,
          col: EMAIL_COLS.EMAIL,
          cellRef: cellRef(row, EMAIL_COLS.EMAIL),
          columnLabel: EMAIL_LABELS[EMAIL_COLS.EMAIL],
          schoolCode: sc,
          schoolName: sn,
          severity: 'WARNING',
          ruleCode: 'EMAIL_DOMAIN_COUNTY_DIFF',
          currentValue: email,
          message: `信箱網域「@${analysis.domain}」屬「${analysis.matchedCounty}」教育網域，與該校所屬縣市「${analysis.expectedCounty}」不同`,
          suggestion: '請確認是否填錯學校代碼或承辦人信箱',
        });
      } else if (analysis.status === 'uncommon') {
        ctx.pushIssue({
          sheetName: emailSheet.name,
          row: row.rowNumber,
          col: EMAIL_COLS.EMAIL,
          cellRef: cellRef(row, EMAIL_COLS.EMAIL),
          columnLabel: EMAIL_LABELS[EMAIL_COLS.EMAIL],
          schoolCode: sc,
          schoolName: sn,
          severity: 'WARNING',
          ruleCode: 'EMAIL_DOMAIN_UNCOMMON',
          currentValue: email,
          message: `信箱網域「@${analysis.domain}」非各縣市教育公務網域（*.edu.tw / *.gov.tw）或常見公開信箱`,
          suggestion: '請確認網域拼字是否正確，避免系統寄發帳號密碼信件失敗',
        });
      }
    }
  }

  for (const [code, rows] of emailCodeCounts) {
    if (rows.length > 1) {
      for (const r of rows) {
        ctx.pushIssue({
          sheetName: emailSheet.name,
          row: r.rowNumber,
          col: EMAIL_COLS.SCHOOL_CODE,
          cellRef: cellRef(r, EMAIL_COLS.SCHOOL_CODE),
          columnLabel: EMAIL_LABELS[EMAIL_COLS.SCHOOL_CODE],
          schoolCode: code,
          schoolName: val(r, EMAIL_COLS.SCHOOL_NAME),
          severity: 'ERROR',
          ruleCode: 'EMAIL_SCHOOL_CODE_DUP',
          currentValue: code,
          message: `學校代碼「${code}」在管理者列表重複出現（共 ${rows.length} 筆）`,
          suggestion: '依規定每間學校僅有一位校管理者（若有分校請擇一填寫）',
        });
      }
    }
  }

  for (const [lowerEmail, usage] of emailUsageMap) {
    if (usage.codes.size > 1) {
      const codeList = [...usage.codes].sort().join('、');
      for (const r of usage.rows) {
        ctx.pushIssue({
          sheetName: emailSheet.name,
          row: r.rowNumber,
          col: EMAIL_COLS.EMAIL,
          cellRef: cellRef(r, EMAIL_COLS.EMAIL),
          columnLabel: EMAIL_LABELS[EMAIL_COLS.EMAIL],
          schoolCode: val(r, EMAIL_COLS.SCHOOL_CODE),
          schoolName: val(r, EMAIL_COLS.SCHOOL_NAME),
          severity: 'WARNING',
          ruleCode: 'EMAIL_ADDRESS_SHARED',
          currentValue: val(r, EMAIL_COLS.EMAIL),
          message: `信箱「${lowerEmail}」同時由多所不同學校共用（學校代碼：${codeList}）`,
          suggestion: '系統以 Email 驗證校管理者身分與寄發密碼，建議各校填寫獨立信箱避免帳號衝突',
        });
      }
    }
  }

  for (const entry of emailNameToCodes.values()) {
    if (entry.codes.size > 1) {
      const codeList = [...entry.codes].sort().join('、');
      for (const r of entry.rows) {
        ctx.pushIssue({
          sheetName: emailSheet.name,
          row: r.rowNumber,
          col: EMAIL_COLS.SCHOOL_NAME,
          cellRef: cellRef(r, EMAIL_COLS.SCHOOL_NAME),
          columnLabel: EMAIL_LABELS[EMAIL_COLS.SCHOOL_NAME],
          schoolCode: val(r, EMAIL_COLS.SCHOOL_CODE),
          schoolName: val(r, EMAIL_COLS.SCHOOL_NAME),
          severity: 'WARNING',
          ruleCode: 'EMAIL_SCHOOL_NAME_DUP',
          currentValue: val(r, EMAIL_COLS.SCHOOL_NAME),
          message: `不同學校代碼（${codeList}）填寫了相同的學校名稱「${val(r, EMAIL_COLS.SCHOOL_NAME)}」`,
          suggestion: '請確認是否有學校代碼打錯，或同一學校被重複建檔',
        });
      }
    }
  }
}

function checkSheetStructure(
  sheet: ParsedSheet,
  expectedHeaders: Record<number, string[]>,
  labels: Record<number, string>,
  pushIssue: (issue: Omit<ValidationIssue, 'id'>) => void
) {
  if (!sheet.exists) {
    pushIssue({
      sheetName: sheet.name,
      row: null,
      col: null,
      cellRef: null,
      columnLabel: '工作表',
      schoolCode: '',
      schoolName: '',
      severity: 'ERROR',
      ruleCode: 'SCHEMA_MISSING_SHEET',
      currentValue: '',
      message: `找不到必要工作表「${sheet.name}」`,
      suggestion: '請勿更動或刪除範本工作表名稱，或確認是否選對檢核模式',
    });
    return;
  }

  for (const [colStr, candidates] of Object.entries(expectedHeaders)) {
    const col = Number(colStr);
    const actualRaw = sheet.headers.get(col) ?? '';
    const actualNorm = normalizeHeader(actualRaw);
    const matches = candidates.some((c) => normalizeHeader(c) === actualNorm);
    if (!matches) {
      pushIssue({
        sheetName: sheet.name,
        row: 1,
        col,
        cellRef: `${columnIndexToLetter(col)}1`,
        columnLabel: labels[col],
        schoolCode: '',
        schoolName: '',
        severity: 'ERROR',
        ruleCode: 'SCHEMA_HEADER_MISMATCH',
        currentValue: actualRaw || '(空白)',
        message: `第 1 列欄位標題與範本不符（預期「${candidates[0]}」，實際為「${actualRaw || '空白'}」）`,
        suggestion: '請勿增刪、搬移或修改範本欄位順序與標題名稱',
      });
    }
  }

  if (sheet.rows.length === 0) {
    pushIssue({
      sheetName: sheet.name,
      row: null,
      col: null,
      cellRef: null,
      columnLabel: '工作表',
      schoolCode: '',
      schoolName: '',
      severity: 'WARNING',
      ruleCode: 'SCHEMA_EMPTY_SHEET',
      currentValue: '0 筆',
      message: `工作表「${sheet.name}」沒有任何資料列`,
      suggestion: '請確認是否尚未填入資料或貼錯工作表',
    });
  }
}

function checkFixedDigitCode(params: {
  row: ParsedRow;
  sheetName: string;
  col: number;
  columnLabel: string;
  expectedLen: number;
  rulePrefix: string;
  fieldKind: LeadingZeroFixCandidate['fieldKind'];
  schoolCode: string;
  schoolName: string;
  checkTextFormat: boolean;
  moeMap: Map<string, MoeSchoolRecord> | undefined;
  ctx: ValidationContext;
}): boolean {
  const {
    row,
    sheetName,
    col,
    columnLabel,
    expectedLen,
    rulePrefix,
    fieldKind,
    schoolCode,
    schoolName,
    checkTextFormat,
    moeMap,
    ctx,
  } = params;

  const cell = row.cells.get(col);
  const value = cell?.trimmed ?? '';
  const ref = cell?.cellRef ?? `${columnIndexToLetter(col)}${row.rowNumber}`;

  if (!value) {
    ctx.pushIssue({
      sheetName,
      row: row.rowNumber,
      col,
      cellRef: ref,
      columnLabel,
      schoolCode,
      schoolName,
      severity: 'ERROR',
      ruleCode: `${rulePrefix}_REQUIRED`,
      currentValue: '',
      message: `${columnLabel}不可為空`,
      suggestion: `請填入半形數字 ${expectedLen} 碼`,
    });
    return false;
  }

  if (hasFullWidthDigitsOrLetters(value)) {
    ctx.pushIssue({
      sheetName,
      row: row.rowNumber,
      col,
      cellRef: ref,
      columnLabel,
      schoolCode,
      schoolName,
      severity: 'ERROR',
      ruleCode: 'FMT_FULLWIDTH',
      currentValue: value,
      message: `${columnLabel}不可使用全形數字`,
      suggestion: `請改為半形數字 ${expectedLen} 碼`,
    });
    return false;
  }

  if (cell?.isNumberType && /^\d+$/.test(value) && value.length < expectedLen) {
    const padded = value.padStart(expectedLen, '0');
    const moeMatch = fieldKind === 'school_code' ? moeMap?.get(padded) : undefined;

    ctx.pushFix({
      sheetName,
      row: row.rowNumber,
      col,
      cellRef: ref,
      columnLabel,
      fieldKind,
      originalValue: value,
      suggestedValue: padded,
      moeVerified: Boolean(moeMatch),
      moeSchoolName: moeMatch?.name,
      rowSchoolName: schoolName,
    });

    const moeNote = moeMatch
      ? `；比對教育部學校代碼表符合「${padded}（${moeMatch.name}）」`
      : '';

    ctx.pushIssue({
      sheetName,
      row: row.rowNumber,
      col,
      cellRef: ref,
      columnLabel,
      schoolCode,
      schoolName,
      severity: 'ERROR',
      ruleCode: 'FMT_LEADING_ZERO_LOST',
      currentValue: value,
      message: `${columnLabel}因儲存格為「數值」格式導致首位 0 遺失（目前僅 ${value.length} 碼${moeNote}）`,
      suggestion: `可透過上方「前導零補齊」一鍵補為文字格式「${padded}」`,
    });
    return false;
  }

  const regex = new RegExp(`^\\d{${expectedLen}}$`);
  if (!regex.test(value)) {
    ctx.pushIssue({
      sheetName,
      row: row.rowNumber,
      col,
      cellRef: ref,
      columnLabel,
      schoolCode,
      schoolName,
      severity: 'ERROR',
      ruleCode: `${rulePrefix}_FORMAT`,
      currentValue: value,
      message: `${columnLabel}「${value}」格式錯誤，須為半形數字 ${expectedLen} 碼`,
      suggestion: `請修正為 ${expectedLen} 碼半形數字（不足請補前導零）`,
    });
    return false;
  }

  if (checkTextFormat && cell?.isNumberType) {
    ctx.pushIssue({
      sheetName,
      row: row.rowNumber,
      col,
      cellRef: ref,
      columnLabel,
      schoolCode,
      schoolName,
      severity: 'WARNING',
      ruleCode: 'FMT_NOT_TEXT',
      currentValue: value,
      message: `${columnLabel}目前為數值格式而非「文字」格式，轉存或開啟時可能遺失前導 0`,
      suggestion: '建議將該欄儲存格格式統一設定為「文字」',
    });
  }

  return true;
}

function runRosterGroupChecks(
  rows: ParsedRow[],
  sheetName: string,
  config: ValidationConfig,
  pushIssue: (issue: Omit<ValidationIssue, 'id'>) => void
) {
  // All group keys include schoolCode (`sc`) so different schools never collide
  const schoolBranches = new Map<string, Map<string, Map<string, ParsedRow[]>>>();
  const classKeyMap = new Map<string, Map<string, ParsedRow[]>>();
  const classNameToCodes = new Map<string, Map<string, ParsedRow[]>>();
  const seatGroups = new Map<string, Map<string, ParsedRow[]>>();
  const gradeClasses = new Map<
    string,
    Map<string, { classCode: string; minSeat: number; maxSeat: number; count: number; firstRow: ParsedRow }>
  >();
  const studentCrossSubject = new Map<string, ParsedRow[]>();
  const idBySubject = new Map<string, ParsedRow[]>();
  const sameNameInClass = new Map<string, ParsedRow[]>();
  const classSubjectCoverage = new Map<
    string,
    { subjects: Set<string>; students: Map<string, { subjects: Set<string>; firstRow: ParsedRow }> }
  >();

  for (const row of rows) {
    const sc = val(row, ROSTER_COLS.SCHOOL_CODE);
    const sn = val(row, ROSTER_COLS.SCHOOL_NAME);
    const br = val(row, ROSTER_COLS.BRANCH);
    const rawSubj = val(row, ROSTER_COLS.SUBJECT);
    const subj = CHINESE_SUBJECT_MAP[rawSubj] ?? toHalfWidthAscii(rawSubj).toUpperCase();
    const grade = val(row, ROSTER_COLS.GRADE);
    const cc = val(row, ROSTER_COLS.CLASS_CODE);
    const cn = val(row, ROSTER_COLS.CLASS_NAME);
    const seat = val(row, ROSTER_COLS.SEAT);
    const stuName = val(row, ROSTER_COLS.STUDENT_NAME);
    const nid = val(row, ROSTER_COLS.NATIONAL_ID);

    if (nid && subj) {
      const idKey = `${subj}|${nid.toUpperCase()}`;
      const list = idBySubject.get(idKey) ?? [];
      list.push(row);
      idBySubject.set(idKey, list);
    }

    if (/^\d{6}$/.test(sc) && /^\d+$/.test(br) && subj && /^\d{3}$/.test(cc) && stuName) {
      const nameKey = `${sc}|${br}|${subj}|${cc}|${stuName}`;
      const list = sameNameInClass.get(nameKey) ?? [];
      list.push(row);
      sameNameInClass.set(nameKey, list);
    }

    if (/^\d{6}$/.test(sc) && /^\d+$/.test(br) && subj && /^\d{3}$/.test(cc) && /^\d{2}$/.test(seat) && seat !== '00') {
      const covKey = `${sc}|${br}|${cc}`;
      let cov = classSubjectCoverage.get(covKey);
      if (!cov) {
        cov = { subjects: new Set<string>(), students: new Map() };
        classSubjectCoverage.set(covKey, cov);
      }
      cov.subjects.add(subj);
      const st = cov.students.get(seat);
      if (!st) {
        cov.students.set(seat, { subjects: new Set([subj]), firstRow: row });
      } else {
        st.subjects.add(subj);
      }
    }

    if (/^\d{6}$/.test(sc) && /^\d+$/.test(br)) {
      if (!schoolBranches.has(sc)) schoolBranches.set(sc, new Map());
      const brMap = schoolBranches.get(sc)!;
      if (!brMap.has(br)) brMap.set(br, new Map());
      const nameMap = brMap.get(br)!;
      const list = nameMap.get(sn) ?? [];
      list.push(row);
      nameMap.set(sn, list);

      if (br === '0' && /(分校|分班)/.test(sn)) {
        pushIssue({
          sheetName,
          row: row.rowNumber,
          col: ROSTER_COLS.BRANCH,
          cellRef: cellRef(row, ROSTER_COLS.BRANCH),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.BRANCH],
          schoolCode: sc,
          schoolName: sn,
          severity: 'WARNING',
          ruleCode: 'GROUP_BRANCH_ZERO_BUT_NAMED',
          currentValue: `${br} / ${sn}`,
          message: `校名「${sn}」含有分校／分班字樣，但分校註記卻填 0（無分校）`,
          suggestion: '若有分校，本校請填「1」、各分校依序填「2」「3」...',
        });
      }
    }

    if (/^\d{6}$/.test(sc) && /^\d+$/.test(br) && subj && /^\d{3}$/.test(cc)) {
      const cKey = `${sc}|${br}|${subj}|${cc}`;
      if (!classKeyMap.has(cKey)) classKeyMap.set(cKey, new Map());
      const cnMap = classKeyMap.get(cKey)!;
      if (cn) {
        const list = cnMap.get(cn) ?? [];
        list.push(row);
        cnMap.set(cn, list);
      }

      if (grade && cn) {
        const nameKey = `${sc}|${br}|${subj}|${grade}|${cn}`;
        if (!classNameToCodes.has(nameKey)) classNameToCodes.set(nameKey, new Map());
        const codeMap = classNameToCodes.get(nameKey)!;
        const list = codeMap.get(cc) ?? [];
        list.push(row);
        codeMap.set(cc, list);
      }

      if (/^\d{2}$/.test(seat) && seat !== '00') {
        if (!seatGroups.has(cKey)) seatGroups.set(cKey, new Map());
        const sMap = seatGroups.get(cKey)!;
        const list = sMap.get(seat) ?? [];
        list.push(row);
        sMap.set(seat, list);

        if (grade) {
          const gKey = `${sc}|${br}|${subj}|${grade}`;
          if (!gradeClasses.has(gKey)) gradeClasses.set(gKey, new Map());
          const gcMap = gradeClasses.get(gKey)!;
          const seatNum = Number(seat);
          const cur = gcMap.get(cc);
          if (!cur) {
            gcMap.set(cc, { classCode: cc, minSeat: seatNum, maxSeat: seatNum, count: 1, firstRow: row });
          } else {
            cur.minSeat = Math.min(cur.minSeat, seatNum);
            cur.maxSeat = Math.max(cur.maxSeat, seatNum);
            cur.count++;
          }
        }
      }
    }

    if (
      config.checkCrossSubject &&
      /^\d{6}$/.test(sc) &&
      /^\d+$/.test(br) &&
      /^\d{3}$/.test(cc) &&
      /^\d{2}$/.test(seat)
    ) {
      const stuKey = `${sc}|${br}|${cc}|${seat}`;
      const list = studentCrossSubject.get(stuKey) ?? [];
      list.push(row);
      studentCrossSubject.set(stuKey, list);
    }
  }

  for (const [sc, brMap] of schoolBranches) {
    const branchNums = [...brMap.keys()].map(Number).sort((a, b) => a - b);
    const hasZero = branchNums.includes(0);

    for (const [br, nameMap] of brMap) {
      if (nameMap.size > 1) {
        const names = [...nameMap.keys()].join('、');
        for (const rList of nameMap.values()) {
          for (const r of rList) {
            pushIssue({
              sheetName,
              row: r.rowNumber,
              col: ROSTER_COLS.SCHOOL_NAME,
              cellRef: cellRef(r, ROSTER_COLS.SCHOOL_NAME),
              columnLabel: ROSTER_LABELS[ROSTER_COLS.SCHOOL_NAME],
              schoolCode: sc,
              schoolName: val(r, ROSTER_COLS.SCHOOL_NAME),
              severity: 'ERROR',
              ruleCode: 'GROUP_BRANCH_NAME_CONFLICT',
              currentValue: `分校=${br}, 校名=${val(r, ROSTER_COLS.SCHOOL_NAME)}`,
              message: `同一學校代碼「${sc}」且分校註記同為「${br}」，卻填了不同校名（${names}）`,
              suggestion: '每個分校註記只能對應一間校區（如本校=1、地球分校=2、火星分校=3）',
            });
          }
        }
      }

      if (branchNums.length > 1 && hasZero) {
        for (const rList of nameMap.values()) {
          const r = rList[0];
          pushIssue({
            sheetName,
            row: r.rowNumber,
            col: ROSTER_COLS.BRANCH,
            cellRef: cellRef(r, ROSTER_COLS.BRANCH),
            columnLabel: ROSTER_LABELS[ROSTER_COLS.BRANCH],
            schoolCode: sc,
            schoolName: val(r, ROSTER_COLS.SCHOOL_NAME),
            severity: 'ERROR',
            ruleCode: 'GROUP_BRANCH_ZERO_WITH_MULTI',
            currentValue: br,
            message: `同一學校代碼「${sc}」同時出現「0」與其他分校編號（${branchNums.join('、')}）`,
            suggestion: '無分校才填 0；若有分校，本校請填 1、分校依序填 2、3…，不可混用 0',
          });
        }
      }
    }

    if (branchNums.length > 1 && !hasZero) {
      const isContiguous = branchNums.every((n, idx) => n === idx + 1);
      if (!isContiguous) {
        const firstMap = brMap.get(String(branchNums[0]))!;
        const firstRow = [...firstMap.values()][0][0];
        pushIssue({
          sheetName,
          row: firstRow.rowNumber,
          col: ROSTER_COLS.BRANCH,
          cellRef: cellRef(firstRow, ROSTER_COLS.BRANCH),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.BRANCH],
          schoolCode: sc,
          schoolName: val(firstRow, ROSTER_COLS.SCHOOL_NAME),
          severity: 'WARNING',
          ruleCode: 'GROUP_BRANCH_NON_CONTIGUOUS',
          currentValue: branchNums.join(', '),
          message: `學校代碼「${sc}」的分校註記為 ${branchNums.join('、')}，未從 1 連續編號`,
          suggestion: '有分校時應依序編為 1、2、3…（避免跳號）',
        });
      }
    }
  }

  for (const cnMap of classKeyMap.values()) {
    if (cnMap.size > 1) {
      const names = [...cnMap.keys()].join('、');
      for (const rList of cnMap.values()) {
        for (const r of rList) {
          pushIssue({
            sheetName,
            row: r.rowNumber,
            col: ROSTER_COLS.CLASS_NAME,
            cellRef: cellRef(r, ROSTER_COLS.CLASS_NAME),
            columnLabel: ROSTER_LABELS[ROSTER_COLS.CLASS_NAME],
            schoolCode: val(r, ROSTER_COLS.SCHOOL_CODE),
            schoolName: val(r, ROSTER_COLS.SCHOOL_NAME),
            severity: 'ERROR',
            ruleCode: 'GROUP_CLASS_NAME_CONFLICT',
            currentValue: `${val(r, ROSTER_COLS.CLASS_CODE)} → ${val(r, ROSTER_COLS.CLASS_NAME)}`,
            message: `同校同科同一班級代碼「${val(r, ROSTER_COLS.CLASS_CODE)}」出現多個不同班級名稱：${names}`,
            suggestion: '請確認是否誤將同校不同班級編為相同班級代碼或班名拼寫不一致',
          });
        }
      }
    }
  }

  for (const codeMap of classNameToCodes.values()) {
    if (codeMap.size > 1) {
      const codes = [...codeMap.keys()].join('、');
      for (const rList of codeMap.values()) {
        const r = rList[0];
        pushIssue({
          sheetName,
          row: r.rowNumber,
          col: ROSTER_COLS.CLASS_CODE,
          cellRef: cellRef(r, ROSTER_COLS.CLASS_CODE),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.CLASS_CODE],
          schoolCode: val(r, ROSTER_COLS.SCHOOL_CODE),
          schoolName: val(r, ROSTER_COLS.SCHOOL_NAME),
          severity: 'WARNING',
          ruleCode: 'GROUP_CLASS_CODE_DUPLICATE_NAME',
          currentValue: `${val(r, ROSTER_COLS.CLASS_NAME)} → ${val(r, ROSTER_COLS.CLASS_CODE)}`,
          message: `同校相同班級名稱「${val(r, ROSTER_COLS.CLASS_NAME)}」對應多個班級代碼（${codes}）`,
          suggestion: '請確認同班是否被誤拆成不同班級代碼',
        });
      }
    }
  }

  for (const sMap of seatGroups.values()) {
    for (const [seat, rList] of sMap) {
      if (rList.length > 1) {
        for (const r of rList) {
          pushIssue({
            sheetName,
            row: r.rowNumber,
            col: ROSTER_COLS.SEAT,
            cellRef: cellRef(r, ROSTER_COLS.SEAT),
            columnLabel: ROSTER_LABELS[ROSTER_COLS.SEAT],
            schoolCode: val(r, ROSTER_COLS.SCHOOL_CODE),
            schoolName: val(r, ROSTER_COLS.SCHOOL_NAME),
            severity: 'ERROR',
            ruleCode: 'GROUP_SEAT_DUP',
            currentValue: seat,
            message: `班級「${val(r, ROSTER_COLS.CLASS_CODE)}（${val(r, ROSTER_COLS.CLASS_NAME)}）」科目 ${val(r, ROSTER_COLS.SUBJECT)} 內座號「${seat}」重複（共 ${rList.length} 筆）`,
            suggestion: '同一班級同一科目內學生座號不可重複',
          });
        }
      }
    }
  }

  if (config.checkSeatSequence) {
    for (const gcMap of gradeClasses.values()) {
      const sorted = [...gcMap.values()].sort((a, b) => a.classCode.localeCompare(b.classCode));
      const flaggedContinuation = new Set<string>();

      for (let i = 1; i < sorted.length; i++) {
        const prev = sorted[i - 1];
        const curr = sorted[i];
        if (curr.minSeat > 5 && curr.minSeat >= prev.maxSeat + 1 && curr.minSeat <= prev.maxSeat + 3) {
          flaggedContinuation.add(curr.classCode);
          const r = curr.firstRow;
          pushIssue({
            sheetName,
            row: r.rowNumber,
            col: ROSTER_COLS.SEAT,
            cellRef: cellRef(r, ROSTER_COLS.SEAT),
            columnLabel: ROSTER_LABELS[ROSTER_COLS.SEAT],
            schoolCode: val(r, ROSTER_COLS.SCHOOL_CODE),
            schoolName: val(r, ROSTER_COLS.SCHOOL_NAME),
            severity: 'WARNING',
            ruleCode: 'GROUP_SEAT_CONTINUATION',
            currentValue: `${curr.classCode} 起號 ${String(curr.minSeat).padStart(2, '0')}`,
            message: `班級「${curr.classCode}」座號從 ${String(curr.minSeat).padStart(2, '0')} 開始，疑似延續前一班「${prev.classCode}」末號（${String(prev.maxSeat).padStart(2, '0')}）接續編排`,
            suggestion: '依規定各班座號應分別由 01 開始編排，不可跨班延續編號',
          });
        }
      }

      for (const cls of sorted) {
        if (!flaggedContinuation.has(cls.classCode) && cls.count >= 3 && (cls.minSeat >= 10 || cls.maxSeat > 50)) {
          const r = cls.firstRow;
          pushIssue({
            sheetName,
            row: r.rowNumber,
            col: ROSTER_COLS.SEAT,
            cellRef: cellRef(r, ROSTER_COLS.SEAT),
            columnLabel: ROSTER_LABELS[ROSTER_COLS.SEAT],
            schoolCode: val(r, ROSTER_COLS.SCHOOL_CODE),
            schoolName: val(r, ROSTER_COLS.SCHOOL_NAME),
            severity: 'WARNING',
            ruleCode: 'GROUP_SEAT_IRREGULAR',
            currentValue: `${String(cls.minSeat).padStart(2, '0')}–${String(cls.maxSeat).padStart(2, '0')}`,
            message: `班級「${cls.classCode}」座號範圍異常（最小 ${String(cls.minSeat).padStart(2, '0')}、最大 ${String(cls.maxSeat).padStart(2, '0')}）`,
            suggestion: '請確認該班座號是否誤填准考證號或跨班編排',
          });
        }
      }
    }
  }

  if (config.checkCrossSubject) {
    for (const rList of studentCrossSubject.values()) {
      const subjects = new Set(
        rList.map((r) => {
          const s = val(r, ROSTER_COLS.SUBJECT);
          return CHINESE_SUBJECT_MAP[s] ?? toHalfWidthAscii(s).toUpperCase();
        })
      );
      if (subjects.size <= 1) continue;

      const names = new Set(rList.map((r) => val(r, ROSTER_COLS.STUDENT_NAME)).filter(Boolean));
      const genders = new Set(rList.map((r) => val(r, ROSTER_COLS.GENDER)).filter(Boolean));
      const ids = new Set(rList.map((r) => val(r, ROSTER_COLS.NATIONAL_ID)).filter(Boolean));

      const hasCoreConflict = names.size > 1 || genders.size > 1 || ids.size > 1;
      if (hasCoreConflict) {
        const first = rList[0];
        for (const r of rList.slice(1)) {
          if (
            val(r, ROSTER_COLS.STUDENT_NAME) !== val(first, ROSTER_COLS.STUDENT_NAME) ||
            val(r, ROSTER_COLS.GENDER) !== val(first, ROSTER_COLS.GENDER) ||
            (val(r, ROSTER_COLS.NATIONAL_ID) &&
              val(first, ROSTER_COLS.NATIONAL_ID) &&
              val(r, ROSTER_COLS.NATIONAL_ID) !== val(first, ROSTER_COLS.NATIONAL_ID))
          ) {
            pushIssue({
              sheetName,
              row: r.rowNumber,
              col: ROSTER_COLS.STUDENT_NAME,
              cellRef: cellRef(r, ROSTER_COLS.STUDENT_NAME),
              columnLabel: '跨科基本資料',
              schoolCode: val(r, ROSTER_COLS.SCHOOL_CODE),
              schoolName: val(r, ROSTER_COLS.SCHOOL_NAME),
              severity: 'ERROR',
              ruleCode: 'GROUP_CROSS_SUBJECT_MISMATCH',
              currentValue: `${val(r, ROSTER_COLS.SUBJECT)}科：${val(r, ROSTER_COLS.STUDENT_NAME)}`,
              message: `同班（${val(r, ROSTER_COLS.CLASS_CODE)}）同座號（${val(r, ROSTER_COLS.SEAT)}）在不同科目的基本資料（姓名/性別/證號）與第 ${first.rowNumber} 列不一致`,
              suggestion: '請確認同一位學生各科資料是否一致，或座號是否誤植',
            });
          }
        }
      }

      const flagSignature = (r: ParsedRow) =>
        [15, 16, 17, 18, 19, 20, 21].map((c) => val(r, c)).join('|');
      const firstSig = flagSignature(rList[0]);
      for (const r of rList.slice(1)) {
        if (flagSignature(r) !== firstSig) {
          pushIssue({
            sheetName,
            row: r.rowNumber,
            col: ROSTER_COLS.SPECIAL,
            cellRef: cellRef(r, ROSTER_COLS.SPECIAL),
            columnLabel: 'O–U 身分註記',
            schoolCode: val(r, ROSTER_COLS.SCHOOL_CODE),
            schoolName: val(r, ROSTER_COLS.SCHOOL_NAME),
            severity: 'WARNING',
            ruleCode: 'GROUP_CROSS_SUBJECT_MISMATCH',
            currentValue: `與第 ${rList[0].rowNumber} 列不同`,
            message: `同班（${val(r, ROSTER_COLS.CLASS_CODE)}）同座號（${val(r, ROSTER_COLS.SEAT)}）的身分註記（O–U欄）與第 ${rList[0].rowNumber} 列不一致`,
            suggestion: '請確認該生各科的特殊身分註記是否漏填或不一致',
          });
        }
      }
    }
  }

  // Duplicate National ID within same subject (across classes/schools)
  for (const rList of idBySubject.values()) {
    if (rList.length > 1) {
      for (const r of rList) {
        pushIssue({
          sheetName,
          row: r.rowNumber,
          col: ROSTER_COLS.NATIONAL_ID,
          cellRef: cellRef(r, ROSTER_COLS.NATIONAL_ID),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.NATIONAL_ID],
          schoolCode: val(r, ROSTER_COLS.SCHOOL_CODE),
          schoolName: val(r, ROSTER_COLS.SCHOOL_NAME),
          severity: 'ERROR',
          ruleCode: 'GROUP_ID_DUP',
          currentValue: val(r, ROSTER_COLS.NATIONAL_ID),
          message: `身分證/居留證字號「${val(r, ROSTER_COLS.NATIONAL_ID)}」在同科目重複出現（共 ${rList.length} 筆）`,
          suggestion: '請確認是否轉班或重複建檔導致同一位學生出現兩筆資料',
        });
      }
    }
  }

  // Same student name appearing under different seats in same class & subject
  for (const rList of sameNameInClass.values()) {
    const distinctSeats = new Set(rList.map((r) => val(r, ROSTER_COLS.SEAT)).filter(Boolean));
    if (rList.length > 1 && distinctSeats.size > 1) {
      const seatsLabel = [...distinctSeats].sort().join('、');
      for (const r of rList) {
        pushIssue({
          sheetName,
          row: r.rowNumber,
          col: ROSTER_COLS.STUDENT_NAME,
          cellRef: cellRef(r, ROSTER_COLS.STUDENT_NAME),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.STUDENT_NAME],
          schoolCode: val(r, ROSTER_COLS.SCHOOL_CODE),
          schoolName: val(r, ROSTER_COLS.SCHOOL_NAME),
          severity: 'WARNING',
          ruleCode: 'GROUP_SAME_NAME_IN_CLASS',
          currentValue: `${val(r, ROSTER_COLS.STUDENT_NAME)}（座號 ${val(r, ROSTER_COLS.SEAT)}）`,
          message: `同班（${val(r, ROSTER_COLS.CLASS_CODE)}）同科出現同名學生「${val(r, ROSTER_COLS.STUDENT_NAME)}」（座號：${seatsLabel}）`,
          suggestion: '請確認是同班同名同姓，或是學生換座號重複建檔',
        });
      }
    }
  }

  // Cross-subject missing student within a class
  if (config.checkCrossSubject) {
    for (const cov of classSubjectCoverage.values()) {
      if (cov.subjects.size < 2) continue;
      const allClassSubjs = [...cov.subjects].sort();
      for (const [seat, info] of cov.students) {
        const missing = allClassSubjs.filter((s) => !info.subjects.has(s));
        if (missing.length > 0) {
          const r = info.firstRow;
          const missingLabel = missing.map((s) => `${s}(${SUBJECT_LABELS[s] ?? s})`).join('、');
          pushIssue({
            sheetName,
            row: r.rowNumber,
            col: ROSTER_COLS.SUBJECT,
            cellRef: cellRef(r, ROSTER_COLS.SUBJECT),
            columnLabel: '跨科名單缺漏',
            schoolCode: val(r, ROSTER_COLS.SCHOOL_CODE),
            schoolName: val(r, ROSTER_COLS.SCHOOL_NAME),
            severity: 'WARNING',
            ruleCode: 'GROUP_CROSS_SUBJECT_MISSING',
            currentValue: `座號 ${seat}（${val(r, ROSTER_COLS.STUDENT_NAME)}）`,
            message: `班級「${val(r, ROSTER_COLS.CLASS_CODE)}（${val(r, ROSTER_COLS.CLASS_NAME)}）」共有 ${allClassSubjs.join('、')} 科，但座號 ${seat}（${val(r, ROSTER_COLS.STUDENT_NAME)}）缺少科目：${missingLabel}`,
            suggestion: '請確認該生是否漏填該科名冊（若為轉出或免測生請確認處理方式）',
          });
        }
      }
    }
  }
}

function runCrossSheetChecks(
  rosterRows: ParsedRow[],
  rosterSheetName: string,
  emailSheetName: string,
  emailCodeCounts: Map<string, ParsedRow[]>,
  emailSchoolNamesByCode: Map<string, string>,
  pushIssue: (issue: Omit<ValidationIssue, 'id'>) => void
) {
  const rosterFirstRowByCode = new Map<string, ParsedRow>();
  for (const row of rosterRows) {
    const sc = val(row, ROSTER_COLS.SCHOOL_CODE);
    if (!/^\d{6}$/.test(sc)) continue;
    if (!rosterFirstRowByCode.has(sc)) {
      rosterFirstRowByCode.set(sc, row);
    }
  }

  for (const [sc, firstRow] of rosterFirstRowByCode) {
    if (!emailCodeCounts.has(sc)) {
      pushIssue({
        sheetName: rosterSheetName,
        row: firstRow.rowNumber,
        col: ROSTER_COLS.SCHOOL_CODE,
        cellRef: cellRef(firstRow, ROSTER_COLS.SCHOOL_CODE),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.SCHOOL_CODE],
        schoolCode: sc,
        schoolName: val(firstRow, ROSTER_COLS.SCHOOL_NAME),
        severity: 'ERROR',
        ruleCode: 'XSHEET_MISSING_ADMIN',
        currentValue: sc,
        message: `「${val(firstRow, ROSTER_COLS.SCHOOL_NAME)}（${sc}）」出現在學生名冊，但校管理者列表未填報該校管理者`,
        suggestion: `請於校管理者列表補填學校代碼 ${sc} 的校管理者資料`,
      });
    } else {
      const emailName = emailSchoolNamesByCode.get(sc) ?? '';
      const rosterName = val(firstRow, ROSTER_COLS.SCHOOL_NAME);
      const rosterNorm = stripBranchSuffix(
        normalizeSchoolName(rosterName, val(firstRow, ROSTER_COLS.COUNTY), val(firstRow, ROSTER_COLS.DISTRICT))
      );
      const emailNorm = stripBranchSuffix(
        normalizeSchoolName(emailName, val(firstRow, ROSTER_COLS.COUNTY), val(firstRow, ROSTER_COLS.DISTRICT))
      );
      if (rosterNorm && emailNorm && !rosterNorm.includes(emailNorm) && !emailNorm.includes(rosterNorm)) {
        const emailFirstRow = emailCodeCounts.get(sc)![0];
        pushIssue({
          sheetName: emailSheetName,
          row: emailFirstRow.rowNumber,
          col: EMAIL_COLS.SCHOOL_NAME,
          cellRef: cellRef(emailFirstRow, EMAIL_COLS.SCHOOL_NAME),
          columnLabel: EMAIL_LABELS[EMAIL_COLS.SCHOOL_NAME],
          schoolCode: sc,
          schoolName: emailName,
          severity: 'WARNING',
          ruleCode: 'XSHEET_SCHOOL_NAME_DIFF',
          currentValue: `名冊=${rosterName} / Email表=${emailName}`,
          message: `學校代碼「${sc}」在兩份資料的學校名稱不一致（名冊：「${rosterName}」、Email表：「${emailName}」）`,
          suggestion: '請核對學校代碼或學校名稱是否填錯',
        });
      }
    }
  }

  if (rosterRows.length > 0) {
    for (const [sc, rows] of emailCodeCounts) {
      if (!rosterFirstRowByCode.has(sc)) {
        const r = rows[0];
        pushIssue({
          sheetName: emailSheetName,
          row: r.rowNumber,
          col: EMAIL_COLS.SCHOOL_CODE,
          cellRef: cellRef(r, EMAIL_COLS.SCHOOL_CODE),
          columnLabel: EMAIL_LABELS[EMAIL_COLS.SCHOOL_CODE],
          schoolCode: sc,
          schoolName: val(r, EMAIL_COLS.SCHOOL_NAME),
          severity: 'WARNING',
          ruleCode: 'XSHEET_EXTRA_ADMIN',
          currentValue: sc,
          message: `學校代碼「${sc}」存在於校管理者列表，但學生名冊中沒有該校學生資料`,
          suggestion: '請確認是否漏附該校名冊或誤填多餘學校',
        });
      }
    }
  }
}

function runRosterMoeChecks(
  rosterRows: ParsedRow[],
  rosterSheetName: string,
  moeMap: Map<string, MoeSchoolRecord>,
  pushIssue: (issue: Omit<ValidationIssue, 'id'>) => void
) {
  const checkedRosterKeys = new Set<string>();

  for (const row of rosterRows) {
    const sc = val(row, ROSTER_COLS.SCHOOL_CODE);
    if (!/^\d{6}$/.test(sc)) continue;

    const county = val(row, ROSTER_COLS.COUNTY);
    const district = val(row, ROSTER_COLS.DISTRICT);
    const sn = val(row, ROSTER_COLS.SCHOOL_NAME);
    const br = val(row, ROSTER_COLS.BRANCH);
    const grade = val(row, ROSTER_COLS.GRADE);

    const dedupKey = `${sc}|${br}|${county}|${sn}|${grade}`;
    if (checkedRosterKeys.has(dedupKey)) continue;
    checkedRosterKeys.add(dedupKey);

    const moe = moeMap.get(sc);
    if (!moe) {
      pushIssue({
        sheetName: rosterSheetName,
        row: row.rowNumber,
        col: ROSTER_COLS.SCHOOL_CODE,
        cellRef: cellRef(row, ROSTER_COLS.SCHOOL_CODE),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.SCHOOL_CODE],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'MOE_CODE_NOT_FOUND',
        currentValue: sc,
        message: `教育部學校代碼表中查無代碼「${sc}」`,
        suggestion: '請至教育部統計處網站重新查詢正確 6 碼學校代碼',
      });
      continue;
    }

    if (moe.county && county && normalizeTai(county) !== normalizeTai(moe.county)) {
      pushIssue({
        sheetName: rosterSheetName,
        row: row.rowNumber,
        col: ROSTER_COLS.COUNTY,
        cellRef: cellRef(row, ROSTER_COLS.COUNTY),
        columnLabel: ROSTER_LABELS[ROSTER_COLS.COUNTY],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'MOE_COUNTY_MISMATCH',
        currentValue: county,
        message: `學校代碼「${sc}（${moe.name}）」在教育部屬「${moe.county}」，與填報縣市「${county}」不符`,
        suggestion: `請確認學校代碼或將縣市修正為「${moe.county}」`,
      });
    }

    if (sn) {
      const normRoster = stripBranchSuffix(normalizeSchoolName(sn, county, district));
      const normMoe = stripBranchSuffix(normalizeSchoolName(moe.name, moe.county, moe.district));
      if (normRoster && normMoe && !normRoster.includes(normMoe) && !normMoe.includes(normRoster)) {
        const overlap = charOverlapRatio(normRoster, normMoe);
        const severity: Severity = overlap >= 0.5 ? 'WARNING' : 'ERROR';
        pushIssue({
          sheetName: rosterSheetName,
          row: row.rowNumber,
          col: ROSTER_COLS.SCHOOL_NAME,
          cellRef: cellRef(row, ROSTER_COLS.SCHOOL_NAME),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.SCHOOL_NAME],
          schoolCode: sc,
          schoolName: sn,
          severity,
          ruleCode: 'MOE_SCHOOL_NAME_MISMATCH',
          currentValue: sn,
          message: `學校代碼「${sc}」在教育部對應校名為「${moe.name}」，與填報「${sn}」不符`,
          suggestion: `請確認學校代碼是否填錯，或依教育部名稱修正為「${moe.name}」`,
        });
      }
    }

    if (/^\d$/.test(grade)) {
      const gNum = Number(grade);
      if (moe.level === 'elementary' && gNum >= 7) {
        pushIssue({
          sheetName: rosterSheetName,
          row: row.rowNumber,
          col: ROSTER_COLS.GRADE,
          cellRef: cellRef(row, ROSTER_COLS.GRADE),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.GRADE],
          schoolCode: sc,
          schoolName: sn,
          severity: 'ERROR',
          ruleCode: 'MOE_LEVEL_MISMATCH',
          currentValue: `國小代碼(${sc}) / 年級=${grade}`,
          message: `「${moe.name}」為國小學制，卻填報國中年級「${grade}」`,
          suggestion: '請確認學校代碼或填報年級是否有誤',
        });
      } else if (moe.level === 'junior' && gNum <= 6) {
        pushIssue({
          sheetName: rosterSheetName,
          row: row.rowNumber,
          col: ROSTER_COLS.GRADE,
          cellRef: cellRef(row, ROSTER_COLS.GRADE),
          columnLabel: ROSTER_LABELS[ROSTER_COLS.GRADE],
          schoolCode: sc,
          schoolName: sn,
          severity: 'ERROR',
          ruleCode: 'MOE_LEVEL_MISMATCH',
          currentValue: `國中代碼(${sc}) / 年級=${grade}`,
          message: `「${moe.name}」為國中學制，卻填報國小年級「${grade}」`,
          suggestion: '請確認學校代碼或填報年級是否有誤',
        });
      }
    }
  }
}

function runEmailMoeChecks(
  emailRows: ParsedRow[],
  emailSheetName: string,
  moeMap: Map<string, MoeSchoolRecord>,
  pushIssue: (issue: Omit<ValidationIssue, 'id'>) => void
) {
  for (const row of emailRows) {
    const sc = val(row, EMAIL_COLS.SCHOOL_CODE);
    if (!/^\d{6}$/.test(sc)) continue;
    const sn = val(row, EMAIL_COLS.SCHOOL_NAME);
    const moe = moeMap.get(sc);

    if (!moe) {
      pushIssue({
        sheetName: emailSheetName,
        row: row.rowNumber,
        col: EMAIL_COLS.SCHOOL_CODE,
        cellRef: cellRef(row, EMAIL_COLS.SCHOOL_CODE),
        columnLabel: EMAIL_LABELS[EMAIL_COLS.SCHOOL_CODE],
        schoolCode: sc,
        schoolName: sn,
        severity: 'ERROR',
        ruleCode: 'MOE_CODE_NOT_FOUND',
        currentValue: sc,
        message: `教育部學校代碼表中查無代碼「${sc}」`,
        suggestion: '請至教育部統計處網站查詢正確 6 碼學校代碼',
      });
    } else if (sn) {
      const normEmail = stripBranchSuffix(normalizeSchoolName(sn, moe.county, moe.district));
      const normMoe = stripBranchSuffix(normalizeSchoolName(moe.name, moe.county, moe.district));
      if (normEmail && normMoe && !normEmail.includes(normMoe) && !normMoe.includes(normEmail)) {
        const overlap = charOverlapRatio(normEmail, normMoe);
        pushIssue({
          sheetName: emailSheetName,
          row: row.rowNumber,
          col: EMAIL_COLS.SCHOOL_NAME,
          cellRef: cellRef(row, EMAIL_COLS.SCHOOL_NAME),
          columnLabel: EMAIL_LABELS[EMAIL_COLS.SCHOOL_NAME],
          schoolCode: sc,
          schoolName: sn,
          severity: overlap >= 0.5 ? 'WARNING' : 'ERROR',
          ruleCode: 'MOE_SCHOOL_NAME_MISMATCH',
          currentValue: sn,
          message: `學校代碼「${sc}」在教育部對應校名為「${moe.name}」，與填報「${sn}」不符`,
          suggestion: `請確認學校代碼或依教育部校名修正（${moe.name}）`,
        });
      }
    }
  }
}

function buildSchoolStats(
  rosterRows: ParsedRow[],
  emailRows: ParsedRow[],
  issues: ValidationIssue[]
): SchoolStats[] {
  const schoolMap = new Map<string, SchoolStats>();

  for (const row of rosterRows) {
    const code = val(row, ROSTER_COLS.SCHOOL_CODE) || '(未填代碼)';
    const name = val(row, ROSTER_COLS.SCHOOL_NAME) || '(未填校名)';
    const existing = schoolMap.get(code);
    if (!existing) {
      schoolMap.set(code, { schoolCode: code, schoolName: name, rosterCount: 1, errorCount: 0, warningCount: 0 });
    } else {
      existing.rosterCount++;
    }
  }

  for (const row of emailRows) {
    const code = val(row, EMAIL_COLS.SCHOOL_CODE) || '(未填代碼)';
    const name = val(row, EMAIL_COLS.SCHOOL_NAME) || '(未填校名)';
    if (!schoolMap.has(code)) {
      schoolMap.set(code, { schoolCode: code, schoolName: name, rosterCount: 0, errorCount: 0, warningCount: 0 });
    }
  }

  for (const iss of issues) {
    const key = iss.schoolCode || '(工作表層級)';
    let stat = schoolMap.get(key);
    if (!stat) {
      stat = {
        schoolCode: key,
        schoolName: iss.schoolName || '',
        rosterCount: 0,
        errorCount: 0,
        warningCount: 0,
      };
      schoolMap.set(key, stat);
    }
    if (iss.severity === 'ERROR') stat.errorCount++;
    else stat.warningCount++;
  }

  return [...schoolMap.values()].sort((a, b) => a.schoolCode.localeCompare(b.schoolCode));
}

function buildSubjectStats(rosterRows: ParsedRow[], issues: ValidationIssue[]): SubjectStats[] {
  const map = new Map<string, SubjectStats>();
  for (const code of ALL_SUBJECTS) {
    map.set(code, {
      code,
      label: SUBJECT_LABELS[code] ?? code,
      count: 0,
      errorCount: 0,
      warningCount: 0,
    });
  }

  const rowToSubject = new Map<number, string>();
  for (const row of rosterRows) {
    const rawSubj = val(row, ROSTER_COLS.SUBJECT) || '(未填)';
    rowToSubject.set(row.rowNumber, rawSubj);

    let stat = map.get(rawSubj);
    if (!stat) {
      stat = {
        code: rawSubj,
        label: SUBJECT_LABELS[rawSubj] ?? '其他/異常',
        count: 0,
        errorCount: 0,
        warningCount: 0,
      };
      map.set(rawSubj, stat);
    }
    stat.count++;
  }

  for (const iss of issues) {
    if (iss.row === null) continue;
    const subj = rowToSubject.get(iss.row);
    if (!subj) continue;
    const stat = map.get(subj);
    if (!stat) continue;
    if (iss.severity === 'ERROR') stat.errorCount++;
    else stat.warningCount++;
  }

  return [...map.values()];
}
