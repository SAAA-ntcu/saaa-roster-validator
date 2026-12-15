export type Severity = 'ERROR' | 'WARNING';

export type ValidationMode = 'roster' | 'email' | 'cross' | 'grade_split' | 'grade_merge';

export interface ValidationConfig {
  year: number;
  rosterSheetName: string;
  emailSheetName: string;
  allowedGrades: number[];
  allowedSubjects: string[];
  checkTaiwanGeo: boolean;
  checkIdChecksum: boolean;
  checkSeatSequence: boolean;
  checkCrossSubject: boolean;
  checkTextFormat: boolean;
  moeSchoolFilePath: string | null;
}

export interface ValidationIssue {
  id: string;
  sheetName: string;
  row: number | null;
  col: number | null;
  cellRef: string | null;
  columnLabel: string;
  schoolCode: string;
  schoolName: string;
  severity: Severity;
  ruleCode: string;
  currentValue: string;
  message: string;
  suggestion: string;
}

export interface LeadingZeroFixCandidate {
  id: string;
  sheetName: string;
  row: number;
  col: number;
  cellRef: string;
  columnLabel: string;
  fieldKind:
    | 'school_code'
    | 'class_code'
    | 'seat'
    | 'subject_case'
    | 'clear_special_keep_gifted'
    | 'strip_invisible';
  originalValue: string;
  suggestedValue: string;
  moeVerified: boolean;
  moeSchoolName?: string;
  rowSchoolName: string;
}

export interface SubjectStats {
  code: string;
  label: string;
  count: number;
  errorCount: number;
  warningCount: number;
}

export interface MoeSchoolRecord {
  code: string;
  name: string;
  county: string;
  district: string;
  level: 'elementary' | 'junior' | 'mixed' | 'other';
}

export interface SchoolStats {
  schoolCode: string;
  schoolName: string;
  rosterCount: number;
  errorCount: number;
  warningCount: number;
}

export interface ValidationResult {
  mode: ValidationMode;
  filePath: string;
  fileName: string;
  secondaryFilePath?: string;
  secondaryFileName?: string;
  actualRosterSheetName?: string;
  actualEmailSheetName?: string;
  checkedAt: string;
  configUsed: ValidationConfig;
  moeLoadedCount: number;
  rosterRowCount: number;
  emailRowCount: number;
  errorCount: number;
  warningCount: number;
  issues: ValidationIssue[];
  schoolStats: SchoolStats[];
  subjectStats: SubjectStats[];
  leadingZeroFixes: LeadingZeroFixCandidate[];
  rosterLastCol: number;
  emailLastCol: number;
}

export interface MoeInspectResponse {
  ok: boolean;
  count: number;
  sample: MoeSchoolRecord[];
  error?: string;
}

export interface ExportResponse {
  canceled: boolean;
  outputPath?: string;
  error?: string;
}

export interface FixApplyResponse {
  canceled: boolean;
  outputPath?: string;
  fixedCount?: number;
  error?: string;
}

export interface BatchExportResponse {
  canceled: boolean;
  outputDir?: string;
  exportedCount?: number;
  error?: string;
}

export interface GradeBucketSummary {
  gradeKey: string;
  label: string;
  rowCount: number;
  schoolCount: number;
  sourceFiles: string[];
}

export interface GradeInspectResult {
  filePaths: string[];
  totalRows: number;
  hiddenRowCount: number;
  emailRowCount: number;
  buckets: GradeBucketSummary[];
  fileErrors: { filePath: string; fileName: string; error: string }[];
}

export interface GradeExportOptions {
  filePaths: string[];
  selectedGrades: string[];
  filePrefix: string;
  sortRows: boolean;
  skipHiddenRows: boolean;
  includeSourceColumn: boolean;
  alsoMergeEmails: boolean;
  mergeIntoSingleFile?: boolean;
}

export interface GradeExportOutputFile {
  gradeKey: string;
  label: string;
  filePath: string;
  fileName: string;
  rowCount: number;
}

export interface GradeExportResponse {
  canceled: boolean;
  outputDir?: string;
  files?: GradeExportOutputFile[];
  emailOutputPath?: string;
  error?: string;
}

export interface TaskProgress {
  phase: string;
  current: number;
  total: number;
  fileName?: string;
}

export interface BatchValidationItem {
  filePath: string;
  fileName: string;
  result?: ValidationResult;
  error?: string;
}
