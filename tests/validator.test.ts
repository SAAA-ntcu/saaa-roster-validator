import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { afterEach, describe, expect, it } from 'vitest';
import {
  validateCrossFiles,
  validateEmailFile,
  validateRosterFile,
  validateWorkbook,
} from '../src/core/validator';
import { DEFAULT_CONFIG } from '../src/shared/defaultConfig';
import type { MoeSchoolRecord } from '../src/shared/types';

const tempFiles: string[] = [];

afterEach(() => {
  for (const f of tempFiles.splice(0)) {
    if (fs.existsSync(f)) fs.unlinkSync(f);
  }
});

const ROSTER_HEADERS = [
  '縣市',
  '學校所屬區域(鄉鎮區)',
  '學校代碼',
  '學校名稱',
  '分校註記',
  '測驗科目代碼',
  '年級',
  '班級代碼',
  '班級名稱',
  '座號',
  '學生姓名',
  '性別代碼',
  '身分證\n字號',
  '導師姓名',
  '資賦優異',
  '特殊生（成績不列入平均）',
  '原住民子女',
  '新住民子女',
  '藝才班學生',
  '體育班學生',
  '非學校型態實驗教育者(在家教育)',
];

const EMAIL_HEADERS = [
  '學校代碼',
  '學校名稱(含所屬鄉鎮區)',
  '校管理者職稱',
  '校管理者姓名',
  '校管理Email',
];

async function buildSingleSheetFile(sheetName: string, headers: string[], rows: unknown[][]): Promise<string> {
  const filePath = path.join(os.tmpdir(), `single-${Date.now()}-${Math.random().toString(36).slice(2)}.xlsx`);
  tempFiles.push(filePath);
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet(sheetName);
  ws.addRow(headers);
  for (const r of rows) ws.addRow(r);
  await wb.xlsx.writeFile(filePath);
  return filePath;
}

async function buildWorkbook(rosterRows: unknown[][], emailRows: unknown[][]): Promise<string> {
  const filePath = path.join(os.tmpdir(), `validator-test-${Date.now()}-${Math.random().toString(36).slice(2)}.xlsx`);
  tempFiles.push(filePath);

  const wb = new ExcelJS.Workbook();
  const rWs = wb.addWorksheet('學生名冊');
  rWs.addRow(ROSTER_HEADERS);
  for (const r of rosterRows) rWs.addRow(r);

  const eWs = wb.addWorksheet('校管理者Email列表');
  eWs.addRow(EMAIL_HEADERS);
  for (const r of emailRows) eWs.addRow(r);

  await wb.xlsx.writeFile(filePath);
  return filePath;
}

describe('validateRosterFile, validateEmailFile, and validateCrossFiles', () => {
  it('validates standalone roster file (even with custom sheet name) without requiring Email sheet', async () => {
    const rosterPath = await buildSingleSheetFile('工作表1', ROSTER_HEADERS, [
      ['彰化縣', '彰化市', '094711', '月亮國小', '0', 'C', '3', '301', '三年甲班', '01', '王小明', '1', 'A123456789', '林老師', '', '', '', '', '', '', ''],
      // Different school using same class code 301 & different class name should NOT conflict!
      ['臺中市', '西屯區', '064701', '太陽國小', '0', 'E', '3', '301', '三年忠班', '01', '陳小玉', '2', 'A800000014', '黃老師', '', '', '', '', '', '', ''],
    ]);

    const res = await validateRosterFile(rosterPath, DEFAULT_CONFIG);
    expect(res.mode).toBe('roster');
    // Note: Row 2 has A800000014 (male) with gender '2', let's check what we got:
    const codes = res.issues.map((i) => i.ruleCode);
    expect(codes).not.toContain('SCHEMA_MISSING_SHEET');
    expect(codes).not.toContain('GROUP_CLASS_NAME_CONFLICT');
    expect(codes).toContain('CROSS_ID_GENDER');
    // Check subjectStats labels: C(國文), E(英文), M(數學), S(自然), Q(問卷)
    expect(res.subjectStats.find((s) => s.code === 'C')?.label).toBe('國文');
    expect(res.subjectStats.find((s) => s.code === 'E')?.label).toBe('英文');
    expect(res.subjectStats.find((s) => s.code === 'M')?.label).toBe('數學');
    expect(res.subjectStats.find((s) => s.code === 'S')?.label).toBe('自然');
    expect(res.subjectStats.find((s) => s.code === 'Q')?.label).toBe('問卷');
  });

  it('validates standalone email file with Taiwan edu domains and typo detection', async () => {
    const emailPath = await buildSingleSheetFile('管理者名單', EMAIL_HEADERS, [
      ['064701', '西屯區太陽國小', '教務主任', '張主任', 'chief@st.tc.edu.tw'],
      ['094711', '彰化市月亮國小', '教學組長', '李組長', 'test@gamil.com'],
    ]);

    const moeMap = new Map<string, MoeSchoolRecord>([
      ['064701', { code: '064701', name: '臺中市西屯區太陽國小', county: '臺中市', district: '西屯區', level: 'elementary' }],
      ['094711', { code: '094711', name: '彰化縣彰化市月亮國小', county: '彰化縣', district: '彰化市', level: 'elementary' }],
    ]);

    const res = await validateEmailFile(emailPath, DEFAULT_CONFIG, moeMap);
    expect(res.mode).toBe('email');
    expect(res.errorCount).toBe(1); // only gamil.com typo
    expect(res.issues[0].ruleCode).toBe('EMAIL_DOMAIN_TYPO');
    expect(res.issues[0].suggestion).toContain('gmail.com');
  });

  it('cross-validates two separate files and populates leadingZeroFixes with MOE verification', async () => {
    const rosterPath = await buildSingleSheetFile('學生名冊', ROSTER_HEADERS, [
      // Numeric 94711 (missing leading zero) -> MOE has 094711! Also Chinese subject '數學', passport-like ID
      ['彰化縣', '彰化市', 94711, '月亮國小', '0', '數學', '3', '301', '三年甲班', 2, '外籍生', '1', 'P1234567', '', '', '', '', '', '', '', ''],
      ['彰化縣', '彰化市', '094799', '缺管理者國小', '0', 'M', '3', '301', '三年甲班', '01', '王小明', '1', '', '', '', '', '', '', '', '', ''],
    ]);
    const emailPath = await buildSingleSheetFile('校管理者Email列表', EMAIL_HEADERS, [
      ['094711', '彰化市月亮國小', '主任', '林主任', 'admin@chc.edu.tw'],
    ]);

    const moeMap = new Map<string, MoeSchoolRecord>([
      ['094711', { code: '094711', name: '彰化縣立月亮國民小學', county: '彰化縣', district: '彰化市', level: 'elementary' }],
      ['094799', { code: '094799', name: '彰化縣立缺管理者國民小學', county: '彰化縣', district: '彰化市', level: 'elementary' }],
    ]);

    const res = await validateCrossFiles(rosterPath, emailPath, DEFAULT_CONFIG, moeMap);
    expect(res.mode).toBe('cross');
    expect(res.secondaryFilePath).toBe(emailPath);

    // Check leadingZeroFixes (school_code 94711, subject '數學'->'M', seat 2)
    expect(res.leadingZeroFixes.length).toBe(3);
    const schoolFix = res.leadingZeroFixes.find((f) => f.fieldKind === 'school_code')!;
    expect(schoolFix.originalValue).toBe('94711');
    expect(schoolFix.suggestedValue).toBe('094711');
    expect(schoolFix.moeVerified).toBe(true);
    expect(schoolFix.moeSchoolName).toBe('彰化縣立月亮國民小學');

    const subjFix = res.leadingZeroFixes.find((f) => f.fieldKind === 'subject_case')!;
    expect(subjFix.originalValue).toBe('數學');
    expect(subjFix.suggestedValue).toBe('M');

    const seatFix = res.leadingZeroFixes.find((f) => f.fieldKind === 'seat')!;
    expect(seatFix.originalValue).toBe('2');
    expect(seatFix.suggestedValue).toBe('02');

    // Check Chinese subject suggestion & passport warning & missing admin
    const codes = new Set(res.issues.map((i) => i.ruleCode));
    expect(codes.has('ROSTER_SUBJECT_INVALID')).toBe(true);
    expect(codes.has('ROSTER_ID_PASSPORT_LIKE')).toBe(true);
    expect(codes.has('XSHEET_MISSING_ADMIN')).toBe(true);
  });

  it('catches group-level errors in single workbook via validateWorkbook', async () => {
    const filePath = await buildWorkbook(
      [
        ['彰化縣', '彰化市', '094711', '月亮國小', '1', 'C', '3', '301', '三年忠班', '01', '甲生', '1', '', '', '', '', '', '', '', '', ''],
        ['彰化縣', '彰化市', '094711', '月亮國小', '1', 'C', '3', '301', '三年忠班', '01', '乙生', '2', '', '', '', '', '', '', '', '', ''],
        ['彰化縣', '彰化市', '094711', '月亮國小', '1', 'C', '3', '301', '三年忠班', '06', '丁生', '1', '', '', '', '', '', '', '', '', ''],
        ['彰化縣', '彰化市', '094711', '月亮國小', '1', 'C', '3', '302', '三年孝班', '07', '戊生', '2', '', '', '', '', '', '', '', '', ''],
        ['彰化縣', '彰化市', '094711', '月亮國小別校', '0', 'C', '3', '303', '三年仁班', '01', '己生', '1', '', '', '', '', '', '', '', '', ''],
      ],
      [['094711', '彰化市月亮國小', '主任', '林主任', 'a@chc.edu.tw']]
    );

    const res = await validateWorkbook(filePath, DEFAULT_CONFIG);
    const codes = new Set(res.issues.map((i) => i.ruleCode));
    expect(codes.has('GROUP_SEAT_DUP')).toBe(true);
    expect(codes.has('GROUP_SEAT_CONTINUATION')).toBe(true);
    expect(codes.has('GROUP_BRANCH_ZERO_WITH_MULTI')).toBe(true);
  });

  it('catches lowercase and full-width subject codes, emits auto-fix candidates, and still catches duplicate seats across mixed case', async () => {
    const rosterPath = await buildSingleSheetFile('學生名冊', ROSTER_HEADERS, [
      ['彰化縣', '彰化市', '094711', '月亮國小', '0', 'C', '3', '301', '三年甲班', '01', '甲生', '1', '', '', '', '', '', '', '', '', ''],
      // Lowercase 'c' on same class & seat 01 -> should catch ROSTER_SUBJECT_CASE AND GROUP_SEAT_DUP!
      ['彰化縣', '彰化市', '094711', '月亮國小', '0', 'c', '3', '301', '三年甲班', '01', '乙生', '2', '', '', '', '', '', '', '', '', ''],
      // Full-width 'Ｍ' on seat 02 -> should catch FMT_FULLWIDTH + auto-fix to 'M'
      ['彰化縣', '彰化市', '094711', '月亮國小', '0', 'Ｍ', '3', '301', '三年甲班', '02', '丙生', '1', '', '', '', '', '', '', '', '', ''],
    ]);

    const res = await validateRosterFile(rosterPath, DEFAULT_CONFIG);
    const codes = new Set(res.issues.map((i) => i.ruleCode));
    expect(codes.has('ROSTER_SUBJECT_CASE')).toBe(true);
    expect(codes.has('FMT_FULLWIDTH')).toBe(true);
    expect(codes.has('GROUP_SEAT_DUP')).toBe(true);

    const subjFixes = res.leadingZeroFixes.filter((f) => f.fieldKind === 'subject_case');
    expect(subjFixes.map((f) => `${f.originalValue}->${f.suggestedValue}`)).toEqual(['c->C', 'Ｍ->M']);
  });

  it('catches cross-subject missing student, hidden rows, invisible chars, name annotations, duplicate IDs, same-name seats, homeschool, gifted+special conflict, shared emails, and .xls rejection', async () => {
    const filePath = path.join(os.tmpdir(), `adv-test-${Date.now()}.xlsx`);
    tempFiles.push(filePath);

    const wb = new ExcelJS.Workbook();
    const rWs = wb.addWorksheet('學生名冊');
    rWs.addRow(ROSTER_HEADERS);
    // Row 2: hidden row + invisible char (zero-width space) + duplicate ID A123456789
    rWs.addRow([
      '彰化縣', '彰化市', '094711', '月亮國小', '0', 'C', '3', '301', '三年甲班', '01', '王\u200B小明', '1', 'A123456789', '', '', '', '', '', '', '', '',
    ]);
    rWs.getRow(2).hidden = true;
    // Row 3: same student in M (ok)
    rWs.addRow([
      '彰化縣', '彰化市', '094711', '月亮國小', '0', 'M', '3', '301', '三年甲班', '01', '王小明', '1', 'A123456789', '', '', '', '', '', '', '', '',
    ]);
    // Row 4: seat 02 in C ONLY (missing M!), name annotation '(轉出)', homeschool U=1, gifted O=1 + special P=1, duplicate ID A123456789 in C!
    rWs.addRow([
      '彰化縣', '彰化市', '094711', '月亮國小', '0', 'C', '3', '301', '三年甲班', '02', '林大華(轉出)', '1', 'A123456789', '', '1', '1', '', '', '', '', '1',
    ]);
    // Row 5 & 6: same name '同名生' at seat 03 and 04 in C
    rWs.addRow([
      '彰化縣', '彰化市', '094711', '月亮國小', '0', 'C', '3', '301', '三年甲班', '03', '同名生', '1', '', '', '', '', '', '', '', '', '',
    ]);
    rWs.addRow([
      '彰化縣', '彰化市', '094711', '月亮國小', '0', 'C', '3', '301', '三年甲班', '04', '同名生', '1', '', '', '', '', '', '', '', '', '',
    ]);

    const eWs = wb.addWorksheet('校管理者Email列表');
    eWs.addRow(EMAIL_HEADERS);
    eWs.addRow(['094711', '月亮國小', '主任', '張主任', 'shared@chc.edu.tw']);
    eWs.addRow(['094712', '星星國小', '主任', '李主任', 'shared@chc.edu.tw']);

    await wb.xlsx.writeFile(filePath);

    const res = await validateWorkbook(filePath, DEFAULT_CONFIG);
    const codes = new Set(res.issues.map((i) => i.ruleCode));

    expect(codes.has('FMT_HIDDEN_ROW')).toBe(true);
    expect(codes.has('FMT_INVISIBLE_CHAR')).toBe(true);
    expect(codes.has('GROUP_ID_DUP')).toBe(true);
    expect(codes.has('GROUP_CROSS_SUBJECT_MISSING')).toBe(true);
    expect(codes.has('ROSTER_NAME_ANNOTATION')).toBe(true);
    expect(codes.has('ROSTER_HOMESCHOOL_REVIEW')).toBe(true);
    expect(codes.has('CROSS_GIFTED_SPECIAL_CONFLICT')).toBe(true);
    expect(codes.has('GROUP_SAME_NAME_IN_CLASS')).toBe(true);
    expect(codes.has('EMAIL_ADDRESS_SHARED')).toBe(true);

    const giftedFix = res.leadingZeroFixes.find((f) => f.fieldKind === 'clear_special_keep_gifted');
    expect(giftedFix).toBeDefined();
    expect(giftedFix?.row).toBe(4);

    // Stage 1 Q-only check
    const qPath = await buildSingleSheetFile('學生名冊', ROSTER_HEADERS, [
      ['彰化縣', '彰化市', '094711', '月亮國小', '0', 'Q', '3', '301', '三年甲班', '01', '王小明', '1', '', '', '', '', '', '', '', '', ''],
      ['彰化縣', '彰化市', '094711', '月亮國小', '0', 'C', '3', '301', '三年甲班', '01', '王小明', '1', '', '', '', '', '', '', '', '', ''],
    ]);
    const qRes = await validateRosterFile(qPath, { ...DEFAULT_CONFIG, allowedSubjects: ['Q'] });
    expect(qRes.errorCount).toBe(1);
    expect(qRes.issues[0].ruleCode).toBe('ROSTER_SUBJECT_INVALID');

    // .xls rejection check
    await expect(validateRosterFile('C:\\fake\\old_roster.xls', DEFAULT_CONFIG)).rejects.toThrow('不支援舊版 Excel 格式（.xls）');
  });

  it('validates Taiwan official school name keywords on both roster and email sheets, plus Email sheet garbled & duplicate school names', async () => {
    const validNames = [
      '月亮國小',
      '彰化縣立月亮國民小學',
      '太陽國中',
      '政大附中',
      '國北教大實小',
      '曉明女中',
      '善水國中小',
      '私立磊川華德福實驗教育學校',
      '宇宙國小地球分校',
    ];
    const validRosterPath = await buildSingleSheetFile(
      '學生名冊',
      ROSTER_HEADERS,
      validNames.map((name, idx) => [
        '彰化縣', '彰化市', String(94701 + idx).padStart(6, '0'), name, '0', 'C', '3', '301', '三年甲班', '01', '王小明', '1', '', '', '', '', '', '', '', '', '',
      ])
    );
    const validRes = await validateRosterFile(validRosterPath, DEFAULT_CONFIG);
    expect(validRes.errorCount).toBe(0);

    // Invalid school names on roster
    const badRosterPath = await buildSingleSheetFile('學生名冊', ROSTER_HEADERS, [
      ['彰化縣', '彰化市', '094711', '測試', '0', 'C', '3', '301', '三年甲班', '01', '王小明', '1', '', '', '', '', '', '', '', '', ''],
      ['彰化縣', '彰化市', '094712', '國民小學', '0', 'C', '3', '301', '三年甲班', '01', '陳小玉', '2', '', '', '', '', '', '', '', '', ''],
    ]);
    const badRosterRes = await validateRosterFile(badRosterPath, DEFAULT_CONFIG);
    expect(badRosterRes.issues.filter((i) => i.ruleCode === 'ROSTER_SCHOOL_NAME_INVALID').length).toBe(2);

    // Email sheet: valid names + invalid keyword + garbled + duplicate school name under different codes
    const emailPath = await buildSingleSheetFile('校管理者Email列表', EMAIL_HEADERS, [
      ['094711', '彰化市月亮國小', '主任', '張主任', 'a@chc.edu.tw'],
      ['094712', '彰化市月亮國小', '主任', '李主任', 'b@chc.edu.tw'],
      ['094713', '亂填的名稱', '主任', '王主任', 'c@chc.edu.tw'],
      ['094714', '王?國小', '主任', '陳主任', 'd@chc.edu.tw'],
      ['094715', '文山區政大附中', '主任', '林主任', 'e@tp.edu.tw'],
    ]);
    const emailRes = await validateEmailFile(emailPath, DEFAULT_CONFIG);
    const emailCodes = emailRes.issues.map((i) => i.ruleCode);
    expect(emailCodes).toContain('EMAIL_SCHOOL_NAME_INVALID');
    expect(emailCodes).toContain('EMAIL_SCHOOL_NAME_GARBLED');
    expect(emailCodes).toContain('EMAIL_SCHOOL_NAME_DUP');
  });
});
