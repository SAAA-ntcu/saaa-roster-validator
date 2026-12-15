import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { afterEach, describe, expect, it } from 'vitest';
import {
  exportFilesByGrade,
  inspectFilesByGrade,
  STANDARD_EMAIL_HEADERS,
  STANDARD_ROSTER_HEADERS,
} from '../src/core/gradeSplitterMerger';
import { validateRosterFile } from '../src/core/validator';
import { DEFAULT_CONFIG } from '../src/shared/defaultConfig';

const tempDirs: string[] = [];

afterEach(() => {
  for (const dir of tempDirs.splice(0)) {
    if (fs.existsSync(dir)) {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  }
});

function createTempDir(): string {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'grade-tool-'));
  tempDirs.push(dir);
  return dir;
}

describe('gradeSplitterMerger', () => {
  it('splits a single mixed-grade workbook by grade and preserves leading zeros as text', async () => {
    const dir = createTempDir();
    const srcPath = path.join(dir, '混年級總表.xlsx');
    const outDir = path.join(dir, 'out');
    fs.mkdirSync(outDir);

    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('學生名冊');
    ws.addRow(STANDARD_ROSTER_HEADERS);
    // Grade 3 (2 rows)
    ws.addRow(['彰化縣', '彰化市', '094711', '月亮國小', '0', 'C', '3', '301', '三年甲班', '02', '王小二', '1', '', '', '', '', '', '', '', '', '']);
    ws.addRow(['彰化縣', '彰化市', '094711', '月亮國小', '0', 'C', '3', '301', '三年甲班', '01', '王小一', '1', '', '', '', '', '', '', '', '', '']);
    // Grade 8 (2 rows)
    ws.addRow(['彰化縣', '彰化市', '094501', '太陽國中', '0', 'E', '8', '801', '二年甲班', '01', '陳小明', '2', '', '', '', '', '', '', '', '', '']);
    ws.addRow(['彰化縣', '彰化市', '094501', '太陽國中', '0', 'E', '8', '801', '二年甲班', '02', '林小華', '1', '', '', '', '', '', '', '', '', '']);
    // Unknown grade (blank)
    ws.addRow(['彰化縣', '彰化市', '094711', '月亮國小', '0', 'C', '', '301', '三年甲班', '03', '無年級', '1', '', '', '', '', '', '', '', '', '']);
    await wb.xlsx.writeFile(srcPath);

    const inspect = await inspectFilesByGrade([srcPath], DEFAULT_CONFIG);
    expect(inspect.totalRows).toBe(5);
    expect(inspect.buckets.map((b) => `${b.gradeKey}:${b.rowCount}`)).toEqual(['3:2', '8:2', 'UNKNOWN:1']);

    const exported = await exportFilesByGrade(
      {
        filePaths: [srcPath],
        selectedGrades: ['3', '8', 'UNKNOWN'],
        filePrefix: '混年級總表',
        sortRows: true,
        skipHiddenRows: false,
        includeSourceColumn: false,
        alsoMergeEmails: false,
      },
      outDir,
      DEFAULT_CONFIG
    );

    expect(exported.files.map((f) => f.fileName)).toEqual([
      '混年級總表_3年級.xlsx',
      '混年級總表_8年級.xlsx',
      '混年級總表_未填或異常年級.xlsx',
    ]);

    const g3Path = path.join(outDir, '混年級總表_3年級.xlsx');
    const g3Wb = new ExcelJS.Workbook();
    await g3Wb.xlsx.readFile(g3Path);
    const g3Ws = g3Wb.getWorksheet('學生名冊')!;
    // Sorted by seat: '01' should come before '02'!
    expect(g3Ws.getCell('C2').value).toBe('094711');
    expect(g3Ws.getCell('C2').numFmt).toBe('@');
    expect(g3Ws.getCell('J2').value).toBe('01');
    expect(g3Ws.getCell('J3').value).toBe('02');

    // Re-validate generated files
    const val3 = await validateRosterFile(g3Path, DEFAULT_CONFIG);
    expect(val3.errorCount).toBe(0);
    const val8 = await validateRosterFile(path.join(outDir, '混年級總表_8年級.xlsx'), DEFAULT_CONFIG);
    expect(val8.errorCount).toBe(0);
  });

  it('merges multiple separate school files by grade, sorts by schoolCode, and deduplicates Email rows', async () => {
    const dir = createTempDir();
    const outDir = path.join(dir, 'merged');
    fs.mkdirSync(outDir);

    const schoolBPath = path.join(dir, 'schoolB.xlsx');
    const schoolAPath = path.join(dir, 'schoolA.xlsx');
    const schoolCPath = path.join(dir, 'schoolC.xlsx');

    // School B (code 094722): Grade 3 + Email
    const wbB = new ExcelJS.Workbook();
    wbB.addWorksheet('學生名冊').addRows([
      STANDARD_ROSTER_HEADERS,
      ['彰化縣', '彰化市', '094722', '大竹國小', '0', 'C', '3', '301', '三年忠班', '01', 'B生', '1', '', '', '', '', '', '', '', '', ''],
    ]);
    wbB.addWorksheet('校管理者Email列表').addRows([
      STANDARD_EMAIL_HEADERS,
      ['094722', '彰化市大竹國小', '主任', '王主任', 'b@chc.edu.tw'],
    ]);
    await wbB.xlsx.writeFile(schoolBPath);

    // School A (code 094711): Grade 3 & Grade 8 + Email
    const wbA = new ExcelJS.Workbook();
    wbA.addWorksheet('工作表1').addRows([
      STANDARD_ROSTER_HEADERS,
      ['彰化縣', '彰化市', '094711', '月亮國中小', '0', 'C', '3', '301', '三年甲班', '01', 'A3生', '1', '', '', '', '', '', '', '', '', ''],
      ['彰化縣', '彰化市', '094711', '月亮國中小', '0', 'E', '8', '801', '八年甲班', '01', 'A8生', '2', '', '', '', '', '', '', '', '', ''],
    ]);
    wbA.addWorksheet('校管理者Email列表').addRows([
      STANDARD_EMAIL_HEADERS,
      ['094711', '彰化市月亮國中小', '主任', '張主任', 'a@chc.edu.tw'],
    ]);
    await wbA.xlsx.writeFile(schoolAPath);

    // School C (code 094799): Grade 8 + duplicate Email for 094711
    const wbC = new ExcelJS.Workbook();
    wbC.addWorksheet('學生名冊').addRows([
      STANDARD_ROSTER_HEADERS,
      ['彰化縣', '彰化市', '094799', '星辰國中', '0', 'E', '8', '801', '二年一班', '01', 'C8生', '1', '', '', '', '', '', '', '', '', ''],
    ]);
    wbC.addWorksheet('校管理者Email列表').addRows([
      STANDARD_EMAIL_HEADERS,
      ['094711', '彰化市月亮國中小', '主任', '張主任', 'a@chc.edu.tw'],
      ['094799', '彰化市星辰國中', '組長', '李組長', 'c@chc.edu.tw'],
    ]);
    await wbC.xlsx.writeFile(schoolCPath);

    const inspect = await inspectFilesByGrade([schoolBPath, schoolAPath, schoolCPath], DEFAULT_CONFIG);
    expect(inspect.totalRows).toBe(4);
    expect(inspect.emailRowCount).toBe(4);
    expect(inspect.buckets.find((b) => b.gradeKey === '3')?.schoolCount).toBe(2);
    expect(inspect.buckets.find((b) => b.gradeKey === '8')?.schoolCount).toBe(2);

    const exported = await exportFilesByGrade(
      {
        filePaths: [schoolBPath, schoolAPath, schoolCPath],
        selectedGrades: ['3', '8'],
        filePrefix: '116年合併',
        sortRows: true,
        skipHiddenRows: false,
        includeSourceColumn: false,
        alsoMergeEmails: true,
      },
      outDir,
      DEFAULT_CONFIG
    );

    expect(exported.files.length).toBe(2);
    expect(exported.emailOutputPath).toBeDefined();

    // Verify 3年級 sorted order: 094711 before 094722
    const g3Wb = new ExcelJS.Workbook();
    await g3Wb.xlsx.readFile(path.join(outDir, '116年合併_3年級.xlsx'));
    const g3Ws = g3Wb.getWorksheet('學生名冊')!;
    expect(g3Ws.getCell('C2').value).toBe('094711');
    expect(g3Ws.getCell('C3').value).toBe('094722');

    // Verify deduplicated Email sheet (3 unique rows, not 4)
    const emailWb = new ExcelJS.Workbook();
    await emailWb.xlsx.readFile(exported.emailOutputPath!);
    const emailWs = emailWb.getWorksheet('校管理者Email列表')!;
    expect(emailWs.actualRowCount).toBe(4); // header + 3 unique schools
  });

  it('respects skipHiddenRows and includeSourceColumn options', async () => {
    const dir = createTempDir();
    const srcPath = path.join(dir, 'schoolX.xlsx');
    const outDir = path.join(dir, 'out');
    fs.mkdirSync(outDir);

    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('學生名冊');
    ws.addRow(STANDARD_ROSTER_HEADERS);
    ws.addRow(['彰化縣', '彰化市', '094711', '月亮國小', '0', 'C', '3', '301', '三年甲班', '01', '正常生', '1', '', '', '', '', '', '', '', '', '']);
    ws.addRow(['彰化縣', '彰化市', '094711', '月亮國小', '0', 'C', '3', '301', '三年甲班', '02', '隱藏轉出生', '1', '', '', '', '', '', '', '', '', '']);
    ws.getRow(3).hidden = true;
    await wb.xlsx.writeFile(srcPath);

    const inspect = await inspectFilesByGrade([srcPath], DEFAULT_CONFIG);
    expect(inspect.hiddenRowCount).toBe(1);

    const exported = await exportFilesByGrade(
      {
        filePaths: [srcPath],
        selectedGrades: ['3'],
        filePrefix: 'test',
        sortRows: true,
        skipHiddenRows: true,
        includeSourceColumn: true,
        alsoMergeEmails: false,
      },
      outDir,
      DEFAULT_CONFIG
    );

    expect(exported.files[0].rowCount).toBe(1);
    const outWb = new ExcelJS.Workbook();
    await outWb.xlsx.readFile(exported.files[0].filePath);
    const outWs = outWb.getWorksheet('學生名冊')!;
    expect(outWs.getCell('V1').value).toBe('來源檔案');
    expect(outWs.getCell('V2').value).toBe('schoolX.xlsx');
  });

  it('handles 71 separate school workbooks quickly and reports progress accurately', async () => {
    const dir = createTempDir();
    const outDir = path.join(dir, 'out71');
    fs.mkdirSync(outDir);

    const filePaths: string[] = [];
    for (let i = 0; i < 71; i++) {
      const fp = path.join(dir, `school_${String(i + 1).padStart(2, '0')}.xlsx`);
      const code = String(94701 + i).padStart(6, '0');
      const grade = i % 2 === 0 ? '3' : '8';
      const classCode = `${grade}01`;

      const wb = new ExcelJS.stream.xlsx.WorkbookWriter({
        filename: fp,
        useStyles: false,
        useSharedStrings: false,
      });
      const ws = wb.addWorksheet('學生名冊');
      ws.addRow(STANDARD_ROSTER_HEADERS).commit();
      for (let s = 1; s <= 10; s++) {
        ws.addRow([
          '彰化縣',
          '彰化市',
          code,
          `測試學校${i + 1}`,
          '0',
          'Q',
          grade,
          classCode,
          `${grade}年1班`,
          String(s).padStart(2, '0'),
          `學生${s}`,
          s % 2 === 0 ? '2' : '1',
          '',
          '',
          '',
          '',
          '',
          '',
          '',
          '',
          '',
        ]).commit();
      }
      ws.commit();
      await wb.commit();
      filePaths.push(fp);
    }

    const inspectProgress: number[] = [];
    const inspect = await inspectFilesByGrade(filePaths, DEFAULT_CONFIG, (p) => {
      inspectProgress.push(p.current);
    });
    expect(inspect.totalRows).toBe(710);
    expect(inspectProgress.length).toBe(71);
    expect(inspectProgress[inspectProgress.length - 1]).toBe(71);
    expect(inspect.buckets.find((b) => b.gradeKey === '3')?.rowCount).toBe(360);
    expect(inspect.buckets.find((b) => b.gradeKey === '8')?.rowCount).toBe(350);

    const exportPhases: string[] = [];
    const exported = await exportFilesByGrade(
      {
        filePaths,
        selectedGrades: ['3', '8'],
        filePrefix: 'batch71',
        sortRows: true,
        skipHiddenRows: false,
        includeSourceColumn: false,
        alsoMergeEmails: false,
      },
      outDir,
      DEFAULT_CONFIG,
      (p) => {
        exportPhases.push(p.phase);
      }
    );

    expect(exported.files.length).toBe(2);
    expect(exported.files[0].rowCount).toBe(360);
    expect(exported.files[1].rowCount).toBe(350);
    expect(exportPhases).toContain('讀取來源名冊');
    expect(exportPhases).toContain('寫出年級檔案');
  });

  it('merges all selected grades into one single file when mergeIntoSingleFile is true', async () => {
    const dir = createTempDir();
    const outDir = path.join(dir, 'singleOut');
    fs.mkdirSync(outDir);

    const p1 = path.join(dir, 's1.xlsx');
    const p2 = path.join(dir, 's2.xlsx');

    const wb1 = new ExcelJS.Workbook();
    wb1.addWorksheet('學生名冊').addRows([
      STANDARD_ROSTER_HEADERS,
      ['彰化縣', '彰化市', '094722', '大竹國小', '0', 'C', '8', '801', '八年一班', '01', 'B8生', '1', '', '', '', '', '', '', '', '', ''],
    ]);
    await wb1.xlsx.writeFile(p1);

    const wb2 = new ExcelJS.Workbook();
    wb2.addWorksheet('學生名冊').addRows([
      STANDARD_ROSTER_HEADERS,
      ['彰化縣', '彰化市', '094711', '月亮國小', '0', 'C', '3', '301', '三年甲班', '01', 'A3生', '1', '', '', '', '', '', '', '', '', ''],
    ]);
    await wb2.xlsx.writeFile(p2);

    const exported = await exportFilesByGrade(
      {
        filePaths: [p1, p2],
        selectedGrades: ['3', '8'],
        filePrefix: '116年全部合併總表',
        sortRows: true,
        skipHiddenRows: false,
        includeSourceColumn: false,
        alsoMergeEmails: false,
        mergeIntoSingleFile: true,
      },
      outDir,
      DEFAULT_CONFIG
    );

    expect(exported.files.length).toBe(1);
    expect(exported.files[0].fileName).toBe('116年全部合併總表.xlsx');
    expect(exported.files[0].rowCount).toBe(2);

    const outWb = new ExcelJS.Workbook();
    await outWb.xlsx.readFile(exported.files[0].filePath);
    const ws = outWb.getWorksheet('學生名冊')!;
    // Sorted by grade: 3 comes before 8
    expect(ws.getCell('G2').value).toBe('3');
    expect(ws.getCell('C2').value).toBe('094711');
    expect(ws.getCell('C2').numFmt).toBe('@');
    expect(ws.getCell('G3').value).toBe('8');
    expect(ws.getCell('C3').value).toBe('094722');
  });
});
