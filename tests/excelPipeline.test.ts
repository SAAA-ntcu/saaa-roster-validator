import fs from 'node:fs';
import fsPromises from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  applyLeadingZeroFixes,
  exportBatchHighlightedWorkbooks,
  exportHighlightedWorkbook,
} from '../src/core/excelExporter';
import { STYLE_ID, writeFastXlsxSafe } from '../src/core/fastXlsxWriter';
import { validateRosterFile, validateWorkbook } from '../src/core/validator';
import { DEFAULT_CONFIG } from '../src/shared/defaultConfig';

const tempFiles: string[] = [];

afterEach(() => {
  for (const f of tempFiles.splice(0)) {
    if (fs.existsSync(f)) fs.unlinkSync(f);
  }
});

const REAL_TEMPLATE_PATH = process.env.SAAA_TEMPLATE_XLSX ?? '';

describe('excelExporter pipeline', () => {
  it('highlights ERROR and WARNING cells, appends status/description columns, and prepends 檢核總覽 sheet', async () => {
    const srcPath = path.join(os.tmpdir(), `pipe-src-${Date.now()}.xlsx`);
    const outPath = path.join(os.tmpdir(), `pipe-out-${Date.now()}.xlsx`);
    tempFiles.push(srcPath, outPath);

    const wb = new ExcelJS.Workbook();
    const rWs = wb.addWorksheet('學生名冊');
    rWs.addRow([
      '縣市', '學校所屬區域(鄉鎮區)', '學校代碼', '學校名稱', '分校註記', '測驗科目代碼',
      '年級', '班級代碼', '班級名稱', '座號', '學生姓名', '性別代碼', '身分證\n字號', '導師姓名',
      '資賦優異', '特殊生（成績不列入平均）', '原住民子女', '新住民子女', '藝才班學生', '體育班學生',
      '非學校型態實驗教育者(在家教育)',
    ]);
    rWs.addRow([
      '臺北市', '不存在區', '014701', '太陽國小', '0', 'C', '3', '301', '三年甲班', '01', '王小明', '1', '', ' 林老師 ',
      '', '', '', '', '', '', '',
    ]);

    const eWs = wb.addWorksheet('校管理者Email列表');
    eWs.addRow(['學校代碼', '學校名稱(含所屬鄉鎮區)', '校管理者職稱', '校管理者姓名', '校管理Email']);
    eWs.addRow(['014701', '太陽國小', '主任', '張主任', 'invalid-email']);

    await wb.xlsx.writeFile(srcPath);

    const result = await validateWorkbook(srcPath, DEFAULT_CONFIG);
    expect(result.errorCount).toBeGreaterThanOrEqual(2);
    expect(result.warningCount).toBeGreaterThanOrEqual(1);

    await exportHighlightedWorkbook(srcPath, outPath, result);
    expect(fs.existsSync(outPath)).toBe(true);

    const outWb = new ExcelJS.Workbook();
    await outWb.xlsx.readFile(outPath);

    expect(outWb.worksheets[0].name).toBe('檢核總覽');

    const outRoster = outWb.getWorksheet('學生名冊')!;
    const b2Fill = outRoster.getCell('B2').fill as ExcelJS.FillPattern;
    expect(b2Fill.fgColor?.argb).toBe('FFFFE4E6');

    const n2Fill = outRoster.getCell('N2').fill as ExcelJS.FillPattern;
    expect(n2Fill.fgColor?.argb).toBe('FFFEF3C7');

    expect(outRoster.getCell('V1').value).toBe('檢核狀態');
    expect(outRoster.getCell('W1').value).toBe('檢核說明');
    expect(outRoster.getCell('V2').value).toBe('錯誤');
    expect(String(outRoster.getCell('W2').value)).toContain('不存在區');
  });

  it('applies leading-zero fixes as text format and passes subsequent re-validation', async () => {
    const srcPath = path.join(os.tmpdir(), `fix-src-${Date.now()}.xlsx`);
    const fixedPath = path.join(os.tmpdir(), `fix-out-${Date.now()}.xlsx`);
    tempFiles.push(srcPath, fixedPath);

    const wb = new ExcelJS.Workbook();
    const rWs = wb.addWorksheet('學生名冊');
    rWs.addRow([
      '縣市', '學校所屬區域(鄉鎮區)', '學校代碼', '學校名稱', '分校註記', '測驗科目代碼',
      '年級', '班級代碼', '班級名稱', '座號', '學生姓名', '性別代碼', '身分證\n字號', '導師姓名',
      '資賦優異', '特殊生（成績不列入平均）', '原住民子女', '新住民子女', '藝才班學生', '體育班學生',
      '非學校型態實驗教育者(在家教育)',
    ]);
    // Numeric 94711, numeric 2, and lowercase 'c' + full-width 'Ｍ'
    rWs.addRow([
      '彰化縣', '彰化市', 94711, '月亮國小', '0', 'c', '3', '301', '三年甲班', 2, '王小明', '1', '', '',
      '', '', '', '', '', '', '',
    ]);
    await wb.xlsx.writeFile(srcPath);

    const before = await validateRosterFile(srcPath, DEFAULT_CONFIG);
    expect(before.leadingZeroFixes.length).toBe(3);

    const applied = await applyLeadingZeroFixes(srcPath, fixedPath, before.leadingZeroFixes);
    expect(applied).toBe(3);

    const fixedWb = new ExcelJS.Workbook();
    await fixedWb.xlsx.readFile(fixedPath);
    const fixedWs = fixedWb.getWorksheet('學生名冊')!;
    expect(fixedWs.getCell('C2').value).toBe('094711');
    expect(fixedWs.getCell('C2').numFmt).toBe('@');
    expect(fixedWs.getCell('F2').value).toBe('C');
    expect(fixedWs.getCell('J2').value).toBe('02');
    expect(fixedWs.getCell('J2').numFmt).toBe('@');

    const after = await validateRosterFile(fixedPath, DEFAULT_CONFIG);
    expect(after.errorCount).toBe(0);
    expect(after.leadingZeroFixes.length).toBe(0);
  });

  it('applies clear_special_keep_gifted fix (keeps O=1, clears P) and strips invisible characters', async () => {
    const srcPath = path.join(os.tmpdir(), `gifted-src-${Date.now()}.xlsx`);
    const fixedPath = path.join(os.tmpdir(), `gifted-out-${Date.now()}.xlsx`);
    tempFiles.push(srcPath, fixedPath);

    const wb = new ExcelJS.Workbook();
    const rWs = wb.addWorksheet('學生名冊');
    rWs.addRow([
      '縣市', '學校所屬區域(鄉鎮區)', '學校代碼', '學校名稱', '分校註記', '測驗科目代碼',
      '年級', '班級代碼', '班級名稱', '座號', '學生姓名', '性別代碼', '身分證\n字號', '導師姓名',
      '資賦優異', '特殊生（成績不列入平均）', '原住民子女', '新住民子女', '藝才班學生', '體育班學生',
      '非學校型態實驗教育者(在家教育)',
    ]);
    rWs.addRow([
      '彰化縣', '彰化市', '094711', '月亮國小', '0', 'Q', '3', '301', '三年甲班', '01', '王\u200B小明', '1', '', '',
      '1', '1', '', '', '', '', '',
    ]);
    await wb.xlsx.writeFile(srcPath);

    const before = await validateRosterFile(srcPath, DEFAULT_CONFIG);
    expect(before.issues.some((i) => i.ruleCode === 'CROSS_GIFTED_SPECIAL_CONFLICT')).toBe(true);
    expect(before.issues.some((i) => i.ruleCode === 'FMT_INVISIBLE_CHAR')).toBe(true);

    const applied = await applyLeadingZeroFixes(srcPath, fixedPath, before.leadingZeroFixes);
    expect(applied).toBe(2);

    const fixedWb = new ExcelJS.Workbook();
    await fixedWb.xlsx.readFile(fixedPath);
    const fixedWs = fixedWb.getWorksheet('學生名冊')!;
    expect(fixedWs.getCell('K2').value).toBe('王小明');
    expect(fixedWs.getCell('O2').value).toBe('1');
    expect(fixedWs.getCell('P2').value).toBeNull();

    const after = await validateRosterFile(fixedPath, DEFAULT_CONFIG);
    expect(after.errorCount).toBe(0);
    expect(after.warningCount).toBe(0);
  });

  it('handles the real 116 official template without crashing on 1,000 blank formatted rows or Google Sheets DataValidations', async () => {
    if (!REAL_TEMPLATE_PATH || !fs.existsSync(REAL_TEMPLATE_PATH)) {
      return;
    }
    const outPath = path.join(os.tmpdir(), `real-template-out-${Date.now()}.xlsx`);
    tempFiles.push(outPath);

    const result = await validateWorkbook(REAL_TEMPLATE_PATH, DEFAULT_CONFIG);
    expect(result.rosterRowCount).toBe(0);
    expect(result.emailRowCount).toBe(0);
    expect(result.errorCount).toBe(0);
    expect(result.warningCount).toBe(2);

    await exportHighlightedWorkbook(REAL_TEMPLATE_PATH, outPath, result);
    expect(fs.existsSync(outPath)).toBe(true);

    const reRead = new ExcelJS.Workbook();
    await reRead.xlsx.readFile(outPath);
    expect(reRead.worksheets[0].name).toBe('檢核總覽');
  });

  it('batch exports 20 highlighted workbooks quickly with progress callbacks', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'batch-export-'));
    const outDir = path.join(dir, 'out');
    fs.mkdirSync(outDir);

    try {
      const items: { sourcePath: string; result: Awaited<ReturnType<typeof validateRosterFile>> }[] = [];
      for (let i = 0; i < 20; i++) {
        const fp = path.join(dir, `school_${i + 1}.xlsx`);
        const wb = new ExcelJS.Workbook();
        const ws = wb.addWorksheet('學生名冊');
        ws.addRow([
          '縣市', '學校所屬區域(鄉鎮區)', '學校代碼', '學校名稱', '分校註記', '測驗科目代碼',
          '年級', '班級代碼', '班級名稱', '座號', '學生姓名', '性別代碼', '身分證\n字號', '導師姓名',
          '資賦優異', '特殊生（成績不列入平均）', '原住民子女', '新住民子女', '藝才班學生', '體育班學生',
          '非學校型態實驗教育者(在家教育)',
        ]);
        ws.addRow([
          '臺北市', '假區', '014701', '太陽國小', '0', 'c', '3', '301', '三年甲班', '01', '王小明', '1', '', '',
          '', '', '', '', '', '', '',
        ]);
        await wb.xlsx.writeFile(fp);
        const res = await validateRosterFile(fp, DEFAULT_CONFIG);
        items.push({ sourcePath: fp, result: res });
      }

      const progressHits: number[] = [];
      const count = await exportBatchHighlightedWorkbooks(items, outDir, (p) => {
        progressHits.push(p.current);
      });
      expect(count).toBe(20);
      expect(progressHits.length).toBe(20);
      expect(progressHits[19]).toBe(20);
      expect(fs.existsSync(path.join(outDir, 'school_1_檢核標色退件版.xlsx'))).toBe(true);
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  });

  it('handles EBUSY file lock with auto-rename when enabled and friendly Chinese message when disabled', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'ebusy-test-'));
    const lockedPath = path.join(dir, 'locked.xlsx');
    const sheets = [
      {
        name: 'Sheet1',
        colWidths: [14],
        rows: [{ rowNumber: 1, cells: [{ col: 1, value: '測試', style: STYLE_ID.TEXT }] }],
      },
    ];

    const origWriteFile = fsPromises.writeFile.bind(fsPromises);
    const spy = vi.spyOn(fsPromises, 'writeFile').mockImplementation(async (target, data, ...rest) => {
      if (String(target) === lockedPath) {
        const err = new Error('EBUSY: resource busy or locked') as NodeJS.ErrnoException;
        err.code = 'EBUSY';
        throw err;
      }
      return origWriteFile(target, data, ...rest);
    });

    try {
      await expect(writeFastXlsxSafe(lockedPath, sheets, false)).rejects.toThrow(
        '檔案正被 Excel 或其他程式開啟中'
      );

      const actualPath = await writeFastXlsxSafe(lockedPath, sheets, true);
      expect(actualPath).toBe(path.join(dir, 'locked_2.xlsx'));
      expect(fs.existsSync(actualPath)).toBe(true);
    } finally {
      spy.mockRestore();
      fs.rmSync(dir, { recursive: true, force: true });
    }
  });
});
