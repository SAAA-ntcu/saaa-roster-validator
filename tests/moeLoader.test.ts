import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { afterEach, describe, expect, it } from 'vitest';
import { inferSchoolLevel, loadMoeSchools, normalizeSchoolName } from '../src/core/moeLoader';

const tempFiles: string[] = [];

afterEach(() => {
  for (const f of tempFiles.splice(0)) {
    if (fs.existsSync(f)) fs.unlinkSync(f);
  }
});

describe('moeLoader', () => {
  it('loads UTF-8 BOM CSV with MOE county prefixes and infers school level', async () => {
    const csvPath = path.join(os.tmpdir(), `moe-test-${Date.now()}.csv`);
    tempFiles.push(csvPath);
    const content =
      '\uFEFF學校代碼,學校名稱,縣市名稱,鄉鎮市區\n' +
      '014701,"[01]新北市",新北市,板橋區\n' +
      '094711,月亮國民小學,[09]彰化縣,彰化市\n' +
      '094501,銀河國民中學,09彰化縣,員林市\n' +
      '014801,星辰實驗教育學校,新北市,新店區\n';
    // Fix row 2 school name:
    const csvFixed =
      '\uFEFF學校代碼,學校名稱,縣市名稱,鄉鎮市區\n' +
      '094711,彰化縣立月亮國民小學,[09]彰化縣,彰化市\n' +
      '094501,彰化縣立銀河國民中學,09彰化縣,員林市\n' +
      '014801,新北市立星辰國中小,[01]新北市,新店區\n';
    fs.writeFileSync(csvPath, csvFixed, 'utf-8');

    const map = await loadMoeSchools(csvPath);
    expect(map.size).toBe(3);

    const elem = map.get('094711')!;
    expect(elem.county).toBe('彰化縣');
    expect(elem.district).toBe('彰化市');
    expect(elem.level).toBe('elementary');

    const junior = map.get('094501')!;
    expect(junior.county).toBe('彰化縣');
    expect(junior.level).toBe('junior');

    const mixed = map.get('014801')!;
    expect(mixed.county).toBe('新北市');
    expect(mixed.level).toBe('mixed');
  });

  it('loads XLSX MOE file and pads 5-digit numeric school codes', async () => {
    const xlsxPath = path.join(os.tmpdir(), `moe-test-${Date.now()}.xlsx`);
    tempFiles.push(xlsxPath);

    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('學校名錄');
    ws.addRow(['教育部學校名錄']);
    ws.addRow(['代碼', '學校名稱', '縣市', '鄉鎮區']);
    ws.addRow([14701, '臺北市立太陽國小', '台北市', '大安區']);
    await wb.xlsx.writeFile(xlsxPath);

    const map = await loadMoeSchools(xlsxPath);
    expect(map.size).toBe(1);
    const rec = map.get('014701')!;
    expect(rec.county).toBe('臺北市');
    expect(rec.level).toBe('elementary');
  });

  it('normalizes school names consistently', () => {
    expect(normalizeSchoolName('彰化縣立月亮國民小學', '彰化縣', '彰化市')).toBe('月亮國小');
    expect(normalizeSchoolName('台北市大安區太陽國小', '臺北市', '大安區')).toBe('太陽國小');
    expect(inferSchoolLevel('某某高級中學附設國中部')).toBe('junior');
  });
});
