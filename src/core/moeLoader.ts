import fs from 'node:fs';
import path from 'node:path';
import ExcelJS from 'exceljs';
import type { MoeSchoolRecord } from '../shared/types';
import { normalizeTai } from '../shared/taiwanGeo';

export function cleanCountyName(raw: string): string {
  const stripped = raw.replace(/^\s*(?:\[\d+\]|\d{1,2})\s*/, '').trim();
  return normalizeTai(stripped);
}

export function inferSchoolLevel(name: string): MoeSchoolRecord['level'] {
  const n = name.trim();
  if (/(國中小|中小學|中小|完全中學|實驗教育|實驗學校|實中)/.test(n)) {
    return 'mixed';
  }
  const hasElem = /(國小|國民小學|小學)/.test(n);
  const hasJunior = /(國中|國民中學)/.test(n);
  if (hasElem && hasJunior) return 'mixed';
  if (hasElem) return 'elementary';
  if (hasJunior) return 'junior';
  return 'other';
}

export function normalizeSchoolName(name: string, county?: string, district?: string): string {
  let s = normalizeTai(name)
    .replace(/\s+/g, '')
    .replace(/[()（）]/g, '')
    .replace(/國民小學/g, '國小')
    .replace(/國民中學/g, '國中');

  if (county) {
    const c = normalizeTai(county).replace(/\s+/g, '');
    if (c && s.startsWith(c)) {
      s = s.slice(c.length);
      if (s.startsWith('立') && s.length > 2) {
        s = s.slice(1);
      }
    }
  }

  s = s.replace(/^(國立|縣立|市立|區立|私立)/, '');

  if (district) {
    const d = normalizeTai(district).replace(/\s+/g, '');
    if (d && s.startsWith(d) && s.length > d.length + 1) {
      s = s.slice(d.length);
      if (s.startsWith('立') && s.length > 2) {
        s = s.slice(1);
      }
    }
  }

  return s;
}

export function stripBranchSuffix(normalizedName: string): string {
  return normalizedName.replace(/[\u4e00-\u9fa5A-Za-z0-9]{1,8}(分校|分班)$/, '').replace(/本校$/, '');
}

function parseCsvRows(content: string): string[][] {
  const text = content.replace(/^\uFEFF/, '');
  const rows: string[][] = [];
  let currentRow: string[] = [];
  let currentField = '';
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          currentField += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        currentField += ch;
      }
    } else {
      if (ch === '"') {
        inQuotes = true;
      } else if (ch === ',') {
        currentRow.push(currentField.trim());
        currentField = '';
      } else if (ch === '\r') {
        if (text[i + 1] === '\n') i++;
        currentRow.push(currentField.trim());
        if (currentRow.some((c) => c !== '')) rows.push(currentRow);
        currentRow = [];
        currentField = '';
      } else if (ch === '\n') {
        currentRow.push(currentField.trim());
        if (currentRow.some((c) => c !== '')) rows.push(currentRow);
        currentRow = [];
        currentField = '';
      } else {
        currentField += ch;
      }
    }
  }

  currentRow.push(currentField.trim());
  if (currentRow.some((c) => c !== '')) {
    rows.push(currentRow);
  }

  return rows;
}

function cellToString(val: ExcelJS.CellValue): string {
  if (val === null || val === undefined) return '';
  if (typeof val === 'string' || typeof val === 'number' || typeof val === 'boolean') {
    return String(val).trim();
  }
  if (val instanceof Date) {
    return val.toISOString();
  }
  if (typeof val === 'object') {
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((r) => r.text).join('').trim();
    }
    if ('result' in val) {
      return cellToString(val.result as ExcelJS.CellValue);
    }
    if ('text' in val && typeof val.text === 'string') {
      return val.text.trim();
    }
  }
  return String(val).trim();
}

function extractRecordsFromRows(rows: string[][]): Map<string, MoeSchoolRecord> {
  let headerIdx = -1;
  let codeCol = -1;
  let nameCol = -1;
  let countyCol = -1;
  let districtCol = -1;

  for (let r = 0; r < Math.min(rows.length, 6); r++) {
    const row = rows[r].map((h) => h.replace(/\s+/g, ''));
    const cIdx = row.findIndex((h) => h.includes('學校代碼') || h === '代碼' || h.includes('代碼'));
    const nIdx = row.findIndex((h) => h.includes('學校名稱') || h === '校名' || h.includes('校名'));
    if (cIdx !== -1 && nIdx !== -1) {
      headerIdx = r;
      codeCol = cIdx;
      nameCol = nIdx;
      countyCol = row.findIndex((h) => h.includes('縣市'));
      districtCol = row.findIndex(
        (h) => h.includes('鄉鎮') || h.includes('市區') || h.includes('區域') || h.includes('行政區')
      );
      break;
    }
  }

  if (headerIdx === -1) {
    throw new Error('找不到包含「代碼」與「學校名稱」的標題列，請確認檔案是否為教育部學校名錄');
  }

  const map = new Map<string, MoeSchoolRecord>();
  for (let r = headerIdx + 1; r < rows.length; r++) {
    const row = rows[r];
    let code = (row[codeCol] ?? '').trim();
    if (!code) continue;
    if (/^\d{1,5}$/.test(code)) {
      code = code.padStart(6, '0');
    }
    if (!/^\d{6}$/.test(code)) continue;

    const name = (row[nameCol] ?? '').trim();
    if (!name) continue;

    const county = countyCol !== -1 ? cleanCountyName(row[countyCol] ?? '') : '';
    const district = districtCol !== -1 ? normalizeTai((row[districtCol] ?? '').trim()) : '';
    const level = inferSchoolLevel(name);

    map.set(code, { code, name, county, district, level });
  }

  return map;
}

export async function loadMoeSchools(filePath: string): Promise<Map<string, MoeSchoolRecord>> {
  if (!fs.existsSync(filePath)) {
    throw new Error(`找不到教育部學校代碼檔案：${filePath}`);
  }

  const ext = path.extname(filePath).toLowerCase();
  if (ext === '.csv') {
    const content = fs.readFileSync(filePath, 'utf-8');
    const rows = parseCsvRows(content);
    return extractRecordsFromRows(rows);
  }

  if (ext === '.xlsx') {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(filePath);
    for (const ws of wb.worksheets) {
      const rows: string[][] = [];
      ws.eachRow({ includeEmpty: false }, (row) => {
        const vals: string[] = [];
        const maxCol = Math.max(row.cellCount, 15);
        for (let c = 1; c <= maxCol; c++) {
          vals.push(cellToString(row.getCell(c).value));
        }
        if (vals.some((v) => v !== '')) {
          rows.push(vals);
        }
      });
      if (rows.length > 0) {
        try {
          const map = extractRecordsFromRows(rows);
          if (map.size > 0) return map;
        } catch {
          // Try next sheet
        }
      }
    }
    throw new Error('無法在 Excel 檔案中解析出教育部學校代碼資料');
  }

  throw new Error(`不支援的學校代碼檔案格式：${ext}（僅支援 .xlsx 或 .csv）`);
}
