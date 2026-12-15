import fs from 'node:fs/promises';
import path from 'node:path';
import JSZip from 'jszip';
import { columnIndexToLetter } from './excelReader';

export function isFileLockError(err: unknown): boolean {
  if (!err || typeof err !== 'object') return false;
  const code = (err as { code?: unknown }).code;
  return code === 'EBUSY' || code === 'EPERM';
}

export function formatFileLockMessage(targetPath: string): string {
  return `無法寫入「${path.basename(targetPath)}」：檔案正被 Excel 或其他程式開啟中（或正在雲端同步）。請先關閉該檔案，或改選其他資料夾／檔名後重試。`;
}

async function writeBufferWithRetry(outputPath: string, buffer: Buffer): Promise<void> {
  try {
    await fs.writeFile(outputPath, buffer);
  } catch (err) {
    if (!isFileLockError(err)) throw err;
    await new Promise((resolve) => setTimeout(resolve, 250));
    await fs.writeFile(outputPath, buffer);
  }
}

export const STYLE_ID = {
  DEFAULT: 0,
  TEXT: 1,
  HEADER: 2,
  ERROR: 3,
  WARNING: 4,
  ERROR_WRAP: 5,
  WARNING_WRAP: 6,
  TITLE: 7,
  META_LABEL: 8,
  WRAP_TEXT: 9,
} as const;

export type StyleId = (typeof STYLE_ID)[keyof typeof STYLE_ID];

export interface FastCellSpec {
  col: number;
  value: string | number;
  style?: StyleId;
  isNumber?: boolean;
}

export interface FastRowSpec {
  rowNumber: number;
  height?: number;
  cells: FastCellSpec[];
}

export interface FastSheetSpec {
  name: string;
  colWidths: number[];
  rows: FastRowSpec[];
  merges?: string[];
  autoFilter?: string;
}

export function escapeXml(raw: string): string {
  // Strip illegal XML 1.0 control chars except \t \n \r
  const safe = raw.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '');
  return safe
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function sanitizeSheetName(name: string): string {
  return name.replace(/[\\/?*[\]:]/g, '_').slice(0, 31) || 'Sheet1';
}

const STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="6">
    <font><sz val="11"/><name val="Microsoft JhengHei"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Microsoft JhengHei"/></font>
    <font><b/><sz val="11"/><color rgb="FF991B1B"/><name val="Microsoft JhengHei"/></font>
    <font><sz val="11"/><color rgb="FF92400E"/><name val="Microsoft JhengHei"/></font>
    <font><b/><sz val="14"/><color rgb="FFFFFFFF"/><name val="Microsoft JhengHei"/></font>
    <font><b/><sz val="11"/><color rgb="FF334155"/><name val="Microsoft JhengHei"/></font>
  </fonts>
  <fills count="6">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1E293B"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFE4E6"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="3">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFDC2626"/></left>
      <right style="thin"><color rgb="FFDC2626"/></right>
      <top style="thin"><color rgb="FFDC2626"/></top>
      <bottom style="thin"><color rgb="FFDC2626"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left style="thin"><color rgb="FFD97706"/></left>
      <right style="thin"><color rgb="FFD97706"/></right>
      <top style="thin"><color rgb="FFD97706"/></top>
      <bottom style="thin"><color rgb="FFD97706"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="10">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="49" fontId="1" fillId="2" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="49" fontId="2" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="49" fontId="3" fillId="4" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="49" fontId="2" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
    <xf numFmtId="49" fontId="3" fillId="4" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
    <xf numFmtId="49" fontId="4" fillId="2" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="49" fontId="5" fillId="5" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1"/>
    <xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
  </cellXfs>
</styleSheet>`;

function buildWorksheetXml(sheet: FastSheetSpec): string {
  const parts: string[] = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
  ];

  if (sheet.colWidths.length > 0) {
    parts.push('<cols>');
    for (let i = 0; i < sheet.colWidths.length; i++) {
      const colNum = i + 1;
      const w = sheet.colWidths[i] || 14;
      parts.push(`<col min="${colNum}" max="${colNum}" width="${w}" customWidth="1"/>`);
    }
    parts.push('</cols>');
  }

  parts.push('<sheetData>');
  for (const row of sheet.rows) {
    const htAttr = row.height !== undefined ? ` ht="${row.height}" customHeight="1"` : '';
    parts.push(`<row r="${row.rowNumber}"${htAttr}>`);

    const sortedCells = [...row.cells].sort((a, b) => a.col - b.col);
    for (const cell of sortedCells) {
      const ref = `${columnIndexToLetter(cell.col)}${row.rowNumber}`;
      const style = cell.style ?? STYLE_ID.TEXT;
      if (cell.isNumber && typeof cell.value === 'number' && Number.isFinite(cell.value)) {
        parts.push(`<c r="${ref}" s="${style}"><v>${cell.value}</v></c>`);
      } else {
        const strVal = String(cell.value);
        if (strVal === '' && style === STYLE_ID.TEXT) continue;
        parts.push(
          `<c r="${ref}" t="inlineStr" s="${style}"><is><t xml:space="preserve">${escapeXml(strVal)}</t></is></c>`
        );
      }
    }

    parts.push('</row>');
  }
  parts.push('</sheetData>');

  if (sheet.autoFilter) {
    parts.push(`<autoFilter ref="${escapeXml(sheet.autoFilter)}"/>`);
  }

  if (sheet.merges && sheet.merges.length > 0) {
    parts.push(`<mergeCells count="${sheet.merges.length}">`);
    for (const m of sheet.merges) {
      parts.push(`<mergeCell ref="${escapeXml(m)}"/>`);
    }
    parts.push('</mergeCells>');
  }

  parts.push('</worksheet>');
  return parts.join('');
}

export async function writeFastXlsx(outputPath: string, sheets: FastSheetSpec[]): Promise<void> {
  const zip = new JSZip();

  const sheetOverrides: string[] = [];
  const wbSheets: string[] = [];
  const wbRels: string[] = [];

  sheets.forEach((sheet, idx) => {
    const sheetNum = idx + 1;
    const sheetFile = `worksheets/sheet${sheetNum}.xml`;
    zip.file(`xl/${sheetFile}`, buildWorksheetXml(sheet));

    sheetOverrides.push(
      `<Override PartName="/xl/${sheetFile}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    );
    wbSheets.push(
      `<sheet name="${escapeXml(sanitizeSheetName(sheet.name))}" sheetId="${sheetNum}" r:id="rId${sheetNum}"/>`
    );
    wbRels.push(
      `<Relationship Id="rId${sheetNum}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="${sheetFile}"/>`
    );
  });

  const styleRelId = sheets.length + 1;
  wbRels.push(
    `<Relationship Id="rId${styleRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`
  );

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  ${sheetOverrides.join('\n  ')}
</Types>`
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
  );

  zip.file(
    'xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    ${wbSheets.join('\n    ')}
  </sheets>
</workbook>`
  );

  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${wbRels.join('\n  ')}
</Relationships>`
  );

  zip.file('xl/styles.xml', STYLES_XML);

  const buffer = await zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 1 },
  });

  await writeBufferWithRetry(outputPath, buffer);
}

export async function writeFastXlsxSafe(
  outputPath: string,
  sheets: FastSheetSpec[],
  autoRenameOnLock = false
): Promise<string> {
  const zip = new JSZip();

  const sheetOverrides: string[] = [];
  const wbSheets: string[] = [];
  const wbRels: string[] = [];

  sheets.forEach((sheet, idx) => {
    const sheetNum = idx + 1;
    const sheetFile = `worksheets/sheet${sheetNum}.xml`;
    zip.file(`xl/${sheetFile}`, buildWorksheetXml(sheet));

    sheetOverrides.push(
      `<Override PartName="/xl/${sheetFile}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    );
    wbSheets.push(
      `<sheet name="${escapeXml(sanitizeSheetName(sheet.name))}" sheetId="${sheetNum}" r:id="rId${sheetNum}"/>`
    );
    wbRels.push(
      `<Relationship Id="rId${sheetNum}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="${sheetFile}"/>`
    );
  });

  const styleRelId = sheets.length + 1;
  wbRels.push(
    `<Relationship Id="rId${styleRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`
  );

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  ${sheetOverrides.join('\n  ')}
</Types>`
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
  );

  zip.file(
    'xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    ${wbSheets.join('\n    ')}
  </sheets>
</workbook>`
  );

  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${wbRels.join('\n  ')}
</Relationships>`
  );

  zip.file('xl/styles.xml', STYLES_XML);

  const buffer = await zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 1 },
  });

  try {
    await writeBufferWithRetry(outputPath, buffer);
    return outputPath;
  } catch (err) {
    if (!isFileLockError(err)) throw err;

    if (autoRenameOnLock) {
      const parsed = path.parse(outputPath);
      for (let suffix = 2; suffix <= 20; suffix++) {
        const altPath = path.join(parsed.dir, `${parsed.name}_${suffix}${parsed.ext}`);
        try {
          await writeBufferWithRetry(altPath, buffer);
          return altPath;
        } catch (altErr) {
          if (!isFileLockError(altErr)) throw altErr;
        }
      }
    }

    throw new Error(formatFileLockMessage(outputPath));
  }
}
