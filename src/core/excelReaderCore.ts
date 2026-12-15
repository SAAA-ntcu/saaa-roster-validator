import JSZip from 'jszip';
import { SaxesParser } from 'saxes';
import { getExtName } from '../shared/pathUtils';
import type { ValidationConfig } from '../shared/types';

export interface CellMeta {
  col: number;
  cellRef: string;
  text: string;
  trimmed: string;
  isNumberType: boolean;
  numFmt: string;
  hasEdgeWhitespace: boolean;
}

export interface ParsedRow {
  rowNumber: number;
  hidden: boolean;
  cells: Map<number, CellMeta>;
}

export interface ParsedSheet {
  exists: boolean;
  name: string;
  matchedByFallback: boolean;
  headers: Map<number, string>;
  lastCol: number;
  rows: ParsedRow[];
}

export interface ParsedWorkbook {
  rosterSheet: ParsedSheet;
  emailSheet: ParsedSheet;
}

interface SheetEntry {
  name: string;
  targetPath: string;
}

export function assertXlsxSupported(filePath: string): void {
  const ext = getExtName(filePath).toLowerCase();
  if (ext === '.xls') {
    throw new Error(
      '不支援舊版 Excel 格式（.xls）。請先以 Excel 開啟後，點選「另存新檔 → Excel 活頁簿 (*.xlsx)」再拖入檢核。'
    );
  }
  if (ext !== '.xlsx') {
    throw new Error(`不支援的檔案格式「${ext || '未知'}」，請使用 .xlsx 檔案。`);
  }
}

export function columnIndexToLetter(col: number): string {
  let n = col;
  let result = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

function colLettersToIndex(letters: string): number {
  let col = 0;
  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  return col;
}

function parseCellRef(ref: string): { col: number; row: number } | null {
  const match = /^([A-Z]+)(\d+)$/.exec(ref);
  if (!match) return null;
  return {
    col: colLettersToIndex(match[1]),
    row: Number(match[2]),
  };
}

function normalizeHeaderForMatch(s: string): string {
  return s
    .replace(/\s+/g, '')
    .replace(/（/g, '(')
    .replace(/）/g, ')')
    .trim();
}

function normalizeZipPath(target: string): string {
  const cleaned = target.replace(/\\/g, '/').replace(/^\/+/, '');
  if (cleaned.startsWith('xl/')) return cleaned;
  if (cleaned.startsWith('../')) return cleaned.replace(/^\.\.\//, '');
  return `xl/${cleaned}`;
}

function getZipFile(zip: JSZip, targetPath: string): JSZip.JSZipObject | null {
  const exact = zip.file(targetPath);
  if (exact) return exact;
  const lower = targetPath.toLowerCase();
  for (const [name, file] of Object.entries(zip.files)) {
    if (!file.dir && name.toLowerCase() === lower) {
      return file;
    }
  }
  return null;
}

function parseWorkbookRels(xml: string): Map<string, string> {
  const map = new Map<string, string>();
  const parser = new SaxesParser();
  parser.on('opentag', (tag) => {
    if (tag.name === 'Relationship') {
      const id = String(tag.attributes.Id ?? '');
      const target = String(tag.attributes.Target ?? '');
      if (id && target) {
        map.set(id, normalizeZipPath(target));
      }
    }
  });
  parser.write(xml).close();
  return map;
}

function parseWorkbookSheets(xml: string, rels: Map<string, string>): SheetEntry[] {
  const sheets: SheetEntry[] = [];
  const parser = new SaxesParser();
  parser.on('opentag', (tag) => {
    if (tag.name === 'sheet') {
      const name = String(tag.attributes.name ?? '');
      const rid = String(tag.attributes['r:id'] ?? tag.attributes.id ?? '');
      const targetPath = rels.get(rid);
      if (name && targetPath) {
        sheets.push({ name, targetPath });
      }
    }
  });
  parser.write(xml).close();
  return sheets;
}

function parseSharedStrings(xml: string): string[] {
  const list: string[] = [];
  const parser = new SaxesParser();
  let inSi = false;
  let inT = false;
  let inRPh = false;
  let buf = '';

  parser.on('opentag', (tag) => {
    if (tag.name === 'si') {
      inSi = true;
      buf = '';
    } else if (tag.name === 'rPh') {
      inRPh = true;
    } else if (tag.name === 't' && inSi && !inRPh) {
      inT = true;
    }
  });

  parser.on('text', (txt) => {
    if (inT && inSi && !inRPh) {
      buf += txt;
    }
  });

  parser.on('closetag', (tag) => {
    if (tag.name === 't') {
      inT = false;
    } else if (tag.name === 'rPh') {
      inRPh = false;
    } else if (tag.name === 'si') {
      inSi = false;
      list.push(buf);
    }
  });

  parser.write(xml).close();
  return list;
}

function parseStyles(xml: string): string[] {
  const numFmts = new Map<string, string>();
  const xfFormats: string[] = [];
  const parser = new SaxesParser();
  let inCellXfs = false;

  parser.on('opentag', (tag) => {
    if (tag.name === 'numFmt') {
      const id = String(tag.attributes.numFmtId ?? '');
      const code = String(tag.attributes.formatCode ?? '');
      if (id) numFmts.set(id, code);
    } else if (tag.name === 'cellXfs') {
      inCellXfs = true;
    } else if (tag.name === 'xf' && inCellXfs) {
      const numFmtId = String(tag.attributes.numFmtId ?? '0');
      const fmt = numFmts.get(numFmtId) ?? (numFmtId === '49' ? '@' : '');
      xfFormats.push(fmt);
    }
  });

  parser.on('closetag', (tag) => {
    if (tag.name === 'cellXfs') {
      inCellXfs = false;
    }
  });

  parser.write(xml).close();
  return xfFormats;
}

function decodeCellText(
  cellType: string,
  valBuf: string,
  sharedStrings: string[]
): { text: string; isNumberType: boolean } {
  let text = '';
  let isNumberType = false;

  if (cellType === 's') {
    const idx = Number(valBuf);
    text = Number.isInteger(idx) && idx >= 0 && idx < sharedStrings.length ? sharedStrings[idx] : '';
  } else if (cellType === 'inlineStr' || cellType === 'str' || cellType === 'e' || cellType === 'd') {
    text = valBuf;
  } else if (cellType === 'b') {
    text = valBuf === '1' || valBuf.toLowerCase() === 'true' ? 'TRUE' : 'FALSE';
  } else if (valBuf !== '') {
    const num = Number(valBuf);
    text = Number.isFinite(num) ? String(num) : valBuf;
    isNumberType = true;
  }

  return { text, isNumberType };
}

function parseWorksheetXml(params: {
  xml: string;
  sharedStrings: string[];
  xfFormats: string[];
  sheetName: string;
  matchedByFallback: boolean;
  minExpectedCols: number;
  headerOnly?: boolean;
}): ParsedSheet {
  const { xml, sharedStrings, xfFormats, sheetName, matchedByFallback, minExpectedCols, headerOnly } =
    params;

  const headers = new Map<number, string>();
  let maxHeaderCol = minExpectedCols;
  const rows: ParsedRow[] = [];

  const parser = new SaxesParser();
  let doneHeader = false;
  let inRow = false;
  let rowSeq = 0;
  let currentRowNum = 0;
  let currentRowHidden = false;
  let currentRowCells = new Map<number, CellMeta>();
  let currentRowHasValue = false;

  let inCell = false;
  let cellCol = 0;
  let cellColCursor = 0;
  let cellRefStr = '';
  let cellType = '';
  let cellStyleIdx = -1;
  let inV = false;
  let inIs = false;
  let inT = false;
  let valBuf = '';
  let hasRawVal = false;

  parser.on('opentag', (tag) => {
    if (doneHeader) return;

    if (tag.name === 'row') {
      rowSeq++;
      const rAttr = tag.attributes.r ? Number(tag.attributes.r) : rowSeq;
      if (headerOnly && rAttr > 1) {
        doneHeader = true;
        return;
      }
      inRow = true;
      currentRowNum = rAttr;
      currentRowHidden = tag.attributes.hidden === '1' || tag.attributes.hidden === 'true';
      currentRowCells = new Map<number, CellMeta>();
      currentRowHasValue = false;
      cellColCursor = 0;
    } else if (tag.name === 'c' && inRow) {
      inCell = true;
      cellColCursor++;
      const rAttr = tag.attributes.r ? String(tag.attributes.r) : '';
      const parsedRef = rAttr ? parseCellRef(rAttr) : null;
      cellCol = parsedRef ? parsedRef.col : cellColCursor;
      cellColCursor = cellCol;
      cellRefStr = rAttr || `${columnIndexToLetter(cellCol)}${currentRowNum}`;
      cellType = String(tag.attributes.t ?? '');
      cellStyleIdx = tag.attributes.s !== undefined ? Number(tag.attributes.s) : -1;
      inV = false;
      inIs = false;
      inT = false;
      valBuf = '';
      hasRawVal = false;
    } else if (tag.name === 'v' && inCell) {
      inV = true;
      hasRawVal = true;
    } else if (tag.name === 'is' && inCell) {
      inIs = true;
    } else if (tag.name === 't' && inCell && inIs) {
      inT = true;
      hasRawVal = true;
    }
  });

  parser.on('text', (txt) => {
    if (doneHeader || !inCell) return;
    if (inV || (inIs && inT)) {
      valBuf += txt;
    }
  });

  parser.on('closetag', (tag) => {
    if (doneHeader) return;

    if (tag.name === 'v') {
      inV = false;
    } else if (tag.name === 't') {
      inT = false;
    } else if (tag.name === 'is') {
      inIs = false;
    } else if (tag.name === 'c' && inCell) {
      inCell = false;
      if (!hasRawVal) return;

      const { text, isNumberType } = decodeCellText(cellType, valBuf, sharedStrings);
      const trimmed = text.trim();
      if (currentRowNum === 1) {
        if (trimmed) {
          headers.set(cellCol, trimmed);
          if (cellCol > maxHeaderCol) maxHeaderCol = cellCol;
        }
      } else if (trimmed !== '' || text !== '') {
        if (trimmed !== '') {
          currentRowHasValue = true;
        }
        const numFmt =
          cellStyleIdx >= 0 && cellStyleIdx < xfFormats.length ? xfFormats[cellStyleIdx] : '';
        currentRowCells.set(cellCol, {
          col: cellCol,
          cellRef: cellRefStr,
          text,
          trimmed,
          isNumberType,
          numFmt,
          hasEdgeWhitespace: text !== trimmed && trimmed !== '',
        });
      }
    } else if (tag.name === 'row' && inRow) {
      inRow = false;
      if (currentRowNum === 1) {
        if (headerOnly) {
          doneHeader = true;
        }
      } else if (currentRowHasValue) {
        rows.push({
          rowNumber: currentRowNum,
          hidden: currentRowHidden,
          cells: currentRowCells,
        });
      }
    }
  });

  parser.write(xml).close();

  return {
    exists: true,
    name: sheetName,
    matchedByFallback,
    headers,
    lastCol: maxHeaderCol,
    rows,
  };
}

function parseWorksheetMatrix(xml: string, sharedStrings: string[]): string[][] {
  const rows: string[][] = [];
  const parser = new SaxesParser();
  let inRow = false;
  let currentCells = new Map<number, string>();
  let maxCol = 0;

  let inCell = false;
  let cellCol = 0;
  let cellColCursor = 0;
  let cellType = '';
  let inV = false;
  let inIs = false;
  let inT = false;
  let valBuf = '';
  let hasRawVal = false;

  parser.on('opentag', (tag) => {
    if (tag.name === 'row') {
      inRow = true;
      currentCells = new Map<number, string>();
      maxCol = 0;
      cellColCursor = 0;
    } else if (tag.name === 'c' && inRow) {
      inCell = true;
      cellColCursor++;
      const rAttr = tag.attributes.r ? String(tag.attributes.r) : '';
      const parsedRef = rAttr ? parseCellRef(rAttr) : null;
      cellCol = parsedRef ? parsedRef.col : cellColCursor;
      cellColCursor = cellCol;
      cellType = String(tag.attributes.t ?? '');
      inV = false;
      inIs = false;
      inT = false;
      valBuf = '';
      hasRawVal = false;
    } else if (tag.name === 'v' && inCell) {
      inV = true;
      hasRawVal = true;
    } else if (tag.name === 'is' && inCell) {
      inIs = true;
    } else if (tag.name === 't' && inCell && inIs) {
      inT = true;
      hasRawVal = true;
    }
  });

  parser.on('text', (txt) => {
    if (!inCell) return;
    if (inV || (inIs && inT)) {
      valBuf += txt;
    }
  });

  parser.on('closetag', (tag) => {
    if (tag.name === 'v') {
      inV = false;
    } else if (tag.name === 't') {
      inT = false;
    } else if (tag.name === 'is') {
      inIs = false;
    } else if (tag.name === 'c' && inCell) {
      inCell = false;
      if (!hasRawVal) return;
      const { text } = decodeCellText(cellType, valBuf, sharedStrings);
      const trimmed = text.trim();
      if (trimmed !== '') {
        currentCells.set(cellCol, trimmed);
        if (cellCol > maxCol) maxCol = cellCol;
      }
    } else if (tag.name === 'row' && inRow) {
      inRow = false;
      if (currentCells.size > 0) {
        const width = Math.max(maxCol, 15);
        const vals: string[] = [];
        for (let c = 1; c <= width; c++) {
          vals.push(currentCells.get(c) ?? '');
        }
        rows.push(vals);
      }
    }
  });

  parser.write(xml).close();
  return rows;
}

function looksLikeRosterHeaders(headersMap: Map<number, string>): boolean {
  const set = new Set<string>();
  for (const h of headersMap.values()) {
    set.add(normalizeHeaderForMatch(h));
  }
  const markers = ['學校代碼', '班級代碼', '座號', '學生姓名', '測驗科目代碼'];
  let hit = 0;
  for (const m of markers) {
    if (set.has(m)) hit++;
  }
  return hit >= 3;
}

function looksLikeEmailHeaders(headersMap: Map<number, string>): boolean {
  if (looksLikeRosterHeaders(headersMap)) return false;
  const set = new Set<string>();
  for (const h of headersMap.values()) {
    set.add(normalizeHeaderForMatch(h));
  }
  if (!set.has('學校代碼')) return false;
  const emailMarkers = ['校管理Email', '校管理者Email', '校管理者職稱', '校管理者姓名'];
  return emailMarkers.some((m) => set.has(m));
}

async function openZipContextFromBuffer(data: Uint8Array | ArrayBuffer, fileName: string) {
  assertXlsxSupported(fileName);
  const zip = await JSZip.loadAsync(data);

  const wbFile = getZipFile(zip, 'xl/workbook.xml');
  const relsFile = getZipFile(zip, 'xl/_rels/workbook.xml.rels');
  if (!wbFile || !relsFile) {
    throw new Error('無效的 .xlsx 檔案結構（缺少 workbook.xml）');
  }

  const [wbXml, relsXml, ssFile, stylesFile] = [
    await wbFile.async('string'),
    await relsFile.async('string'),
    getZipFile(zip, 'xl/sharedStrings.xml'),
    getZipFile(zip, 'xl/styles.xml'),
  ];

  const rels = parseWorkbookRels(relsXml);
  const sheets = parseWorkbookSheets(wbXml, rels);
  const sharedStrings = ssFile ? parseSharedStrings(await ssFile.async('string')) : [];
  const xfFormats = stylesFile ? parseStyles(await stylesFile.async('string')) : [];

  return { zip, sheets, sharedStrings, xfFormats };
}

async function extractSheetFromContext(
  ctx: Awaited<ReturnType<typeof openZipContextFromBuffer>>,
  preferredName: string,
  kind: 'roster' | 'email',
  minExpectedCols: number
): Promise<ParsedSheet> {
  const exact = ctx.sheets.find((s) => s.name === preferredName);
  if (exact) {
    const file = getZipFile(ctx.zip, exact.targetPath);
    if (file) {
      const xml = await file.async('string');
      return parseWorksheetXml({
        xml,
        sharedStrings: ctx.sharedStrings,
        xfFormats: ctx.xfFormats,
        sheetName: exact.name,
        matchedByFallback: false,
        minExpectedCols,
      });
    }
  }

  // Fallback: inspect Row 1 headers only
  for (const entry of ctx.sheets) {
    const file = getZipFile(ctx.zip, entry.targetPath);
    if (!file) continue;
    const xml = await file.async('string');
    const preview = parseWorksheetXml({
      xml,
      sharedStrings: ctx.sharedStrings,
      xfFormats: ctx.xfFormats,
      sheetName: entry.name,
      matchedByFallback: true,
      minExpectedCols,
      headerOnly: true,
    });

    const matches =
      kind === 'roster'
        ? looksLikeRosterHeaders(preview.headers)
        : looksLikeEmailHeaders(preview.headers);

    if (matches) {
      return parseWorksheetXml({
        xml,
        sharedStrings: ctx.sharedStrings,
        xfFormats: ctx.xfFormats,
        sheetName: entry.name,
        matchedByFallback: true,
        minExpectedCols,
      });
    }
  }

  return {
    exists: false,
    name: preferredName,
    matchedByFallback: false,
    headers: new Map(),
    lastCol: minExpectedCols,
    rows: [],
  };
}

export async function readRosterSheetFromBuffer(
  data: Uint8Array | ArrayBuffer,
  fileName: string,
  config: ValidationConfig
): Promise<ParsedSheet> {
  const ctx = await openZipContextFromBuffer(data, fileName);
  return extractSheetFromContext(ctx, config.rosterSheetName, 'roster', 21);
}

export async function readEmailSheetFromBuffer(
  data: Uint8Array | ArrayBuffer,
  fileName: string,
  config: ValidationConfig
): Promise<ParsedSheet> {
  const ctx = await openZipContextFromBuffer(data, fileName);
  return extractSheetFromContext(ctx, config.emailSheetName, 'email', 5);
}

export async function readWorkbookDataFromBuffer(
  data: Uint8Array | ArrayBuffer,
  fileName: string,
  config: ValidationConfig
): Promise<ParsedWorkbook> {
  const ctx = await openZipContextFromBuffer(data, fileName);
  const [rosterSheet, emailSheet] = await Promise.all([
    extractSheetFromContext(ctx, config.rosterSheetName, 'roster', 21),
    extractSheetFromContext(ctx, config.emailSheetName, 'email', 5),
  ]);
  return { rosterSheet, emailSheet };
}

export async function readAllSheetsMatrixFromBuffer(
  data: Uint8Array | ArrayBuffer
): Promise<string[][][]> {
  const ctx = await openZipContextFromBuffer(data, 'sheet.xlsx');
  const matrices: string[][][] = [];
  for (const entry of ctx.sheets) {
    const file = getZipFile(ctx.zip, entry.targetPath);
    if (!file) continue;
    const xml = await file.async('string');
    const matrix = parseWorksheetMatrix(xml, ctx.sharedStrings);
    if (matrix.length > 0) {
      matrices.push(matrix);
    }
  }
  return matrices;
}
