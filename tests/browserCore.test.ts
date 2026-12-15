import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import {
  applyFixesToParsedWorkbookBytes,
  buildHighlightedWorkbookBytes,
} from '../src/core/excelExporterCore';
import { readWorkbookDataFromBuffer } from '../src/core/excelReaderCore';
import { buildFastXlsxBytes, STYLE_ID } from '../src/core/fastXlsxCore';
import {
  exportBuffersByGrade,
  inspectBuffersByGrade,
  STANDARD_EMAIL_HEADERS,
  STANDARD_ROSTER_HEADERS,
} from '../src/core/gradeSplitterMergerCore';
import { loadMoeSchoolsFromBuffer } from '../src/core/moeCore';
import {
  validateCrossBuffers,
  validateEmailBuffer,
  validateRosterBuffer,
} from '../src/core/validatorCore';
import { DEFAULT_CONFIG } from '../src/shared/defaultConfig';

async function buildSampleWorkbookBytes(
  rosterRows: (string | number)[][],
  emailRows: (string | number)[][]
): Promise<Uint8Array> {
  return buildFastXlsxBytes([
    {
      name: '學生名冊',
      colWidths: STANDARD_ROSTER_HEADERS.map(() => 14),
      rows: [
        {
          rowNumber: 1,
          cells: STANDARD_ROSTER_HEADERS.map((h, idx) => ({
            col: idx + 1,
            value: h,
            style: STYLE_ID.HEADER,
          })),
        },
        ...rosterRows.map((r, rIdx) => ({
          rowNumber: rIdx + 2,
          cells: r.map((v, cIdx) => ({
            col: cIdx + 1,
            value: v,
            style: typeof v === 'number' ? STYLE_ID.DEFAULT : STYLE_ID.TEXT,
            isNumber: typeof v === 'number',
          })),
        })),
      ],
    },
    {
      name: '校管理者Email列表',
      colWidths: STANDARD_EMAIL_HEADERS.map(() => 18),
      rows: [
        {
          rowNumber: 1,
          cells: STANDARD_EMAIL_HEADERS.map((h, idx) => ({
            col: idx + 1,
            value: h,
            style: STYLE_ID.HEADER,
          })),
        },
        ...emailRows.map((r, rIdx) => ({
          rowNumber: rIdx + 2,
          cells: r.map((v, cIdx) => ({
            col: cIdx + 1,
            value: v,
            style: typeof v === 'number' ? STYLE_ID.DEFAULT : STYLE_ID.TEXT,
            isNumber: typeof v === 'number',
          })),
        })),
      ],
    },
  ]);
}

describe('pure-buffer core pipeline (browser & offline worker compatible)', () => {
  it('loads MOE school data from both CSV and XLSX buffers without Node fs', async () => {
    const csvText = '\uFEFF縣市別,學校代碼,學校名稱,鄉鎮市區\n[01]臺北市,14701,市立太陽國民小學,中正區\n';
    const csvBytes = new TextEncoder().encode(csvText);
    const fromCsv = await loadMoeSchoolsFromBuffer('schools.csv', csvBytes);
    expect(fromCsv.get('014701')?.name).toBe('市立太陽國民小學');
    expect(fromCsv.get('014701')?.county).toBe('臺北市');

    const xlsxBytes = await buildFastXlsxBytes([
      {
        name: '學校一覽表',
        colWidths: [14, 14, 24, 14],
        rows: [
          {
            rowNumber: 1,
            cells: [
              { col: 1, value: '縣市別', style: STYLE_ID.HEADER },
              { col: 2, value: '學校代碼', style: STYLE_ID.HEADER },
              { col: 3, value: '學校名稱', style: STYLE_ID.HEADER },
              { col: 4, value: '鄉鎮市區', style: STYLE_ID.HEADER },
            ],
          },
          {
            rowNumber: 2,
            cells: [
              { col: 1, value: '臺中市', style: STYLE_ID.TEXT },
              { col: 2, value: '64601', style: STYLE_ID.TEXT },
              { col: 3, value: '臺中市立月亮國民小學', style: STYLE_ID.TEXT },
              { col: 4, value: '西區', style: STYLE_ID.TEXT },
            ],
          },
        ],
      },
    ]);
    const fromXlsx = await loadMoeSchoolsFromBuffer('schools.xlsx', xlsxBytes);
    expect(fromXlsx.get('064601')?.name).toBe('臺中市立月亮國民小學');
    expect(fromXlsx.get('064601')?.level).toBe('elementary');
  });

  it('validates roster/email/cross buffers, applies fixes in memory, and exports highlighted xlsx bytes', async () => {
    const bytes = await buildSampleWorkbookBytes(
      [
        [
          '臺北市', '中正區', 14701, '太陽國小', '0', 'q', '3', '301', '三年甲班', 1,
          '王小明', '1', 'A123456789', '林老師', '1', '1', '', '', '', '', '',
        ],
      ],
      [['014701', '臺北市太陽國小', '教學組長', '張主任', 'admin@tp.edu.tw']]
    );

    const rosterRes = await validateRosterBuffer(bytes, 'browser://1/太陽國小.xlsx', DEFAULT_CONFIG);
    expect(rosterRes.fileName).toBe('太陽國小.xlsx');
    expect(rosterRes.leadingZeroFixes.some((f) => f.fieldKind === 'school_code')).toBe(true);
    expect(rosterRes.leadingZeroFixes.some((f) => f.fieldKind === 'subject_case')).toBe(true);
    expect(
      rosterRes.leadingZeroFixes.some((f) => f.fieldKind === 'clear_special_keep_gifted')
    ).toBe(true);

    const emailRes = await validateEmailBuffer(bytes, 'browser://1/太陽國小.xlsx', DEFAULT_CONFIG);
    expect(emailRes.errorCount).toBe(0);

    const crossRes = await validateCrossBuffers(
      bytes,
      'browser://1/太陽國小.xlsx',
      bytes,
      'browser://1/太陽國小.xlsx',
      DEFAULT_CONFIG
    );
    expect(crossRes.rosterRowCount).toBe(1);
    expect(crossRes.emailRowCount).toBe(1);

    const parsed = await readWorkbookDataFromBuffer(bytes, '太陽國小.xlsx', DEFAULT_CONFIG);
    const highlightedBytes = await buildHighlightedWorkbookBytes(parsed, rosterRes);
    const outWb = new ExcelJS.Workbook();
    const outArrayBuffer = new ArrayBuffer(highlightedBytes.byteLength);
    new Uint8Array(outArrayBuffer).set(highlightedBytes);
    await outWb.xlsx.load(outArrayBuffer);
    expect(outWb.worksheets[0].name).toBe('檢核總覽');

    const { bytes: fixedBytes, applied } = await applyFixesToParsedWorkbookBytes(
      parsed,
      rosterRes.leadingZeroFixes,
      DEFAULT_CONFIG
    );
    expect(applied).toBeGreaterThanOrEqual(4);

    const recheck = await validateRosterBuffer(fixedBytes, '太陽國小_已修正版.xlsx', DEFAULT_CONFIG);
    expect(recheck.errorCount).toBe(0);
    expect(recheck.warningCount).toBe(0);
  });

  it('inspects and exports buffers by grade and supports single-file merge + email dedup', async () => {
    const fileA = await buildSampleWorkbookBytes(
      [
        [
          '臺中市', '西區', '064601', '月亮國小', '0', 'Q', '3', '301', '三甲', '01',
          '陳小華', '1', 'A123456789', '李師', '', '', '', '', '', '', '',
        ],
        [
          '臺中市', '西區', '064601', '月亮國小', '0', 'Q', '5', '501', '五甲', '02',
          '林小美', '2', 'A223456787', '陳師', '', '', '', '', '', '', '',
        ],
      ],
      [['064601', '臺中市西區月亮國小', '組長', '王組長', 'teacher@st.tc.edu.tw']]
    );

    const fileB = await buildSampleWorkbookBytes(
      [
        [
          '臺中市', '北區', '064602', '星星國小', '0', 'Q', '3', '302', '三乙', '01',
          '張大明', '1', 'B123456780', '吳師', '', '', '', '', '', '', '',
        ],
      ],
      [
        ['064601', '臺中市西區月亮國小', '組長', '王組長', 'teacher@st.tc.edu.tw'],
        ['064602', '臺中市北區星星國小', '主任', '劉主任', 'dir@tc.edu.tw'],
      ]
    );

    const files = [
      { filePath: 'browser://1/月亮國小.xlsx', data: fileA },
      { filePath: 'browser://2/星星國小.xlsx', data: fileB },
    ];
    const cache = new Map();
    const inspected = await inspectBuffersByGrade(files, DEFAULT_CONFIG, undefined, cache);
    expect(inspected.totalRows).toBe(3);
    expect(inspected.buckets.map((b) => b.gradeKey)).toEqual(['3', '5']);

    const filesMap = new Map(files.map((f) => [f.filePath, f.data]));
    const splitOut = await exportBuffersByGrade(
      {
        filePaths: files.map((f) => f.filePath),
        selectedGrades: ['3', '5'],
        filePrefix: '116合併',
        mergeIntoSingleFile: false,
        skipHiddenRows: true,
        includeSourceColumn: true,
        alsoMergeEmails: true,
        sortRows: true,
      },
      filesMap,
      DEFAULT_CONFIG,
      undefined,
      cache
    );
    expect(splitOut.files).toHaveLength(2);
    expect(splitOut.files[0].fileName).toBe('116合併_3年級.xlsx');
    expect(splitOut.files[0].rowCount).toBe(2);
    expect(splitOut.emailFile?.fileName).toBe('116合併_校管理者Email彙整.xlsx');

    const singleOut = await exportBuffersByGrade(
      {
        filePaths: files.map((f) => f.filePath),
        selectedGrades: ['3', '5'],
        filePrefix: '116全校合併總表',
        mergeIntoSingleFile: true,
        skipHiddenRows: true,
        includeSourceColumn: false,
        alsoMergeEmails: false,
        sortRows: true,
      },
      filesMap,
      DEFAULT_CONFIG,
      undefined,
      cache
    );
    expect(singleOut.files).toHaveLength(1);
    expect(singleOut.files[0].rowCount).toBe(3);
  });
});
