import fs from 'node:fs/promises';
import type { ValidationConfig } from '../shared/types';
import {
  assertXlsxSupported,
  columnIndexToLetter,
  type CellMeta,
  type ParsedRow,
  type ParsedSheet,
  type ParsedWorkbook,
  readEmailSheetFromBuffer,
  readRosterSheetFromBuffer,
  readWorkbookDataFromBuffer,
} from './excelReaderCore';

export {
  assertXlsxSupported,
  columnIndexToLetter,
  type CellMeta,
  type ParsedRow,
  type ParsedSheet,
  type ParsedWorkbook,
};

export async function readRosterSheet(
  filePath: string,
  config: ValidationConfig
): Promise<ParsedSheet> {
  assertXlsxSupported(filePath);
  const buffer = await fs.readFile(filePath);
  return readRosterSheetFromBuffer(buffer, filePath, config);
}

export async function readEmailSheet(
  filePath: string,
  config: ValidationConfig
): Promise<ParsedSheet> {
  assertXlsxSupported(filePath);
  const buffer = await fs.readFile(filePath);
  return readEmailSheetFromBuffer(buffer, filePath, config);
}

export async function readWorkbookData(
  filePath: string,
  config: ValidationConfig
): Promise<ParsedWorkbook> {
  assertXlsxSupported(filePath);
  const buffer = await fs.readFile(filePath);
  return readWorkbookDataFromBuffer(buffer, filePath, config);
}
