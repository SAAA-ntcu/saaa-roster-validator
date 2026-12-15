import fs from 'node:fs/promises';
import path from 'node:path';
import {
  buildFastXlsxBytes,
  escapeXml,
  STYLE_ID,
  type FastCellSpec,
  type FastRowSpec,
  type FastSheetSpec,
  type StyleId,
} from './fastXlsxCore';

export {
  buildFastXlsxBytes,
  escapeXml,
  STYLE_ID,
  type FastCellSpec,
  type FastRowSpec,
  type FastSheetSpec,
  type StyleId,
};

export function isFileLockError(err: unknown): boolean {
  if (!err || typeof err !== 'object') return false;
  const code = (err as { code?: unknown }).code;
  return code === 'EBUSY' || code === 'EPERM';
}

export function formatFileLockMessage(targetPath: string): string {
  return `無法寫入「${path.basename(targetPath)}」：檔案正被 Excel 或其他程式開啟中（或正在雲端同步）。請先關閉該檔案，或改選其他資料夾／檔名後重試。`;
}

async function writeBufferWithRetry(outputPath: string, buffer: Uint8Array): Promise<void> {
  try {
    await fs.writeFile(outputPath, buffer);
  } catch (err) {
    if (!isFileLockError(err)) throw err;
    await new Promise((resolve) => setTimeout(resolve, 250));
    await fs.writeFile(outputPath, buffer);
  }
}

export async function writeFastXlsx(outputPath: string, sheets: FastSheetSpec[]): Promise<void> {
  const bytes = await buildFastXlsxBytes(sheets);
  await writeBufferWithRetry(outputPath, bytes);
}

export async function writeFastXlsxSafe(
  outputPath: string,
  sheets: FastSheetSpec[],
  autoRenameOnLock = false
): Promise<string> {
  const bytes = await buildFastXlsxBytes(sheets);

  try {
    await writeBufferWithRetry(outputPath, bytes);
    return outputPath;
  } catch (err) {
    if (!isFileLockError(err)) throw err;

    if (autoRenameOnLock) {
      const parsed = path.parse(outputPath);
      for (let suffix = 2; suffix <= 20; suffix++) {
        const altPath = path.join(parsed.dir, `${parsed.name}_${suffix}${parsed.ext}`);
        try {
          await writeBufferWithRetry(altPath, bytes);
          return altPath;
        } catch (altErr) {
          if (!isFileLockError(altErr)) throw altErr;
        }
      }
    }

    throw new Error(formatFileLockMessage(outputPath));
  }
}
