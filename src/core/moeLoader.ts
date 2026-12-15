import fs from 'node:fs';
import type { MoeSchoolRecord } from '../shared/types';
import {
  cleanCountyName,
  inferSchoolLevel,
  loadMoeSchoolsFromBuffer,
  normalizeSchoolName,
  stripBranchSuffix,
} from './moeCore';

export { cleanCountyName, inferSchoolLevel, normalizeSchoolName, stripBranchSuffix };

export async function loadMoeSchools(filePath: string): Promise<Map<string, MoeSchoolRecord>> {
  if (!fs.existsSync(filePath)) {
    throw new Error(`找不到教育部學校代碼檔案：${filePath}`);
  }
  const buffer = fs.readFileSync(filePath);
  return loadMoeSchoolsFromBuffer(filePath, buffer);
}
