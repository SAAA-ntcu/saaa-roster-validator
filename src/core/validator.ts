import type { MoeSchoolRecord, ValidationConfig, ValidationResult } from '../shared/types';
import { readEmailSheet, readRosterSheet, readWorkbookData } from './excelReader';
import { runValidationPipeline } from './validatorCore';

export async function validateRosterFile(
  filePath: string,
  config: ValidationConfig,
  moeMap?: Map<string, MoeSchoolRecord>
): Promise<ValidationResult> {
  const rosterSheet = await readRosterSheet(filePath, config);
  return runValidationPipeline({
    mode: 'roster',
    filePath,
    rosterSheet,
    emailSheet: undefined,
    config,
    moeMap,
  });
}

export async function validateEmailFile(
  filePath: string,
  config: ValidationConfig,
  moeMap?: Map<string, MoeSchoolRecord>
): Promise<ValidationResult> {
  const emailSheet = await readEmailSheet(filePath, config);
  return runValidationPipeline({
    mode: 'email',
    filePath,
    rosterSheet: undefined,
    emailSheet,
    config,
    moeMap,
  });
}

export async function validateCrossFiles(
  rosterFilePath: string,
  emailFilePath: string,
  config: ValidationConfig,
  moeMap?: Map<string, MoeSchoolRecord>
): Promise<ValidationResult> {
  if (rosterFilePath === emailFilePath) {
    const parsed = await readWorkbookData(rosterFilePath, config);
    return runValidationPipeline({
      mode: 'cross',
      filePath: rosterFilePath,
      rosterSheet: parsed.rosterSheet,
      emailSheet: parsed.emailSheet,
      config,
      moeMap,
    });
  }

  const [rosterSheet, emailSheet] = await Promise.all([
    readRosterSheet(rosterFilePath, config),
    readEmailSheet(emailFilePath, config),
  ]);

  return runValidationPipeline({
    mode: 'cross',
    filePath: rosterFilePath,
    secondaryFilePath: emailFilePath,
    rosterSheet,
    emailSheet,
    config,
    moeMap,
  });
}

export async function validateWorkbook(
  filePath: string,
  config: ValidationConfig,
  moeMap?: Map<string, MoeSchoolRecord>
): Promise<ValidationResult> {
  return validateCrossFiles(filePath, filePath, config, moeMap);
}
