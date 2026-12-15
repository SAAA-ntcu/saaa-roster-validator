export function getBaseName(filePath: string): string {
  const cleaned = filePath.replace(/[\\/]+$/, '');
  const parts = cleaned.split(/[\\/]/);
  return parts[parts.length - 1] || cleaned;
}

export function getExtName(filePath: string): string {
  const base = getBaseName(filePath);
  const idx = base.lastIndexOf('.');
  if (idx <= 0) return '';
  return base.slice(idx);
}

export function getStemName(filePath: string): string {
  const base = getBaseName(filePath);
  const idx = base.lastIndexOf('.');
  if (idx <= 0) return base;
  return base.slice(0, idx);
}

export function joinPath(dir: string, fileName: string): string {
  if (!dir) return fileName;
  const trimmedDir = dir.replace(/[\\/]+$/, '');
  const sep = trimmedDir.includes('\\') && !trimmedDir.includes('/') ? '\\' : '/';
  return `${trimmedDir}${sep}${fileName}`;
}
