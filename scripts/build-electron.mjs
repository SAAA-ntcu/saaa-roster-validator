import esbuild from 'esbuild';

await esbuild.build({
  entryPoints: ['electron/main.ts'],
  bundle: true,
  platform: 'node',
  format: 'cjs',
  target: 'node20',
  external: ['electron', 'exceljs', 'jszip', 'saxes'],
  outfile: 'dist-electron/main.cjs',
  sourcemap: true,
});

await esbuild.build({
  entryPoints: ['electron/worker.ts'],
  bundle: true,
  platform: 'node',
  format: 'cjs',
  target: 'node20',
  external: ['exceljs', 'jszip', 'saxes'],
  outfile: 'dist-electron/worker.cjs',
  sourcemap: true,
});

await esbuild.build({
  entryPoints: ['electron/preload.ts'],
  bundle: true,
  platform: 'node',
  format: 'cjs',
  target: 'node20',
  external: ['electron'],
  outfile: 'dist-electron/preload.cjs',
  sourcemap: true,
});

console.log('Electron main, worker & preload bundled.');
