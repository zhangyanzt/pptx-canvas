import { execFileSync } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync, statSync, writeFileSync } from 'node:fs';
import { resolve, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = dirname(fileURLToPath(import.meta.url));
const root = resolve(__dirname, '..');
mkdirSync(resolve(root, 'dist'), { recursive: true });

const esbuildBin = process.env.ESBUILD_BIN || 'esbuild';

function runEsbuild(args) {
  execFileSync(esbuildBin, args, { cwd: root, stdio: 'inherit' });
}

runEsbuild([
  'src/index.js',
  '--bundle',
  '--minify',
  '--format=iife',
  '--target=es2018',
  '--outfile=dist/pptx-canvas.min.js',
]);

runEsbuild([
  'src/esm.mjs',
  '--bundle',
  '--minify',
  '--format=esm',
  '--target=es2018',
  '--outfile=dist/pptx-canvas.esm.js',
]);

const shapesRaw = readFileSync(resolve(root, 'data/preset-shapes.json'), 'utf8').trim();
writeFileSync(
  resolve(root, 'dist/preset-shapes.js'),
  `// Compiled ECMA-376 Part 1 Annex D preset shapes (186 shapes) for zero-CORS <script> loading\nwindow.SV_PRESET_SHAPES = ${shapesRaw};\n`,
  'utf8'
);

for (const rel of ['dist/pptx-canvas.min.js', 'dist/pptx-canvas.esm.js', 'dist/preset-shapes.js']) {
  const full = resolve(root, rel);
  if (existsSync(full)) {
    const kb = (statSync(full).size / 1024).toFixed(1);
    console.log(`Built ${rel} (${kb} KB)`);
  }
}
