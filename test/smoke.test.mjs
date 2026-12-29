import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { resolve, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createRequire } from 'node:module';

const __dirname = dirname(fileURLToPath(import.meta.url));
const root = resolve(__dirname, '..');
const require = createRequire(import.meta.url);

test('CJS and ESM entrypoints export version and parseAndRender', async () => {
  const cjs = require(resolve(root, 'src/index.js'));
  const esm = await import(resolve(root, 'src/esm.mjs'));

  assert.equal(typeof cjs.version, 'string');
  assert.equal(typeof cjs.parseAndRender, 'function');
  assert.equal(esm.version, cjs.version);
  assert.equal(esm.parseAndRender, cjs.parseAndRender);
  assert.equal(globalThis.PptxCanvas, cjs);
  assert.equal(globalThis.SVPptxEngine, cjs);
});

test('parseAndRender rejects cleanly when JSZip is missing', async () => {
  const { parseAndRender } = await import(resolve(root, 'src/esm.mjs'));
  const prev = globalThis.JSZip;
  delete globalThis.JSZip;
  try {
    await assert.rejects(
      () => parseAndRender(new Uint8Array([0])),
      /JSZip is required/
    );
  } finally {
    if (prev !== undefined) globalThis.JSZip = prev;
  }
});

test('data/preset-shapes.json contains all 186 valid ECMA-376 preset shapes', () => {
  const shapes = JSON.parse(readFileSync(resolve(root, 'data/preset-shapes.json'), 'utf8'));
  const keys = Object.keys(shapes);
  assert.equal(keys.length, 186);

  for (const required of ['rect', 'roundRect', 'ellipse', 'rightArrow', 'star5', 'cloud', 'wedgeRoundRectCallout']) {
    assert.ok(Array.isArray(shapes[required]), `missing preset shape: ${required}`);
    assert.ok(Array.isArray(shapes[required][2]) && shapes[required][2].length > 0);
  }
});

test('source files contain zero hardcoded local paths or credentials', () => {
  const src = readFileSync(resolve(root, 'src/index.js'), 'utf8');
  for (const forbidden of ['/Users/', 'C:\\Users\\', 'API_KEY', 'Bearer ']) {
    assert.equal(src.includes(forbidden), false, `unexpected literal: ${forbidden}`);
  }
});
