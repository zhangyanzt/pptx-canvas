# pptx-canvas

**High-precision, zero-framework, pure-browser OOXML PowerPoint (`.pptx`) to HTML5 Canvas 2D rendering engine.**

English | [简体中文](./README.zh-CN.md)

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)
[![Zero Framework](https://img.shields.io/badge/Framework-None%20(Vanilla%20JS)-14b8a6.svg)](#architecture)
[![ECMA-376 Preset Shapes](https://img.shields.io/badge/ECMA--376%20Shapes-186-2563eb.svg)](#key-capabilities)
[![Production Showcase](https://img.shields.io/badge/Live%20Showcase-SlidesVideo.com-0f172a.svg)](https://slidesvideo.com)
[![Online Demo](https://img.shields.io/badge/Live%20Demo-GitHub%20Pages-2563eb.svg)](https://zhangyanzt.github.io/pptx-canvas/demo/)

`pptx-canvas` parses `.pptx` presentations directly inside the user's web browser and renders each slide onto a crisp, high-DPI HTML5 `<canvas>` — preserving **slide masters, layouts, brand color schemes, 186 ECMA-376 preset shapes, nested rotated groups, tables, charts, SmartArt, and rich text**, while also extracting **PowerPoint speaker notes** and **structured slide text**.

No LibreOffice server farm. No headless Chrome containers. No file uploads. No React/Vue runtime lock-in.

> **Production Showcase:** `pptx-canvas` was built for and runs in production at **[SlidesVideo.com](https://slidesvideo.com)** — a privacy-first online [slides to video converter](https://slidesvideo.com) that turns PowerPoint, Google Slides, and PDF decks into 1080p narrated MP4/WebM videos with synchronized `.srt` subtitles directly in your browser.

---

## Real-World Production Showcase: [SlidesVideo.com](https://slidesvideo.com)

Most online slide-to-video tools either upload your confidential pitch decks to remote servers running LibreOffice, or use AI to discard your deck design and replace it with generic stock templates.

**[SlidesVideo.com](https://slidesvideo.com)** uses `pptx-canvas` as its core client-side PowerPoint rendering engine to solve both problems at once:

| Layer | Responsibility | Powered By |
|---|---|---|
| **1. Layout-Faithful Slide Rendering** | Unpacks `.pptx` locally in the browser, resolves 4-layer OOXML theme/master/layout inheritance, and paints crisp 1080p Canvas frames keeping the deck's exact brand colors, logos, tables, and charts intact | **`pptx-canvas`** (this repo) |
| **2. Script & Speaker Notes Pipeline** | Auto-imports PowerPoint speaker notes (`notesSlide*.xml`) and visible slide text (`titleText` + `bodyLines`) to populate a slide-by-slide narration & caption editor | **`pptx-canvas`** + [SlidesVideo.com](https://slidesvideo.com/ppt-to-video) |
| **3. AI Script Writing & Audio** | Optional AI narration script generation, multilingual AI voiceover across 8 languages, per-slide microphone recording, or MP3/WAV audio attachment | [SlidesVideo.com](https://slidesvideo.com) |
| **4. 1080p Video & `.SRT` Export** | Composites `pptx-canvas` slide canvases with crossfade transitions, burned-in captions, and audio tracks via Canvas `captureStream()` + Web Audio + `MediaRecorder` directly in the browser | [SlidesVideo.com](https://slidesvideo.com) |

### Try It Live on Real Presentations
- **[Slides to Video Converter](https://slidesvideo.com/)** — Drop any `.pptx`, `.pdf`, or slide image deck and preview `pptx-canvas` rendering live.
- **[PowerPoint Slides to Video (PPTX to MP4)](https://slidesvideo.com/ppt-to-video)** — Test speaker notes extraction, layout-faithful PPTX rendering, and 1080p video export.
- **[Google Slides to Video](https://slidesvideo.com/google-slides-to-video)** — Export public or private Google Slides directly in your browser session without a paid Workspace subscription.
- **[PDF to Video Converter](https://slidesvideo.com/pdf-to-video)** — Companion pixel-exact PDF workflow for decks using proprietary desktop fonts not installed on the viewer's device.

---

## Why `pptx-canvas`?

Typical browser `.pptx` libraries convert slides to deeply nested HTML `<div>` trees, which routinely suffer from CSS box-model drift, broken nested rotations, missing preset geometries, and painful `html2canvas` export glitches.

| Approach | Server Cost | Data Privacy | Nested Rotations & 186 Shapes | Direct Video / PNG Export | Framework Lock-In |
|---|---|---|---|---|---|
| **LibreOffice + FFmpeg Server** | High (CPU/RAM containers) | Files uploaded to server | High | Requires server pipeline | N/A |
| **HTML/DOM PPTX Converters** | None | Client-side | Partial (CSS approximation) | Fragile (`html2canvas` / SVG taint) | Often React/Vue tied |
| **`pptx-canvas` (Canvas 2D OOXML)** | **Zero** | **100% client-side** | **Native Canvas 2D affine matrix + 186 ECMA-376 Path2D** | **Instant `toDataURL()` / `captureStream()`** | **Zero (Vanilla JS)** |

---

## Key Capabilities

- **Exact 1:1 Logical Coordinate System:** Converts PowerPoint EMU (`12700 EMU = 1 pt`) into a uniform logical coordinate space scaled cleanly to 720p / 1080p / 4K Canvas 2D without cumulative rounding drift.
- **Full 4-Layer OOXML Inheritance Cascade:** Resolves `presentation.xml` (`defaultTextStyle`) → `slideMaster` (`txStyles`, `clrMap`, decorative background shapes, placeholders) → `slideLayout` (`clrMapOvr`, `showMasterSp`, placeholder geometry/text styles) → `slide` (`spTree`).
- **Complete 186 ECMA-376 Preset Shapes + `custGeom`:** Includes a compact compiled table (`data/preset-shapes.json`) of all **186** ISO/IEC 29500-1 Annex D preset shapes plus a live OOXML geometry formula evaluator (`avLst` / `gdLst` / `pathLst` / `arcTo` with 360° arc splitting, multi-path shading modes `darken`/`lighten`/`none`, `stroke="false"` flags, and shape-specific `<rect>` text inscribing boxes).
- **Native Affine Matrix Stack for Groups (`p:grpSp`):** Accurately handles arbitrarily nested group coordinate spaces (`chOff` / `chExt`), rotations (`rot`), and horizontal/vertical flips (`flipH` / `flipV`).
- **Full ECMA-376 Color & Transform Engine:** Supports `srgbClr`, `schemeClr` (with `clrMap` + `phClr`), `prstClr`, `sysClr`, `scrgbClr`, `hslClr`, `lumMod`/`lumOff`, `satMod`/`satOff`, `hueMod`/`hueOff`, `tint`/`shade`, `alpha`/`alphaMod`/`alphaOff`, plus `p:style` (`fillRef`/`lnRef`/`fontRef`), linear/radial gradients, and outer shadows.
- **Precision Rich-Text Layout (`a:txBody`):** Uses true Canvas `fontBoundingBoxAscent`/`Descent` metrics, `bodyPr` insets, vertical anchoring (`t`/`ctr`/`b`), `anchorCtr`, `normAutofit` (`fontScale` & `lnSpcReduction`), `wrap="none"`, hanging bullet indentation (`marL`/`indent`), auto-numbering schemes, CJK/Latin kinsoku line-breaking, multi-run baseline alignment, theme fonts (`+mj-lt`, `+mn-lt`, `+mj-ea`, `+mn-ea`), and vertical text.
- **Rich Embedded Objects:**
  - **Images:** `srcRect` cropping/padding, stretch/tile fills, and arbitrary preset/custom shape clipping masks.
  - **Tables (`a:tbl`):** Merged cells (`gridSpan`/`rowSpan`), `tableStyles.xml` banding & accent rules, per-edge borders, and cell text layout.
  - **Charts (`c:chart`):** Optional Chart.js v4 integration for bar, stacked bar, line, area, pie, doughnut, radar, and scatter charts with theme color palettes.
  - **SmartArt (`diagrams/drawing*.xml`):** Renders PowerPoint's pre-computed DrawingML fallback geometry cleanly.
- **Speaker Notes & Slide Text Extraction:** Automatically extracts `ppt/notesSlides/notesSlide*.xml` speaker notes plus clean `titleText` and `bodyLines` per slide — ready for captions, search indexing, accessibility transcripts, or AI script pipelines.
- **`mc:AlternateContent` Aware:** Unwraps `<mc:Choice>` and `<mc:Fallback>` smartly to avoid duplicate rendering while keeping DrawingML fallbacks intact.

---

## Architecture

```mermaid
flowchart LR
  A[".pptx File / ArrayBuffer"] --> B["JSZip Unpack & Part Index"]
  B --> C["OOXML 4-Layer Inheritance\n(presentation -> master -> layout -> slide)"]
  C --> D["Theme & Color Transform Engine\n(clrMap, schemeClr, lumMod, tint/shade)"]
  C --> E["Geometry Engine\n(186 ECMA-376 Shapes + custGeom -> Path2D)"]
  C --> F["Rich Text Engine\n(font metrics, autofit, CJK/Latin wrap)"]
  C --> G["Tables, Charts (Chart.js), Images & SmartArt"]
  D & E & F & G --> H["HTML5 Canvas 2D\n(Affine Group Matrix Stack)"]
  H --> I["RenderResult\n(canvases[], notes, titleText, bodyLines)"]
  I --> J["Your App\n(PNG export, PDF, Web viewer,\nor SlidesVideo.com 1080p Video)"]
```

---

## Quick Start

### 1. Browser `<script>` (Zero Build)

```html
<input id="picker" type="file" accept=".pptx" />
<div id="stage"></div>

<!-- Peer dependencies -->
<script src="https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js"></script>
<!-- Optional: include Chart.js v4 to render embedded PowerPoint charts -->
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>

<!-- pptx-canvas UMD bundle (~66 KB minified) -->
<script src="./dist/pptx-canvas.min.js"></script>

<script>
  document.getElementById('picker').addEventListener('change', async (e) => {
    const file = e.target.files[0];
    if (!file) return;

    const result = await window.PptxCanvas.parseAndRender(file, {
      maxWidth: 1920,
      shapesUrl: './data/preset-shapes.json',
      onProgress: (index, total, message) => {
        console.log(`[${index + 1}/${total}] ${message}`);
      },
    });

    const stage = document.getElementById('stage');
    stage.innerHTML = '';
    for (const slide of result.slides) {
      stage.appendChild(slide.canvas);
      if (slide.notes) {
        console.log(`Slide ${slide.slideNumber} speaker notes:`, slide.notes);
      }
    }
  });
</script>
```

### 2. ES Modules (Vite / Next.js / React / Vanilla ESM)

```js
import JSZip from 'jszip';
import Chart from 'chart.js/auto'; // optional
import { parseAndRender } from 'pptx-canvas';
import presetShapes from 'pptx-canvas/preset-shapes.json';

export async function renderDeck(pptxFile) {
  const result = await parseAndRender(pptxFile, {
    maxWidth: 1920,
    maxSlides: 120,
    jszip: JSZip,
    chart: Chart, // optional
    presetShapes, // zero runtime fetch needed
    onProgress: (idx, total, msg) => console.log(idx + 1, total, msg),
  });

  return result;
}
```

### 3. Piping Slides Into a Browser Video (`MediaRecorder`)

Because every rendered slide is already a standard `HTMLCanvasElement`, you can draw frames onto a recording canvas at 30 fps with smooth crossfades, captions, and Web Audio narration — the exact client-side architecture powering **[SlidesVideo.com](https://slidesvideo.com)**. See [`examples/slides-to-video-canvas.js`](./examples/slides-to-video-canvas.js) for a complete minimal implementation.

### 4. Run the Interactive Demo Locally

```bash
npm test
npm run demo
# Open http://localhost:3000/demo/ and drop any .pptx deck
```

---

## API Reference

### `parseAndRender(fileOrBuf, options?)`

Returns `Promise<RenderResult>`.

#### Parameters

| Parameter | Type | Default | Description |
|---|---|---|---|
| `fileOrBuf` | `File \| Blob \| ArrayBuffer \| Uint8Array` | **Required** | Input `.pptx` binary payload. |
| `options.maxWidth` | `number` | `1920` | Maximum output canvas width in pixels. Height scales proportionally from `p:sldSz`. |
| `options.maxSlides` | `number` | `120` | Safety cap on the number of slides rendered. |
| `options.shapesUrl` | `string` | `undefined` | URL to `data/preset-shapes.json` (186 ECMA-376 preset shapes). Ignored if `presetShapes` or `globalThis.SV_PRESET_SHAPES` is provided. |
| `options.presetShapes` | `Record<string, unknown>` | `undefined` | Pre-loaded preset shapes dictionary (from `pptx-canvas/preset-shapes.json`). |
| `options.jszip` | `JSZip` | `globalThis.JSZip` | JSZip v3 library instance (required if not loaded as a global `<script>`). |
| `options.chart` | `Chart` | `globalThis.Chart` | Optional Chart.js v4 constructor for embedded OOXML charts. |
| `options.onProgress` | `(idx, total, msg) => void` | `noop` | Progress callback invoked before rendering each slide. |

#### Return Value (`RenderResult`)

```ts
interface RenderResult {
  slideWidthPt: number;   // Logical PowerPoint width in points (e.g. 960 for 16:9 widescreen)
  slideHeightPt: number;  // Logical PowerPoint height in points (e.g. 540 for 16:9 widescreen)
  canvasWidth: number;    // Output pixel width (e.g. 1920)
  canvasHeight: number;   // Output pixel height (e.g. 1080)
  notesFound: number;     // Count of slides with PowerPoint speaker notes
  slides: Array<{
    canvas: HTMLCanvasElement;
    notes: string;        // Extracted speaker notes
    titleText: string;    // Detected slide title
    bodyLines: string[];  // Extracted slide body text lines
    slideNumber: number;  // 1-based slide index
  }>;
}
```

---

## Rebuilding `preset-shapes.json`

`data/preset-shapes.json` is compiled directly from the public ISO/IEC 29500-1 (ECMA-376 Part 1 Annex D) `presetShapeDefinitions.xml` specification into a compact ~100 KB JSON table. You can inspect or regenerate it with:

```bash
python3 scripts/compile-preset-shapes.py /path/to/presetShapeDefinitions.xml data/preset-shapes.json
```

---

## Known Limitations & Honest Tradeoffs

Client-side browser rendering trades a few proprietary desktop-Office features for zero server cost and 100% local privacy:

1. **Proprietary Desktop Fonts:** Browsers can only measure and paint fonts installed on the user's OS or loaded via CSS `@font-face` (`pptx-canvas` maps common Office/CJK font families cleanly to cross-platform stacks). For decks relying on licensed corporate desktop fonts not available in the browser, exporting to PDF first locks every glyph 100% pixel-for-pixel (as done in [SlidesVideo's PDF to Video workflow](https://slidesvideo.com/pdf-to-video)).
2. **Legacy `.ppt` (Binary 97–2003):** Only modern OOXML `.pptx` archives are parsed. Save `.ppt` files as `.pptx` in PowerPoint, Google Slides, or LibreOffice first.
3. **Slide Animations & Embedded Videos:** Renders the static layout of each slide (ideal for thumbnails, slide-by-slide video narration, previews, and PNG/PDF export); PowerPoint timeline animation triggers (`p:timing`) and embedded `.mp4` clips inside slides are not played.
4. **3D Extrusions & Artistic Picture Effects:** Advanced 3D bevels/cameras (`a:sp3d`) and Office-only artistic filters render as clean 2D equivalents.

---

## Roadmap

- [ ] Optional Web Font loader hook (`options.loadFont`) for custom corporate font injection
- [ ] OffscreenCanvas / Web Worker rendering mode for ultra-smooth UI on 100+ slide decks
- [ ] Additional OOXML drawing primitives (`a:pattFill` pattern fills, soft edges, reflection effects)
- [ ] Visual regression test suite across diverse real-world `.pptx` decks

---

## Contributing & License

Contributions, minimal `.pptx` bug repros, and rendering accuracy PRs are very welcome! See [CONTRIBUTING.md](./CONTRIBUTING.md).

Released under the [MIT License](./LICENSE). Built with care by the team behind **[SlidesVideo.com](https://slidesvideo.com)**.
