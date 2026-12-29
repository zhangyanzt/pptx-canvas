export interface ParseAndRenderOptions {
  /**
   * Maximum output canvas width in pixels (default: 1920).
   * Height is computed proportionally from the deck's OOXML slide dimensions (p:sldSz).
   */
  maxWidth?: number;

  /**
   * Maximum number of slides to render (default: 120).
   */
  maxSlides?: number;

  /**
   * URL pointing to `data/preset-shapes.json` (186 compiled ECMA-376 preset shapes).
   * Ignored if `presetShapes` is provided or `globalThis.SV_PRESET_SHAPES` is already loaded.
   */
  shapesUrl?: string;

  /**
   * Pre-loaded ECMA-376 preset shapes dictionary (from `pptx-canvas/preset-shapes.json`).
   * Useful for bundler / ESM setups without a separate runtime fetch.
   */
  presetShapes?: Record<string, unknown>;

  /**
   * Optional JSZip constructor (falls back to `globalThis.JSZip` when omitted).
   */
  jszip?: { loadAsync: (data: Blob | ArrayBuffer | Uint8Array) => Promise<unknown> };

  /**
   * Optional Chart.js v4 constructor for embedded OOXML charts
   * (falls back to `globalThis.Chart` when omitted).
   */
  chart?: new (ctx: CanvasRenderingContext2D, config: unknown) => { destroy: () => void };

  /**
   * Progress callback invoked before rendering each slide.
   */
  onProgress?: (slideIndex: number, totalSlides: number, message: string) => void;
}

export interface RenderedSlide {
  /** Rendered HTML5 Canvas containing the rasterized slide at HD resolution. */
  canvas: HTMLCanvasElement;
  /** Extracted PowerPoint speaker notes (`ppt/notesSlides/notesSlide*.xml`), empty string if none. */
  notes: string;
  /** Detected slide title text extracted from title/ctrTitle placeholders or largest text box. */
  titleText: string;
  /** Extracted body lines for captioning, search indexing, or AI narration workflows. */
  bodyLines: string[];
  /** 1-based slide number in presentation order. */
  slideNumber: number;
}

export interface RenderResult {
  /** Logical presentation width in PowerPoint points (1/72 in). */
  slideWidthPt: number;
  /** Logical presentation height in PowerPoint points (1/72 in). */
  slideHeightPt: number;
  /** Pixel width of each output canvas. */
  canvasWidth: number;
  /** Pixel height of each output canvas. */
  canvasHeight: number;
  /** Ordered array of rendered slides with canvases, speaker notes, and extracted text. */
  slides: RenderedSlide[];
  /** Number of slides that contained PowerPoint speaker notes. */
  notesFound: number;
}

export interface PptxCanvasEngine {
  readonly version: string;
  parseAndRender(
    fileOrBuf: File | Blob | ArrayBuffer | Uint8Array,
    options?: ParseAndRenderOptions
  ): Promise<RenderResult>;
}

export declare const version: string;
export declare function parseAndRender(
  fileOrBuf: File | Blob | ArrayBuffer | Uint8Array,
  options?: ParseAndRenderOptions
): Promise<RenderResult>;

declare const PptxCanvas: PptxCanvasEngine;
export default PptxCanvas;
