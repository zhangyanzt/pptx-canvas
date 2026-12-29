# Contributing to pptx-canvas

Thank you for your interest in improving `pptx-canvas`!

## Development Setup

```bash
# Run smoke tests (Node >= 18)
npm test

# Rebuild minified bundles (requires esbuild)
npm run build

# Start a local static server to test demo/index.html
npm run demo
```

## Reporting Rendering Bugs

Because OOXML (ECMA-376) contains many subtle inheritance and geometry edge cases, the most helpful bug reports include:

1. A minimal `.pptx` slide (1–2 slides) reproducing the mismatch.
2. A screenshot of how Microsoft PowerPoint renders the slide vs. how `pptx-canvas` renders it.
3. Browser name and OS version (font metrics can differ across macOS, Windows, and Linux).

## Scope Guidelines

- Keep `src/index.js` **zero-framework** (pure vanilla JavaScript + standard browser Canvas 2D / DOMParser APIs).
- Follow the official ECMA-376 Part 1 specification for geometry formulas, color transforms, and inheritance.
- Never add server-side dependencies or cloud uploads — client-side privacy is a core principle of this library.
