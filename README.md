# ChatGPT to Word (.docx) Exporter

<img src="src/assets/icons/icon128.png" width="96" alt="ChatGPT to Word (.docx) Exporter Icon" />

A production-quality **Manifest V3** browser extension for **Google Chrome** and **Brave** that exports full ChatGPT conversations or individual messages into cleanly formatted Microsoft Word (`.docx`) documents—complete with **native editable Word equations (OMML)**, preserved images, editable tables, syntax-highlighted code blocks, and full rich-text fidelity.

---

## Key Features

- **Full Conversation Export**: Click **Export `.docx`** in the ChatGPT conversation header (or from the extension popup). Automatically performs a non-destructive scroll sweep when conversations are long or virtualized so messages outside the current viewport are captured in exact chronological order without duplicates.
- **Individual Message Export**: Click the Word export icon on any **User** or **Assistant** message to export just that message as an independent `.docx` file.
- **Native Microsoft Word Equations (OMML)**:
  - Extracts LaTeX & MathML directly from ChatGPT's KaTeX DOM (plus raw `$...$` / `$$...$$` / `\(...\)` / `\[...\]` in user prompts while ignoring currency like `$50`).
  - Converts inline and display equations—fractions, square/higher roots, summations, products, integrals, limits, matrices, determinants, `cases`, `aligned` equations, accents (`\hat`, `\vec`, `\bar`, `\tilde`), binomials, overbrace/underbrace, and Greek symbols—into native **Office Math Markup Language (`<m:oMath>` / `<m:oMathPara>`)** editable directly in Word's Equation Editor.
  - Includes a high-resolution (3× DPI) transparent PNG fallback if an exotic expression cannot be represented in OMML—never falling back to raw LaTeX source text.
- **High-Fidelity Image Preservation**:
  - Captures user-uploaded images, DALL·E / GPT-4o generated images, figures with captions, and substantive inline SVG diagrams.
  - Fetches authenticated same-origin (`/backend-api/estuary/content...`) and CDN (`oaiusercontent.com`) assets with deduplicated caching, preserves original aspect ratios, keeps PNG/JPEG/GIF/BMP bytes uncompressed, and transparently transcodes WebP/AVIF/SVG to lossless PNG for full Word compatibility.
  - Emits a clear inline warning placeholder if an image is expired or unreachable rather than silently omitting it.
- **Rich Text, Tables & Code Blocks**:
  - Preserves H1–H6 headings, bold, italic, underline, strikethrough, superscript/subscript, inline code, blockquotes, horizontal rules, hyperlinks, web citations, nested bullet/numbered lists, Unicode symbols, and emojis.
  - Converts HTML tables into real editable Word tables with proportional column widths, repeating headers, alignment, and inline math/formatting inside cells.
  - Formats code blocks with language labels, preserved indentation/whitespace, syntax highlighting, and selectable **Light** or **Dark** themes.
- **Configurable Settings**: Toggle user/assistant messages, images, code blocks, timestamps, message separators, document style (`Academic / Technical`, `Modern Clean`, `Compact Reference`), and code-block theme (`Light` / `Dark`).

---

## Installation Instructions

### Option 1: Load Unpacked in Google Chrome

1. Download or locate the built unpacked extension folder:
   `chatgpt-docx-exporter/dist`
   *(If you have `chatgpt-docx-exporter-v1.0.0.zip`, extract it to a permanent folder first.)*
2. Open Chrome and navigate to `chrome://extensions`.
3. Enable **Developer mode** using the toggle in the top-right corner.
4. Click **Load unpacked**.
5. Select the `dist` folder (the folder containing `manifest.json`).
6. Pin **ChatGPT to Word (.docx) Exporter** from the Chrome Extensions puzzle-piece menu for quick access to settings.
7. Open or refresh `https://chatgpt.com`.

### Option 2: Load Unpacked in Brave

1. Locate `chatgpt-docx-exporter/dist` (or extract `chatgpt-docx-exporter-v1.0.0.zip`).
2. Open Brave and navigate to `brave://extensions`.
3. Enable **Developer mode** using the toggle in the top-right corner.
4. Click **Load unpacked**.
5. Select the `dist` folder containing `manifest.json`.
6. Open or refresh `https://chatgpt.com`. *(Note: Brave Shields do not block local extension content scripts or downloads on ChatGPT.)*

---

## Project Architecture

```text
src/
├── manifest.json                  # Manifest V3 configuration
├── types/                         # AST, settings, and runtime message types
├── core/                          # Error handler, settings store, filenames, progress toast
├── dom/
│   ├── dom-detector.ts            # Resilient ChatGPT selectors & DOM health checks
│   ├── conversation-extractor.ts  # Scroll-and-collect sweep for virtualized chats
│   ├── message-extractor.ts       # Per-turn extraction (user & assistant)
│   └── rich-text-parser.ts        # DOM -> strongly-typed Document AST
├── converters/
│   ├── latex-normalizer.ts        # LaTeX normalization & user-prompt math detection
│   ├── mathml-to-omml.ts          # Temml + MathML -> native Word OMML converter
│   ├── math-fallback-renderer.ts  # High-DPI transparent PNG fallback renderer
│   ├── image-extractor.ts         # Multi-strategy image fetcher & WebP/SVG->PNG transcoder
│   ├── code-highlighter.ts        # Syntax tokenizer + Light/Dark palettes
│   ├── code-block-converter.ts    # CodeBlock -> Word formatted monospace block
│   ├── table-converter.ts         # TableBlock -> editable Word table
│   └── docx-generator.ts          # Document AST -> .docx generator
└── extension/
    ├── background.ts              # MV3 service worker (CORS image proxy & downloads)
    ├── content-script.ts          # Main page orchestration
    ├── ui-injector.ts             # Header & per-message export buttons
    ├── download-manager.ts        # Blob / chrome.downloads saver
    └── popup/                     # Extension popup & settings UI
```

---

## Known Limitations & Notes

- **Expired Image URLs**: ChatGPT uses time-limited signed URLs (`files.oaiusercontent.com`) for some older sessions. If an image URL has expired before export, the extension inserts a clear `[Image unavailable: ...]` notice in the document instead of failing silently.
- **Unloaded Deep History**: If ChatGPT has only loaded recent turns via server pagination (rather than DOM virtualization), the extension exports the currently loaded thread and scrolls through all virtualized turns within it; it does not call undocumented ChatGPT backend APIs.
- **Exotic Custom TeX Macros**: Standard LaTeX, AMS math (`aligned`, `cases`, `pmatrix`, `bmatrix`, `vmatrix`), and KaTeX macros are converted to native Word OMML. Rare unsupported macros automatically render via the high-DPI transparent PNG fallback.

---

## Development & Testing

```bash
# Install dependencies
npm install

# TypeScript type check
npm run typecheck

# Run automated unit & end-to-end tests (MathML->OMML, DOM parser, virtualization, DOCX OOXML)
npm test

# Build unpacked extension to ./dist
npm run build

# Build ./dist and package chatgpt-docx-exporter-v1.0.0.zip
npm run package
```
