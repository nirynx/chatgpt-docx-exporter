<div align="center">
  <img src="src/assets/icons/icon128.png" width="96" alt="ChatGPT to Word (.docx) Exporter Icon" />
  <h1>ChatGPT to Word (<code>.docx</code>) Exporter</h1>
  <p>
    <strong>Export full ChatGPT conversations or individual messages into clean, publication-ready Microsoft Word documents.</strong><br />
    Native editable Word equations (OMML) • Preserved images • Editable tables • Syntax-highlighted code blocks
  </p>

  <p>
    <img src="https://img.shields.io/badge/Manifest-V3-2563EB?style=for-the-badge&logo=googlechrome&logoColor=white" alt="Manifest V3" />
    <img src="https://img.shields.io/badge/Browsers-Chrome%20%7C%20Brave-0F766E?style=for-the-badge&logo=brave&logoColor=white" alt="Chrome & Brave" />
    <img src="https://img.shields.io/badge/TypeScript-5.x-3178C6?style=for-the-badge&logo=typescript&logoColor=white" alt="TypeScript" />
    <img src="https://img.shields.io/badge/Equations-Native%20OMML-7C3AED?style=for-the-badge" alt="Native Word OMML" />
  </p>

  <p>
    <a href="#-key-features">Features</a> •
    <a href="#-installation">Installation</a> •
    <a href="#-export-settings">Settings</a> •
    <a href="#-project-architecture">Architecture</a> •
    <a href="#-development--testing">Development</a>
  </p>
</div>

---

## ✨ Key Features

- **📄 Full Conversation Export**  
  Click **Export `.docx`** in the ChatGPT header (or from the extension popup) to export the entire conversation in chronological order. Automatically performs a non-destructive scroll sweep on long or virtualized threads so off-screen turns aren't missed.
- **💬 Individual Message Export**  
  Click the Word export button on any **User** or **Assistant** message to save just that message as its own standalone `.docx` file.
- **∑ Native Microsoft Word Equations (OMML)**  
  - Extracts LaTeX & MathML directly from ChatGPT's KaTeX DOM (plus raw `$...$`, `$$...$$`, `\(...\)`, and `\[...\]` in user prompts while safely ignoring currency like `$50`).
  - Converts inline and display math—fractions, roots, summations, products, integrals, limits, matrices, determinants, `cases`, `aligned` blocks, accents (`\hat`, `\vec`, `\bar`, `\tilde`), binomials, overbrace/underbrace, and Greek symbols—into **native editable Office Math (`<m:oMath>` / `<m:oMathPara>`)**.
  - Falls back to a crisp **3× DPI transparent PNG** for rare unsupported macros—never dumping raw LaTeX source into your document.
- **🖼️ High-Fidelity Image Preservation**  
  - Captures uploaded images, DALL·E / GPT-4o generated images, captioned figures, and inline SVG diagrams.
  - Fetches authenticated same-origin and `oaiusercontent.com` assets with deduplicated caching, preserves aspect ratios, keeps PNG/JPEG/GIF/BMP uncompressed, and transcodes WebP/AVIF/SVG to lossless PNG.
  - Inserts a clear `[Image unavailable: ...]` placeholder if a signed URL has expired rather than silently dropping it.
- **📝 Rich Text, Editable Tables & Code Blocks**  
  - Preserves H1–H6 headings, bold, italic, underline, strikethrough, superscript/subscript, inline code, blockquotes, horizontal rules, hyperlinks, web citations, nested bullet/numbered lists, Unicode symbols, and emojis.
  - Converts HTML tables into **real editable Word tables** with proportional column widths, repeating headers, cell alignment, and inline math.
  - Formats code blocks with language labels, preserved indentation/tabs, syntax highlighting, and **Light** or **Dark** themes.

---

## 🚀 Installation

### Option A: From GitHub Releases *(Recommended — No Node.js Required)*

1. Download `chatgpt-docx-exporter-v1.0.0.zip` from [**Releases**](https://github.com/nirynx/chatgpt-docx-exporter/releases) and extract it to a permanent folder.
2. Open your browser's extensions page:
   - **Google Chrome:** `chrome://extensions`
   - **Brave:** `brave://extensions`
3. Enable **Developer mode** (toggle in the top-right corner).
4. Click **Load unpacked** and select the extracted folder (containing `manifest.json`).
5. Open or refresh [`chatgpt.com`](https://chatgpt.com) — you're ready to export!

*(Tip: Pin **ChatGPT to Word (.docx) Exporter** from the extensions toolbar menu for quick access to settings.)*

### Option B: Build from Source

```bash
git clone https://github.com/nirynx/chatgpt-docx-exporter.git
cd chatgpt-docx-exporter
npm install
npm run build
```

Then load the generated `dist/` folder via **Load unpacked** in `chrome://extensions` or `brave://extensions`.

---

## ⚙️ Export Settings

Click the extension icon in your browser toolbar to customize:

| Setting | Options |
| :--- | :--- |
| **Message Filters** | Include/exclude User messages and Assistant responses |
| **Rich Content** | Toggle Images, Code blocks, Timestamps, and Message separators |
| **Document Style** | `Academic / Technical`, `Modern Clean`, or `Compact Reference` |
| **Code Block Theme** | `Light` (print-friendly) or `Dark` (IDE slate) |

---

## 🏗️ Project Architecture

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

## 🛠️ Development & Testing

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

---

## 📌 Notes & Limitations

- **Expired Image URLs:** ChatGPT uses time-limited signed URLs (`files.oaiusercontent.com`) for older sessions. If an image has expired before export, a clear `[Image unavailable: ...]` notice is inserted instead of failing silently.
- **Unloaded Deep History:** The extension exports the currently loaded conversation and scrolls through all virtualized turns within it; it does not call undocumented ChatGPT backend APIs.
- **Custom TeX Macros:** Standard LaTeX, AMS math (`aligned`, `cases`, `pmatrix`, `bmatrix`, `vmatrix`), and KaTeX macros convert to native Word OMML. Rare unsupported macros automatically render via the high-DPI transparent PNG fallback.
