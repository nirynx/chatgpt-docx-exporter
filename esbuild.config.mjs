import esbuild from "esbuild";
import fs from "fs";
import path from "path";
import zlib from "zlib";
import JSZip from "jszip";

const ROOT = process.cwd();
const DIST_DIR = path.join(ROOT, "dist");
const ICONS_DIST = path.join(DIST_DIR, "icons");
const POPUP_DIST = path.join(DIST_DIR, "popup");
const ICONS_SRC = path.join(ROOT, "src", "assets", "icons");

function ensureDir(dir) {
  fs.mkdirSync(dir, { recursive: true });
}

// CRC32 for PNG chunk generation
const crcTable = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[n] = c >>> 0;
  }
  return table;
})();

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c = crcTable[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

function pngChunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length, 0);
  const typeBuf = Buffer.from(type, "ascii");
  const crcBuf = Buffer.alloc(4);
  const crcVal = crc32(Buffer.concat([typeBuf, data]));
  crcBuf.writeUInt32BE(crcVal, 0);
  return Buffer.concat([len, typeBuf, data, crcBuf]);
}

function createIconPng(size) {
  const raw = Buffer.alloc(size * (1 + size * 4));
  const rCorner = size * 0.22;

  for (let y = 0; y < size; y++) {
    const rowStart = y * (1 + size * 4);
    raw[rowStart] = 0; // filter none
    for (let x = 0; x < size; x++) {
      const px = rowStart + 1 + x * 4;
      // Signed distance to rounded rect
      const dx = Math.max(0, Math.abs(x + 0.5 - size / 2) - (size / 2 - rCorner));
      const dy = Math.max(0, Math.abs(y + 0.5 - size / 2) - (size / 2 - rCorner));
      const dist = Math.hypot(dx, dy) - rCorner;

      if (dist > 0.7) {
        raw[px] = 0;
        raw[px + 1] = 0;
        raw[px + 2] = 0;
        raw[px + 3] = 0;
        continue;
      }

      const alpha = dist < -0.5 ? 255 : Math.max(0, Math.min(255, Math.round((0.7 - dist) * 212)));
      // Gradient from ChatGPT emerald #10A37F to Word royal blue #1D4ED8
      const t = (x + y) / (2 * size);
      let r = Math.round(16 + (29 - 16) * t);
      let g = Math.round(163 + (78 - 163) * t);
      let b = Math.round(127 + (216 - 127) * t);

      // Draw crisp white 'W' monogram in center
      const nx = (x + 0.5) / size;
      const ny = (y + 0.5) / size;
      let isLetter = false;
      if (ny >= 0.28 && ny <= 0.72) {
        const stroke = 0.085;
        const progress = (ny - 0.28) / 0.44; // 0 at top, 1 at bottom
        // 4 strokes of 'W': (0.22->0.34), (0.34->0.50), (0.50->0.66), (0.66->0.78)
        const x1 = 0.21 + 0.14 * progress;
        const x2 = 0.50 - 0.15 * progress;
        const x3 = 0.50 + 0.15 * progress;
        const x4 = 0.79 - 0.14 * progress;
        if (
          Math.abs(nx - x1) < stroke ||
          Math.abs(nx - x2) < stroke * 0.85 ||
          Math.abs(nx - x3) < stroke * 0.85 ||
          Math.abs(nx - x4) < stroke
        ) {
          isLetter = true;
        }
      }

      if (isLetter) {
        r = 255;
        g = 255;
        b = 255;
      }

      raw[px] = r;
      raw[px + 1] = g;
      raw[px + 2] = b;
      raw[px + 3] = alpha;
    }
  }

  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(size, 0);
  ihdr.writeUInt32BE(size, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;

  const idat = zlib.deflateSync(raw, { level: 9 });
  return Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    pngChunk("IHDR", ihdr),
    pngChunk("IDAT", idat),
    pngChunk("IEND", Buffer.alloc(0)),
  ]);
}

function generateAndCopyIcons() {
  ensureDir(ICONS_SRC);
  ensureDir(ICONS_DIST);
  for (const size of [16, 32, 48, 128]) {
    const srcPath = path.join(ICONS_SRC, `icon${size}.png`);
    const distPath = path.join(ICONS_DIST, `icon${size}.png`);
    if (fs.existsSync(srcPath)) {
      fs.copyFileSync(srcPath, distPath);
    } else {
      const png = createIconPng(size);
      fs.writeFileSync(srcPath, png);
      fs.writeFileSync(distPath, png);
    }
  }
}

async function buildExtension() {
  fs.rmSync(DIST_DIR, { recursive: true, force: true });
  ensureDir(DIST_DIR);
  ensureDir(POPUP_DIST);

  generateAndCopyIcons();

  fs.copyFileSync(
    path.join(ROOT, "src", "manifest.json"),
    path.join(DIST_DIR, "manifest.json"),
  );
  fs.copyFileSync(
    path.join(ROOT, "src", "extension", "popup", "popup.html"),
    path.join(POPUP_DIST, "popup.html"),
  );
  fs.copyFileSync(
    path.join(ROOT, "src", "extension", "popup", "popup.css"),
    path.join(POPUP_DIST, "popup.css"),
  );

  await Promise.all([
    esbuild.build({
      entryPoints: [path.join(ROOT, "src", "extension", "content-script.ts")],
      bundle: true,
      format: "iife",
      target: ["chrome114", "edge114"],
      minify: true,
      sourcemap: false,
      outfile: path.join(DIST_DIR, "content-script.js"),
    }),
    esbuild.build({
      entryPoints: [path.join(ROOT, "src", "extension", "background.ts")],
      bundle: true,
      format: "iife",
      target: ["chrome114", "edge114"],
      minify: true,
      sourcemap: false,
      outfile: path.join(DIST_DIR, "background.js"),
    }),
    esbuild.build({
      entryPoints: [path.join(ROOT, "src", "extension", "popup", "popup.ts")],
      bundle: true,
      format: "iife",
      target: ["chrome114", "edge114"],
      minify: true,
      sourcemap: false,
      outfile: path.join(POPUP_DIST, "popup.js"),
    }),
  ]);

  console.log("Built unpacked extension in:", DIST_DIR);

  if (process.argv.includes("--zip")) {
    const zip = new JSZip();
    const addFolder = (dir, prefix = "") => {
      for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
        const full = path.join(dir, entry.name);
        const rel = prefix ? `${prefix}/${entry.name}` : entry.name;
        if (entry.isDirectory()) {
          addFolder(full, rel);
        } else {
          zip.file(rel, fs.readFileSync(full));
        }
      }
    };
    addFolder(DIST_DIR);
    const zipBuf = await zip.generateAsync({
      type: "nodebuffer",
      compression: "DEFLATE",
      compressionOptions: { level: 9 },
    });
    const zipPath = path.join(ROOT, "chatgpt-docx-exporter-v1.0.0.zip");
    fs.writeFileSync(zipPath, zipBuf);
    console.log("Packaged extension ZIP:", zipPath);
  }
}

buildExtension().catch((err) => {
  console.error(err);
  process.exit(1);
});
