let workerPromise = null;

const OCR_TARGET_LEN = 6;
const OCR_MIN_LEN = 4;
const OCR_GLYPH_BOX = 64;
const OCR_FUZZY_TOLERANCE = 1.5;
const OCR_GLYPH_MAP_KEY = "ocrGlyphMap";
const OCR_GLYPH_MAP_MAX = 800;

// Portal captcha SVG: one <path> per glyph in code order (positions are
// scrambled, so document order — not left-to-right — pairs glyphs to code
// characters) plus strike-through paths with fill="none".
export function extractGlyphPaths(svgString) {
  const tags = String(svgString || "").match(/<path\b[^>]*>/g) || [];
  const glyphs = [];
  for (const tag of tags) {
    const d = /d="([^"]+)"/.exec(tag)?.[1] || "";
    if (!d || /fill="none"/.test(tag)) {
      continue;
    }
    glyphs.push(d);
  }
  return glyphs;
}

export function parseGlyphPoints(d) {
  const parts = String(d || "").split(/(?=[MmLlQqCcZz])/);
  let cx = 0;
  let cy = 0;
  const points = [];
  const tokens = [];
  for (const part of parts) {
    if (!part) {
      continue;
    }
    const cmd = part[0];
    const up = cmd.toUpperCase();
    if (!"MLQCZ".includes(up)) {
      return null;
    }
    if (up === "Z") {
      tokens.push({ cmd: "Z", nums: [] });
      continue;
    }
    const size = up === "M" || up === "L" ? 2 : up === "Q" ? 4 : 6;
    const nums = (part.slice(1).match(/-?\d*\.?\d+(?:e-?\d+)?/gi) || []).map(Number);
    if (!nums.length || nums.length % size !== 0 || nums.some((v) => !Number.isFinite(v))) {
      return null;
    }
    const rel = cmd !== up;
    const abs = [];
    for (let i = 0; i < nums.length; i += 2) {
      const x = rel ? cx + nums[i] : nums[i];
      const y = rel ? cy + nums[i + 1] : nums[i + 1];
      abs.push(x, y);
      points.push([x, y]);
    }
    cx = abs[abs.length - 2];
    cy = abs[abs.length - 1];
    tokens.push({ cmd: up, nums: abs });
  }
  if (!points.length) {
    return null;
  }
  return { points, tokens };
}

export function fnv1a(str) {
  let h = 0x811c9dc5;
  for (let i = 0; i < str.length; i += 1) {
    h ^= str.charCodeAt(i);
    h = Math.imul(h, 0x01000193) >>> 0;
  }
  return h.toString(16).padStart(8, "0");
}

// Translation + uniform-scale normalization: identical glyph templates at any
// position/size hash alike. Returns { fp, pts } with integer points for fuzzy
// comparison, or null for degenerate/unparsed paths.
export function normalizeGlyph(d) {
  const parsed = parseGlyphPoints(d);
  if (!parsed) {
    return null;
  }
  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;
  for (const [x, y] of parsed.points) {
    if (x < minX) minX = x;
    if (y < minY) minY = y;
    if (x > maxX) maxX = x;
    if (y > maxY) maxY = y;
  }
  const span = Math.max(maxX - minX, maxY - minY);
  if (!(span > 0)) {
    return null;
  }
  const scale = OCR_GLYPH_BOX / span;
  const streams = [];
  const pts = [];
  for (const tok of parsed.tokens) {
    if (tok.cmd === "Z") {
      streams.push("Z");
      continue;
    }
    const out = [];
    for (let i = 0; i < tok.nums.length; i += 2) {
      const nx = Math.round((tok.nums[i] - minX) * scale);
      const ny = Math.round((tok.nums[i + 1] - minY) * scale);
      out.push(nx, ny);
      pts.push(nx, ny);
    }
    streams.push(tok.cmd + out.join(","));
  }
  return { fp: fnv1a(streams.join(" ")), pts };
}

export function glyphPointsClose(a, b) {
  if (!Array.isArray(a) || !Array.isArray(b) || a.length !== b.length || !a.length) {
    return false;
  }
  let total = 0;
  for (let i = 0; i < a.length; i += 1) {
    total += Math.abs(a[i] - b[i]);
  }
  return total / a.length <= OCR_FUZZY_TOLERANCE;
}

// Pairs document-order glyphs to code characters; null on any mismatch so a
// wrong pairing can never poison the learned map.
export function pairGlyphsToCode(svgString, code) {
  const glyphs = extractGlyphPaths(svgString);
  const chars = String(code || "").toUpperCase();
  if (glyphs.length !== chars.length || !glyphs.length) {
    return null;
  }
  const pairs = [];
  for (let i = 0; i < glyphs.length; i += 1) {
    const norm = normalizeGlyph(glyphs[i]);
    if (!norm) {
      return null;
    }
    pairs.push({ fp: norm.fp, pts: norm.pts, ch: chars[i] });
  }
  return pairs;
}

import { OCR_SEED_MAP } from "./ocr-seed.js";

async function loadGlyphMap() {
  let merged = {};
  try {
    if (OCR_SEED_MAP && typeof OCR_SEED_MAP === "object") {
      for (const [fp, entry] of Object.entries(OCR_SEED_MAP)) {
        merged[fp] = {
          chars: { ...(entry?.chars || {}) },
          pts: Array.isArray(entry?.pts) ? entry.pts.slice() : [],
          n: Number(entry?.n) || 0
        };
      }
    }
    const { [OCR_GLYPH_MAP_KEY]: stored } = await chrome.storage.local.get({ [OCR_GLYPH_MAP_KEY]: {} });
    if (stored && typeof stored === "object") {
      for (const [fp, entry] of Object.entries(stored)) {
        const base = merged[fp] || { chars: {}, pts: [], n: 0 };
        const chars = { ...base.chars };
        for (const [ch, count] of Object.entries(entry?.chars || {})) {
          chars[ch] = (chars[ch] || 0) + Number(count || 0);
        }
        merged[fp] = {
          chars,
          pts: Array.isArray(entry?.pts) && entry.pts.length ? entry.pts : base.pts,
          n: base.n + (Number(entry?.n) || 0)
        };
      }
    }
  } catch (e) {
    // Storage failure still leaves the seed base usable.
  }
  return merged;
}

function lookupGlyph(map, fp, pts) {
  const exact = map[fp];
  if (exact) {
    return exact;
  }
  for (const key of Object.keys(map)) {
    if (glyphPointsClose(map[key]?.pts, pts)) {
      return map[key];
    }
  }
  return null;
}

function trustedChar(entry) {
  if (!entry || !entry.chars || typeof entry.chars !== "object") {
    return "";
  }
  const chars = Object.keys(entry.chars);
  return chars.length === 1 ? chars[0] : "";
}

export async function learnCaptchaSample(svgString, code) {
  try {
    const pairs = pairGlyphsToCode(svgString, code);
    if (!pairs) {
      return false;
    }
    const map = await loadGlyphMap();
    for (const p of pairs) {
      let entry = map[p.fp];
      if (!entry) {
        entry = { chars: {}, pts: p.pts, n: 0 };
        map[p.fp] = entry;
      }
      entry.chars[p.ch] = (entry.chars[p.ch] || 0) + 1;
      entry.n += 1;
    }
    while (Object.keys(map).length > OCR_GLYPH_MAP_MAX) {
      delete map[Object.keys(map)[0]];
    }
    await chrome.storage.local.set({ [OCR_GLYPH_MAP_KEY]: map });
    return true;
  } catch (e) {
    return false;
  }
}

// Fingerprint suggestion: all glyphs recognized from pure single-char history.
// Abstains ('') on any unknown/impure/unparsed glyph — Tesseract stays fallback.
export async function suggestCaptchaFingerprint(svgString) {
  try {
    const glyphs = extractGlyphPaths(svgString);
    if (glyphs.length !== OCR_TARGET_LEN) {
      return "";
    }
    const map = await loadGlyphMap();
    let out = "";
    for (const d of glyphs) {
      const norm = normalizeGlyph(d);
      if (!norm) {
        return "";
      }
      const ch = trustedChar(lookupGlyph(map, norm.fp, norm.pts));
      if (!ch) {
        return "";
      }
      out += ch;
    }
    return out.length === OCR_TARGET_LEN ? out : "";
  } catch (e) {
    return "";
  }
}

export async function suggestCaptchaText(svgString) {
  // Fingerprint matching stays OFF: leave-one-out over real solves showed
  // zero exact cross-render hits and fuzzy hits confidently wrong (portal
  // jitters every render, so same-char distance overlaps different-char
  // distance). Tesseract-only suggestion until templates prove stable.
  try {
    if (!svgString || typeof globalThis.Tesseract === "undefined") {
      return "";
    }
    const worker = await getWorkerOnce();
    if (!worker) {
      return "";
    }
    await worker.setParameters({
      tessedit_pageseg_mode: "8",
      tessedit_char_whitelist: "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789"
    });
    // Pass 1: strike-line removal + balanced threshold (best for 3D-block font).
    const first = await recognizeCanvas(worker, preprocessCaptcha(svgString, 165));
    const firstText = cleanOcrText(first);
    if (firstText.length === OCR_TARGET_LEN) {
      return firstText;
    }
    // Pass 2: stronger threshold + single-line mode for survivors of heavy strikes.
    await worker.setParameters({
      tessedit_pageseg_mode: "7",
      tessedit_char_whitelist: "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789"
    });
    const second = await recognizeCanvas(worker, preprocessCaptcha(svgString, 195));
    const secondText = cleanOcrText(second);
    const best = secondText.length === OCR_TARGET_LEN
      ? secondText
      : (firstText.length >= secondText.length ? firstText : secondText);
    return best.length >= OCR_MIN_LEN ? best : "";
  } catch (e) {
    workerPromise = null;
    return "";
  }
}

function cleanOcrText(value) {
  return String(value || "").toUpperCase().replace(/[^A-Z0-9]/g, "").slice(0, OCR_TARGET_LEN);
}

async function recognizeCanvas(worker, canvasPromise) {
  const canvas = await canvasPromise;
  const { data } = await worker.recognize(canvas);
  return data?.text || "";
}

async function getWorkerOnce() {
  try {
    if (workerPromise) {
      return await workerPromise;
    }
    const Tesseract = globalThis.Tesseract;
    const base = globalThis.chrome?.runtime?.getURL
      ? globalThis.chrome.runtime.getURL("src/vendor/tesseract").replace(/\/$/, "")
      : "src/vendor/tesseract";
    // OEM 1 = LSTM only; Dawg dictionaries disabled — captchas are random
    // strings, dictionary correction only corrupts them. These load_* flags are
    // init-only, so they must go in the 4th (config) argument.
    workerPromise = Tesseract.createWorker("eng", 1, {
      workerPath: `${base}/worker.min.js`,
      corePath: `${base}/tesseract-core`,
      langPath: `${base}/lang`,
      workerBlobURL: false,
      gzip: true
    }, {
      load_system_dawg: "0",
      load_freq_dawg: "0",
      load_number_dawg: "0"
    });
    return await workerPromise;
  } catch (e) {
    workerPromise = null;
    return null;
  }
}

// Portal captcha SVG: one <path> per glyph (colored fill) plus 2 strike-through
// <path> elements with fill="none". Glyph paths never use fill="none".
function stripStrikePaths(svgString) {
  return String(svgString || "").replace(/<path\b(?=[^>]*fill="none")[^>]*>/g, "");
}

// Grayscale -> threshold -> strike-line removal -> 1px dilation -> 4x upscale
// with quiet-zone padding. The portal captcha uses thin 3D-block glyphs crossed
// by 2 long near-horizontal strike lines; without removing those lines
// Tesseract merges/splits glyphs (e.g. HTBA8N reads as HPBA).
function preprocessCaptcha(svgString, threshold) {
  return rasterizeSvg(stripStrikePaths(svgString), 4).then((canvas) => {
    const ctx = canvas.getContext("2d", { willReadFrequently: true });
    const width = canvas.width;
    const height = canvas.height;
    const image = ctx.getImageData(0, 0, width, height);
    const d = image.data;
    const dark = new Uint8Array(width * height);
    for (let i = 0; i < dark.length; i += 1) {
      const r = d[i * 4];
      const g = d[i * 4 + 1];
      const b = d[i * 4 + 2];
      dark[i] = (r + g + b) / 3 < threshold ? 1 : 0;
    }
    removeStrikeLines(dark, width, height);
    dilateOnce(dark, width, height);
    const pad = 12;
    const out = document.createElement("canvas");
    out.width = width + pad * 2;
    out.height = height + pad * 2;
    const octx = out.getContext("2d");
    octx.fillStyle = "#ffffff";
    octx.fillRect(0, 0, out.width, out.height);
    const outImage = octx.createImageData(width, height);
    for (let i = 0; i < dark.length; i += 1) {
      const v = dark[i] ? 0 : 255;
      outImage.data[i * 4] = v;
      outImage.data[i * 4 + 1] = v;
      outImage.data[i * 4 + 2] = v;
      outImage.data[i * 4 + 3] = 255;
    }
    octx.putImageData(outImage, pad, pad);
    return out;
  });
}

// Whiten rows that are mostly dark across most of the width: those are the
// strike lines, not glyph strokes (glyphs are vertical/diagonal and never fill
// a full row at this scale).
function removeStrikeLines(dark, width, height) {
  for (let y = 0; y < height; y += 1) {
    let count = 0;
    const row = y * width;
    for (let x = 0; x < width; x += 1) {
      count += dark[row + x];
    }
    if (count > width * 0.45) {
      for (let x = 0; x < width; x += 1) {
        dark[row + x] = 0;
      }
    }
  }
}

// 3x3 max-filter: re-thickens thin glyph strokes broken by thresholding so
// characters like 8/B and T/P stay distinguishable.
function dilateOnce(dark, width, height) {
  const copy = Uint8Array.from(dark);
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      if (copy[y * width + x]) {
        continue;
      }
      let hit = false;
      for (let dy = -1; dy <= 1 && !hit; dy += 1) {
        for (let dx = -1; dx <= 1; dx += 1) {
          const nx = x + dx;
          const ny = y + dy;
          if (nx >= 0 && ny >= 0 && nx < width && ny < height && copy[ny * width + nx]) {
            hit = true;
            break;
          }
        }
      }
      if (hit) {
        dark[y * width + x] = 1;
      }
    }
  }
}

function rasterizeSvg(svgString, scale) {
  return new Promise((resolve, reject) => {
    try {
      const blob = new Blob([svgString], { type: "image/svg+xml;charset=utf-8" });
      const url = URL.createObjectURL(blob);
      const img = new Image();
      img.onload = () => {
        try {
          const width = Math.max(1, Math.round((img.naturalWidth || 200) * scale));
          const height = Math.max(1, Math.round((img.naturalHeight || 40) * scale));
          const canvas = document.createElement("canvas");
          canvas.width = width;
          canvas.height = height;
          const ctx = canvas.getContext("2d");
          ctx.fillStyle = "#ffffff";
          ctx.fillRect(0, 0, width, height);
          ctx.imageSmoothingEnabled = false;
          ctx.drawImage(img, 0, 0, width, height);
          URL.revokeObjectURL(url);
          resolve(canvas);
        } catch (err) {
          URL.revokeObjectURL(url);
          reject(err);
        }
      };
      img.onerror = (err) => {
        URL.revokeObjectURL(url);
        reject(err instanceof Error ? err : new Error("Không đọc được ảnh captcha"));
      };
      img.src = url;
    } catch (err) {
      reject(err);
    }
  });
}
