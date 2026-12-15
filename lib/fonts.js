'use strict';

// Lightweight helpers shared by the extension host and the renderer. Kept separate so the extension host
// does not need to load the whole OOXML renderer (which runs in a worker thread).
const fs = require('fs');
const os = require('os');
const path = require('path');

/** Escapes a value for use inside a single-quoted CSS string (e.g. font-family:'...'). */
function cssString(s) {
  return String(s).replace(/[\\'"<>&\n\r]/g, ' ');
}

function parseFontFilenameMeta(fileName) {
  const base = path.basename(fileName, path.extname(fileName));
  const parts = base.split(/[-_]/);
  const suffixRaw = parts.length > 1 ? parts.slice(1).join('') : '';
  const suffix = suffixRaw.toLowerCase();

  let style = suffix.includes('italic') || suffix.includes('oblique') ? 'italic' : 'normal';
  let weight = 400;
  if (suffix.includes('thin') || suffix.includes('hairline')) weight = 100;
  else if (suffix.includes('extralight') || suffix.includes('ultralight')) weight = 200;
  else if (suffix.includes('light')) weight = 300;
  else if (suffix.includes('medium')) weight = 500;
  else if (suffix.includes('semibold') || suffix.includes('demibold')) weight = 600;
  else if (suffix.includes('extrabold') || suffix.includes('ultrabold')) weight = 800;
  else if (suffix.includes('black') || suffix.includes('heavy')) weight = 900;
  else if (suffix.includes('bold')) weight = 700;

  // Turn PascalCase/CamelCase stem like "IBMPlexSans" into "IBM Plex Sans"
  const stem = parts[0]
    .replace(/([a-z])([A-Z])/g, '$1 $2')
    .replace(/([A-Z]+)([A-Z][a-z])/g, '$1 $2')
    .replace(/\s+/g, ' ')
    .trim();

  return { family: stem, weight, style };
}

/**
 * Cross-platform user font discovery (Windows user fonts, macOS ~/Library/Fonts, Linux ~/.local/share/fonts).
 * Also loads standard DejaVu fallback from system Windows Fonts if present.
 */
function getLocalFonts() {
  const results = [];
  const seen = new Set();
  const userDirs = [];

  if (process.platform === 'win32') {
    if (process.env.LOCALAPPDATA) {
      userDirs.push(path.join(process.env.LOCALAPPDATA, 'Microsoft', 'Windows', 'Fonts'));
    }
  } else if (process.platform === 'darwin') {
    userDirs.push(path.join(os.homedir(), 'Library', 'Fonts'));
  } else {
    userDirs.push(path.join(os.homedir(), '.local', 'share', 'fonts'));
    userDirs.push(path.join(os.homedir(), '.fonts'));
  }

  const scanDir = (dir, filterFn = null) => {
    if (!dir || !fs.existsSync(dir)) return;
    let entries;
    try {
      entries = fs.readdirSync(dir, { withFileTypes: true });
    } catch {
      return;
    }
    for (const entry of entries) {
      const full = path.join(dir, entry.name);
      if (entry.isDirectory()) {
        scanDir(full, filterFn);
        continue;
      }
      if (!/\.(ttf|otf|woff2)$/i.test(entry.name)) continue;
      if (filterFn && !filterFn(entry.name)) continue;
      const meta = parseFontFilenameMeta(entry.name);
      if (!meta.family) continue;
      const key = `${meta.family.toLowerCase()}|${meta.weight}|${meta.style}`;
      if (!seen.has(key)) {
        seen.add(key);
        results.push({
          family: meta.family,
          weight: meta.weight,
          style: meta.style,
          filePath: full,
        });
      }
    }
  };

  for (const d of userDirs) scanDir(d);

  // Office cloud fonts (Aptos, the default since Word 2024, and others): downloaded by Office into its own
  // cache with numeric file names, one folder per family; weight and style come from the font's OS/2 table
  if (process.platform === 'win32' && process.env.LOCALAPPDATA) {
    const cloudRoot = path.join(process.env.LOCALAPPDATA, 'Microsoft', 'FontCache', '4', 'CloudFonts');
    let families = [];
    try {
      families = fs.readdirSync(cloudRoot, { withFileTypes: true }).filter((e) => e.isDirectory());
    } catch {
      families = [];
    }
    for (const fam of families) {
      const dir = path.join(cloudRoot, fam.name);
      let files = [];
      try {
        files = fs.readdirSync(dir).filter((f) => /\.(ttf|otf)$/i.test(f));
      } catch {
        continue;
      }
      for (const f of files) {
        const full = path.join(dir, f);
        const meta = readOs2Meta(full);
        if (!meta) continue;
        const key = `${fam.name.toLowerCase()}|${meta.weight}|${meta.style}`;
        if (seen.has(key)) continue;
        seen.add(key);
        results.push({ family: fam.name, weight: meta.weight, style: meta.style, filePath: full });
      }
    }
  }
  if (process.platform === 'win32' && process.env.WINDIR) {
    scanDir(path.join(process.env.WINDIR, 'Fonts'), (fn) => /^(IBMPlex|DejaVu)/i.test(fn));
  }

  return results;
}

/** Weight (usWeightClass) and italic flag of a TrueType/OpenType file, reading only its table directory and OS/2. */
function readOs2Meta(filePath) {
  let fd;
  try {
    fd = fs.openSync(filePath, 'r');
    const head = Buffer.alloc(12);
    fs.readSync(fd, head, 0, 12, 0);
    const numTables = head.readUInt16BE(4);
    if (!numTables || numTables > 200) return null;
    const dir = Buffer.alloc(numTables * 16);
    fs.readSync(fd, dir, 0, dir.length, 12);
    for (let i = 0; i < numTables; i++) {
      if (dir.toString('latin1', i * 16, i * 16 + 4) !== 'OS/2') continue;
      const offset = dir.readUInt32BE(i * 16 + 8);
      const os2 = Buffer.alloc(64);
      fs.readSync(fd, os2, 0, 64, offset);
      const weight = Math.min(900, Math.max(100, Math.round(os2.readUInt16BE(4) / 100) * 100 || 400));
      const italic = (os2.readUInt16BE(62) & 1) === 1;
      return { weight, style: italic ? 'italic' : 'normal' };
    }
    return null;
  } catch {
    return null;
  } finally {
    if (fd !== undefined) {
      try {
        fs.closeSync(fd);
      } catch {
        // ignore
      }
    }
  }
}

module.exports = { cssString, getLocalFonts, parseFontFilenameMeta, readOs2Meta };
