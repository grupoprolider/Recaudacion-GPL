import fs from 'fs';
import path from 'path';
import crypto from 'crypto';
import { fileURLToPath } from 'url';
import { parseExcelBuffer } from './src/utils/parser.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const rootDir = path.resolve(__dirname, '..');
const publicDir = path.resolve(__dirname, 'public');
const dataDir = path.resolve(publicDir, 'data');

if (!fs.existsSync(dataDir)) {
  fs.mkdirSync(dataDir, { recursive: true });
}

// 1. Copy LOGO-gpl.png if present in root
const logoSrc = path.join(rootDir, 'LOGO-gpl.png');
const logoDest = path.join(publicDir, 'logo-gpl.png');
if (fs.existsSync(logoSrc)) {
  fs.copyFileSync(logoSrc, logoDest);
}

// 2. Copy all .xlsx and .xls files from rootDir to public/data/
const isExcel = (f) => (f.toLowerCase().endsWith('.xlsx') || f.toLowerCase().endsWith('.xls')) && !f.startsWith('~$');

const rootFiles = fs.readdirSync(rootDir);
rootFiles.forEach(file => {
  if (isExcel(file)) {
    fs.copyFileSync(path.join(rootDir, file), path.join(dataDir, file));
  }
});

// 3. Generate manifest.json of all Excel files in public/data/ with content hashes
const dataFiles = fs.readdirSync(dataDir).filter(isExcel);

dataFiles.sort((a, b) => {
  const aIsAcum = a.toUpperCase().includes('ACUMULADO') ? 0 : 1;
  const bIsAcum = b.toUpperCase().includes('ACUMULADO') ? 0 : 1;
  if (aIsAcum !== bIsAcum) return aIsAcum - bIsAcum;
  return a.localeCompare(b);
});

const fileHashes = {};
dataFiles.forEach(file => {
  const buf = fs.readFileSync(path.join(dataDir, file));
  fileHashes[file] = crypto.createHash('sha1').update(buf).digest('hex').slice(0, 12);
});

const manifestPath = path.join(dataDir, 'manifest.json');
let prevHashes = {};
let prevUpdatedAt = null;
if (fs.existsSync(manifestPath)) {
  try {
    const prev = JSON.parse(fs.readFileSync(manifestPath, 'utf8'));
    prevHashes = prev.hashes || {};
    prevUpdatedAt = prev.updatedAt || null;
  } catch (_e) {
    // ignore
  }
}

const hashesChanged = JSON.stringify(fileHashes) !== JSON.stringify(prevHashes);
const updatedAt = hashesChanged || !prevUpdatedAt ? new Date().toISOString() : prevUpdatedAt;
const fingerprint = dataFiles.map(f => `${f}:${fileHashes[f]}`).join('|');

fs.writeFileSync(
  manifestPath,
  JSON.stringify({ updatedAt, fingerprint, files: dataFiles, hashes: fileHashes }, null, 2)
);

// 4. Pre-parse all Excel files into a single lightweight JSON for instant mobile loading
let combined = [];
for (const file of dataFiles) {
  try {
    const buf = fs.readFileSync(path.join(dataDir, file));
    const arrayBuffer = buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
    const parsed = parseExcelBuffer(arrayBuffer);

    parsed.forEach(d => {
      const platform = d.subPlatform ? d.subPlatform : 'GLOBAL';
      const newItem = { ...d, platform };
      const existingIndex = combined.findIndex(item =>
        item.year === newItem.year &&
        item.month === newItem.month &&
        item.platform === newItem.platform
      );
      if (existingIndex >= 0) {
        const prev = combined[existingIndex];
        combined[existingIndex] = {
          ...newItem,
          daily: (newItem.daily && newItem.daily.length > 0) ? newItem.daily : (prev.daily || [])
        };
      } else {
        combined.push(newItem);
      }
    });
  } catch (err) {
    console.warn(`Aviso: no se pudo pre-procesar ${file}:`, err.message);
  }
}

const parsedPath = path.join(dataDir, 'parsed-data.json');
fs.writeFileSync(
  parsedPath,
  JSON.stringify({ updatedAt, fingerprint, files: dataFiles, data: combined })
);

console.log(`Datos sincronizados para web/GitHub: ${dataFiles.length} planillas -> ${combined.length} registros pre-procesados.`);
