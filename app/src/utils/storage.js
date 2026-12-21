import localforage from 'localforage';
import { parseExcelBuffer } from './parser';

const DATA_KEY = 'recaudacion_data_v11';
const MANIFEST_KEY = 'recaudacion_manifest_ts_v11';

const GITHUB_RAW_BASE = 'https://raw.githubusercontent.com/grupoprolider/Recaudacion-GPL/main/';

const isLocalhost = () =>
  typeof window !== 'undefined' &&
  (window.location.hostname === 'localhost' || window.location.hostname === '127.0.0.1');

// Safe IndexedDB wrappers with timeout so restricted mobile WebViews / Safari Private Mode never hang
const withTimeout = (promise, ms = 2500) =>
  Promise.race([
    promise,
    new Promise((_, reject) => setTimeout(() => reject(new Error('Storage timeout')), ms))
  ]);

const safeGetItem = async (key) => {
  try {
    return await withTimeout(localforage.getItem(key), 2500);
  } catch (_e) {
    return null;
  }
};

const safeSetItem = async (key, value) => {
  try {
    await withTimeout(localforage.setItem(key, value), 2500);
  } catch (_e) {
    // Ignore storage errors (e.g., Safari Private Mode / QuotaExceeded)
  }
};

const fetchWithTimeout = async (url, timeoutMs = 4500) => {
  const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
  const timer = controller ? setTimeout(() => controller.abort(), timeoutMs) : null;
  try {
    const res = await fetch(url, {
      cache: 'no-store',
      signal: controller ? controller.signal : undefined
    });
    return res;
  } finally {
    if (timer) clearTimeout(timer);
  }
};

export const mergeParsedData = (existingData, parsedData) => {
  const newData = [...existingData];

  parsedData.forEach(d => {
    const platform = d.subPlatform ? d.subPlatform : 'GLOBAL';
    const newItem = { ...d, platform };

    const existingIndex = newData.findIndex(item =>
      item.year === newItem.year &&
      item.month === newItem.month &&
      item.platform === newItem.platform
    );

    if (existingIndex >= 0) {
      const prev = newData[existingIndex];
      newData[existingIndex] = {
        ...newItem,
        daily: (newItem.daily && newItem.daily.length > 0) ? newItem.daily : (prev.daily || [])
      };
    } else {
      newData.push(newItem);
    }
  });

  return newData;
};

export const saveData = async (parsedData, _filename) => {
  const existingData = (await safeGetItem(DATA_KEY)) || [];
  const newData = mergeParsedData(existingData, parsedData);
  await safeSetItem(DATA_KEY, newData);
  return newData;
};

// Carga rápida desde un único JSON pre-procesado (~45 KB comprimido, sin parsear 13 Excel en el celular)
const fetchPreparsedBundle = async () => {
  const bust = Date.now();
  const candidates = isLocalhost()
    ? [`./data/parsed-data.json?t=${bust}`]
    : [
        `${GITHUB_RAW_BASE}app/public/data/parsed-data.json?t=${bust}`,
        `./data/parsed-data.json?t=${bust}`
      ];

  for (const url of candidates) {
    try {
      const res = await fetchWithTimeout(url, 4500);
      if (res.ok) {
        const json = await res.json();
        if (json && Array.isArray(json.data) && json.data.length > 0) {
          return {
            fingerprint: json.fingerprint || json.updatedAt || String(bust),
            data: json.data
          };
        }
      }
    } catch (_e) {
      // Try next candidate
    }
  }
  return null;
};

// Fallback si por algún motivo no existiera parsed-data.json: descarga desde ./data/ en paralelo
const fetchAndParseExcelFallback = async () => {
  const bust = Date.now();
  let files = ['TABLA ACUMULADOS.xlsx'];
  let fp = String(bust);

  try {
    const res = await fetchWithTimeout(`./data/manifest.json?t=${bust}`, 4000);
    if (res.ok) {
      const man = await res.json();
      if (Array.isArray(man.files) && man.files.length > 0) {
        files = man.files;
      }
      fp = man.fingerprint || man.updatedAt || fp;
    }
  } catch (_e) {
    // ignore
  }

  let combined = [];
  for (const name of files) {
    try {
      const res = await fetchWithTimeout(`./data/${encodeURIComponent(name)}?t=${bust}`, 6000);
      if (res.ok) {
        const buf = await res.arrayBuffer();
        const parsed = parseExcelBuffer(buf);
        combined = mergeParsedData(combined, parsed);
      }
    } catch (_e) {
      // ignore individual file error
    }
  }

  return combined.length > 0 ? { fingerprint: fp, data: combined } : null;
};

export const seedDefaultFiles = async (preserveUserUploads = false) => {
  const preparsed = await fetchPreparsedBundle();
  if (preparsed && preparsed.data.length > 0) {
    let finalData = preparsed.data;
    if (preserveUserUploads) {
      const existing = (await safeGetItem(DATA_KEY)) || [];
      finalData = mergeParsedData(existing, preparsed.data);
    }
    await safeSetItem(DATA_KEY, finalData);
    await safeSetItem(MANIFEST_KEY, preparsed.fingerprint);
    return finalData;
  }

  const fallback = await fetchAndParseExcelFallback();
  if (fallback && fallback.data.length > 0) {
    await safeSetItem(DATA_KEY, fallback.data);
    await safeSetItem(MANIFEST_KEY, fallback.fingerprint);
    return fallback.data;
  }

  return (await safeGetItem(DATA_KEY)) || [];
};

export const loadData = async () => {
  // 1. Intentar traer la última versión pre-procesada (1 sola petición liviana)
  const preparsed = await fetchPreparsedBundle();
  if (preparsed && preparsed.data.length > 0) {
    const storedFp = await safeGetItem(MANIFEST_KEY);
    if (preparsed.fingerprint !== storedFp) {
      await safeSetItem(DATA_KEY, preparsed.data);
      await safeSetItem(MANIFEST_KEY, preparsed.fingerprint);
      return preparsed.data;
    }
    const stored = await safeGetItem(DATA_KEY);
    if (Array.isArray(stored) && stored.length > 0) {
      return stored;
    }
    await safeSetItem(DATA_KEY, preparsed.data);
    return preparsed.data;
  }

  // 2. Si no hubo red, usar datos guardados en caché del teléfono
  const stored = await safeGetItem(DATA_KEY);
  if (Array.isArray(stored) && stored.length > 0) {
    return stored;
  }

  // 3. Último recurso: fallback a archivos Excel locales del sitio
  const fallback = await fetchAndParseExcelFallback();
  if (fallback && fallback.data.length > 0) {
    await safeSetItem(DATA_KEY, fallback.data);
    await safeSetItem(MANIFEST_KEY, fallback.fingerprint);
    return fallback.data;
  }

  return [];
};

export const clearData = async () => {
  await safeSetItem(DATA_KEY, []);
  await safeSetItem(MANIFEST_KEY, '');
};
