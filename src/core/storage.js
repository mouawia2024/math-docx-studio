const DB_NAME = 'math-docx-studio-db';
const DB_VERSION = 1;
const TEMPLATE_STORE = 'templates';
const PINNED_KEY = 'pinned-reference-template';

const HISTORY_STORAGE_KEY = 'math_docx_history_v1';
const SETTINGS_STORAGE_KEY = 'math_docx_settings_v1';
const MAX_HISTORY_ITEMS = 30;

export const DEFAULT_SETTINGS = {
  fontFamily: 'IRANSharp',
  bodyFontSizePt: 14,
  titleFontSizePt: 15,
  colorNumbersRed: true,
  isolateNumbersLTR: true,
  groupThousandsNBSP: true,
  protectYears: true,
  highlightExerciseLabels: true,
  convertFractionsToMath: true,
  normalizeEasternDigits: true,
  tableHeaderFill: 'E6F2F8',
  tableBorderColor: '334155',
  geminiApiKey: '',
  ocrLanguage: 'ara+fra',
  ocrPreprocess: true,
};

function openDB() {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB غير متاح في هذا المتصفح'));
      return;
    }
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(TEMPLATE_STORE)) {
        db.createObjectStore(TEMPLATE_STORE);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

export async function savePinnedTemplate({ name, size, buffer, summary }) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(TEMPLATE_STORE, 'readwrite');
    tx.objectStore(TEMPLATE_STORE).put(
      {
        name,
        size,
        buffer: buffer.slice(0),
        summary,
        savedAt: new Date().toISOString(),
      },
      PINNED_KEY
    );
    tx.oncomplete = () => resolve(true);
    tx.onerror = () => reject(tx.error);
  });
}

export async function loadPinnedTemplate() {
  try {
    const db = await openDB();
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(TEMPLATE_STORE, 'readonly');
      const req = tx.objectStore(TEMPLATE_STORE).get(PINNED_KEY);
      req.onsuccess = () => resolve(req.result || null);
      req.onerror = () => reject(req.error);
    });
  } catch {
    return null;
  }
}

export async function clearPinnedTemplate() {
  try {
    const db = await openDB();
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(TEMPLATE_STORE, 'readwrite');
      tx.objectStore(TEMPLATE_STORE).delete(PINNED_KEY);
      tx.oncomplete = () => resolve(true);
      tx.onerror = () => reject(tx.error);
    });
  } catch {
    return false;
  }
}

export function loadSettings() {
  try {
    const raw = localStorage.getItem(SETTINGS_STORAGE_KEY);
    if (!raw) return { ...DEFAULT_SETTINGS };
    const parsed = JSON.parse(raw);
    return { ...DEFAULT_SETTINGS, ...parsed };
  } catch {
    return { ...DEFAULT_SETTINGS };
  }
}

export function saveSettings(settings) {
  try {
    localStorage.setItem(SETTINGS_STORAGE_KEY, JSON.stringify({ ...DEFAULT_SETTINGS, ...settings }));
  } catch {
    // Ignore storage quota issues
  }
}

export function loadHistory() {
  try {
    const raw = localStorage.getItem(HISTORY_STORAGE_KEY);
    if (!raw) return [];
    const list = JSON.parse(raw);
    return Array.isArray(list) ? list : [];
  } catch {
    return [];
  }
}

export function addHistoryEntry(entry) {
  const list = loadHistory();
  const id = `ws_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
  const item = {
    id,
    title: (entry.title || 'ورقة رياضيات بدون عنوان').trim(),
    content: entry.content || '',
    filename: entry.filename || '',
    templateName: entry.templateName || 'modele_2025.docx',
    sourceType: entry.sourceType || 'text',
    stats: entry.stats || null,
    createdAt: new Date().toISOString(),
  };
  const next = [item, ...list.filter((h) => !(h.title === item.title && h.content === item.content))].slice(
    0,
    MAX_HISTORY_ITEMS
  );
  try {
    localStorage.setItem(HISTORY_STORAGE_KEY, JSON.stringify(next));
  } catch {
    // Trim older items if quota exceeded
    try {
      localStorage.setItem(HISTORY_STORAGE_KEY, JSON.stringify(next.slice(0, 10)));
    } catch {
      // Ignore
    }
  }
  return item;
}

export function deleteHistoryEntry(id) {
  const next = loadHistory().filter((item) => item.id !== id);
  try {
    localStorage.setItem(HISTORY_STORAGE_KEY, JSON.stringify(next));
  } catch {
    // Ignore
  }
  return next;
}

export function clearHistory() {
  try {
    localStorage.removeItem(HISTORY_STORAGE_KEY);
  } catch {
    // Ignore
  }
}
