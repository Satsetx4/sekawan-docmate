import type {
  AnalyticsEvent,
  AnalyticsEventType,
  DocMateSettings,
  DraftFeatureKey,
  HistoryItem,
  ThemeMode,
} from '@/types/docmate';

export const STORAGE_KEYS = {
  THEME: 'sekawan_docmate_theme',
  SETTINGS: 'sekawan_docmate_settings',
  HISTORY: 'sekawan_docmate_history',
  ANALYTICS: 'sekawan_docmate_analytics',
  DRAFT_PREFIX: 'sekawan_docmate_draft_',
  REOPEN_PAYLOAD: 'sekawan_docmate_reopen_payload',
} as const;

export const MAX_HISTORY_ITEMS = 40;
export const MAX_ANALYTICS_EVENTS = 100;

export const DEFAULT_SETTINGS: DocMateSettings = {
  apiKey: '',
  selectedModel: 'gemini-4-hydrogen',
  docxFont: 'Times New Roman',
  docxSpacing: 1.15,
  formulaDelimiter: ';',
  theme: 'dark',
  trackChangesDefault: false,
  autoFallbackModel: false,
  cachedModels: undefined,
};

function safeGetItem(key: string): string | null {
  try {
    if (typeof window === 'undefined' || !window.localStorage) return null;
    return window.localStorage.getItem(key);
  } catch {
    return null;
  }
}

function safeSetItem(key: string, value: string): boolean {
  try {
    if (typeof window === 'undefined' || !window.localStorage) return false;
    window.localStorage.setItem(key, value);
    return true;
  } catch {
    return false;
  }
}

function safeRemoveItem(key: string): void {
  try {
    if (typeof window === 'undefined' || !window.localStorage) return;
    window.localStorage.removeItem(key);
  } catch {
    // Ignore storage errors in restricted environments
  }
}

function safeParseJson<T>(raw: string | null, fallback: T): T {
  if (!raw) return fallback;
  try {
    return JSON.parse(raw) as T;
  } catch {
    return fallback;
  }
}

function generateId(prefix: string): string {
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    return `${prefix}_${crypto.randomUUID()}`;
  }
  return `${prefix}_${Date.now()}_${Math.random().toString(36).slice(2, 9)}`;
}

export function applyThemeToDocument(theme: ThemeMode): void {
  try {
    if (typeof document === 'undefined') return;
    const root = document.documentElement;
    root.dataset.theme = theme;
    root.classList.remove('dark', 'light');
    root.classList.add(theme);
    root.style.colorScheme = theme;
  } catch {
    // Ignore DOM errors during SSR/non-browser environments
  }
}

export function getTheme(): ThemeMode {
  const stored = safeGetItem(STORAGE_KEYS.THEME);
  if (stored === 'light' || stored === 'dark') {
    return stored;
  }
  const settings = getSettings();
  return settings.theme === 'light' ? 'light' : 'dark';
}

export function setTheme(theme: ThemeMode): ThemeMode {
  const normalized: ThemeMode = theme === 'light' ? 'light' : 'dark';
  safeSetItem(STORAGE_KEYS.THEME, normalized);
  const currentSettings = getSettings();
  if (currentSettings.theme !== normalized) {
    safeSetItem(
      STORAGE_KEYS.SETTINGS,
      JSON.stringify({ ...currentSettings, theme: normalized })
    );
  }
  applyThemeToDocument(normalized);
  return normalized;
}

export function getSettings(): DocMateSettings {
  const raw = safeGetItem(STORAGE_KEYS.SETTINGS);
  const parsed = safeParseJson<Partial<DocMateSettings>>(raw, {});
  const themeStored = safeGetItem(STORAGE_KEYS.THEME);
  const resolvedTheme: ThemeMode =
    themeStored === 'light' || themeStored === 'dark'
      ? themeStored
      : parsed.theme === 'light'
        ? 'light'
        : 'dark';

  return {
    ...DEFAULT_SETTINGS,
    ...parsed,
    apiKey: typeof parsed.apiKey === 'string' ? parsed.apiKey : '',
    selectedModel:
      typeof parsed.selectedModel === 'string' && parsed.selectedModel.trim()
        ? parsed.selectedModel
        : DEFAULT_SETTINGS.selectedModel,
    docxFont:
      parsed.docxFont === 'Arial' ||
      parsed.docxFont === 'Calibri' ||
      parsed.docxFont === 'Times New Roman'
        ? parsed.docxFont
        : DEFAULT_SETTINGS.docxFont,
    docxSpacing: parsed.docxSpacing === 1.5 ? 1.5 : 1.15,
    formulaDelimiter: parsed.formulaDelimiter === ',' ? ',' : ';',
    theme: resolvedTheme,
    trackChangesDefault: Boolean(parsed.trackChangesDefault),
    autoFallbackModel: Boolean(parsed.autoFallbackModel),
    cachedModels: Array.isArray(parsed.cachedModels) ? parsed.cachedModels : undefined,
  };
}

export function saveSettings(partial: Partial<DocMateSettings>): DocMateSettings {
  const next: DocMateSettings = {
    ...getSettings(),
    ...partial,
  };
  safeSetItem(STORAGE_KEYS.SETTINGS, JSON.stringify(next));
  if (partial.theme) {
    safeSetItem(STORAGE_KEYS.THEME, next.theme);
    applyThemeToDocument(next.theme);
  }
  return next;
}

export function getDraft<T>(feature: DraftFeatureKey): T | null {
  const raw = safeGetItem(`${STORAGE_KEYS.DRAFT_PREFIX}${feature}`);
  return safeParseJson<T | null>(raw, null);
}

export function saveDraft<T>(feature: DraftFeatureKey, data: T): void {
  try {
    safeSetItem(`${STORAGE_KEYS.DRAFT_PREFIX}${feature}`, JSON.stringify(data));
  } catch {
    // Ignore serialization errors
  }
}

export function clearDraft(feature: DraftFeatureKey): void {
  safeRemoveItem(`${STORAGE_KEYS.DRAFT_PREFIX}${feature}`);
}

export function getHistory(): HistoryItem[] {
  const raw = safeGetItem(STORAGE_KEYS.HISTORY);
  const parsed = safeParseJson<HistoryItem[]>(raw, []);
  return Array.isArray(parsed) ? parsed : [];
}

export function addHistoryItem(
  item: Omit<HistoryItem, 'id' | 'createdAt'>
): HistoryItem {
  const newItem: HistoryItem = {
    ...item,
    id: generateId('hist'),
    createdAt: new Date().toISOString(),
  };
  const existing = getHistory();
  const updated = [newItem, ...existing].slice(0, MAX_HISTORY_ITEMS);
  safeSetItem(STORAGE_KEYS.HISTORY, JSON.stringify(updated));
  return newItem;
}

export function deleteHistoryItem(id: string): HistoryItem[] {
  const updated = getHistory().filter((item) => item.id !== id);
  safeSetItem(STORAGE_KEYS.HISTORY, JSON.stringify(updated));
  return updated;
}

export function clearHistory(): void {
  safeSetItem(STORAGE_KEYS.HISTORY, JSON.stringify([]));
}

export function saveReopenPayload(item: HistoryItem): void {
  safeSetItem(STORAGE_KEYS.REOPEN_PAYLOAD, JSON.stringify(item));
}

export function consumeReopenPayload(): HistoryItem | null {
  const raw = safeGetItem(STORAGE_KEYS.REOPEN_PAYLOAD);
  if (!raw) return null;
  safeRemoveItem(STORAGE_KEYS.REOPEN_PAYLOAD);
  return safeParseJson<HistoryItem | null>(raw, null);
}

export function getAnalyticsEvents(): AnalyticsEvent[] {
  const raw = safeGetItem(STORAGE_KEYS.ANALYTICS);
  const parsed = safeParseJson<AnalyticsEvent[]>(raw, []);
  return Array.isArray(parsed) ? parsed : [];
}

export function trackEvent(
  type: AnalyticsEventType,
  label: string,
  page: string
): AnalyticsEvent {
  const event: AnalyticsEvent = {
    id: generateId('evt'),
    type,
    label,
    page,
    createdAt: new Date().toISOString(),
  };
  const existing = getAnalyticsEvents();
  const updated = [event, ...existing].slice(0, MAX_ANALYTICS_EVENTS);
  safeSetItem(STORAGE_KEYS.ANALYTICS, JSON.stringify(updated));
  return event;
}

export function resetAllDocMateData(): void {
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      const keysToDelete: string[] = [];
      for (let i = 0; i < window.localStorage.length; i += 1) {
        const k = window.localStorage.key(i);
        if (k && k.startsWith('sekawan_docmate_')) {
          keysToDelete.push(k);
        }
      }
      keysToDelete.forEach((k) => safeRemoveItem(k));
    }
  } catch {
    // Ignore storage enumeration errors
  }
  applyThemeToDocument('dark');
}
