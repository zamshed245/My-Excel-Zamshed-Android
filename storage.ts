import type { WorkbookData } from './types';
import { createSeedWorkbooks } from './templates';

const WORKBOOKS_KEY = 'my_excel_zamshed_workbooks_v1';
const RECOVERY_KEY = 'my_excel_zamshed_recovery_v1';
const THEME_KEY = 'my_excel_zamshed_theme_v1';

export function loadWorkbooks(): WorkbookData[] {
  try {
    const raw = localStorage.getItem(WORKBOOKS_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as WorkbookData[];
      if (Array.isArray(parsed) && parsed.length > 0) return parsed;
    }
  } catch {
    // Corrupted storage falls back to seeded examples
  }
  const seeded = createSeedWorkbooks();
  saveWorkbooks(seeded);
  return seeded;
}

export function saveWorkbooks(workbooks: WorkbookData[]): boolean {
  try {
    localStorage.setItem(WORKBOOKS_KEY, JSON.stringify(workbooks));
    return true;
  } catch {
    return false;
  }
}

export function saveRecoverySnapshot(wb: WorkbookData) {
  try {
    localStorage.setItem(RECOVERY_KEY, JSON.stringify({ wb, savedAt: Date.now() }));
  } catch {
    // ignore quota error
  }
}

export function loadRecoverySnapshot(): { wb: WorkbookData; savedAt: number } | null {
  try {
    const raw = localStorage.getItem(RECOVERY_KEY);
    if (!raw) return null;
    return JSON.parse(raw);
  } catch {
    return null;
  }
}

export function clearRecoverySnapshot() {
  try {
    localStorage.removeItem(RECOVERY_KEY);
  } catch {
    // ignore
  }
}

export function loadTheme(): 'light' | 'dark' {
  try {
    const saved = localStorage.getItem(THEME_KEY);
    if (saved === 'dark' || saved === 'light') return saved;
  } catch {
    // ignore
  }
  return 'light';
}

export function saveTheme(theme: 'light' | 'dark') {
  try {
    localStorage.setItem(THEME_KEY, theme);
  } catch {
    // ignore
  }
}
