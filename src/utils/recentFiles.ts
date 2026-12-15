export interface RecentFileEntry {
  fileName: string;
  fileSize: number;
  fileType: string;
  openedAt: string;
}

const STORAGE_KEY = 'sheetview:recent-filenames';
const MAX_RECENT = 8;

/**
 * Stores ONLY filename metadata (never workbook contents) in localStorage.
 */
export function loadRecentFiles(): RecentFileEntry[] {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

export function addRecentFile(entry: Omit<RecentFileEntry, 'openedAt'>): RecentFileEntry[] {
  const existing = loadRecentFiles().filter((item) => item.fileName !== entry.fileName);
  const updated: RecentFileEntry[] = [
    { ...entry, openedAt: new Date().toISOString() },
    ...existing,
  ].slice(0, MAX_RECENT);

  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(updated));
  } catch {
    // Ignore storage quota errors
  }
  return updated;
}

export function clearRecentFiles(): void {
  try {
    localStorage.removeItem(STORAGE_KEY);
  } catch {
    // Ignore
  }
}

export function formatFileSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}
