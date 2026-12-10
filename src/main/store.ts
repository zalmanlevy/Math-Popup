import { app } from 'electron';
import { readFileSync, writeFileSync, existsSync, mkdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { DEFAULT_SETTINGS, Settings, Mode, TaskbarIconMode } from '../shared/types';

let cache: Settings | null = null;
let saveTimer: NodeJS.Timeout | null = null;

function filePath(): string {
  return join(app.getPath('userData'), 'settings.json');
}

function migrateSettings(settings: Settings): Settings {
  if (!settings.pages || settings.pages.length === 0) {
    settings.pages = [{
      id: Date.now().toString(),
      title: 'Page 1',
      content: settings.noteContent || '',
      mode: settings.mode || 'math'
    }];
    settings.activePageId = settings.pages[0].id;
  }
  if (!settings.closedPages) {
    settings.closedPages = [];
  }
  if (!Array.isArray(settings.archivedPages)) {
    settings.archivedPages = [];
  }
  if (!Array.isArray(settings.obsidianRecentNotes)) {
    settings.obsidianRecentNotes = [];
  }
  // Per-line modes: seed from the legacy per-page mode so existing notes keep
  // behaving the same (a 'math' page becomes all-math lines, otherwise text).
  for (const p of settings.pages) {
    if (!Array.isArray(p.lineModes)) {
      const n = Math.max(1, (p.content ?? '').split('\n').length);
      const seed: Mode = p.mode === 'math' ? 'math' : 'text';
      p.lineModes = Array.from({ length: n }, () => seed);
    }
  }
  return settings;
}

export function loadSettings(): Settings {
  if (cache) return cache;
  const path = filePath();
  if (existsSync(path)) {
    try {
      const raw = JSON.parse(readFileSync(path, 'utf8'));
      cache = { ...DEFAULT_SETTINGS, ...raw };
      // Settings files from before 2.0.16 only have the on/off showTaskbarIcon
      // checkbox: carry that choice over (on → always, off → never).
      const modes: TaskbarIconMode[] = ['never', 'unpinned', 'always'];
      if (!modes.includes(raw.taskbarIcon)) {
        cache!.taskbarIcon = raw.showTaskbarIcon ? 'always' : 'never';
      }
      // Merge suffix arrays: prefer user value if present
      if (!Array.isArray(cache!.suffixes) || cache!.suffixes.length === 0) {
        cache!.suffixes = DEFAULT_SETTINGS.suffixes;
      }
      return migrateSettings(cache!);
    } catch {
      cache = { ...DEFAULT_SETTINGS };
      return migrateSettings(cache);
    }
  }
  cache = { ...DEFAULT_SETTINGS };
  return migrateSettings(cache);
}

export function saveSettings(next: Partial<Settings>): Settings {
  const merged: Settings = { ...loadSettings(), ...next };
  cache = merged;
  if (saveTimer) clearTimeout(saveTimer);
  saveTimer = setTimeout(() => {
    const path = filePath();
    if (!existsSync(dirname(path))) mkdirSync(dirname(path), { recursive: true });
    writeFileSync(path, JSON.stringify(merged, null, 2), 'utf8');
  }, 150);
  return merged;
}

export function flushSettings(): void {
  if (saveTimer) {
    clearTimeout(saveTimer);
    saveTimer = null;
  }
  if (!cache) return;
  const path = filePath();
  if (!existsSync(dirname(path))) mkdirSync(dirname(path), { recursive: true });
  writeFileSync(path, JSON.stringify(cache, null, 2), 'utf8');
}
