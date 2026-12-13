import { useCallback, useState } from 'react';
import { getDefaultStorage, type KeyValueStorage } from '../providers/configStore';
import { CONTEXT_BUDGET_OPTIONS, DEFAULT_CONTEXT_BUDGET } from '../core/chunking';

export const PREF_KEYS = {
  trackChanges: 'office-ai-addin.prefs.trackChanges.v1',
  contextBudget: 'office-ai-addin.prefs.contextBudget.v1',
} as const;

let storage: KeyValueStorage | undefined;
function prefsStorage(): KeyValueStorage {
  storage ??= getDefaultStorage();
  return storage;
}

/** Override the storage (tests). Pass undefined to go back to the default. */
export function setPreferenceStorage(s: KeyValueStorage | undefined): void {
  storage = s;
}

/** Read a JSON preference; any storage or parse failure falls back to `fallback`. */
export function readPref<T>(key: string, fallback: T, valid: (v: unknown) => v is T): T {
  try {
    const raw = prefsStorage().getItem(key);
    if (raw === null) return fallback;
    const v: unknown = JSON.parse(raw);
    return valid(v) ? v : fallback;
  } catch {
    return fallback;
  }
}

/** Persist a JSON preference; failures (quota, disabled storage) are ignored — the in-memory value still applies. */
export function writePref(key: string, value: unknown): void {
  try {
    prefsStorage().setItem(key, JSON.stringify(value));
  } catch {
    /* storage unavailable: keep the session value only */
  }
}

const isBool = (v: unknown): v is boolean => typeof v === 'boolean';
const isBudget = (v: unknown): v is number => typeof v === 'number' && (CONTEXT_BUDGET_OPTIONS as readonly number[]).includes(v);

function usePref<T>(key: string, fallback: T, valid: (v: unknown) => v is T): [T, (v: T) => void] {
  const [value, setValue] = useState<T>(() => readPref(key, fallback, valid));
  const set = useCallback(
    (v: T) => {
      setValue(v);
      writePref(key, v);
    },
    [key],
  );
  return [value, set];
}

/** "修订模式写入" switch (off by default). */
export const useTrackChangesPref = () => usePref(PREF_KEYS.trackChanges, false, isBool);
/** Per-request character budget for long attachments. */
export const useContextBudgetPref = () => usePref(PREF_KEYS.contextBudget, DEFAULT_CONTEXT_BUDGET, isBudget);
