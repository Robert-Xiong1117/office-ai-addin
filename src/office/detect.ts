import { ExcelDocumentAdapter } from './excel';
import { MockDocumentAdapter } from './mock';
import { MockExcelDocumentAdapter } from './mockExcel';
import { PowerPointDocumentAdapter } from './powerpoint';
import type { HostKind, OfficeDocumentAdapter } from './types';
import { WordDocumentAdapter } from './word';

export interface HostInfo {
  host: HostKind;
  isMock?: boolean;
  /** Office platform (PC / Mac / OfficeOnline ...) when running inside Office. */
  platform?: string;
  /** Why we fell back to the mock, for display/debug. */
  reason?: string;
}

/** Minimal shape of the Office global we depend on (eases testing). */
export interface OfficeLike {
  onReady(): Promise<{ host: unknown; platform: unknown }>;
}

const HOST_MAP: Record<string, HostKind> = {
  Word: 'word',
  Excel: 'excel',
  PowerPoint: 'powerpoint',
};

/**
 * Resolve which Office host we run in. Falls back to `mock` when Office.js is absent,
 * the host is unsupported, or `Office.onReady` does not settle within `timeoutMs`.
 */
export async function detectHost(
  office: OfficeLike | undefined = (globalThis as unknown as { Office?: OfficeLike }).Office,
  timeoutMs = 4000,
): Promise<HostInfo> {
  if (!office || typeof office.onReady !== 'function') {
    return { host: 'mock', reason: 'Office.js not loaded' };
  }
  let timer: ReturnType<typeof setTimeout> | undefined;
  try {
    const info = await Promise.race([
      office.onReady(),
      new Promise<null>((resolve) => {
        timer = setTimeout(() => resolve(null), timeoutMs);
      }),
    ]);
    if (!info) return { host: 'mock', reason: 'Office.onReady timed out' };
    const hostName = info.host ? String(info.host) : '';
    const host = hostName ? HOST_MAP[hostName] : undefined;
    if (!host) {
      return { host: 'mock', reason: hostName ? `Unsupported host: ${hostName}` : 'Not running inside Office' };
    }
    return { host, platform: info.platform ? String(info.platform) : undefined };
  } catch (e) {
    return { host: 'mock', reason: (e as Error).message };
  } finally {
    if (timer) clearTimeout(timer);
  }
}

export type AdapterFactory = () => OfficeDocumentAdapter;

/** Host → adapter factory table; extend here to support new hosts (Outlook, OneNote ...). */
export const ADAPTER_FACTORIES: Record<HostKind, AdapterFactory> = {
  word: () => new WordDocumentAdapter(),
  excel: () => new ExcelDocumentAdapter(),
  powerpoint: () => new PowerPointDocumentAdapter(),
  mock: () => new MockDocumentAdapter(),
};

export function createDocumentAdapter(host: HostKind): OfficeDocumentAdapter {
  return ADAPTER_FACTORIES[host]();
}

export async function initDocumentAdapter(office?: OfficeLike, timeoutMs?: number) {
  const info = await detectHost(office, timeoutMs);
  if (info.host === 'mock' && typeof location !== 'undefined' && new URLSearchParams(location.search).get('mockHost') === 'excel') {
    return { info: { host: 'excel' as const, isMock: true, reason: 'Browser Excel mock (no formula calculation)' }, adapter: new MockExcelDocumentAdapter() };
  }
  return { info, adapter: createDocumentAdapter(info.host) };
}
