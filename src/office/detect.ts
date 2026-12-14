import { ExcelDocumentAdapter } from './excel';
import { MockDocumentAdapter } from './mock';
import { MockExcelDocumentAdapter } from './mockExcel';
import { MockPowerPointDocumentAdapter } from './mockPowerPoint';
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

/** Hosts the browser mock can impersonate (`?mockHost=word|excel|powerpoint`). */
export type MockHostKind = 'word' | 'excel' | 'powerpoint';
export const MOCK_HOSTS: readonly MockHostKind[] = ['word', 'excel', 'powerpoint'];

/** Read `?mockHost=` from a query string; unknown / missing values mean the Word mock. */
export function parseMockHost(search: string | undefined): MockHostKind {
  const v = new URLSearchParams(search ?? '').get('mockHost')?.trim().toLowerCase();
  return v === 'excel' || v === 'powerpoint' ? v : 'word';
}

/** Which mock host an adapter represents, or undefined for live Office adapters. */
export function mockHostOf(adapter: OfficeDocumentAdapter): MockHostKind | undefined {
  if (adapter.isLive) return undefined;
  if (adapter instanceof MockExcelDocumentAdapter) return 'excel';
  if (adapter instanceof MockPowerPointDocumentAdapter) return 'powerpoint';
  if (adapter instanceof MockDocumentAdapter) return 'word';
  return undefined;
}

/** Build the browser mock for one host (no Office.js needed). */
export function createMockHost(kind: MockHostKind, reason?: string): { info: HostInfo; adapter: OfficeDocumentAdapter } {
  if (kind === 'excel') return { info: { host: 'excel', isMock: true, reason: 'Browser Excel mock (no formula calculation)' }, adapter: new MockExcelDocumentAdapter() };
  if (kind === 'powerpoint') return { info: { host: 'powerpoint', isMock: true, reason: 'Browser PowerPoint mock' }, adapter: new MockPowerPointDocumentAdapter() };
  return { info: { host: 'mock', reason: reason ?? 'Browser Word mock' }, adapter: new MockDocumentAdapter() };
}

/** Keep the address bar in sync with the chosen mock host (no reload; Word drops the parameter). */
export function mockHostUrl(href: string, kind: MockHostKind): string {
  const url = new URL(href);
  if (kind === 'word') url.searchParams.delete('mockHost');
  else url.searchParams.set('mockHost', kind);
  return url.toString();
}

/**
 * Mirror the chosen mock host in the address bar (browser mock only, never inside Office).
 * Office.js sets `history.replaceState` to null on the instance; the `History.prototype` method
 * still works outside Office. The switch itself never depends on this: on failure the URL stays.
 */
export function syncMockHostUrl(kind: MockHostKind, win: Pick<Window, 'history' | 'location'> | undefined = typeof window !== 'undefined' ? window : undefined): boolean {
  try {
    if (!win?.history) return false;
    const own = win.history.replaceState as unknown;
    const replace = typeof own === 'function' ? own : (Object.getPrototypeOf(win.history) as History | null)?.replaceState;
    if (typeof replace !== 'function') return false;
    replace.call(win.history, win.history.state, '', mockHostUrl(win.location.href, kind));
    return true;
  } catch {
    return false;
  }
}

export async function initDocumentAdapter(office?: OfficeLike, timeoutMs?: number) {
  const info = await detectHost(office, timeoutMs);
  if (info.host === 'mock') {
    // Real Office hosts never reach here, so a query parameter cannot override them.
    return createMockHost(parseMockHost(typeof location !== 'undefined' ? location.search : ''), info.reason);
  }
  return { info, adapter: createDocumentAdapter(info.host) };
}
