/**
 * Shared lookup of the Office Add-in dev certificates created by `npx office-addin-dev-certs install`
 * (~/.office-addin-dev-certs/localhost.{key,crt} + ca.crt). Used by vite.config.ts, the local proxy
 * and `npm run doctor`. Only Node built-ins and erasable TypeScript, so `node` runs it directly.
 *
 * Nothing here installs or trusts certificates: that needs the macOS Keychain / admin prompt and
 * is left to the user (`npm run certs`).
 */
import { X509Certificate } from 'node:crypto';
import { existsSync, readFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { join } from 'node:path';

/** Overrides the certificate folder (tests, or a custom location). */
export const DEV_CERTS_DIR_ENV = 'OFFICE_ADDIN_DEV_CERTS_DIR';

export function devCertsDir(env: Record<string, string | undefined> = process.env): string {
  return env[DEV_CERTS_DIR_ENV] || join(homedir(), '.office-addin-dev-certs');
}

export function devCertPaths(dir: string = devCertsDir()) {
  return { dir, key: join(dir, 'localhost.key'), cert: join(dir, 'localhost.crt'), ca: join(dir, 'ca.crt') };
}

export interface DevTls {
  key: Buffer;
  cert: Buffer;
}

/** The key/cert pair for an HTTPS dev server, or undefined (caller falls back to plain HTTP). */
export function loadDevCerts(dir: string = devCertsDir()): DevTls | undefined {
  const p = devCertPaths(dir);
  if (!existsSync(p.key) || !existsSync(p.cert)) return undefined;
  try {
    return { key: readFileSync(p.key), cert: readFileSync(p.cert) };
  } catch {
    return undefined;
  }
}

export interface DevCertReport {
  dir: string;
  keyExists: boolean;
  certExists: boolean;
  caExists: boolean;
  /** Parsed certificate details (only when localhost.crt exists and parses). */
  validFrom?: Date;
  validTo?: Date;
  daysLeft?: number;
  expired?: boolean;
  notYetValid?: boolean;
  coversLocalhost?: boolean;
  error?: string;
}

/** Read-only inspection of the dev certificate folder: presence, validity window, SAN. */
export function inspectDevCerts(dir: string = devCertsDir(), now: Date = new Date()): DevCertReport {
  const p = devCertPaths(dir);
  const report: DevCertReport = { dir, keyExists: existsSync(p.key), certExists: existsSync(p.cert), caExists: existsSync(p.ca) };
  if (!report.certExists) return report;
  try {
    const x = new X509Certificate(readFileSync(p.cert));
    const validFrom = new Date(x.validFrom);
    const validTo = new Date(x.validTo);
    report.validFrom = validFrom;
    report.validTo = validTo;
    report.daysLeft = Math.floor((validTo.getTime() - now.getTime()) / 86_400_000);
    report.expired = validTo.getTime() < now.getTime();
    report.notYetValid = validFrom.getTime() > now.getTime();
    report.coversLocalhost = x.checkHost('localhost') !== undefined;
  } catch (e) {
    report.error = `localhost.crt 无法解析：${(e as Error).message}`;
  }
  return report;
}

/** True when the folder holds a usable (present, parseable, in-date) localhost certificate. */
export function devCertsUsable(r: DevCertReport): boolean {
  return r.keyExists && r.certExists && !r.error && !r.expired && !r.notYetValid && r.coversLocalhost !== false;
}
