// @vitest-environment node
import { cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync, readdirSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { devCertsDir, devCertsUsable, inspectDevCerts, loadDevCerts } from '../server/devCerts.ts';
import { optionsFromEnv } from '../server/proxy.ts';
import { checkCerts, checkManifestResult, checkNode, checkWef, checkWord, formatReport, runDoctor, versionAtLeast } from '../scripts/doctor.ts';
import { checkManifest, parseManifest, pngSize } from '../scripts/manifest.ts';
import { defaultWefDir, parseArgs, resolveWefDir, sideload, SIDELOAD_FILE_NAME, sideloadStatus, unsideload } from '../scripts/sideload-mac.ts';

const ROOT = resolve(__dirname, '..');
const MANIFEST = join(ROOT, 'manifest.xml');
const FIXTURE_CERT = join(__dirname, 'fixtures', 'localhost.crt');
const OUR_ID = parseManifest(readFileSync(MANIFEST, 'utf8')).id!;
const foreignXml = (id = '00000000-1111-2222-3333-444444444444') => `<?xml version="1.0"?><OfficeApp><Id>${id}</Id><DisplayName DefaultValue="Other"/></OfficeApp>`;

let tmp: string;
beforeEach(() => void (tmp = mkdtempSync(join(tmpdir(), 'office-ai-devtools-'))));
afterEach(() => rmSync(tmp, { recursive: true, force: true }));

describe('dev certificates', () => {
  it('honours OFFICE_ADDIN_DEV_CERTS_DIR and falls back to HTTP when certs are missing', () => {
    expect(devCertsDir({ OFFICE_ADDIN_DEV_CERTS_DIR: tmp })).toBe(tmp);
    expect(devCertsDir({})).toMatch(/\.office-addin-dev-certs$/);
    expect(loadDevCerts(tmp)).toBeUndefined();
    const opts = optionsFromEnv({ PROXY_HTTPS: '1', OFFICE_ADDIN_DEV_CERTS_DIR: tmp });
    expect(opts.tls).toBeUndefined();
    expect(opts.host).toBe('127.0.0.1');
  });

  it('loads and inspects a localhost certificate', () => {
    cpSync(FIXTURE_CERT, join(tmp, 'localhost.crt'));
    writeFileSync(join(tmp, 'localhost.key'), 'KEY');
    expect(loadDevCerts(tmp)?.key.toString()).toBe('KEY');
    expect(optionsFromEnv({ PROXY_HTTPS: '1', OFFICE_ADDIN_DEV_CERTS_DIR: tmp }).host).toBe('localhost');

    const r = inspectDevCerts(tmp, new Date('2026-12-20T00:00:00Z'));
    expect(r.coversLocalhost).toBe(true);
    expect(r.expired).toBe(false);
    expect(r.caExists).toBe(false);
    expect(devCertsUsable(r)).toBe(true);
    const late = inspectDevCerts(tmp, new Date('2030-01-01T00:00:00Z'));
    expect(late.expired).toBe(true);
    expect(devCertsUsable(late)).toBe(false);
    expect(checkCerts(late).detail).toContain('已过期');
  });

  it('reports an unparsable certificate without throwing', () => {
    writeFileSync(join(tmp, 'localhost.crt'), 'not a cert');
    writeFileSync(join(tmp, 'localhost.key'), 'KEY');
    const r = inspectDevCerts(tmp);
    expect(r.error).toContain('无法解析');
    expect(devCertsUsable(r)).toBe(false);
  });
});

describe('manifest check', () => {
  it('finds every icon and page of the real manifest with matching PNG sizes', () => {
    const m = checkManifest(ROOT);
    expect(m.issues).toEqual([]);
    expect(m.info.id).toMatch(/^[0-9a-f-]{36}$/);
    const icons = m.files.filter((f) => f.png).map((f) => [f.url.split('/').pop(), f.png!.width]);
    expect(icons).toEqual(expect.arrayContaining([['icon-16.png', 16], ['icon-32.png', 32], ['icon-64.png', 64], ['icon-80.png', 80]]));
    expect(m.files.every((f) => f.exists)).toBe(true);
    expect(checkManifestResult(m, ROOT).level).toBe('ok');
  });

  it('flags missing icons, wrong sizes, http URLs and bad ids', () => {
    mkdirSync(join(tmp, 'public', 'assets'), { recursive: true });
    writeFileSync(join(tmp, 'index.html'), '<!doctype html>');
    cpSync(join(ROOT, 'public/assets/icon-64.png'), join(tmp, 'public/assets/icon-32.png'));
    writeFileSync(
      join(tmp, 'manifest.xml'),
      `<OfficeApp><Id>nope</Id><Version>1.0.0.0</Version><IconUrl DefaultValue="https://localhost:3000/assets/icon-32.png"/>
       <bt:Image id="Icon.16x16" DefaultValue="https://localhost:3000/assets/icon-16.png"/>
       <SourceLocation DefaultValue="http://localhost:3000/index.html"/></OfficeApp>`,
    );
    const msgs = checkManifest(tmp).issues.map((i) => i.message).join('\n');
    expect(msgs).toContain('不是合法 GUID');
    expect(msgs).toContain('图标尺寸不符');
    expect(msgs).toContain('不存在：https://localhost:3000/assets/icon-16.png');
    expect(msgs).toContain('Office 要求 HTTPS');
    expect(checkManifestResult(checkManifest(tmp), tmp).level).toBe('fail');
  });

  it('reads PNG dimensions', () => {
    expect(pngSize(readFileSync(join(ROOT, 'public/assets/icon-80.png')))).toEqual({ width: 80, height: 80 });
    expect(pngSize(Buffer.from('nope'))).toBeUndefined();
  });
});

describe('sideload:mac', () => {
  const wef = () => join(tmp, 'wef');

  it('resolves the wef folder from flag, env or the Word container default', () => {
    expect(defaultWefDir('/Users/u')).toBe('/Users/u/Library/Containers/com.microsoft.Word/Data/Documents/wef');
    expect(resolveWefDir({ wefDir: '/x/wef', env: { OFFICE_ADDIN_WEF_DIR: '/y' } })).toBe('/x/wef');
    expect(resolveWefDir({ env: { OFFICE_ADDIN_WEF_DIR: '/y/wef' } })).toBe('/y/wef');
    expect(parseArgs(['--wef-dir', '/a', '--dry-run', '--remove'])).toMatchObject({ wefDir: '/a', dryRun: true, remove: true });
    expect(parseArgs(['--manifest=m.xml']).manifest).toBe('m.xml');
  });

  it('installs under its own name, is idempotent, updates, and leaves other manifests alone', () => {
    mkdirSync(wef());
    writeFileSync(join(wef(), 'other.xml'), foreignXml());
    expect(sideload({ manifestPath: MANIFEST, wefDir: wef(), dryRun: true }).action).toBe('dry-run');
    expect(existsSync(join(wef(), SIDELOAD_FILE_NAME))).toBe(false);

    expect(sideload({ manifestPath: MANIFEST, wefDir: wef() })).toMatchObject({ ok: true, action: 'installed' });
    expect(readFileSync(join(wef(), SIDELOAD_FILE_NAME), 'utf8')).toBe(readFileSync(MANIFEST, 'utf8'));
    expect(sideload({ manifestPath: MANIFEST, wefDir: wef() }).action).toBe('unchanged');

    writeFileSync(join(wef(), SIDELOAD_FILE_NAME), readFileSync(MANIFEST, 'utf8').replace('1.0.0.0', '0.9.0.0'));
    expect(sideloadStatus(readFileSync(MANIFEST, 'utf8'), wef()).state).toBe('outdated');
    expect(sideload({ manifestPath: MANIFEST, wefDir: wef() }).action).toBe('updated');

    expect(readdirSync(wef()).sort()).toEqual(['office-ai-addin.manifest.xml', 'other.xml']);
    expect(readFileSync(join(wef(), 'other.xml'), 'utf8')).toBe(foreignXml());
  });

  it('creates a missing wef folder only inside an existing Word container', () => {
    const containerWef = join(tmp, 'Library/Containers/com.microsoft.Word/Data/Documents/wef');
    const refused = sideload({ manifestPath: MANIFEST, wefDir: containerWef });
    expect(refused).toMatchObject({ ok: false, action: 'refused' });
    expect(refused.message).toContain('启动一次 Microsoft Word');
    mkdirSync(join(tmp, 'Library/Containers/com.microsoft.Word/Data/Documents'), { recursive: true });
    expect(sideload({ manifestPath: MANIFEST, wefDir: containerWef }).action).toBe('installed');
  });

  it('refuses to overwrite or delete a same-named file that belongs to another add-in', () => {
    mkdirSync(wef());
    writeFileSync(join(wef(), SIDELOAD_FILE_NAME), foreignXml());
    expect(sideload({ manifestPath: MANIFEST, wefDir: wef() })).toMatchObject({ ok: false, action: 'refused' });
    expect(unsideload({ wefDir: wef(), manifestPath: MANIFEST })).toMatchObject({ ok: false, action: 'refused' });
    expect(readFileSync(join(wef(), SIDELOAD_FILE_NAME), 'utf8')).toBe(foreignXml());
  });

  it('refuses a file that is not an add-in manifest', () => {
    writeFileSync(join(tmp, 'bad.xml'), '<html/>');
    expect(sideload({ manifestPath: join(tmp, 'bad.xml'), wefDir: wef() }).ok).toBe(false);
    expect(existsSync(wef())).toBe(false);
  });

  it('refuses removal when the source manifest is absent or invalid', () => {
    mkdirSync(wef());
    const target = join(wef(), SIDELOAD_FILE_NAME);
    writeFileSync(target, foreignXml());
    const missing = join(tmp, 'missing.xml');
    expect(unsideload({ wefDir: wef(), manifestPath: missing }).ok).toBe(false);
    expect(unsideload({ wefDir: wef() }).ok).toBe(false);
    writeFileSync(missing, '<html/>');
    expect(unsideload({ wefDir: wef(), manifestPath: missing }).ok).toBe(false);
    expect(readFileSync(target, 'utf8')).toBe(foreignXml());
  });

  it('unsideload removes only our file and reports duplicates with the same Id', () => {
    mkdirSync(wef());
    writeFileSync(join(wef(), 'other.xml'), foreignXml());
    writeFileSync(join(wef(), `${OUR_ID}.manifest.xml`), readFileSync(MANIFEST, 'utf8'));
    expect(sideload({ manifestPath: MANIFEST, wefDir: wef() }).duplicates).toEqual([`${OUR_ID}.manifest.xml`]);
    expect(unsideload({ wefDir: wef(), manifestPath: MANIFEST }).action).toBe('removed');
    expect(readdirSync(wef()).sort()).toEqual([`${OUR_ID}.manifest.xml`, 'other.xml']);
    expect(unsideload({ wefDir: wef(), manifestPath: MANIFEST }).action).toBe('absent');
  });
});

describe('doctor', () => {
  it('compares versions and checks Node', () => {
    expect(versionAtLeast('v22.18.0', '>=22.18')).toBe(true);
    expect(versionAtLeast('v22.17.9', '>=22.18')).toBe(false);
    expect(versionAtLeast('v26.1.0', '>=22.18')).toBe(true);
    expect(checkNode('v20.0.0').level).toBe('fail');
  });

  it('gives a manual (non-prompting) command when certs are missing', () => {
    const c = checkCerts(inspectDevCerts(tmp));
    expect(c.level).toBe('warn');
    expect(c.next).toContain('npx office-addin-dev-certs install');
  });

  it('describes Word and the wef folder', () => {
    expect(checkWord({ installed: false, path: '/nope' }, 'darwin').level).toBe('warn');
    expect(checkWord({ installed: true, version: '16.99', path: '/W' }, 'darwin').detail).toContain('16.99');
    expect(checkWord({ installed: false, path: '/nope' }, 'linux').level).toBe('info');

    const xml = readFileSync(MANIFEST, 'utf8');
    expect(checkWef(join(tmp, 'wef'), xml, 'darwin').detail).toContain('尚不存在');
    mkdirSync(join(tmp, 'wef'));
    expect(checkWef(join(tmp, 'wef'), xml, 'darwin').next).toBe('npm run sideload:mac');
    sideload({ manifestPath: MANIFEST, wefDir: join(tmp, 'wef') });
    expect(checkWef(join(tmp, 'wef'), xml, 'darwin').level).toBe('ok');
  });

  it('runs read-only and prints next steps', async () => {
    const before = readdirSync(tmp);
    const checks = await runDoctor({ projectDir: ROOT, certsDir: tmp, wefDir: join(tmp, 'wef'), wordApp: join(tmp, 'Word.app'), platform: 'darwin', skipPorts: true, skipKeychain: true });
    expect(checks.map((c) => c.name)).toEqual(['Node.js', 'HTTPS 开发证书', 'Microsoft Word', 'Word wef 侧载目录', 'manifest.xml']);
    expect(checks.some((c) => c.level === 'fail')).toBe(false);
    expect(readdirSync(tmp)).toEqual(before);
    const text = formatReport(checks, false);
    expect(text).toContain('下一步');
    expect(text).toContain('npx office-addin-dev-certs install');
    expect(text).toContain('npm run sideload:mac');
  });
});
