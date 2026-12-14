import { act, cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { buildProductionManifest, checkWellFormed, DEFAULT_OUT, parseArgs as parseBuildArgs, run as runBuildManifest, validateProductionUrl, verifyProductionManifest } from '../scripts/build-manifest.ts';
import { parseManifest } from '../scripts/manifest.ts';
import {
  containerOf,
  defaultWefDir,
  MAC_HOST_BUNDLES,
  parseArgs as parseSideloadArgs,
  parseHosts,
  resolveWefDir,
  runHosts,
  sideload,
  SIDELOAD_FILE_NAME,
  unsideload,
} from '../scripts/sideload-mac.ts';
import { ConversationStore, type Conversation } from '../src/core/conversations';
import { conversationToMarkdown, copyMarkdown, describeAttachment, downloadMarkdown, exportFileName, redactSecrets, REDACTED } from '../src/core/exportConversation';
import { BUILTIN_TEMPLATES, PROMPT_TEMPLATES_KEY, PromptTemplateStore, templateMatchesHost, templateToInput, validateTemplateInput } from '../src/core/promptTemplates';
import { MockDocumentAdapter } from '../src/office/mock';
import { MemoryStorage, ProviderConfigStore, type KeyValueStorage } from '../src/providers/configStore';
import { App } from '../src/ui/App';
import { ExportMenu } from '../src/ui/components/ExportMenu';
import { TemplatePicker } from '../src/ui/components/TemplatePicker';
import { setPreferenceStorage } from '../src/ui/preferences';
import { openAIStream, recordingFetch, streamResponse } from './helpers';

const ROOT = resolve(__dirname, '..');
const MANIFEST = join(ROOT, 'manifest.xml');
const MANIFEST_XML = readFileSync(MANIFEST, 'utf8');

let tmp: string;
beforeEach(() => {
  tmp = mkdtempSync(join(tmpdir(), 'office-ai-release-'));
  setPreferenceStorage(new MemoryStorage());
});
afterEach(() => {
  cleanup();
  rmSync(tmp, { recursive: true, force: true });
  setPreferenceStorage(undefined);
  vi.restoreAllMocks();
});

// ---------------------------------------------------------------- CI workflow
describe('CI workflow (.github/workflows/ci.yml)', () => {
  const yml = readFileSync(join(ROOT, '.github/workflows/ci.yml'), 'utf8');

  it('triggers on push to main and pull requests, using Node 22.18+ and npm ci', () => {
    expect(yml).toMatch(/^on:\n\s+push:\n\s+branches: \[main\]\n\s+pull_request:/m);
    expect(yml).toMatch(/node-version: '22\.(1[89]|[2-9]\d)'/);
    expect(yml).toMatch(/run: npm ci\b/);
    expect(yml).not.toMatch(/\t/);
  });

  it('runs the verification steps in order and only references existing npm scripts', () => {
    const steps = [...yml.matchAll(/run: (.+)/g)].map((m) => m[1].trim());
    const order = ['npm ci', 'npm run typecheck', 'npm test', 'npm run build', 'npm run validate:manifest', 'git diff --check'];
    const idx = order.map((cmd) => steps.findIndex((s) => s === cmd));
    expect(idx.every((i) => i >= 0)).toBe(true);
    expect([...idx].sort((a, b) => a - b)).toEqual(idx);
    const scripts = JSON.parse(readFileSync(join(ROOT, 'package.json'), 'utf8')).scripts as Record<string, string>;
    for (const s of steps) {
      const name = /^npm run ([\w:-]+)/.exec(s)?.[1];
      if (name) expect(scripts[name], name).toBeTruthy();
    }
    expect(scripts['build:manifest']).toBe('node scripts/build-manifest.ts');
  });
});

// ---------------------------------------------------------------- build-manifest
describe('build-manifest: production URL validation', () => {
  it.each([
    ['https://addin.example.com', 'https://addin.example.com'],
    ['https://addin.example.com/', 'https://addin.example.com'],
    ['https://cdn.example.com/office/addin/', 'https://cdn.example.com/office/addin'],
    ['https://addin.example.com:8443', 'https://addin.example.com:8443'],
    ['HTTPS://Addin.Example.com', 'https://addin.example.com'],
  ])('accepts %s', (input, base) => {
    const r = validateProductionUrl(input);
    expect(r).toMatchObject({ ok: true, base });
  });

  it.each([
    [undefined, '缺少 --url'],
    ['', '缺少 --url'],
    ['http://addin.example.com', 'https://'],
    ['addin.example.com', 'https://'],
    ['ftp://addin.example.com', 'https://'],
    ['https://addin.example.com/?env=prod', '查询参数'],
    ['https://addin.example.com?', '查询参数'],
    ['https://addin.example.com/#top', '片段'],
    ['https://addin.example.com#', '片段'],
    ['https://user:pass@addin.example.com', '凭证'],
    ['https://user@addin.example.com', '凭证'],
    ['https://localhost:3000', '回环'],
    ['https://127.0.0.1', '回环'],
    ['https://intranet', '完整域名'],
    ['https://addin.example.com/a b', '空白'],
    ['https://addin.example.com/a"b', '不允许的字符'],
    ['https://addin.example.com/a&b', '不允许的字符'],
    ['https://', '不是合法'],
  ])('rejects %s', (input, message) => {
    const r = validateProductionUrl(input as string | undefined);
    expect(r.ok).toBe(false);
    if (!r.ok) expect(r.error).toContain(message);
  });
});

describe('build-manifest: replacement', () => {
  it('replaces every dev URL exactly, updates AppDomains and keeps the manifest valid', () => {
    const r = buildProductionManifest(MANIFEST_XML, 'https://addin.example.com');
    expect(r.issues).toEqual([]);
    expect(r.xml).not.toContain('localhost');
    expect(r.appDomains).toEqual(['https://addin.example.com']);
    expect(r.xml).toMatch(/<AppDomains>\n\s+<AppDomain>https:\/\/addin\.example\.com<\/AppDomain>\n\s+<\/AppDomains>/);
    const src = parseManifest(MANIFEST_XML);
    const out = parseManifest(r.xml);
    expect(out.id).toBe(src.id);
    expect(out.version).toBe(src.version);
    expect(out.urls.every((u) => u.startsWith('https://addin.example.com'))).toBe(true);
    expect(out.sourceLocations.map((s) => s.url)).toEqual(src.sourceLocations.map((s) => s.url.replace('https://localhost:3000', 'https://addin.example.com')));
    expect(r.replacements.filter((x) => x.tag === 'AppDomain')).toHaveLength(1);
    // Only the URLs change: stripping them gives identical documents apart from the header comment.
    const norm = (x: string) => x.replace(/<!--[\s\S]*?-->/, '').replace(/https:\/\/(localhost:3000|addin\.example\.com)/g, 'URL');
    expect(norm(r.xml)).toBe(norm(MANIFEST_XML));
    expect(checkWellFormed(r.xml)).toEqual([]);
  });

  it('keeps a path prefix in resource URLs but only the origin in AppDomain', () => {
    const r = buildProductionManifest(MANIFEST_XML, 'https://cdn.example.com/office');
    expect(r.issues).toEqual([]);
    expect(r.xml).toContain('DefaultValue="https://cdn.example.com/office/index.html"');
    expect(r.xml).toContain('<AppDomain>https://cdn.example.com</AppDomain>');
  });

  it('does not touch look-alike origins and keeps other AppDomains', () => {
    const xml = MANIFEST_XML.replace('<AppDomain>https://localhost:3000</AppDomain>', '<AppDomain>https://localhost:3000</AppDomain>\n    <AppDomain>https://login.example.org</AppDomain>').replace(
      '<SupportUrl DefaultValue="https://localhost:3000/index.html"/>',
      '<SupportUrl DefaultValue="https://localhost:30001/help"/>',
    );
    const r = buildProductionManifest(xml, 'https://addin.example.com');
    expect(r.xml).toContain('https://localhost:30001/help');
    expect(r.appDomains).toEqual(['https://login.example.org', 'https://addin.example.com']);
    // The look-alike is not on the production origin: the verifier flags it.
    expect(r.issues.some((i) => i.includes('localhost:30001'))).toBe(true);
  });

  it('inserts AppDomains when the manifest has none, and detects malformed XML', () => {
    const xml = MANIFEST_XML.replace(/\s*<AppDomains>[\s\S]*?<\/AppDomains>/, '');
    const r = buildProductionManifest(xml, 'https://addin.example.com');
    expect(r.issues).toEqual([]);
    expect(r.xml).toMatch(/<\/AppDomains>\n\s+<Hosts>/);
    expect(checkWellFormed('<a><b></a>')).not.toEqual([]);
    expect(checkWellFormed('<a/><b/>')[0]).toContain('根元素');
    expect(verifyProductionManifest('<OfficeApp><Id>x</Id></OfficeApp>', 'https://addin.example.com').join()).toContain('GUID');
  });

  it('CLI: --dry-run writes nothing; a real run writes --out; bad input fails', () => {
    expect(parseBuildArgs(['--url=https://a.example.com', '--out', 'x.xml', '--dry-run'])).toMatchObject({ url: 'https://a.example.com', out: 'x.xml', dryRun: true });
    writeFileSync(join(tmp, 'manifest.xml'), MANIFEST_XML);
    const dry = runBuildManifest(['--url', 'https://addin.example.com', '--dry-run'], tmp);
    expect(dry.ok).toBe(true);
    expect(dry.written).toBe(false);
    expect(dry.lines.join('\n')).toMatch(/替换 10 处 https:\/\/localhost:3000/);
    expect(existsSync(join(tmp, DEFAULT_OUT))).toBe(false);

    const real = runBuildManifest(['--url', 'https://addin.example.com'], tmp);
    expect(real).toMatchObject({ ok: true, written: true, outPath: join(tmp, DEFAULT_OUT) });
    expect(readFileSync(join(tmp, DEFAULT_OUT), 'utf8')).toContain('<SourceLocation DefaultValue="https://addin.example.com/index.html"/>');
    expect(readFileSync(join(tmp, 'manifest.xml'), 'utf8')).toBe(MANIFEST_XML);

    expect(runBuildManifest(['--url', 'http://addin.example.com'], tmp).ok).toBe(false);
    expect(runBuildManifest(['--url', 'https://addin.example.com', '--out', 'manifest.xml'], tmp).ok).toBe(false);
    expect(runBuildManifest(['--url', 'https://addin.example.com', '--bogus'], tmp).ok).toBe(false);
    expect(runBuildManifest(['--url', 'https://addin.example.com', '--manifest', 'missing.xml'], tmp).ok).toBe(false);
  });
});

// ---------------------------------------------------------------- sideload-mac --host
describe('sideload-mac: multi-host', () => {
  const home = () => join(tmp, 'home');
  const containerDocs = (bundle: string) => join(home(), 'Library/Containers', bundle, 'Data/Documents');

  it('maps hosts to their sandbox wef folders; word stays the default', () => {
    expect(MAC_HOST_BUNDLES).toEqual({ word: 'com.microsoft.Word', excel: 'com.microsoft.Excel', powerpoint: 'com.microsoft.Powerpoint' });
    expect(defaultWefDir('/Users/u')).toBe('/Users/u/Library/Containers/com.microsoft.Word/Data/Documents/wef');
    expect(defaultWefDir('/Users/u', 'excel')).toBe('/Users/u/Library/Containers/com.microsoft.Excel/Data/Documents/wef');
    expect(defaultWefDir('/Users/u', 'powerpoint')).toBe('/Users/u/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef');
    expect(resolveWefDir({ home: '/h', host: 'excel' })).toBe('/h/Library/Containers/com.microsoft.Excel/Data/Documents/wef');
    expect(resolveWefDir({ home: '/h' })).toBe('/h/Library/Containers/com.microsoft.Word/Data/Documents/wef');
    expect(containerOf('/h/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef')?.host).toBe('powerpoint');
    expect(containerOf('/h/Library/Containers/com.microsoft.WordX/Data/Documents/wef')).toBeUndefined();
    expect(containerOf('/tmp/wef')).toBeUndefined();
  });

  it('parses --host (default word, all, ppt alias, invalid values)', () => {
    expect(parseHosts(undefined)).toEqual({ hosts: ['word'] });
    expect(parseHosts('Excel')).toEqual({ hosts: ['excel'] });
    expect(parseHosts('ppt')).toEqual({ hosts: ['powerpoint'] });
    expect(parseHosts('all')).toEqual({ hosts: ['word', 'excel', 'powerpoint'] });
    expect(parseHosts('outlook')).toHaveProperty('error');
    expect(parseSideloadArgs(['--host', 'excel', '--remove']).host).toBe('excel');
    expect(parseSideloadArgs(['--host=powerpoint']).host).toBe('powerpoint');
    expect(parseSideloadArgs(['--dry-run']).host).toBeUndefined();
  });

  it('refuses a missing Excel / PowerPoint container with an app-specific message', () => {
    const r = sideload({ manifestPath: MANIFEST, wefDir: defaultWefDir(home(), 'excel') });
    expect(r).toMatchObject({ ok: false, action: 'refused' });
    expect(r.message).toContain('Microsoft Excel');
    const p = sideload({ manifestPath: MANIFEST, wefDir: defaultWefDir(home(), 'powerpoint') });
    expect(p.message).toContain('Microsoft PowerPoint');
  });

  it('--host all installs into every launched app and skips the rest; remove checks ownership per host', () => {
    mkdirSync(containerDocs('com.microsoft.Word'), { recursive: true });
    mkdirSync(containerDocs('com.microsoft.Powerpoint'), { recursive: true });
    const all = runHosts({ hosts: ['word', 'excel', 'powerpoint'], manifestPath: MANIFEST, home: home(), env: {} });
    expect(all.ok).toBe(true);
    expect(all.runs.map((r) => [r.host, r.skipped ? 'skipped' : r.result.action])).toEqual([
      ['word', 'installed'],
      ['excel', 'skipped'],
      ['powerpoint', 'installed'],
    ]);
    expect(readFileSync(join(defaultWefDir(home(), 'powerpoint'), SIDELOAD_FILE_NAME), 'utf8')).toBe(MANIFEST_XML);

    // A foreign manifest under our file name in PowerPoint is never removed.
    writeFileSync(join(defaultWefDir(home(), 'powerpoint'), SIDELOAD_FILE_NAME), '<OfficeApp><Id>00000000-1111-2222-3333-444444444444</Id></OfficeApp>');
    const removed = runHosts({ hosts: ['word', 'excel', 'powerpoint'], manifestPath: MANIFEST, home: home(), env: {}, remove: true });
    expect(removed.ok).toBe(false);
    expect(removed.runs.map((r) => r.result.action)).toEqual(['removed', 'absent', 'refused']);
    expect(existsSync(join(defaultWefDir(home(), 'powerpoint'), SIDELOAD_FILE_NAME))).toBe(true);
    expect(existsSync(join(defaultWefDir(home(), 'word'), SIDELOAD_FILE_NAME))).toBe(false);
  });

  it('single host keeps the existing behaviour; --wef-dir with several hosts is refused; nothing installed fails', () => {
    mkdirSync(containerDocs('com.microsoft.Excel'), { recursive: true });
    const excel = runHosts({ hosts: ['excel'], manifestPath: MANIFEST, home: home(), env: {}, dryRun: true });
    expect(excel.runs[0].result.action).toBe('dry-run');
    expect(runHosts({ hosts: ['word'], manifestPath: MANIFEST, home: home(), env: {} }).runs[0].result.message).toContain('启动一次 Microsoft Word');
    expect(runHosts({ hosts: ['word', 'excel'], manifestPath: MANIFEST, wefDir: join(tmp, 'wef'), env: {} })).toMatchObject({ ok: false, runs: [] });
    expect(runHosts({ hosts: ['word', 'excel'], manifestPath: MANIFEST, env: { OFFICE_ADDIN_WEF_DIR: join(tmp, 'wef') } }).ok).toBe(false);
    const custom = runHosts({ hosts: ['powerpoint'], manifestPath: MANIFEST, wefDir: join(tmp, 'wef'), env: {} });
    expect(custom.runs[0].result.action).toBe('installed');
    expect(unsideload({ wefDir: join(tmp, 'wef'), manifestPath: MANIFEST }).action).toBe('removed');
    const none = runHosts({ hosts: ['word', 'excel', 'powerpoint'], manifestPath: MANIFEST, home: join(tmp, 'empty'), env: {} });
    expect(none.ok).toBe(false);
    expect(none.error).toContain('未找到任何');
  });
});

// ---------------------------------------------------------------- prompt templates
class QuotaStorage extends MemoryStorage {
  full = false;
  override setItem(key: string, value: string) {
    if (this.full) {
      const e = new Error('The quota has been exceeded.');
      e.name = 'QuotaExceededError';
      throw e;
    }
    super.setItem(key, value);
  }
}

describe('promptTemplates', () => {
  it('ships the office built-ins, read-only', () => {
    const names = BUILTIN_TEMPLATES.map((t) => t.name);
    expect(names).toEqual(expect.arrayContaining(['学术/商务润色', '会议纪要结构化', '英汉对照翻译', '公式解释与排错', 'PPT 逐页讲稿']));
    const store = new PromptTemplateStore(new MemoryStorage());
    expect(store.update('builtin.polish-academic', { name: 'x' })).toMatchObject({ ok: false });
    expect(store.remove('builtin.polish-academic').ok).toBe(false);
    expect(Object.isFrozen(BUILTIN_TEMPLATES[0])).toBe(true);
  });

  it('filters by host and renders input text with the system preamble', () => {
    const store = new PromptTemplateStore(new MemoryStorage());
    const excel = store.listForHost('excel').map((t) => t.id);
    expect(excel).toContain('builtin.formula-explain');
    expect(excel).not.toContain('builtin.ppt-speaker-notes');
    expect(store.listForHost('mock')).toHaveLength(BUILTIN_TEMPLATES.length);
    expect(templateMatchesHost({ host: 'any' }, 'word')).toBe(true);
    expect(templateToInput({ system: ' 角色 ', instruction: ' 做事 ' })).toBe('【角色设定】角色\n\n做事');
    expect(templateToInput({ instruction: '做事' })).toBe('做事');
  });

  it('CRUD persists to storage and survives a reload', () => {
    const storage = new MemoryStorage();
    let t = 1000;
    const store = new PromptTemplateStore(storage, () => t++);
    const listener = vi.fn();
    store.subscribe(listener);
    const added = store.add({ name: ' 周报 ', category: '', host: 'word', instruction: '写周报', system: '' });
    expect(added.ok).toBe(true);
    if (!added.ok) return;
    expect(added.template).toMatchObject({ name: '周报', category: '自定义', host: 'word', createdAt: 1000 });
    expect(added.template).not.toHaveProperty('system');
    expect(listener).toHaveBeenCalledTimes(1);

    const updated = store.update(added.template.id, { instruction: '写本周周报', system: '你是秘书' });
    expect(updated).toMatchObject({ ok: true, template: { instruction: '写本周周报', system: '你是秘书', updatedAt: 1001 } });
    const cleared = store.update(added.template.id, { system: '' });
    expect(cleared.ok && cleared.template.system).toBe(undefined);

    const reloaded = new PromptTemplateStore(storage);
    expect(reloaded.customTemplates().map((x) => x.name)).toEqual(['周报']);
    expect(JSON.parse(storage.getItem(PROMPT_TEMPLATES_KEY)!).version).toBe(1);

    expect(store.remove(added.template.id)).toEqual({ ok: true, persisted: true });
    expect(new PromptTemplateStore(storage).customTemplates()).toEqual([]);
    expect(store.remove('nope').ok).toBe(false);
  });

  it('validates input', () => {
    expect(validateTemplateInput({ name: '', instruction: '' })).toMatchObject({ ok: false, errors: { name: expect.any(String), instruction: expect.any(String) } });
    expect(validateTemplateInput({ name: 'x'.repeat(41), instruction: 'a' })).toMatchObject({ ok: false });
    expect(validateTemplateInput({ name: 'a', instruction: 'b', host: 'outlook' as never })).toMatchObject({ ok: false, errors: { host: expect.any(String) } });
    const store = new PromptTemplateStore(new MemoryStorage());
    expect(store.add({ name: 'a' })).toMatchObject({ ok: false, errors: { instruction: '请填写指令模板' } });
  });

  it('degrades on corrupt data, foreign entries, quota errors and unreadable storage', () => {
    const corrupt = new MemoryStorage();
    corrupt.setItem(PROMPT_TEMPLATES_KEY, '{not json');
    const a = new PromptTemplateStore(corrupt);
    expect(a.customTemplates()).toEqual([]);
    expect(a.lastError).toContain('损坏');
    expect(a.list()).toHaveLength(BUILTIN_TEMPLATES.length);

    const dirty = new MemoryStorage();
    dirty.setItem(
      PROMPT_TEMPLATES_KEY,
      JSON.stringify([
        { id: 'ok1', name: '好', instruction: '指令', host: 'excel' },
        { id: 'ok1', name: '重复', instruction: '指令' },
        { id: 'builtin.polish-academic', name: '伪造内置', instruction: 'x' },
        { id: 'bad', name: 42, instruction: 'x' },
        { id: 'bad2', name: 'n', instruction: '', host: 'excel' },
        { id: 'bad3', name: 'n', instruction: 'x', host: 'outlook' },
        null,
        'str',
      ]),
    );
    expect(new PromptTemplateStore(dirty).customTemplates()).toEqual([{ id: 'ok1', name: '好', category: '自定义', host: 'excel', instruction: '指令', createdAt: 0, updatedAt: 0 }]);

    const quota = new QuotaStorage();
    const store = new PromptTemplateStore(quota);
    quota.full = true;
    const r = store.add({ name: 'mem', instruction: 'only in memory' });
    expect(r).toMatchObject({ ok: true, persisted: false });
    expect(store.lastError).toContain('空间不足');
    expect(store.customTemplates()).toHaveLength(1);
    quota.full = false;
    expect(store.add({ name: 'm2', instruction: 'x' })).toMatchObject({ persisted: true });
    expect(store.lastError).toBeNull();

    const broken: KeyValueStorage = {
      getItem: () => {
        throw new Error('SecurityError');
      },
      setItem: () => {
        throw new Error('SecurityError');
      },
      removeItem: () => undefined,
    };
    const b = new PromptTemplateStore(broken);
    expect(b.lastError).toContain('无法读取');
    expect(b.add({ name: 'x', instruction: 'y' })).toMatchObject({ ok: true, persisted: false });
    expect(b.lastError).toContain('无法写入');
  });
});

// ---------------------------------------------------------------- export
const conv = (): Conversation => ({
  id: 'c1',
  title: '季度汇报 | 草稿',
  createdAt: new Date(2026, 11, 14, 9, 5).getTime(),
  updatedAt: new Date(2026, 11, 14, 9, 30).getTime(),
  messages: [
    {
      id: 'u1',
      role: 'user',
      content: '请润色，我的 key 是 sk-test-123456 别泄露',
      createdAt: new Date(2026, 11, 14, 9, 6).getTime(),
      attachments: [
        { id: 'a1', kind: 'selection', text: '机密原文内容 SECRET_BODY', chars: 18, tokens: 9 },
        { id: 'a2', kind: 'document', text: '全文', chars: 500, totalChars: 9000, range: { kind: 'chunk', index: 1, total: 3, start: 0, end: 500, heading: '第二章' }, truncated: true },
      ],
    },
    {
      id: 'm1',
      role: 'assistant',
      content: '润色结果：\n\n- 要点一\n- Authorization: Bearer abcdefghijklmnopqrstuvwxyz123456',
      createdAt: new Date(2026, 11, 14, 9, 7).getTime(),
      status: 'done',
      connectorName: 'DeepSeek',
      model: 'deepseek-chat',
      usage: { inputTokens: 120, outputTokens: 40 },
    },
    { id: 'u2', role: 'user', content: '再短一点', createdAt: new Date(2026, 11, 14, 9, 8).getTime() },
    { id: 'm2', role: 'assistant', content: '', createdAt: new Date(2026, 11, 14, 9, 9).getTime(), status: 'error', error: '401 invalid api_key=sk-proj-ABCDEFGHIJKLMNOPQRSTUV', connectorName: 'Claude', model: 'claude-sonnet-5-5' },
  ],
});

describe('exportConversation', () => {
  it('renders title, times, models, every turn and attachment metadata', () => {
    const md = conversationToMarkdown(conv(), { now: new Date(2026, 11, 14, 10, 0).getTime(), host: 'word', secrets: ['sk-test-123456'] });
    expect(md.startsWith('# 季度汇报 \\| 草稿\n')).toBe(true);
    expect(md).toContain('- 创建时间：2026-12-14 09:05');
    expect(md).toContain('- 导出时间：2026-12-14 10:00');
    expect(md).toContain('- 模型：DeepSeek · deepseek-chat，Claude · claude-sonnet-5-5');
    expect(md).toContain('- 消息数：4');
    expect(md).toContain('## 🧑 用户 · 第 1 轮 · 2026-12-14 09:06');
    expect(md).toContain('## 🧑 用户 · 第 2 轮');
    expect(md).toContain('## 🤖 AI（DeepSeek · deepseek-chat） · 2026-12-14 09:07');
    expect(md).toContain('- 选区 · 18 字 · ≈9 tokens');
    expect(md).toContain('- 全文 · 500 字 · 第 2/3 段「第二章」 · 原文 9000 字 · 已截断');
    expect(md).toContain('> 状态：出错');
    expect(md).toContain('tokens：输入 120 / 输出 40');
    expect(md).toContain('- 要点一');
  });

  it('never contains attachment text or API keys', () => {
    const md = conversationToMarkdown(conv(), { secrets: ['sk-test-123456', undefined, ''] });
    expect(md).not.toContain('SECRET_BODY');
    expect(md).not.toContain('sk-test-123456');
    expect(md).not.toContain('abcdefghijklmnopqrstuvwxyz123456');
    expect(md).not.toContain('ABCDEFGHIJKLMNOPQRSTUV');
    expect(md.split(REDACTED).length - 1).toBeGreaterThanOrEqual(3);
  });

  it('redacts common key formats', () => {
    expect(redactSecrets('a sk-ant-api03-AAAAAAAAAAAAAAAA b')).toBe(`a ${REDACTED} b`);
    expect(redactSecrets('AIzaSyA1234567890abcdefghijklmn')).toBe(REDACTED);
    expect(redactSecrets('x-api-key: abcdef1234567890')).toBe(`x-api-key: ${REDACTED}`);
    expect(redactSecrets('Bearer eyJhbGciOiJIUzI1NiJ9.payload')).toBe(`Bearer ${REDACTED}`);
    expect(redactSecrets('普通文本 sk 不受影响')).toBe('普通文本 sk 不受影响');
    expect(describeAttachment({ id: 'x', kind: 'document', text: '', chars: 10, range: { kind: 'headTail', headChars: 5, tailChars: 5, omittedChars: 90 } })).toContain('首尾窗口（省略 90 字）');
  });

  it('builds safe file names and handles download / clipboard availability', async () => {
    const now = new Date(2026, 11, 14, 9, 30).getTime();
    expect(exportFileName({ title: '季度汇报 | 草稿/v2?' }, now)).toBe('季度汇报 草稿 v2-20261214-0930.md');
    expect(exportFileName({ title: '...' }, now)).toBe('conversation-20261214-0930.md');
    expect(downloadMarkdown('x', 'a.md', null)).toBe(false);

    const create = vi.fn(() => 'blob:1');
    const revoke = vi.fn();
    Object.assign(URL, { createObjectURL: create, revokeObjectURL: revoke });
    const click = vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => undefined);
    expect(downloadMarkdown('# hi', 'a.md')).toBe(true);
    expect(click).toHaveBeenCalledTimes(1);
    expect(create).toHaveBeenCalledWith(expect.any(Blob));
    expect(document.querySelector('a[download]')).toBeNull();

    const writeText = vi.fn(async () => undefined);
    expect(await copyMarkdown('md', { writeText })).toBe(true);
    expect(writeText).toHaveBeenCalledWith('md');
    expect(await copyMarkdown('md', { writeText: async () => Promise.reject(new Error('denied')) })).toBe(false);
    expect(await copyMarkdown('md', undefined)).toBe(false);
  });
});

// ---------------------------------------------------------------- UI
describe('TemplatePicker UI', () => {
  it('picks a template for the host and fills the input', () => {
    const onPick = vi.fn();
    const onClose = vi.fn();
    render(<TemplatePicker store={new PromptTemplateStore(new MemoryStorage())} host="excel" onPick={onPick} onClose={onClose} />);
    expect(screen.queryByText('PPT 逐页讲稿')).toBeNull();
    fireEvent.click(screen.getByText('公式解释与排错'));
    expect(onPick).toHaveBeenCalledWith(expect.stringContaining('【角色设定】你是 Excel 公式专家'), expect.objectContaining({ id: 'builtin.formula-explain' }));
    expect(onClose).toHaveBeenCalled();
  });

  it('adds, edits and deletes custom templates with validation', () => {
    const storage = new MemoryStorage();
    const store = new PromptTemplateStore(storage);
    render(<TemplatePicker store={store} host="word" onPick={() => undefined} onClose={() => undefined} />);
    fireEvent.click(screen.getByRole('tab', { name: '管理自定义' }));
    expect(screen.getByText('还没有自定义模板')).toBeTruthy();
    fireEvent.click(screen.getByText('＋ 新增模板'));
    fireEvent.click(screen.getByText('保存模板'));
    expect(screen.getByText('请填写模板名称')).toBeTruthy();
    expect(screen.getByText('请填写指令模板')).toBeTruthy();

    fireEvent.change(screen.getByLabelText('模板名称'), { target: { value: '合同审阅' } });
    fireEvent.change(screen.getByLabelText('模板分类'), { target: { value: '法务' } });
    expect((screen.getByLabelText('适用宿主') as HTMLSelectElement).value).toBe('word');
    fireEvent.change(screen.getByLabelText('指令模板'), { target: { value: '找出合同风险条款' } });
    fireEvent.click(screen.getByText('保存模板'));
    expect(screen.getByText('合同审阅')).toBeTruthy();
    expect(new PromptTemplateStore(storage).customTemplates()[0]).toMatchObject({ name: '合同审阅', category: '法务', host: 'word' });

    fireEvent.click(screen.getByRole('button', { name: '编辑 合同审阅' }));
    expect((screen.getByLabelText('指令模板') as HTMLTextAreaElement).value).toBe('找出合同风险条款');
    fireEvent.change(screen.getByLabelText('模板名称'), { target: { value: '合同风险审阅' } });
    fireEvent.click(screen.getByText('保存模板'));
    expect(screen.getByText('合同风险审阅')).toBeTruthy();

    fireEvent.click(screen.getByRole('tab', { name: '选择模板' }));
    expect(screen.getByText('合同风险审阅')).toBeTruthy();
    fireEvent.click(screen.getByRole('tab', { name: '管理自定义' }));
    fireEvent.click(screen.getByRole('button', { name: '删除 合同风险审阅' }));
    fireEvent.click(screen.getByText('确认删除'));
    expect(screen.queryByText('合同风险审阅')).toBeNull();
    expect(store.customTemplates()).toEqual([]);
  });

  it('shows a warning when saving only works in memory', () => {
    const quota = new QuotaStorage();
    quota.full = true;
    render(<TemplatePicker store={new PromptTemplateStore(quota)} host="word" onPick={() => undefined} onClose={() => undefined} />);
    fireEvent.click(screen.getByRole('tab', { name: '管理自定义' }));
    fireEvent.click(screen.getByText('＋ 新增模板'));
    fireEvent.change(screen.getByLabelText('模板名称'), { target: { value: 'tmp' } });
    fireEvent.change(screen.getByLabelText('指令模板'), { target: { value: 'x' } });
    fireEvent.click(screen.getByText('保存模板'));
    expect(screen.getByRole('status').textContent).toContain('空间不足');
    expect(screen.getByText('tmp')).toBeTruthy();
  });
});

describe('chat integration: 模板 button and 导出 menu', () => {
  function renderApp() {
    const store = new ProviderConfigStore(new MemoryStorage());
    store.upsert({ name: 'DeepSeek', kind: 'openai-compatible', baseUrl: 'https://api.deepseek.com/v1', apiKey: 'sk-test-123456', model: 'deepseek-chat' });
    const rec = recordingFetch(() => streamResponse([openAIStream(['好的，', '已润色。'])]));
    render(<App adapter={new MockDocumentAdapter('正文')} hostInfo={{ host: 'mock', reason: 'test' }} store={store} conversations={new ConversationStore(new MemoryStorage())} fetchImpl={rec.fetchImpl} />);
    return rec;
  }

  it('fills the input from a template, then exports the conversation without the API key', async () => {
    const rec = renderApp();
    const exportBtn = screen.getByRole('button', { name: '导出 Markdown' }) as HTMLButtonElement;
    expect(exportBtn.disabled).toBe(true);

    fireEvent.click(screen.getByRole('button', { name: 'Prompt 模板' }));
    fireEvent.click(within(screen.getByRole('region', { name: 'Prompt 模板' })).getByText('会议纪要结构化'));
    const input = screen.getByLabelText('消息输入') as HTMLTextAreaElement;
    expect(input.value).toContain('结构化纪要');
    expect(screen.queryByRole('region', { name: 'Prompt 模板' })).toBeNull();

    fireEvent.change(input, { target: { value: '测试 sk-test-123456' } });
    await act(async () => {
      fireEvent.keyDown(input, { key: 'Enter' });
    });
    await waitFor(() => expect(screen.getByText('已润色。', { exact: false })).toBeTruthy());
    expect(rec.calls).toHaveLength(1);

    const writeText = vi.fn(async (_: string) => undefined);
    Object.defineProperty(navigator, 'clipboard', { value: { writeText }, configurable: true });
    expect(exportBtn.disabled).toBe(false);
    fireEvent.click(exportBtn);
    await act(async () => {
      fireEvent.click(screen.getByRole('menuitem', { name: '复制 Markdown' }));
    });
    await waitFor(() => expect(screen.getByText('✓ 已复制 Markdown 到剪贴板')).toBeTruthy());
    const md = writeText.mock.calls[0][0];
    expect(md).toContain('## 🤖 AI（DeepSeek · deepseek-chat）');
    expect(md).toContain('好的，已润色。');
    expect(md).not.toContain('sk-test-123456');
    expect(md).toContain(REDACTED);
  });

  it('ExportMenu reports download failure and success', () => {
    const onResult = vi.fn();
    const download = vi.fn(() => false);
    const { rerender } = render(<ExportMenu conversation={conv()} onResult={onResult} download={download} />);
    fireEvent.click(screen.getByRole('button', { name: '导出 Markdown' }));
    fireEvent.click(screen.getByRole('menuitem', { name: '下载 .md 文件' }));
    expect(download).toHaveBeenCalledWith(expect.stringContaining('# 季度汇报'), expect.stringMatching(/^季度汇报 草稿-\d{8}-\d{4}\.md$/));
    expect(onResult).toHaveBeenLastCalledWith(expect.stringContaining('不支持下载'), false);
    rerender(<ExportMenu conversation={conv()} onResult={onResult} download={() => true} />);
    fireEvent.click(screen.getByRole('button', { name: '导出 Markdown' }));
    fireEvent.click(screen.getByRole('menuitem', { name: '下载 .md 文件' }));
    expect(onResult).toHaveBeenLastCalledWith(expect.stringContaining('✓ 已导出'), true);
  });
});
