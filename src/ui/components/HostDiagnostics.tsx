import { useMemo, useState } from 'react';
import type { HostInfo } from '../../office/detect';
import type { DocumentCapabilities, HostKind, OfficeDocumentAdapter } from '../../office/types';
import { isEnabled, type ProviderSettings } from '../../providers/configStore';
import { joinUrl } from '../../providers/base';
import { DEFAULT_PROXY_URL, defaultFetch } from '../../providers/proxy';
import type { FetchLike } from '../../providers/types';
import { useCopyFeedback } from '../hooks';

export type WordApiStatus = 'supported' | 'unsupported' | 'unavailable';

export interface WordApiRow {
  version: '1.3' | '1.4' | '1.5' | '1.6';
  feature: string;
  status: WordApiStatus;
}

export type ProxyDiagnosisKind =
  | 'ok'
  | 'mixed-content'
  | 'mixed-content-warn'
  | 'cert-untrusted'
  | 'https-unreachable-or-cert'
  | 'unreachable'
  | 'origin-blocked'
  | 'timeout'
  | 'http-error'
  | 'invalid-url';

export interface ProxyDiagnosis {
  ok: boolean;
  kind: ProxyDiagnosisKind;
  latencyMs: number;
  proxyUrl: string;
  version?: string;
  message: string;
  suggestion?: string;
}

export interface HostDiagnosticsSnapshot {
  timestamp: string;
  host: HostKind;
  hostLabel: string;
  isLive: boolean;
  platform: string;
  officeJsStatus: 'ready' | 'loaded-outside-office' | 'not-loaded';
  officeJsLabel: string;
  officeJsReason?: string;
  pageProtocol: string;
  pageOrigin: string;
  isHttps: boolean;
  wordApi: WordApiRow[];
  capabilities: DocumentCapabilities;
  proxy: {
    url: string;
    mixedContent: boolean;
    totalConnectors: number;
    enabledConnectors: number;
    usingProxyCount: number;
  };
  proxyCheck?: ProxyDiagnosis;
}

export interface HostDiagnosticsProps {
  hostInfo: HostInfo;
  adapter: OfficeDocumentAdapter;
  settings: ProviderSettings;
  fetchImpl?: FetchLike;
  onClose?: () => void;
  /** Injectable overrides for deterministic tests. */
  pageLocation?: { protocol: string; origin: string };
  officeGlobal?: unknown;
  isSetSupported?: (name: string, version: string) => boolean;
}

const HOST_LABELS: Record<HostKind, string> = {
  word: 'Word',
  excel: 'Excel',
  powerpoint: 'PowerPoint',
  mock: 'Browser Mock',
};

const WORD_API_SPECS: ReadonlyArray<{ version: '1.3' | '1.4' | '1.5' | '1.6'; feature: string }> = [
  { version: '1.3', feature: '读写选区 / 全文 / 替换与插入' },
  { version: '1.4', feature: '文档批注（insertComment）' },
  { version: '1.5', feature: '修订模式写入（Track Changes）' },
  { version: '1.6', feature: '逐条修订管理（接受 / 拒绝 TrackedChange）' },
];

const CAPABILITY_LABELS: ReadonlyArray<{ key: keyof DocumentCapabilities; label: string }> = [
  { key: 'readSelection', label: '读选区' },
  { key: 'readDocument', label: '读全文' },
  { key: 'replaceSelection', label: '替换选区' },
  { key: 'insertAfterSelection', label: '插入后方' },
  { key: 'addComment', label: '批注' },
  { key: 'trackChanges', label: '修订模式' },
  { key: 'manageRevisions', label: '修订管理' },
];

/** Strip credentials, query strings and fragments so copied URLs never leak tokens. */
export function sanitizeUrlForDiagnostics(rawUrl: string): string {
  const trimmed = rawUrl.trim();
  if (!trimmed) return '(未配置)';
  try {
    const u = new URL(trimmed);
    const path = u.pathname === '/' ? '' : u.pathname;
    return `${u.protocol}//${u.host}${path}`;
  } catch {
    return '(无效地址)';
  }
}

/** Defensive redaction for any freeform string that enters copied diagnostics. */
export function redactSensitiveText(text: string): string {
  return text
    .replace(/\b((?:authorization|proxy-authorization|x-api-key|api-key|cookie|set-cookie)\s*[:=]\s*)[^\r\n]+/gi, '$1[REDACTED]')
    .replace(/\b(sk-[A-Za-z0-9_-]{6,}|sk-ant-[A-Za-z0-9_-]{6,}|AIza[0-9A-Za-z_-]{10,})\b/g, '[REDACTED]')
    .replace(/\b(Bearer\s+)[A-Za-z0-9._~+/=-]{6,}/gi, '$1[REDACTED]')
    .replace(/([?&](?:api_?key|key|token|secret)=)[^&\s]+/gi, '$1[REDACTED]');
}

/** True when an HTTPS page is configured to talk to an HTTP local proxy (blocked by Word WebView). */
export function isMixedContent(pageProtocol: string, proxyUrl: string): boolean {
  if (pageProtocol !== 'https:') return false;
  try {
    return new URL(proxyUrl.trim()).protocol === 'http:';
  } catch {
    return false;
  }
}

interface OfficeRequirementsLike {
  context?: {
    requirements?: {
      isSetSupported?: (name: string, version: string) => boolean;
    };
  };
}

/** Probe WordApi 1.3 / 1.4 / 1.5 / 1.6 support safely in both real Office and browser-mock environments. */
export function probeWordApiMatrix(opts: {
  host: HostKind;
  isSetSupported?: (name: string, version: string) => boolean;
  officeGlobal?: unknown;
}): WordApiRow[] {
  const office = (opts.officeGlobal ?? (globalThis as { Office?: unknown }).Office) as OfficeRequirementsLike | undefined;
  const checker =
    opts.isSetSupported ??
    (typeof office?.context?.requirements?.isSetSupported === 'function'
      ? (name: string, ver: string) => {
          try {
            return Boolean(office.context!.requirements!.isSetSupported!(name, ver));
          } catch {
            return false;
          }
        }
      : undefined);

  return WORD_API_SPECS.map((spec) => {
    if (!checker) {
      return { ...spec, status: 'unavailable' };
    }
    if (opts.host !== 'word' && !opts.isSetSupported) {
      return { ...spec, status: 'unavailable' };
    }
    let supported = false;
    try {
      supported = Boolean(checker('WordApi', spec.version));
    } catch {
      supported = false;
    }
    return { ...spec, status: supported ? 'supported' : 'unsupported' };
  });
}

const TLS_ERROR_RE = /cert|ssl|tls|untrusted|self[- ]?signed|err_cert|certificate|x509|handshake/i;

/** Run `/health` check against the local proxy and classify Mixed Content / TLS / unreachable issues. */
export async function diagnoseProxyConnectivity(opts: {
  pageProtocol: string;
  proxyUrl: string;
  fetchImpl?: FetchLike;
  timeoutMs?: number;
}): Promise<ProxyDiagnosis> {
  const rawUrl = opts.proxyUrl.trim() || DEFAULT_PROXY_URL;
  const safeUrl = sanitizeUrlForDiagnostics(rawUrl);
  let parsed: URL;
  try {
    parsed = new URL(rawUrl);
    if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') throw new Error('bad protocol');
  } catch {
    return {
      ok: false,
      kind: 'invalid-url',
      latencyMs: 0,
      proxyUrl: safeUrl,
      message: '本地代理地址格式无效',
      suggestion: '请填写完整的本地代理地址（Word 实测推荐使用 https://localhost:8787）。',
    };
  }

  const mixed = isMixedContent(opts.pageProtocol, rawUrl);
  const fetchImpl = opts.fetchImpl ?? defaultFetch;
  const timeoutMs = opts.timeoutMs ?? 3500;
  const started = Date.now();
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), timeoutMs);

  try {
    const res = await fetchImpl(joinUrl(rawUrl, 'health'), { method: 'GET', signal: ctrl.signal });
    const latencyMs = Date.now() - started;
    if (res.status === 403) {
      return {
        ok: false,
        kind: 'origin-blocked',
        latencyMs,
        proxyUrl: safeUrl,
        message: '本地代理拒绝了当前页面来源（HTTP 403）',
        suggestion: '请确认任务窗格运行在 https://localhost:3000，或将该页面源加入 PROXY_ALLOWED_ORIGINS。',
      };
    }
    if (!res.ok) {
      return {
        ok: false,
        kind: 'http-error',
        latencyMs,
        proxyUrl: safeUrl,
        message: `代理返回 HTTP ${res.status}`,
        suggestion: '请确认 8787 端口运行的是本项目的本地 CORS 代理（npm run word:start 或 PROXY_HTTPS=1 npm run proxy）。',
      };
    }
    const json = (await res.json().catch(() => undefined)) as { ok?: boolean; version?: string } | undefined;
    if (!json?.ok) {
      return {
        ok: false,
        kind: 'http-error',
        latencyMs,
        proxyUrl: safeUrl,
        message: '目标地址不是 Office AI 本地代理',
        suggestion: '请检查 8787 端口是否被其他服务占用：lsof -nP -iTCP:8787 -sTCP:LISTEN',
      };
    }
    if (mixed) {
      return {
        ok: true,
        kind: 'mixed-content-warn',
        latencyMs,
        proxyUrl: safeUrl,
        version: json.version,
        message: `代理已响应（${latencyMs} ms），但存在混合内容风险（HTTPS → HTTP）`,
        suggestion:
          'Word for Mac 的 WebView 会拦截 HTTPS 页面请求 HTTP 代理。请改用 PROXY_HTTPS=1 npm run proxy（或 npm run word:start），并将代理地址设为 https://localhost:8787。',
      };
    }
    return {
      ok: true,
      kind: 'ok',
      latencyMs,
      proxyUrl: safeUrl,
      version: json.version,
      message: `本地代理连通正常 · ${latencyMs} ms${json.version ? `（v${json.version}）` : ''}`,
    };
  } catch (e) {
    const latencyMs = Date.now() - started;
    const errMsg = e instanceof Error ? e.message : String(e);

    if (ctrl.signal.aborted) {
      return {
        ok: false,
        kind: 'timeout',
        latencyMs,
        proxyUrl: safeUrl,
        message: '检测本地代理超时',
        suggestion: '请检查本地代理进程是否卡顿或被本机防火墙拦截，重启 npm run word:start 后重试。',
      };
    }
    if (mixed) {
      return {
        ok: false,
        kind: 'mixed-content',
        latencyMs,
        proxyUrl: safeUrl,
        message: '混合内容拦截（Mixed Content）：HTTPS 页面请求了 HTTP 本地代理',
        suggestion:
          'Word for Mac 的 WebView 会直接阻止 HTTPS 任务窗格请求 HTTP 代理。请启动 HTTPS 代理（PROXY_HTTPS=1 npm run proxy 或 npm run word:start），并把代理地址改为 https://localhost:8787。',
      };
    }
    if (parsed.protocol === 'https:' && TLS_ERROR_RE.test(errMsg)) {
      return {
        ok: false,
        kind: 'cert-untrusted',
        latencyMs,
        proxyUrl: safeUrl,
        message: 'HTTPS 本地代理证书未受信任（TLS 握手失败）',
        suggestion:
          '请在终端手动执行 npx office-addin-dev-certs install 并在 macOS 钥匙串弹窗中授权信任；随后可先在 Safari 打开一次 https://localhost:8787/health 确认无证书告警，再重启 Word。',
      };
    }
    if (parsed.protocol === 'https:') {
      return {
        ok: false,
        kind: 'https-unreachable-or-cert',
        latencyMs,
        proxyUrl: safeUrl,
        message: '无法连接 HTTPS 本地代理（代理未启动或自签名证书未信任）',
        suggestion:
          '1) 确认已运行 npm run word:start 或 PROXY_HTTPS=1 npm run proxy；2) 若已启动仍失败，通常是本地开发证书未被系统信任，请运行 npx office-addin-dev-certs install 授权后重启 Word。',
      };
    }
    return {
      ok: false,
      kind: 'unreachable',
      latencyMs,
      proxyUrl: safeUrl,
      message: '无法连接本地代理',
      suggestion: '请先在终端运行 npm run proxy；若在 Word 桌面版中调试，请使用 npm run word:start 并将代理地址改为 https://localhost:8787。',
    };
  } finally {
    clearTimeout(timer);
  }
}

export function buildDiagnosticsSnapshot(input: {
  hostInfo: HostInfo;
  adapter: OfficeDocumentAdapter;
  settings: ProviderSettings;
  pageLocation?: { protocol: string; origin: string };
  officeGlobal?: unknown;
  isSetSupported?: (name: string, version: string) => boolean;
  proxyCheck?: ProxyDiagnosis;
  now?: Date;
}): HostDiagnosticsSnapshot {
  const loc = input.pageLocation ?? (typeof window !== 'undefined' ? { protocol: window.location.protocol, origin: window.location.origin } : { protocol: 'unknown:', origin: 'unknown' });
  const officeObj = input.officeGlobal ?? (globalThis as { Office?: unknown }).Office;
  const officeJsStatus: HostDiagnosticsSnapshot['officeJsStatus'] =
    input.adapter.isLive && input.hostInfo.host !== 'mock'
      ? 'ready'
      : officeObj && typeof (officeObj as { onReady?: unknown }).onReady === 'function'
        ? 'loaded-outside-office'
        : 'not-loaded';

  const officeJsLabel =
    officeJsStatus === 'ready'
      ? '已初始化（Office.onReady 就绪）'
      : officeJsStatus === 'loaded-outside-office'
        ? '已加载脚本，未检测到 Office 宿主'
        : '未加载（浏览器模拟模式）';

  const rawProxy = input.settings.proxyUrl || DEFAULT_PROXY_URL;
  const safeProxy = sanitizeUrlForDiagnostics(rawProxy);
  const enabledConnectors = input.settings.providers.filter(isEnabled);

  const snapshot: HostDiagnosticsSnapshot = {
    timestamp: (input.now ?? new Date()).toISOString(),
    host: input.hostInfo.host,
    hostLabel: HOST_LABELS[input.hostInfo.host],
    isLive: input.adapter.isLive,
    platform: input.hostInfo.platform ?? (input.hostInfo.host === 'mock' ? 'Browser' : 'Unknown'),
    officeJsStatus,
    officeJsLabel,
    officeJsReason: input.hostInfo.reason ? redactSensitiveText(input.hostInfo.reason) : undefined,
    pageProtocol: loc.protocol,
    pageOrigin: sanitizeUrlForDiagnostics(loc.origin),
    isHttps: loc.protocol === 'https:',
    wordApi: probeWordApiMatrix({
      host: input.hostInfo.host,
      isSetSupported: input.isSetSupported,
      officeGlobal: input.officeGlobal,
    }),
    capabilities: { ...input.adapter.capabilities },
    proxy: {
      url: safeProxy,
      mixedContent: isMixedContent(loc.protocol, rawProxy),
      totalConnectors: input.settings.providers.length,
      enabledConnectors: enabledConnectors.length,
      usingProxyCount: input.settings.providers.filter((p) => p.connectionMode === 'proxy').length,
    },
    proxyCheck: input.proxyCheck,
  };
  // Keys need not have a vendor prefix; freeform errors and URL paths can echo
  // any configured credential. Redact known secrets before display or copy.
  const secrets = input.settings.providers.flatMap((p) => [p.apiKey, ...Object.entries(p.extraHeaders ?? {})
    .filter(([name]) => /authorization|key|token|secret|cookie/i.test(name)).map(([, value]) => value)])
    .filter(Boolean).sort((a, b) => b.length - a.length);
  const sanitize = (value: unknown): unknown => {
    if (typeof value === 'string') return redactSensitiveText(secrets.reduce((s, secret) => s.split(secret).join('[REDACTED]'), value));
    if (Array.isArray(value)) return value.map(sanitize);
    if (value && typeof value === 'object') return Object.fromEntries(Object.entries(value).map(([k, v]) => [k, sanitize(v)]));
    return value;
  };
  return sanitize(snapshot) as HostDiagnosticsSnapshot;
}

const WORD_API_TEXT: Record<WordApiStatus, string> = {
  supported: '支持',
  unsupported: '不支持',
  unavailable: '不可用（非 Word 宿主）',
};

/**
 * Format strictly sanitized diagnostics text for clipboard copy.
 * Only allowlisted runtime metadata is serialized — zero API keys, zero document text.
 */
export function formatDiagnosticsReport(snapshot: HostDiagnosticsSnapshot): string {
  const lines = [
    '=== Office AI Addin · 宿主诊断报告（已脱敏） ===',
    `时间：${snapshot.timestamp}`,
    `宿主：${snapshot.hostLabel} (${snapshot.host}) · ${snapshot.isLive ? 'Live' : 'Mock'} · 平台：${snapshot.platform}`,
    `Office.js：${snapshot.officeJsLabel}${snapshot.officeJsReason ? `（${snapshot.officeJsReason}）` : ''}`,
    `页面协议：${snapshot.pageProtocol}（${snapshot.isHttps ? 'HTTPS 正常' : '非 HTTPS 警告'}） · 源：${snapshot.pageOrigin}`,
    '',
    'WordApi 能力矩阵：',
    ...snapshot.wordApi.map((row) => `  - WordApi ${row.version}（${row.feature}）：${WORD_API_TEXT[row.status]}`),
    '',
    '当前适配器能力：',
    `  ${CAPABILITY_LABELS.map((c) => `${c.label}:${snapshot.capabilities[c.key] ? '✓' : '✗'}`).join(' | ')}`,
    '',
    '本地代理配置：',
    `  地址：${snapshot.proxy.url}`,
    `  混合内容风险：${snapshot.proxy.mixedContent ? '是（HTTPS 页面 → HTTP 代理）' : '否'}`,
    `  连接器数量：共 ${snapshot.proxy.totalConnectors} 个（启用 ${snapshot.proxy.enabledConnectors}，代理模式 ${snapshot.proxy.usingProxyCount}）`,
  ];

  if (snapshot.proxyCheck) {
    lines.push(
      `  最近 /health 检测：${snapshot.proxyCheck.ok ? '通过' : '失败'} [${snapshot.proxyCheck.kind}] ${redactSensitiveText(snapshot.proxyCheck.message)}（${snapshot.proxyCheck.latencyMs} ms）`,
    );
  } else {
    lines.push('  最近 /health 检测：尚未检测');
  }

  lines.push('', '说明：本报告严格脱敏，不包含任何 API Key、连接器密钥、提示词或文档正文。');
  return redactSensitiveText(lines.join('\n'));
}

export function HostDiagnostics({
  hostInfo,
  adapter,
  settings,
  fetchImpl,
  onClose,
  pageLocation,
  officeGlobal,
  isSetSupported,
}: HostDiagnosticsProps) {
  const [proxyCheck, setProxyCheck] = useState<ProxyDiagnosis | undefined>(undefined);
  const [checking, setChecking] = useState(false);
  const { copied, copy } = useCopyFeedback();

  const snapshot = useMemo(
    () =>
      buildDiagnosticsSnapshot({
        hostInfo,
        adapter,
        settings,
        pageLocation,
        officeGlobal,
        isSetSupported,
        proxyCheck,
      }),
    [hostInfo, adapter, settings, pageLocation, officeGlobal, isSetSupported, proxyCheck],
  );

  const runProxyCheck = async () => {
    setChecking(true);
    const result = await diagnoseProxyConnectivity({
      pageProtocol: snapshot.pageProtocol,
      proxyUrl: settings.proxyUrl || DEFAULT_PROXY_URL,
      fetchImpl,
    });
    setProxyCheck(result);
    setChecking(false);
  };

  return (
    <section className="panel diag-panel" aria-label="宿主诊断" data-testid="host-diagnostics">
      <div className="panel-head">
        <h2>宿主诊断</h2>
        <div className="row">
          <button
            type="button"
            className="btn sm"
            onClick={() => void copy(formatDiagnosticsReport(snapshot))}
          >
            {copied === true ? '✓ 已复制' : copied === false ? '复制失败' : '复制诊断信息'}
          </button>
          {onClose && (
            <button type="button" className="btn ghost sm" onClick={onClose}>
              返回
            </button>
          )}
        </div>
      </div>

      {/* Runtime & Protocol */}
      <div className="diag-card">
        <div className="diag-section-title">运行时与协议</div>
        <dl className="diag-kv">
          <dt>宿主类型</dt>
          <dd>
            <span className={`badge ${snapshot.isLive ? 'badge-live' : 'badge-mock'}`}>
              <span className="dot" />
              {snapshot.hostLabel}
            </span>
            <span className="muted small"> · {snapshot.platform}</span>
          </dd>
          <dt>Office.js</dt>
          <dd>
            <span>{snapshot.officeJsLabel}</span>
            {snapshot.officeJsReason && <div className="hint">{snapshot.officeJsReason}</div>}
          </dd>
          <dt>页面协议</dt>
          <dd>
            <span className={`diag-pill ${snapshot.isHttps ? 'ok' : 'warn'}`} data-testid="diag-protocol">
              {snapshot.isHttps ? 'HTTPS ✓' : `${snapshot.pageProtocol.replace(':', '').toUpperCase()} ⚠`}
            </span>
            <span className="muted small mono"> {snapshot.pageOrigin}</span>
          </dd>
        </dl>
        {!snapshot.isHttps && (
          <div className="diag-alert warn" role="alert" data-testid="diag-http-warning">
            当前页面未使用 HTTPS（{snapshot.pageProtocol}）。Word 桌面版要求受信任的 HTTPS，请在终端运行{' '}
            <code>npm run word:start</code>（首次需先 <code>npx office-addin-dev-certs install</code>）。
          </div>
        )}
      </div>

      {/* WordApi 1.3 – 1.6 Matrix */}
      <div className="diag-card">
        <div className="diag-section-title">WordApi 能力检测矩阵</div>
        <ul className="diag-matrix" data-testid="wordapi-matrix">
          {snapshot.wordApi.map((row) => (
            <li key={row.version} className="diag-matrix-row">
              <div className="diag-matrix-main">
                <span className="mono">WordApi {row.version}</span>
                <span className="muted small">{row.feature}</span>
              </div>
              <span
                className={`diag-pill ${
                  row.status === 'supported' ? 'ok' : row.status === 'unsupported' ? 'error' : 'neutral'
                }`}
              >
                {row.status === 'supported' ? '✓ 支持' : row.status === 'unsupported' ? '✗ 不支持' : '— 非 Word'}
              </span>
            </li>
          ))}
        </ul>
        <div className="diag-caps" aria-label="当前适配器能力">
          {CAPABILITY_LABELS.map((c) => (
            <span key={c.key} className={`diag-cap ${snapshot.capabilities[c.key] ? 'ok' : 'off'}`}>
              {snapshot.capabilities[c.key] ? '✓' : '✗'} {c.label}
            </span>
          ))}
        </div>
      </div>

      {/* Local Proxy Connectivity */}
      <div className="diag-card">
        <div className="diag-section-title">本地代理连通性（/health）</div>
        <div className="diag-proxy-meta">
          <span className="muted small">当前地址：</span>
          <code className="diag-url">{snapshot.proxy.url}</code>
        </div>
        {snapshot.proxy.mixedContent && (
          <div className="diag-alert warn" role="alert" data-testid="diag-mixed-content-warning">
            检测到混合内容（HTTPS 页面 → HTTP 代理）：Word for Mac 的 WebView 会直接拦截。请使用{' '}
            <code>PROXY_HTTPS=1 npm run proxy</code>（或 <code>npm run word:start</code>），并将代理地址设为{' '}
            <code>https://localhost:8787</code>。
          </div>
        )}
        <div className="row">
          <button
            type="button"
            className="btn sm primary"
            disabled={checking}
            onClick={() => void runProxyCheck()}
          >
            {checking ? '检测中…' : '检测本地代理连通性（/health）'}
          </button>
        </div>
        {proxyCheck && (
          <div
            className={`test-result ${
              proxyCheck.ok && proxyCheck.kind === 'ok' ? 'ok' : proxyCheck.kind === 'mixed-content-warn' ? 'warn-box' : 'error'
            }`}
            role={proxyCheck.ok ? 'status' : 'alert'}
            data-testid="diag-proxy-result"
          >
            <div>
              {proxyCheck.ok ? '✓ ' : '✗ '}
              {proxyCheck.message}
            </div>
            {proxyCheck.suggestion && <div className="hint">{proxyCheck.suggestion}</div>}
          </div>
        )}
      </div>

      <p className="hint">
        隐私保护：点击「复制诊断信息」仅包含宿主类型、协议、能力矩阵与代理连通状态，绝不包含任何 API Key 或文档正文。
      </p>
    </section>
  );
}
