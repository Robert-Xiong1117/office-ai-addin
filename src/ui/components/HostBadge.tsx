import type { HostInfo } from '../../office/detect';

const LABELS: Record<HostInfo['host'], string> = {
  word: 'Word',
  excel: 'Excel',
  powerpoint: 'PowerPoint',
  mock: 'Browser Mock',
};

export function HostBadge({ info }: { info: HostInfo }) {
  const live = info.host !== 'mock' && !info.isMock;
  return (
    <span
      className={`badge ${live ? 'badge-live' : 'badge-mock'}`}
      title={live ? `Live Office · ${info.platform ?? ''}` : `浏览器模拟模式${info.reason ? `（${info.reason}）` : ''}`}
      data-testid="host-badge"
    >
      <span className="dot" />
      <span className="badge-label">{live ? `Live · ${LABELS[info.host]}` : info.isMock ? `Mock · ${LABELS[info.host]}` : LABELS.mock}</span>
    </span>
  );
}
