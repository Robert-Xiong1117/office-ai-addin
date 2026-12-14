import type { MockHostKind } from '../../office/detect';
import '../ux.css';

const OPTIONS: Array<{ id: MockHostKind; label: string; title: string }> = [
  { id: 'word', label: 'Word', title: '模拟 Word 文档（?mockHost=word）' },
  { id: 'excel', label: 'Excel', title: '模拟 Excel 表格（?mockHost=excel）' },
  { id: 'powerpoint', label: 'PPT', title: '模拟 PowerPoint 演示稿（?mockHost=powerpoint）' },
];

/** Thin strip shown only in the browser mock: switch the simulated Office host in one click. */
export function MockHostSwitcher({ current, onSwitch }: { current: MockHostKind; onSwitch: (kind: MockHostKind) => void }) {
  return (
    <div className="mock-host-switch" role="radiogroup" aria-label="模拟宿主">
      <small className="muted">模拟宿主</small>
      {OPTIONS.map((o) => (
        <button key={o.id} type="button" role="radio" aria-checked={current === o.id} title={o.title} onClick={() => current !== o.id && onSwitch(o.id)}>
          {o.label}
        </button>
      ))}
    </div>
  );
}
