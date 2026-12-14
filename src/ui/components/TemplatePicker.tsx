import { useState, useSyncExternalStore, useCallback } from 'react';
import '../templates.css';
import {
  TEMPLATE_HOST_LABELS,
  TEMPLATE_HOSTS,
  TEMPLATE_VARIABLES,
  templateToInput,
  type PromptTemplate,
  type PromptTemplateInput,
  type PromptTemplateStore,
  type TemplateHost,
} from '../../core/promptTemplates';

interface Props {
  store: PromptTemplateStore;
  /** Current Office host: templates for other hosts are hidden (except in the browser mock). */
  host?: string;
  /** Fill the chat input with the template text. */
  onPick: (text: string, template: PromptTemplate) => void;
  onClose: () => void;
}

type Draft = PromptTemplateInput & { id?: string };

const emptyDraft = (host?: string): Draft => ({
  name: '',
  category: '',
  host: (TEMPLATE_HOSTS as readonly string[]).includes(host ?? '') ? (host as TemplateHost) : 'any',
  system: '',
  instruction: '',
});

function useTemplates(store: PromptTemplateStore) {
  const subscribe = useCallback((cb: () => void) => store.subscribe(cb), [store]);
  return useSyncExternalStore(subscribe, () => store.list());
}

/** Compact popover above the composer: pick a template, or manage custom templates. */
export function TemplatePicker({ store, host, onPick, onClose }: Props) {
  const all = useTemplates(store);
  const [mode, setMode] = useState<'pick' | 'manage'>('pick');
  const [draft, setDraft] = useState<Draft | null>(null);
  const [errors, setErrors] = useState<Record<string, string>>({});
  const [confirmDelete, setConfirmDelete] = useState<string | null>(null);
  const [warning, setWarning] = useState<string | null>(store.lastError);

  const visible = all.filter((t) => !host || host === 'mock' || t.host === 'any' || t.host === host);
  const groups = new Map<string, PromptTemplate[]>();
  for (const t of visible) groups.set(t.category, [...(groups.get(t.category) ?? []), t]);
  const custom = all.filter((t) => !t.builtin);

  const save = () => {
    if (!draft) return;
    const { id, ...input } = draft;
    const r = id ? store.update(id, input) : store.add(input);
    if (!r.ok) {
      setErrors(r.errors);
      return;
    }
    setErrors({});
    setDraft(null);
    setWarning(r.persisted ? null : store.lastError);
  };

  const remove = (id: string) => {
    const r = store.remove(id);
    setConfirmDelete(null);
    setWarning(r.persisted ? null : store.lastError);
  };

  const field = (key: keyof PromptTemplateInput) => ({
    value: (draft?.[key] as string | undefined) ?? '',
    'aria-invalid': errors[key] ? true : undefined,
    onChange: (e: { target: { value: string } }) => setDraft((d) => (d ? { ...d, [key]: e.target.value } : d)),
  });

  return (
    <section className="template-picker" aria-label="Prompt 模板">
      <div className="panel-head">
        <div className="seg" role="tablist" aria-label="模板模式">
          <button type="button" role="tab" aria-selected={mode === 'pick'} className="btn ghost sm" onClick={() => { setMode('pick'); setDraft(null); }}>
            选择模板
          </button>
          <button type="button" role="tab" aria-selected={mode === 'manage'} className="btn ghost sm" onClick={() => setMode('manage')}>
            管理自定义
          </button>
        </div>
        <button type="button" className="btn ghost sm" aria-label="关闭模板" onClick={onClose}>
          ×
        </button>
      </div>

      {warning && (
        <p className="notice warn" role="status">
          {warning}
        </p>
      )}

      {mode === 'pick' ? (
        <div className="template-list">
          <VariableHint />
          {!visible.length && <p className="muted empty">当前宿主没有可用模板</p>}
          {[...groups].map(([category, items]) => (
            <div key={category} className="template-group">
              <small className="muted">{category}</small>
              <ul>
                {items.map((t) => (
                  <li key={t.id}>
                    <button
                      type="button"
                      className="template-item"
                      title={t.instruction}
                      onClick={() => {
                        onPick(templateToInput(t), t);
                        onClose();
                      }}
                    >
                      <span>{t.name}</span>
                      <small className="muted">
                        {TEMPLATE_HOST_LABELS[t.host]}
                        {t.builtin ? ' · 内置' : ''}
                      </small>
                    </button>
                  </li>
                ))}
              </ul>
            </div>
          ))}
        </div>
      ) : draft ? (
        <form
          className="template-form"
          aria-label={draft.id ? '编辑模板' : '新增模板'}
          onSubmit={(e) => {
            e.preventDefault();
            save();
          }}
        >
          <label>
            名称
            <input aria-label="模板名称" maxLength={60} {...field('name')} />
          </label>
          {errors.name && <small className="error-text">{errors.name}</small>}
          <div className="row">
            <label className="grow">
              分类
              <input aria-label="模板分类" placeholder="自定义" {...field('category')} />
            </label>
            <label>
              适用宿主
              <select aria-label="适用宿主" value={draft.host} onChange={(e) => setDraft({ ...draft, host: e.target.value as TemplateHost })}>
                {TEMPLATE_HOSTS.map((h) => (
                  <option key={h} value={h}>
                    {TEMPLATE_HOST_LABELS[h]}
                  </option>
                ))}
              </select>
            </label>
          </div>
          {errors.category && <small className="error-text">{errors.category}</small>}
          <label>
            系统 / 角色模板（可选）
            <textarea aria-label="系统模板" rows={2} {...field('system')} />
          </label>
          {errors.system && <small className="error-text">{errors.system}</small>}
          <label>
            指令模板
            <textarea aria-label="指令模板" rows={3} {...field('instruction')} />
          </label>
          {errors.instruction && <small className="error-text">{errors.instruction}</small>}
          <VariableHint />
          <div className="row end">
            <button type="button" className="btn ghost sm" onClick={() => { setDraft(null); setErrors({}); }}>
              取消
            </button>
            <button type="submit" className="btn primary sm">
              保存模板
            </button>
          </div>
        </form>
      ) : (
        <div className="template-list">
          <button type="button" className="btn sm" onClick={() => { setErrors({}); setDraft(emptyDraft(host)); }}>
            ＋ 新增模板
          </button>
          {!custom.length && <p className="muted empty">还没有自定义模板</p>}
          <ul>
            {custom.map((t) => (
              <li key={t.id} className="template-row">
                <span className="template-name" title={t.instruction}>
                  {t.name}
                  <small className="muted"> · {t.category} · {TEMPLATE_HOST_LABELS[t.host]}</small>
                </span>
                <button
                  type="button"
                  className="btn ghost sm"
                  aria-label={`编辑 ${t.name}`}
                  onClick={() => {
                    setErrors({});
                    setDraft({ id: t.id, name: t.name, category: t.category, host: t.host, system: t.system ?? '', instruction: t.instruction });
                  }}
                >
                  编辑
                </button>
                {confirmDelete === t.id ? (
                  <button type="button" className="btn sm danger" onClick={() => remove(t.id)}>
                    确认删除
                  </button>
                ) : (
                  <button type="button" className="btn ghost sm danger" aria-label={`删除 ${t.name}`} onClick={() => setConfirmDelete(t.id)}>
                    删除
                  </button>
                )}
              </li>
            ))}
          </ul>
        </div>
      )}
    </section>
  );
}

/** One-line legend of the supported placeholders (full description on hover). */
function VariableHint() {
  return (
    <small className="muted template-vars" data-testid="template-vars" title={TEMPLATE_VARIABLES.map((v) => `{{${v.name}}}：${v.label}`).join('\n')}>
      变量：{TEMPLATE_VARIABLES.map((v) => (
        <code key={v.name} title={v.label}>{`{{${v.name}}}`}</code>
      ))}
      ，选用时自动填入
    </small>
  );
}
