'use client';

import { useEffect, useState } from 'react';
import { supabase } from '@/lib/supabaseClient';
import { Task, WeeklyManualMetrics } from '@/lib/types';

interface Props {
  weekLabel: string;
  userId: string;
  canEdit: boolean;
  metrics: WeeklyManualMetrics;
  tasks?: Task[];
  onSaved: (updated: WeeklyManualMetrics) => void;
}

export function emptyMetrics(weekLabel: string): WeeklyManualMetrics {
  return {
    week_label: weekLabel,
    overall_status: 'Green',
    client_deliverables: 0,
    client_errors: 0,
    internal_errors: 0,
    escalations: 0,
    client_moms: 0,
    client_moms_missed: 0,
    onsite_moms: 0,
    onsite_moms_missed: 0,
    client_meetings: 0,
    onsite_offshore_meetings: 0,
    offshore_challenges: 'NA',
    additional_comments: '',
    value_adds: 'NA',
  };
}

export default function WeeklyMetricsCard({ weekLabel, userId, canEdit, metrics, tasks = [], onSaved }: Props) {
  const [form, setForm] = useState<WeeklyManualMetrics>(metrics);
  const [saving, setSaving] = useState(false);
  const [predicting, setPredicting] = useState(false);
  const [error, setError] = useState('');
  const [savedMsg, setSavedMsg] = useState('');

  useEffect(() => {
    setForm(metrics);
    setError('');
    setSavedMsg('');
  }, [metrics]);

  function update<K extends keyof WeeklyManualMetrics>(key: K, val: WeeklyManualMetrics[K]) {
    setForm((prev) => ({ ...prev, [key]: val }));
    setSavedMsg('');
  }

  async function handleSave(e: React.FormEvent) {
    e.preventDefault();
    setSaving(true);
    setError('');
    setSavedMsg('');

    const payload = {
      week_label: weekLabel,
      overall_status: form.overall_status,
      client_deliverables: Number(form.client_deliverables) || 0,
      client_errors: Number(form.client_errors) || 0,
      internal_errors: Number(form.internal_errors) || 0,
      escalations: Number(form.escalations) || 0,
      client_moms: Number(form.client_moms) || 0,
      client_moms_missed: Number(form.client_moms_missed) || 0,
      onsite_moms: Number(form.onsite_moms) || 0,
      onsite_moms_missed: Number(form.onsite_moms_missed) || 0,
      client_meetings: Number(form.client_meetings) || 0,
      onsite_offshore_meetings: Number(form.onsite_offshore_meetings) || 0,
      offshore_challenges: form.offshore_challenges || 'NA',
      additional_comments: form.additional_comments || '',
      value_adds: form.value_adds || 'NA',
      updated_by: userId,
    };

    const { data, error: err } = await supabase
      .from('weekly_manual_metrics')
      .upsert(payload, { onConflict: 'week_label' })
      .select()
      .single();

    setSaving(false);
    if (err) {
      setError(err.message);
      return;
    }
    setSavedMsg('Saved');
    onSaved(data as WeeklyManualMetrics);
  }

  const badgeCls =
    form.overall_status === 'Green' ? 'green' : form.overall_status === 'Red' ? 'red' : 'amber';

  return (
    <div className="card">
      <div className="toolbar" style={{ marginBottom: 12 }}>
        <div>
          <h2 style={{ marginBottom: 2 }}>
            Weekly Health Metrics <span className="muted">({weekLabel})</span>
          </h2>
          <p className="muted" style={{ margin: 0 }}>
            Feeds the Weekly Health Tracker &amp; PPT Overall Status slide.
          </p>
        </div>
        <span className={`badge ${badgeCls}`}>{form.overall_status}</span>
      </div>

      {!canEdit ? (
        <div className="grid-3">
          <div><span className="muted">Client deliverables:</span> <strong>{form.client_deliverables}</strong></div>
          <div><span className="muted">Client / Internal errors:</span> <strong>{form.client_errors} / {form.internal_errors}</strong></div>
          <div><span className="muted">Escalations:</span> <strong>{form.escalations}</strong></div>
          <div><span className="muted">Client MoMs (missed):</span> <strong>{form.client_moms} ({form.client_moms_missed})</strong></div>
          <div><span className="muted">Onsite MoMs (missed):</span> <strong>{form.onsite_moms} ({form.onsite_moms_missed})</strong></div>
          <div><span className="muted">Meetings (Client / Onsite):</span> <strong>{form.client_meetings} / {form.onsite_offshore_meetings}</strong></div>
        </div>
      ) : (
        <form onSubmit={handleSave}>
          <div className="grid-3">
            <div className="field">
              <label>Overall Status</label>
              <select
                value={form.overall_status}
                onChange={(e) => update('overall_status', e.target.value as WeeklyManualMetrics['overall_status'])}
              >
                <option value="Green">Green</option>
                <option value="Amber">Amber</option>
                <option value="Red">Red</option>
              </select>
            </div>
            <div className="field">
              <label>Client Deliverables</label>
              <input type="number" min="0" value={form.client_deliverables} onChange={(e) => update('client_deliverables', Number(e.target.value))} />
            </div>
            <div className="field">
              <label>Escalations</label>
              <input type="number" min="0" value={form.escalations} onChange={(e) => update('escalations', Number(e.target.value))} />
            </div>
            <div className="field">
              <label>Client Errors</label>
              <input type="number" min="0" value={form.client_errors} onChange={(e) => update('client_errors', Number(e.target.value))} />
            </div>
            <div className="field">
              <label>Internal Errors</label>
              <input type="number" min="0" value={form.internal_errors} onChange={(e) => update('internal_errors', Number(e.target.value))} />
            </div>
            <div className="field">
              <label>Client Meetings</label>
              <input type="number" min="0" value={form.client_meetings} onChange={(e) => update('client_meetings', Number(e.target.value))} />
            </div>
            <div className="field">
              <label>Onsite-Offshore Meetings</label>
              <input type="number" min="0" value={form.onsite_offshore_meetings} onChange={(e) => update('onsite_offshore_meetings', Number(e.target.value))} />
            </div>
            <div className="field">
              <label>Client MoMs / Missed</label>
              <div style={{ display: 'flex', gap: 6 }}>
                <input type="number" min="0" value={form.client_moms} onChange={(e) => update('client_moms', Number(e.target.value))} />
                <input type="number" min="0" value={form.client_moms_missed} onChange={(e) => update('client_moms_missed', Number(e.target.value))} />
              </div>
            </div>
            <div className="field">
              <label>Onsite MoMs / Missed</label>
              <div style={{ display: 'flex', gap: 6 }}>
                <input type="number" min="0" value={form.onsite_moms} onChange={(e) => update('onsite_moms', Number(e.target.value))} />
                <input type="number" min="0" value={form.onsite_moms_missed} onChange={(e) => update('onsite_moms_missed', Number(e.target.value))} />
              </div>
            </div>
          </div>

          <div className="grid-2">
            <div className="field">
              <label>Offshore Challenges / Risks</label>
              <textarea value={form.offshore_challenges} onChange={(e) => update('offshore_challenges', e.target.value)} />
            </div>
            <div className="field">
              <label>Additional Comments (Overall Status summary)</label>
              <textarea
                value={form.additional_comments}
                onChange={(e) => update('additional_comments', e.target.value)}
                placeholder="e.g. Overall status is Green. Planned activities are progressing as expected..."
              />
            </div>
          </div>

          <div className="field">
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 4, gap: 8 }}>
              <label style={{ margin: 0 }}>Weekly ValueAdds (feeds Weekly ValueAdds PPT)</label>
              <button
                type="button"
                className="ghost"
                style={{ padding: '2px 8px', fontSize: 11.5 }}
                disabled={predicting || tasks.length === 0}
                onClick={async () => {
                  setPredicting(true);
                  setError('');
                  try {
                    const seen = new Map<string, Task>();
                    for (const t of tasks) {
                      const k = `${t.deliverable_id ?? ''}::${t.deliverable_title}`;
                      const ex = seen.get(k);
                      if (!ex || t.status === 'Completed' || t.task_date >= ex.task_date) seen.set(k, t);
                    }
                    const payload = Array.from(seen.values()).map((t) => ({
                      title: t.ppt_title || t.deliverable_title,
                      status: t.status,
                      detail: t.deliverable_detail,
                    }));
                    const res = await fetch('/api/ppt-suggest', {
                      method: 'POST',
                      headers: { 'Content-Type': 'application/json' },
                      body: JSON.stringify({ type: 'valueadds', tasks: payload }),
                    });
                    const data = await res.json();
                    if (res.ok && data.suggestion) update('value_adds', data.suggestion);
                  } finally {
                    setPredicting(false);
                  }
                }}
              >
                {predicting ? 'Predicting…' : '✨ Predict ValueAdds (AI)'}
              </button>
            </div>
            <textarea
              value={form.value_adds ?? 'NA'}
              onChange={(e) => update('value_adds', e.target.value)}
              placeholder="NA (or click Predict ValueAdds to generate from this week's tasks)"
            />
          </div>

          {error && <p style={{ color: 'var(--red)', fontSize: 12.5, marginBottom: 10 }}>{error}</p>}
          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            <button className="primary" type="submit" disabled={saving}>
              {saving ? 'Saving…' : 'Save weekly metrics'}
            </button>
            {savedMsg && <span className="muted" style={{ color: 'var(--teal)' }}>{savedMsg}</span>}
          </div>
        </form>
      )}
    </div>
  );
}
