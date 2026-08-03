'use client';

import { useState } from 'react';
import { supabase } from '@/lib/supabaseClient';
import { AccountRow, Task, Workstream } from '@/lib/types';

interface Props {
  ownerId: string;
  accounts: AccountRow[];
  workstreams: Workstream[];
  editingTask?: Task | null;
  onSaved: () => void;
  onCancel?: () => void;
}

const EMPTY = {
  account_id: '',
  workstream_id: '',
  deliverable_id: '',
  deliverable_title: '',
  deliverable_detail: '',
  task_date: new Date().toISOString().slice(0, 10),
  hours: 8,
  status: 'InProgress' as const,
  percent_complete: 0,
  reviewer: '',
};

export default function TaskForm({ ownerId, accounts, workstreams, editingTask, onSaved, onCancel }: Props) {
  const [form, setForm] = useState(
    editingTask
      ? {
          account_id: editingTask.account_id ?? '',
          workstream_id: editingTask.workstream_id ?? '',
          deliverable_id: editingTask.deliverable_id ?? '',
          deliverable_title: editingTask.deliverable_title,
          deliverable_detail: editingTask.deliverable_detail ?? '',
          task_date: editingTask.task_date,
          hours: editingTask.hours,
          status: editingTask.status,
          percent_complete: editingTask.percent_complete,
          reviewer: editingTask.reviewer ?? '',
        }
      : EMPTY
  );
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState('');

  function update<K extends keyof typeof form>(key: K, value: (typeof form)[K]) {
    setForm((f) => ({ ...f, [key]: value }));
  }

  async function handleSubmit(e: React.FormEvent) {
    e.preventDefault();
    setSaving(true);
    setError('');

    const payload = {
      owner_id: ownerId,
      account_id: form.account_id || null,
      workstream_id: form.workstream_id || null,
      deliverable_id: form.deliverable_id || null,
      deliverable_title: form.deliverable_title,
      deliverable_detail: form.deliverable_detail || null,
      task_date: form.task_date,
      hours: form.hours,
      status: form.status,
      percent_complete: form.status === 'Completed' ? 100 : form.percent_complete,
      reviewer: form.reviewer || null,
    };

    const { error } = editingTask
      ? await supabase.from('tasks').update(payload).eq('id', editingTask.id)
      : await supabase.from('tasks').insert(payload);

    setSaving(false);
    if (error) { setError(error.message); return; }
    setForm(EMPTY);
    onSaved();
  }

  return (
    <form onSubmit={handleSubmit} className="card">
      <h3 style={{ marginBottom: 14 }}>{editingTask ? 'Edit task' : 'Log a task'}</h3>

      <div className="field">
        <label>What did you work on?</label>
        <input
          value={form.deliverable_title}
          onChange={(e) => update('deliverable_title', e.target.value)}
          placeholder="e.g. Enhancing cut framework to support geometry products"
          required
        />
      </div>

      <div className="field">
        <label>Detail (optional)</label>
        <textarea
          value={form.deliverable_detail}
          onChange={(e) => update('deliverable_detail', e.target.value)}
          placeholder="Notes for this task, shown only in the daily tracker export"
        />
      </div>

      <div className="grid-3">
        <div className="field">
          <label>Account</label>
          <select value={form.account_id} onChange={(e) => update('account_id', e.target.value)}>
            <option value="">— select —</option>
            {accounts.map((a) => (
              <option key={a.id} value={a.id}>{a.name} ({a.project})</option>
            ))}
          </select>
        </div>
        <div className="field">
          <label>Workstream (for PPT)</label>
          <select value={form.workstream_id} onChange={(e) => update('workstream_id', e.target.value)} required>
            <option value="">— select —</option>
            {workstreams.map((w) => (
              <option key={w.id} value={w.id}>{w.name}{!w.show_in_ppt ? ' (hidden from PPT)' : ''}</option>
            ))}
          </select>
        </div>
        <div className="field">
          <label>Deliverable ID</label>
          <input value={form.deliverable_id} onChange={(e) => update('deliverable_id', e.target.value)} placeholder="e.g. 81516" />
        </div>
      </div>

      <div className="grid-3">
        <div className="field">
          <label>Date</label>
          <input type="date" value={form.task_date} onChange={(e) => update('task_date', e.target.value)} required />
        </div>
        <div className="field">
          <label>Hours</label>
          <input type="number" step="0.5" min="0" max="24" value={form.hours} onChange={(e) => update('hours', Number(e.target.value))} required />
        </div>
        <div className="field">
          <label>Reviewer</label>
          <input value={form.reviewer} onChange={(e) => update('reviewer', e.target.value)} placeholder="e.g. Kevin Dragoset" />
        </div>
      </div>

      <div className="grid-2">
        <div className="field">
          <label>Status</label>
          <select value={form.status} onChange={(e) => update('status', e.target.value as any)}>
            <option value="InProgress">In Progress</option>
            <option value="Completed">Completed</option>
            <option value="Blocked">Blocked</option>
          </select>
        </div>
        <div className="field">
          <label>% Complete {form.status === 'Completed' ? '(auto = 100%)' : ''}</label>
          <input
            type="number" min="0" max="100"
            value={form.status === 'Completed' ? 100 : form.percent_complete}
            disabled={form.status === 'Completed'}
            onChange={(e) => update('percent_complete', Number(e.target.value))}
          />
        </div>
      </div>

      {error && <p style={{ color: 'var(--red)', fontSize: 12.5, marginBottom: 10 }}>{error}</p>}

      <div style={{ display: 'flex', gap: 10 }}>
        <button className="primary" type="submit" disabled={saving}>
          {saving ? 'Saving…' : editingTask ? 'Save changes' : 'Add task'}
        </button>
        {editingTask && onCancel && (
          <button type="button" className="ghost" onClick={onCancel}>Cancel</button>
        )}
      </div>
    </form>
  );
}
