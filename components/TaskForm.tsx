'use client';

import { useEffect, useState } from 'react';
import { supabase } from '@/lib/supabaseClient';
import { getDefaultReportingDate } from '@/lib/date';
import { formatPptHeadline } from '@/lib/pptFormat';
import { AccountRow, Task, Workstream } from '@/lib/types';

const LEAVE_TYPES = ['Planned', 'Sick', 'Half day', 'Holiday', 'Unplanned', 'Other'];

interface Props {
  ownerId: string;
  isLeadOrAdmin?: boolean;
  accounts: AccountRow[];
  workstreams: Workstream[];
  editingTask?: Task | null;
  previousPercent?: number | null;
  inModal?: boolean;
  onSaved: () => void;
  onCancel?: () => void;
}

function createEmptyForm() {
  return {
    account_id: '',
    workstream_id: '',
    deliverable_id: '',
    deliverable_title: '',
    deliverable_detail: '',
    ppt_title: '',
    task_date: getDefaultReportingDate(),
    planned_start_date: '',
    actual_end_date: '',
    hours: 8,
    status: 'InProgress' as Task['status'],
    percent_complete: 0,
    reviewer: '',
  };
}

function createEmptyLeave() {
  return {
    leave_date: getDefaultReportingDate(),
    hours: 8,
    leave_type: 'Planned',
  };
}

function taskToForm(task?: Task | null) {
  if (!task) return createEmptyForm();
  return {
    account_id: task.account_id ?? '',
    workstream_id: task.workstream_id ?? '',
    deliverable_id: task.deliverable_id ?? '',
    deliverable_title: task.deliverable_title,
    deliverable_detail: task.deliverable_detail ?? '',
    ppt_title: task.ppt_title ?? '',
    task_date: task.task_date,
    planned_start_date: task.planned_start_date ?? '',
    actual_end_date: task.actual_end_date ?? '',
    hours: task.hours,
    status: task.status,
    percent_complete: task.percent_complete,
    reviewer: task.reviewer ?? '',
  };
}

export default function TaskForm({
  ownerId, isLeadOrAdmin, accounts, workstreams, editingTask, previousPercent, inModal, onSaved, onCancel,
}: Props) {
  const [entryMode, setEntryMode] = useState<'task' | 'leave'>('task');
  const [form, setForm] = useState(() => taskToForm(editingTask));
  const [leaveForm, setLeaveForm] = useState(() => createEmptyLeave());
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState('');

  useEffect(() => {
    setForm(taskToForm(editingTask));
    setLeaveForm(createEmptyLeave());
    if (editingTask) setEntryMode('task');
    setError('');
  }, [editingTask]);

  function update<K extends keyof typeof form>(key: K, value: (typeof form)[K]) {
    setForm((f) => ({ ...f, [key]: value }));
  }

  async function handleSubmit(e: React.FormEvent) {
    e.preventDefault();
    setSaving(true);
    setError('');

    if (!editingTask && entryMode === 'leave') {
      const { error: leaveErr } = await supabase.from('leaves').insert({
        user_id: ownerId,
        leave_date: leaveForm.leave_date,
        hours: leaveForm.hours,
        leave_type: leaveForm.leave_type,
        status: isLeadOrAdmin ? 'Approved' : 'Requested',
      });
      setSaving(false);
      if (leaveErr) { setError(leaveErr.message); return; }
      setLeaveForm(createEmptyLeave());
      onSaved();
      return;
    }

    const payload = {
      owner_id: editingTask ? editingTask.owner_id : ownerId,
      account_id: form.account_id || null,
      workstream_id: form.workstream_id || null,
      deliverable_id: form.deliverable_id || null,
      deliverable_title: form.deliverable_title,
      deliverable_detail: form.deliverable_detail || null,
      ppt_title: form.ppt_title || null,
      task_date: form.task_date,
      planned_start_date: form.planned_start_date || null,
      actual_end_date:
        form.status === 'Completed'
          ? form.actual_end_date || form.task_date
          : form.actual_end_date || null,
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
    setForm(createEmptyForm());
    onSaved();
  }

  return (
    <form onSubmit={handleSubmit} className={inModal ? undefined : 'card'}>
      <div className="toolbar" style={{ marginBottom: 14 }}>
        <h3 style={{ margin: 0 }}>{editingTask ? 'Edit task' : entryMode === 'leave' ? 'Log leave' : 'Log a task'}</h3>
        {!editingTask && (
          <div style={{ display: 'flex', gap: 6 }}>
            <button
              type="button"
              className={entryMode === 'task' ? 'primary' : 'ghost'}
              onClick={() => { setEntryMode('task'); setError(''); }}
            >
              Log Task
            </button>
            <button
              type="button"
              className={entryMode === 'leave' ? 'primary' : 'ghost'}
              onClick={() => { setEntryMode('leave'); setError(''); }}
            >
              Log Leave
            </button>
          </div>
        )}
      </div>

      {!editingTask && entryMode === 'leave' ? (
        <>
          <div className="grid-3">
            <div className="field">
              <label>Leave Date</label>
              <input
                type="date"
                value={leaveForm.leave_date}
                onChange={(e) => setLeaveForm((f) => ({ ...f, leave_date: e.target.value }))}
                required
              />
            </div>
            <div className="field">
              <label>Hours</label>
              <input
                type="number"
                step="0.5"
                min="1"
                max="8"
                value={leaveForm.hours}
                onChange={(e) => setLeaveForm((f) => ({ ...f, hours: Number(e.target.value) }))}
                required
              />
            </div>
            <div className="field">
              <label>Leave Type</label>
              <select
                value={leaveForm.leave_type}
                onChange={(e) => setLeaveForm((f) => ({ ...f, leave_type: e.target.value }))}
              >
                {LEAVE_TYPES.map((t) => <option key={t} value={t}>{t}</option>)}
              </select>
            </div>
          </div>

          {error && <p style={{ color: 'var(--red)', fontSize: 12.5, marginBottom: 10 }}>{error}</p>}

          <div style={{ display: 'flex', gap: 10 }}>
            <button className="primary" type="submit" disabled={saving}>
              {saving ? 'Saving…' : 'Save leave'}
            </button>
            {onCancel && (
              <button type="button" className="ghost" onClick={onCancel}>Cancel</button>
            )}
          </div>
        </>
      ) : (
        <>

      <div className="field">
        <label>What did you work on? (Daily Status Tracker title)</label>
        <input
          value={form.deliverable_title}
          onChange={(e) => update('deliverable_title', e.target.value)}
          placeholder="e.g. Apply ingestion UI attribute edits to the DB and the MDIO header"
          required
        />
      </div>

      <div className="field">
        <label>
          PPT Wording (optional — auto-formatted as:{' '}
          <span style={{ fontWeight: 400 }}>
            {form.deliverable_title
              ? formatPptHeadline(form.deliverable_title, form.status, form.ppt_title)
              : 'present-progressive when In Progress, past-tense when Completed'}
          </span>
          )
        </label>
        <input
          value={form.ppt_title}
          onChange={(e) => update('ppt_title', e.target.value)}
          placeholder="Leave blank to auto-format from the task title"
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
          <label>Planned Start Date</label>
          <input type="date" value={form.planned_start_date} onChange={(e) => update('planned_start_date', e.target.value)} />
        </div>
        <div className="field">
          <label>Actual End Date</label>
          <input type="date" value={form.actual_end_date} onChange={(e) => update('actual_end_date', e.target.value)} />
        </div>
      </div>

      <div className="grid-2">
        <div className="field">
          <label>Hours</label>
          <input type="number" step="0.5" min="0" max="24" value={form.hours} onChange={(e) => update('hours', Number(e.target.value))} required />
        </div>
        <div className="field">
          <label>Reviewer</label>
          <input value={form.reviewer} onChange={(e) => update('reviewer', e.target.value)} placeholder="e.g. Amit P" />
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
          {editingTask &&
            previousPercent !== null &&
            previousPercent !== undefined &&
            form.status !== 'Completed' &&
            form.percent_complete <= previousPercent && (
              <div style={{ color: 'var(--red)', fontSize: 12, fontWeight: 600, marginTop: 4 }}>
                ⚠ Warning: Progress has not increased from last week ({previousPercent}%).
              </div>
            )}
        </div>
      </div>

      {error && <p style={{ color: 'var(--red)', fontSize: 12.5, marginBottom: 10 }}>{error}</p>}

      <div style={{ display: 'flex', gap: 10 }}>
        <button className="primary" type="submit" disabled={saving}>
          {saving ? 'Saving…' : editingTask ? 'Save changes' : 'Add task'}
        </button>
        {(editingTask || inModal) && onCancel && (
          <button type="button" className="ghost" onClick={onCancel}>Cancel</button>
        )}
      </div>
        </>
      )}
    </form>
  );
}
