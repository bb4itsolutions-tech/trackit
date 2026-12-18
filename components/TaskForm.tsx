'use client';

import { useEffect, useMemo, useState } from 'react';
import { supabase } from '@/lib/supabaseClient';
import { addDays, getActiveReportingWeekStart, getDefaultReportingDate, startOfWeek, toLocalISO } from '@/lib/date';
import { formatPptHeadline } from '@/lib/pptFormat';
import { AccountRow, LeaveRow, Task, Workstream } from '@/lib/types';

const LEAVE_TYPES = ['Planned', 'Sick', 'Half day', 'Holiday', 'Unplanned', 'Other'];
const DAY_LABELS = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri'];

interface Props {
  ownerId: string;
  isLeadOrAdmin?: boolean;
  accounts: AccountRow[];
  workstreams: Workstream[];
  leaves?: LeaveRow[];
  defaultAccountId?: string;
  defaultWorkstreamId?: string;
  defaultReviewer?: string;
  editingTask?: Task | null;
  previousPercent?: number | null;
  inModal?: boolean;
  onSaved: () => void;
  onCancel?: () => void;
}

function createEmptyForm(defaults?: { accountId?: string; workstreamId?: string; reviewer?: string }) {
  return {
    account_id: defaults?.accountId ?? '',
    workstream_id: defaults?.workstreamId ?? '',
    deliverable_id: '',
    deliverable_title: '',
    deliverable_detail: '',
    ppt_title: '',
    show_in_ppt: true,
    task_date: getDefaultReportingDate(),
    planned_start_date: '',
    actual_end_date: '',
    hours: '8',
    status: 'InProgress' as Task['status'],
    percent_complete: 0,
    reviewer: defaults?.reviewer ?? '',
  };
}

function getWeekDayDates(isoDate: string): { iso: string; label: string }[] {
  const [y, m, d] = isoDate.split('-').map(Number);
  const ws = startOfWeek(new Date(y, m - 1, d));
  return [0, 1, 2, 3, 4].map((offset) => {
    const dt = addDays(ws, offset);
    return {
      iso: toLocalISO(dt),
      label: `${DAY_LABELS[offset]} ${String(dt.getDate()).padStart(2, '0')}`,
    };
  });
}

function createEmptyLeave() {
  return {
    leave_date: getDefaultReportingDate(),
    hours: 8,
    leave_type: 'Planned',
  };
}

function taskToForm(task?: Task | null, defaults?: { accountId?: string; workstreamId?: string; reviewer?: string }) {
  if (!task) return createEmptyForm(defaults);
  return {
    account_id: task.account_id ?? '',
    workstream_id: task.workstream_id ?? '',
    deliverable_id: task.deliverable_id ?? '',
    deliverable_title: task.deliverable_title,
    deliverable_detail: task.deliverable_detail ?? '',
    ppt_title: task.ppt_title ?? '',
    show_in_ppt: task.show_in_ppt !== false,
    task_date: task.task_date,
    planned_start_date: task.planned_start_date ?? '',
    actual_end_date: task.actual_end_date ?? '',
    hours: String(task.hours ?? 0),
    status: task.status,
    percent_complete: task.percent_complete,
    reviewer: task.reviewer ?? '',
  };
}

export default function TaskForm({
  ownerId, isLeadOrAdmin, accounts, workstreams, leaves = [], defaultAccountId, defaultWorkstreamId, defaultReviewer, editingTask, previousPercent, inModal, onSaved, onCancel,
}: Props) {
  const defaults = useMemo(
    () => ({ accountId: defaultAccountId, workstreamId: defaultWorkstreamId, reviewer: defaultReviewer }),
    [defaultAccountId, defaultWorkstreamId, defaultReviewer]
  );
  const [entryMode, setEntryMode] = useState<'task' | 'leave'>('task');
  const [form, setForm] = useState(() => taskToForm(editingTask, defaults));
  const [selectedDates, setSelectedDates] = useState<string[]>([]);
  const [leaveForm, setLeaveForm] = useState(() => createEmptyLeave());
  const [saving, setSaving] = useState(false);
  const [suggesting, setSuggesting] = useState(false);
  const [suggestHint, setSuggestHint] = useState('');
  const [error, setError] = useState('');

  const fullLeaveDates = useMemo(
    () => new Set(leaves.filter((l) => Number(l.hours) >= 8).map((l) => l.leave_date)),
    [leaves]
  );

  const weekDays = useMemo(() => getWeekDayDates(form.task_date), [form.task_date]);

  useEffect(() => {
    const nextForm = taskToForm(editingTask, defaults);
    setForm(nextForm);
    setLeaveForm(createEmptyLeave());
    if (editingTask) {
      setEntryMode('task');
      setSelectedDates([editingTask.task_date]);
    } else {
      const days = getWeekDayDates(nextForm.task_date);
      setSelectedDates(
        days
          .map((d) => d.iso)
          .filter((iso) => iso >= nextForm.task_date && !fullLeaveDates.has(iso))
      );
    }
    setError('');
    setSuggestHint('');
  }, [editingTask, defaults, fullLeaveDates]);

  function handleDateChange(nextDate: string) {
    setForm((f) => ({ ...f, task_date: nextDate }));
    if (!editingTask) {
      const days = getWeekDayDates(nextDate);
      if (form.status === 'Completed') {
        setSelectedDates([nextDate]);
      } else {
        setSelectedDates(
          days
            .map((d) => d.iso)
            .filter((iso) => iso >= nextDate && !fullLeaveDates.has(iso))
        );
      }
    }
  }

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

    const finalStatus: Task['status'] =
      form.percent_complete < 100 && form.status === 'Completed' ? 'InProgress' : form.status;
    const finalPct = finalStatus === 'Completed' ? 100 : form.percent_complete;
    const finalActualEnd =
      finalStatus === 'Completed' ? form.actual_end_date || form.task_date : null;

    const parsedHours = Number(form.hours);
    if (Number.isNaN(parsedHours) || parsedHours < 0 || parsedHours > 24) {
      setSaving(false);
      setError('Please enter valid hours between 0 and 24.');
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
      show_in_ppt: form.show_in_ppt,
      task_date: form.task_date,
      planned_start_date: form.planned_start_date || null,
      actual_end_date: finalActualEnd,
      hours: parsedHours,
      status: finalStatus,
      percent_complete: finalPct,
      reviewer: form.reviewer || null,
    };

    let saveErr: any = null;
    if (editingTask) {
      const { error } = await supabase.from('tasks').update(payload).eq('id', editingTask.id);
      saveErr = error;
    } else {
      const datesToCreate = (selectedDates.length > 0 ? selectedDates : [form.task_date])
        .filter((d) => !fullLeaveDates.has(d));
      const targetDates = datesToCreate.length > 0 ? datesToCreate : [form.task_date];

      // Avoid duplicating if the same deliverable already exists on any of those dates
      let existingQuery = supabase
        .from('tasks')
        .select('task_date')
        .eq('owner_id', ownerId)
        .eq('deliverable_title', form.deliverable_title)
        .in('task_date', targetDates);
      if (form.deliverable_id) {
        existingQuery = existingQuery.eq('deliverable_id', form.deliverable_id);
      } else {
        existingQuery = existingQuery.is('deliverable_id', null);
      }
      const { data: existingRows } = await existingQuery;

      const existingSet = new Set((existingRows ?? []).map((r: any) => r.task_date));
      const rowsToInsert = targetDates
        .filter((d) => !existingSet.has(d))
        .map((d) => ({
          ...payload,
          task_date: d,
          actual_end_date: finalStatus === 'Completed' ? form.actual_end_date || d : null,
        }));

      if (rowsToInsert.length > 0) {
        const { error } = await supabase.from('tasks').insert(rowsToInsert);
        saveErr = error;
      }
    }

    if (saveErr) { setSaving(false); setError(saveErr.message); return; }

    // Sync deliverable metadata, status & progress across all rows of this deliverable in the same week
    // (match the ORIGINAL deliverable key when editing so renaming does not split a week's rows)
    const targetOwnerId = editingTask ? editingTask.owner_id : ownerId;
    const matchTitle = editingTask ? editingTask.deliverable_title : form.deliverable_title;
    const matchDelivId = editingTask ? editingTask.deliverable_id : (form.deliverable_id || null);
    const [y, m, d] = form.task_date.split('-').map(Number);
    const taskWeekStart = startOfWeek(new Date(y, m - 1, d));
    const weekStartISO = toLocalISO(taskWeekStart);
    const weekEndISO = toLocalISO(addDays(taskWeekStart, 6));

    let syncQuery = supabase
      .from('tasks')
      .update({
        account_id: form.account_id || null,
        workstream_id: form.workstream_id || null,
        deliverable_id: form.deliverable_id || null,
        deliverable_title: form.deliverable_title,
        deliverable_detail: form.deliverable_detail || null,
        reviewer: form.reviewer || null,
        planned_start_date: form.planned_start_date || null,
        status: finalStatus,
        percent_complete: finalPct,
        actual_end_date: finalActualEnd,
        ppt_title: form.ppt_title || null,
        show_in_ppt: form.show_in_ppt,
      })
      .eq('owner_id', targetOwnerId)
      .eq('deliverable_title', matchTitle)
      .gte('task_date', weekStartISO)
      .lte('task_date', weekEndISO);

    if (matchDelivId) {
      syncQuery = syncQuery.eq('deliverable_id', matchDelivId);
    } else {
      syncQuery = syncQuery.is('deliverable_id', null);
    }
    await syncQuery;

    // If editing a task in the immediate previous week and it is not Completed,
    // carry it forward into the active reporting week (Mon-Fri, skipping leave days & existing rows).
    const activeWeekStart = getActiveReportingWeekStart();
    const activeWeekISO = toLocalISO(activeWeekStart);
    const prevWeekISO = toLocalISO(addDays(activeWeekStart, -7));

    if (editingTask && weekStartISO === prevWeekISO && finalStatus !== 'Completed') {
      const activeWeekEndISO = toLocalISO(addDays(activeWeekStart, 6));
      const [{ data: existingActive }, { data: activeLeaves }] = await Promise.all([
        supabase
          .from('tasks')
          .select('task_date, deliverable_id, deliverable_title')
          .eq('owner_id', targetOwnerId)
          .gte('task_date', activeWeekISO)
          .lte('task_date', activeWeekEndISO),
        supabase
          .from('leaves')
          .select('leave_date, hours')
          .eq('user_id', targetOwnerId)
          .gte('leave_date', activeWeekISO)
          .lte('leave_date', activeWeekEndISO),
      ]);

      const fullLeaveDates = new Set(
        (activeLeaves ?? []).filter((l: any) => Number(l.hours) >= 8).map((l: any) => l.leave_date)
      );
      const existingTaskDates = new Set(
        (existingActive ?? [])
          .filter(
            (t: any) =>
              t.deliverable_title === form.deliverable_title &&
              (t.deliverable_id ?? '') === (form.deliverable_id ?? '')
          )
          .map((t: any) => t.task_date)
      );

      const toInsert = [0, 1, 2, 3, 4]
        .map((offset) => toLocalISO(addDays(activeWeekStart, offset)))
        .filter((dayISO) => !fullLeaveDates.has(dayISO) && !existingTaskDates.has(dayISO))
        .map((dayISO) => ({
          owner_id: targetOwnerId,
          reviewer: form.reviewer || null,
          account_id: form.account_id || null,
          workstream_id: form.workstream_id || null,
          deliverable_id: form.deliverable_id || null,
          deliverable_title: form.deliverable_title,
          deliverable_detail: form.deliverable_detail || null,
          ppt_title: form.ppt_title || null,
          show_in_ppt: form.show_in_ppt,
          task_date: dayISO,
          hours: parsedHours,
          status: finalStatus,
          percent_complete: finalPct,
          planned_start_date: form.planned_start_date || null,
          actual_end_date: null,
        }));

      if (toInsert.length > 0) {
        await supabase.from('tasks').insert(toInsert);
      }
    }

    setSaving(false);
    setForm(createEmptyForm(defaults));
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
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 4, gap: 8, flexWrap: 'wrap' }}>
          <label style={{ margin: 0 }}>
            PPT Wording (optional — auto-formatted as:{' '}
            <span style={{ fontWeight: 400 }}>
              {form.deliverable_title
                ? formatPptHeadline(form.deliverable_title, form.status, form.ppt_title)
                : 'present-progressive when In Progress, past-tense when Completed'}
            </span>
            )
          </label>
          <div style={{ display: 'flex', gap: 10, alignItems: 'center' }}>
            <label style={{ display: 'inline-flex', alignItems: 'center', gap: 5, margin: 0, fontWeight: 500, cursor: 'pointer' }}>
              <input
                type="checkbox"
                style={{ width: 'auto' }}
                checked={form.show_in_ppt}
                onChange={(e) => update('show_in_ppt', e.target.checked)}
              />
              Show in PPT
            </label>
            <button
              type="button"
              className="ghost"
              style={{ padding: '3px 9px', fontSize: 11.5 }}
              disabled={suggesting || !form.deliverable_title.trim()}
              onClick={async () => {
                setSuggesting(true);
                setSuggestHint('');
                try {
                  const { data: { session } } = await supabase.auth.getSession();
                  const wsName = workstreams.find((w) => w.id === form.workstream_id)?.name || '';
                  const res = await fetch('/api/ppt-suggest', {
                    method: 'POST',
                    headers: {
                      'Content-Type': 'application/json',
                      ...(session?.access_token ? { Authorization: `Bearer ${session.access_token}` } : {}),
                    },
                    body: JSON.stringify({
                      type: 'headline',
                      title: form.deliverable_title,
                      detail: form.deliverable_detail,
                      workstream: wsName,
                      previousPptTitle: form.ppt_title || editingTask?.ppt_title || '',
                      status: form.status,
                    }),
                  });
                  const data = await res.json();
                  if (res.ok && data.suggestion) {
                    update('ppt_title', data.suggestion);
                    setSuggestHint(data.usedAi ? 'AI suggestion applied.' : 'Smart rule-based suggestion applied (configure GEMINI_API_KEY for AI).');
                  } else {
                    setSuggestHint(data.error || 'Could not generate suggestion.');
                  }
                } catch {
                  setSuggestHint('Network error while generating suggestion.');
                } finally {
                  setSuggesting(false);
                }
              }}
            >
              {suggesting ? 'Suggesting…' : '✨ Suggest PPT Wording'}
            </button>
          </div>
        </div>
        <input
          value={form.ppt_title}
          onChange={(e) => { update('ppt_title', e.target.value); setSuggestHint(''); }}
          placeholder="Leave blank to auto-format from the task title"
        />
        {suggestHint && <div className="muted" style={{ fontSize: 11.5, marginTop: 3 }}>{suggestHint}</div>}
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
          <label>{editingTask ? 'Date' : 'Start Date'}</label>
          <input type="date" value={form.task_date} onChange={(e) => handleDateChange(e.target.value)} required />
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

      {!editingTask && (
        <div className="field" style={{ background: 'var(--paper)', padding: '10px 12px', borderRadius: 8, border: '1px solid var(--line)' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 8, flexWrap: 'wrap', gap: 6 }}>
            <label style={{ margin: 0 }}>Log for days in this week</label>
            <div style={{ display: 'flex', gap: 6 }}>
              <button
                type="button"
                className="ghost"
                style={{ padding: '3px 8px', fontSize: 11.5 }}
                onClick={() => setSelectedDates([form.task_date])}
              >
                Just this day
              </button>
              <button
                type="button"
                className="ghost"
                style={{ padding: '3px 8px', fontSize: 11.5 }}
                onClick={() =>
                  setSelectedDates(
                    weekDays.map((d) => d.iso).filter((iso) => iso >= form.task_date && !fullLeaveDates.has(iso))
                  )
                }
              >
                Rest of week
              </button>
              <button
                type="button"
                className="ghost"
                style={{ padding: '3px 8px', fontSize: 11.5 }}
                onClick={() =>
                  setSelectedDates(weekDays.map((d) => d.iso).filter((iso) => !fullLeaveDates.has(iso)))
                }
              >
                Full week
              </button>
            </div>
          </div>
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
            {weekDays.map((d) => {
              const onLeave = fullLeaveDates.has(d.iso);
              const active = selectedDates.includes(d.iso);
              return (
                <button
                  key={d.iso}
                  type="button"
                  disabled={onLeave}
                  className={active ? 'primary' : 'ghost'}
                  style={{ padding: '5px 10px', fontSize: 12, opacity: onLeave ? 0.45 : 1 }}
                  onClick={() =>
                    setSelectedDates((prev) =>
                      prev.includes(d.iso) ? prev.filter((x) => x !== d.iso) : [...prev, d.iso].sort()
                    )
                  }
                >
                  {d.label}{onLeave ? ' (Leave)' : ''}
                </button>
              );
            })}
          </div>
        </div>
      )}

      <div className="grid-2">
        <div className="field">
          <label>Hours</label>
          <input
            type="text"
            inputMode="decimal"
            value={form.hours}
            onChange={(e) => {
              const v = e.target.value;
              if (/^\d*(\.\d*)?$/.test(v)) update('hours', v);
            }}
            placeholder="e.g. 8 or 2.5"
            required
          />
        </div>
        <div className="field">
          <label>Reviewer</label>
          <input value={form.reviewer} onChange={(e) => update('reviewer', e.target.value)} placeholder="e.g. Amit P" />
        </div>
      </div>

      <div className="grid-2">
        <div className="field">
          <label>Status</label>
          <select
            value={form.status}
            onChange={(e) => {
              const nextStatus = e.target.value as Task['status'];
              setForm((f) => ({
                ...f,
                status: nextStatus,
                percent_complete: nextStatus === 'Completed' ? 100 : f.percent_complete === 100 ? 90 : f.percent_complete,
              }));
              if (!editingTask) {
                if (nextStatus === 'Completed') {
                  setSelectedDates([form.task_date]);
                } else {
                  setSelectedDates(
                    weekDays.map((d) => d.iso).filter((iso) => iso >= form.task_date && !fullLeaveDates.has(iso))
                  );
                }
              }
            }}
          >
            <option value="InProgress">In Progress</option>
            <option value="Completed">Completed</option>
            <option value="Blocked">Blocked</option>
          </select>
        </div>
        <div className="field">
          <label>% Complete {form.status === 'Completed' ? '(lowering < 100% moves to In Progress)' : ''}</label>
          <input
            type="number" min="0" max="100"
            value={form.percent_complete}
            onChange={(e) => {
              const pct = Math.max(0, Math.min(100, Number(e.target.value)));
              setForm((f) => ({
                ...f,
                percent_complete: pct,
                status: pct < 100 && f.status === 'Completed' ? 'InProgress' : pct === 100 ? 'Completed' : f.status,
              }));
            }}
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
