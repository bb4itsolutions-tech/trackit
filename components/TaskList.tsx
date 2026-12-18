'use client';

import { useEffect, useState } from 'react';
import { supabase } from '@/lib/supabaseClient';
import { LeaveRow, Task } from '@/lib/types';

interface Props {
  tasks: Task[];
  leaves?: LeaveRow[];
  prevWeekPctByTaskId?: Map<string, number>;
  locked?: boolean;
  canEditAll: boolean;
  currentUserId: string;
  onEdit: (task: Task) => void;
  onChanged: () => void;
  onHoursUpdated?: (id: string, kind: 'task' | 'leave', hours: number) => void;
  showOwnerColumn?: boolean;
  ownerNames?: Record<string, string>;
}

function InlineHoursInput({
  value,
  editable,
  onSave,
}: {
  value: number;
  editable: boolean;
  onSave: (nextHours: number) => Promise<void>;
}) {
  const [text, setText] = useState(String(value));
  const [saving, setSaving] = useState(false);

  useEffect(() => {
    setText(String(value));
  }, [value]);

  if (!editable) return <>{value}</>;

  async function commit() {
    const trimmed = text.trim();
    const parsed = Number(trimmed);
    if (!trimmed || Number.isNaN(parsed) || parsed < 0 || parsed > 24) {
      setText(String(value));
      return;
    }
    if (parsed === Number(value)) return;
    setSaving(true);
    await onSave(parsed);
    setSaving(false);
  }

  return (
    <input
      type="text"
      inputMode="decimal"
      value={text}
      disabled={saving}
      onChange={(e) => {
        const v = e.target.value;
        if (/^\d*(\.\d*)?$/.test(v)) setText(v);
      }}
      onBlur={commit}
      onKeyDown={(e) => {
        if (e.key === 'Enter') {
          e.currentTarget.blur();
        } else if (e.key === 'Escape') {
          setText(String(value));
          e.currentTarget.blur();
        }
      }}
      aria-label="Hours"
      style={{
        width: 56,
        padding: '4px 6px',
        fontSize: 13,
        textAlign: 'center',
        opacity: saving ? 0.6 : 1,
      }}
    />
  );
}

type WeekRow =
  | { kind: 'task'; date: string; data: Task }
  | { kind: 'leave'; date: string; data: LeaveRow };

function statusBadge(status: Task['status']) {
  const cls = status === 'Completed' ? 'green' : status === 'Blocked' ? 'red' : 'amber';
  const label = status === 'InProgress' ? 'In Progress' : status;
  return <span className={`badge ${cls}`}>{label}</span>;
}

function PencilIcon() {
  return (
    <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
      <path d="M12 20h9" />
      <path d="M16.5 3.5a2.12 2.12 0 0 1 3 3L7 19l-4 1 1-4Z" />
    </svg>
  );
}

function TrashIcon() {
  return (
    <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
      <path d="M3 6h18" />
      <path d="M19 6v14c0 1-1 2-2 2H7c-1 0-2-1-2-2V6" />
      <path d="M8 6V4c0-1 1-2 2-2h4c1 0 2 1 2 2v2" />
    </svg>
  );
}

export default function TaskList({
  tasks, leaves = [], prevWeekPctByTaskId, locked = false, canEditAll, currentUserId, onEdit, onChanged, onHoursUpdated, showOwnerColumn, ownerNames,
}: Props) {
  async function handleSaveHours(id: string, kind: 'task' | 'leave', hours: number) {
    const table = kind === 'task' ? 'tasks' : 'leaves';
    const { error } = await supabase.from(table).update({ hours }).eq('id', id);
    if (error) { alert(error.message); return; }
    if (onHoursUpdated) {
      onHoursUpdated(id, kind, hours);
    } else {
      onChanged();
    }
  }
  async function handleDeleteTask(id: string) {
    if (!confirm('Delete this task? This removes it from every export.')) return;
    const { error } = await supabase.from('tasks').delete().eq('id', id);
    if (error) { alert(error.message); return; }
    onChanged();
  }

  async function handleDeleteLeave(id: string) {
    if (!confirm('Delete this leave entry?')) return;
    const { error } = await supabase.from('leaves').delete().eq('id', id);
    if (error) { alert(error.message); return; }
    onChanged();
  }

  if (tasks.length === 0 && leaves.length === 0) {
    return <p className="muted">No tasks or leaves logged for this week yet.</p>;
  }

  const rows: WeekRow[] = [
    ...tasks.map((t): WeekRow => ({ kind: 'task', date: t.task_date, data: t })),
    ...leaves.map((l): WeekRow => ({ kind: 'leave', date: l.leave_date, data: l })),
  ].sort((a, b) => a.date.localeCompare(b.date));

  // Group consecutive rows by date so Date renders as one merged cell (rowSpan) like Excel
  const dateGroups: { date: string; dayHours: number; items: WeekRow[] }[] = [];
  for (const row of rows) {
    const last = dateGroups[dateGroups.length - 1];
    const hrs = Number(row.data.hours || 0);
    if (last && last.date === row.date) {
      last.items.push(row);
      last.dayHours += hrs;
    } else {
      dateGroups.push({ date: row.date, dayHours: hrs, items: [row] });
    }
  }

  return (
    <div className="table-wrap">
      <table>
        <thead>
          <tr>
            <th>Date</th>
            {showOwnerColumn && <th>Owner</th>}
            <th>Deliverable ID</th>
            <th>Deliverable</th>
            <th>Hours</th>
            <th>Reviewer</th>
            <th>Status</th>
            <th>Planned Start</th>
            <th>Actual End</th>
            <th>Progress</th>
            <th></th>
          </tr>
        </thead>
        <tbody>
          {dateGroups.map((group) =>
            group.items.map((row, idx) => {
              const dateCell =
                idx === 0 ? (
                  <td
                    rowSpan={group.items.length}
                    style={{
                      whiteSpace: 'nowrap',
                      verticalAlign: 'middle',
                      fontWeight: 600,
                      background: 'var(--paper)',
                      borderRight: '1px solid var(--line)',
                    }}
                  >
                    <div>{group.date}</div>
                    {group.dayHours > 8 && (
                      <div style={{ color: 'var(--amber)', fontSize: 11, fontWeight: 600, marginTop: 2 }}>
                        {group.dayHours}h (&gt;8h)
                      </div>
                    )}
                  </td>
                ) : null;

              if (row.kind === 'leave') {
                const l = row.data;
                const editable = !locked && (canEditAll || l.user_id === currentUserId);
                return (
                  <tr key={`leave-${l.id}`}>
                    {dateCell}
                    {showOwnerColumn && <td>{ownerNames?.[l.user_id] ?? '—'}</td>}
                    <td>Leave</td>
                    <td>
                      <div style={{ fontWeight: 600 }}>Leave ({l.leave_type})</div>
                      <div className="muted">Approval: {l.status}</div>
                    </td>
                    <td>
                      <InlineHoursInput
                        value={Number(l.hours)}
                        editable={editable}
                        onSave={(hrs) => handleSaveHours(l.id, 'leave', hrs)}
                      />
                    </td>
                    <td>—</td>
                    <td><span className="badge gray">Leave</span></td>
                    <td>—</td>
                    <td>—</td>
                    <td>—</td>
                    <td>
                      {editable && (
                        <div className="row-actions">
                          <button
                            className="ghost danger icon-btn"
                            title="Delete leave"
                            aria-label="Delete leave"
                            onClick={() => handleDeleteLeave(l.id)}
                          >
                            <TrashIcon />
                          </button>
                        </div>
                      )}
                    </td>
                  </tr>
                );
              }

              const t = row.data;
              const editable = !locked && (canEditAll || t.owner_id === currentUserId);
              const prevPct = prevWeekPctByTaskId?.get(t.id);
              const notIncreased =
                prevPct !== undefined && t.status !== 'Completed' && t.percent_complete <= prevPct;
              return (
                <tr key={`task-${t.id}`}>
                  {dateCell}
                  {showOwnerColumn && <td>{ownerNames?.[t.owner_id] ?? '—'}</td>}
                  <td>{t.deliverable_id || '—'}</td>
                  <td style={{ minWidth: 220 }}>
                    <div style={{ fontWeight: 600 }}>{t.deliverable_title}</div>
                    {t.deliverable_detail && <div className="muted">{t.deliverable_detail}</div>}
                  </td>
                  <td>
                    <InlineHoursInput
                      value={Number(t.hours)}
                      editable={editable}
                      onSave={(hrs) => handleSaveHours(t.id, 'task', hrs)}
                    />
                  </td>
                  <td>{t.reviewer || '—'}</td>
                  <td>{statusBadge(t.status)}</td>
                  <td style={{ whiteSpace: 'nowrap' }}>{t.planned_start_date || '—'}</td>
                  <td style={{ whiteSpace: 'nowrap' }}>{t.actual_end_date || '—'}</td>
                  <td style={{ minWidth: 120 }}>
                    <div className="progress-track">
                      <div className="progress-fill" style={{ width: `${t.percent_complete}%` }} />
                    </div>
                    <span className="muted">{t.percent_complete}%</span>
                    {notIncreased && (
                      <div style={{ color: 'var(--amber)', fontSize: 11, fontWeight: 600, marginTop: 2 }}>
                        ⚠ Not increased (last week: {prevPct}%)
                      </div>
                    )}
                  </td>
                  <td>
                    {editable && (
                      <div className="row-actions">
                        <button
                          className="ghost icon-btn"
                          title="Edit task"
                          aria-label="Edit task"
                          onClick={() => onEdit(t)}
                        >
                          <PencilIcon />
                        </button>
                        <button
                          className="ghost danger icon-btn"
                          title="Delete task"
                          aria-label="Delete task"
                          onClick={() => handleDeleteTask(t.id)}
                        >
                          <TrashIcon />
                        </button>
                      </div>
                    )}
                  </td>
                </tr>
              );
            })
          )}
        </tbody>
      </table>
    </div>
  );
}
