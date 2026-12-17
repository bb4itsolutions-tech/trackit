'use client';

import { supabase } from '@/lib/supabaseClient';
import { AccountRow, LeaveRow, Task, Workstream } from '@/lib/types';

interface Props {
  tasks: Task[];
  leaves?: LeaveRow[];
  accounts: AccountRow[];
  workstreams: Workstream[];
  canEditAll: boolean;
  currentUserId: string;
  onEdit: (task: Task) => void;
  onChanged: () => void;
  showOwnerColumn?: boolean;
  ownerNames?: Record<string, string>;
}

function statusBadge(status: Task['status']) {
  const cls = status === 'Completed' ? 'green' : status === 'Blocked' ? 'red' : 'amber';
  const label = status === 'InProgress' ? 'In Progress' : status;
  return <span className={`badge ${cls}`}>{label}</span>;
}

export default function TaskList({
  tasks, leaves = [], accounts, workstreams, canEditAll, currentUserId, onEdit, onChanged, showOwnerColumn, ownerNames,
}: Props) {
  const getAccount = (id: string | null) => accounts.find((a) => a.id === id);
  const workstreamName = (id: string | null) => workstreams.find((w) => w.id === id)?.name ?? '—';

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

  return (
    <div className="table-wrap">
      <table>
        <thead>
          <tr>
            {showOwnerColumn && <th>Owner</th>}
            <th>Date</th>
            <th>Account</th>
            <th>Project</th>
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
          {tasks.map((t) => {
            const editable = canEditAll || t.owner_id === currentUserId;
            const acc = getAccount(t.account_id);
            return (
              <tr key={`task-${t.id}`}>
                {showOwnerColumn && <td>{ownerNames?.[t.owner_id] ?? '—'}</td>}
                <td style={{ whiteSpace: 'nowrap' }}>{t.task_date}</td>
                <td>{acc?.name ?? '—'}</td>
                <td>{acc?.project ?? workstreamName(t.workstream_id)}</td>
                <td>{t.deliverable_id || '—'}</td>
                <td style={{ minWidth: 220 }}>
                  <div style={{ fontWeight: 600 }}>{t.deliverable_title}</div>
                  {t.deliverable_detail && <div className="muted">{t.deliverable_detail}</div>}
                </td>
                <td>{t.hours}</td>
                <td>{t.reviewer || '—'}</td>
                <td>{statusBadge(t.status)}</td>
                <td style={{ whiteSpace: 'nowrap' }}>{t.planned_start_date || '—'}</td>
                <td style={{ whiteSpace: 'nowrap' }}>{t.actual_end_date || '—'}</td>
                <td style={{ minWidth: 96 }}>
                  <div className="progress-track">
                    <div className="progress-fill" style={{ width: `${t.percent_complete}%` }} />
                  </div>
                  <span className="muted">{t.percent_complete}%</span>
                </td>
                <td>
                  {editable && (
                    <div className="row-actions">
                      <button className="ghost" onClick={() => onEdit(t)}>Edit</button>
                      <button className="ghost danger" onClick={() => handleDeleteTask(t.id)}>Delete</button>
                    </div>
                  )}
                </td>
              </tr>
            );
          })}
          {leaves.map((l) => {
            const editable = canEditAll || l.user_id === currentUserId;
            return (
              <tr key={`leave-${l.id}`}>
                {showOwnerColumn && <td>{ownerNames?.[l.user_id] ?? '—'}</td>}
                <td style={{ whiteSpace: 'nowrap' }}>{l.leave_date}</td>
                <td>—</td>
                <td>—</td>
                <td>Leave</td>
                <td>
                  <div style={{ fontWeight: 600 }}>Leave ({l.leave_type})</div>
                  <div className="muted">Approval: {l.status}</div>
                </td>
                <td>{l.hours}</td>
                <td>—</td>
                <td><span className="badge gray">Leave</span></td>
                <td>—</td>
                <td>—</td>
                <td>—</td>
                <td>
                  {editable && (
                    <div className="row-actions">
                      <button className="ghost danger" onClick={() => handleDeleteLeave(l.id)}>Delete</button>
                    </div>
                  )}
                </td>
              </tr>
            );
          })}
        </tbody>
      </table>
    </div>
  );
}
