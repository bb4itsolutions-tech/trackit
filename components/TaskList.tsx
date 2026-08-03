'use client';

import { supabase } from '@/lib/supabaseClient';
import { AccountRow, Task, Workstream } from '@/lib/types';

interface Props {
  tasks: Task[];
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
  tasks, accounts, workstreams, canEditAll, currentUserId, onEdit, onChanged, showOwnerColumn, ownerNames,
}: Props) {
  const accountName = (id: string | null) => accounts.find((a) => a.id === id)?.name ?? '—';
  const workstreamName = (id: string | null) => workstreams.find((w) => w.id === id)?.name ?? '—';

  async function handleDelete(id: string) {
    if (!confirm('Delete this task? This removes it from every export.')) return;
    await supabase.from('tasks').delete().eq('id', id);
    onChanged();
  }

  if (tasks.length === 0) {
    return <p className="muted">No tasks logged yet. Add your first one above.</p>;
  }

  return (
    <table>
      <thead>
        <tr>
          {showOwnerColumn && <th>Owner</th>}
          <th>Date</th>
          <th>Deliverable</th>
          <th>Workstream</th>
          <th>Account</th>
          <th>Hours</th>
          <th>Status</th>
          <th>Progress</th>
          <th></th>
        </tr>
      </thead>
      <tbody>
        {tasks.map((t) => {
          const editable = canEditAll || t.owner_id === currentUserId;
          return (
            <tr key={t.id}>
              {showOwnerColumn && <td>{ownerNames?.[t.owner_id] ?? '—'}</td>}
              <td>{t.task_date}</td>
              <td>
                <div style={{ fontWeight: 600 }}>{t.deliverable_title}</div>
                {t.deliverable_id && <div className="muted">#{t.deliverable_id}</div>}
              </td>
              <td>{workstreamName(t.workstream_id)}</td>
              <td>{accountName(t.account_id)}</td>
              <td>{t.hours}</td>
              <td>{statusBadge(t.status)}</td>
              <td style={{ minWidth: 90 }}>
                <div className="progress-track">
                  <div className="progress-fill" style={{ width: `${t.percent_complete}%` }} />
                </div>
                <span className="muted">{t.percent_complete}%</span>
              </td>
              <td>
                {editable && (
                  <div className="row-actions">
                    <button className="ghost" onClick={() => onEdit(t)}>Edit</button>
                    <button className="ghost danger" onClick={() => handleDelete(t.id)}>Delete</button>
                  </div>
                )}
              </td>
            </tr>
          );
        })}
      </tbody>
    </table>
  );
}
