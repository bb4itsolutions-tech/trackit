'use client';

import { useEffect, useState, useCallback, useMemo } from 'react';
import { useRouter } from 'next/navigation';
import { supabase } from '@/lib/supabaseClient';
import { formatMonthWeekHeader, getActiveReportingWeekStart, startOfWeek, toLocalISO } from '@/lib/date';
import { useProfile } from '@/lib/useProfile';
import { AccountRow, LeaveRow, Task, Workstream } from '@/lib/types';
import TaskForm from '@/components/TaskForm';
import TaskList from '@/components/TaskList';

interface WeekGroup {
  weekKey: string;
  weekStart: Date;
  header: string;
  tasks: Task[];
  leaves: LeaveRow[];
  totalHours: number;
}

function parseISODate(iso: string): Date {
  const [y, m, d] = iso.split('-').map(Number);
  return new Date(y, m - 1, d);
}

export default function TasksPage() {
  const router = useRouter();
  const { profile, loading: profileLoading, hasSession, error: profileError } = useProfile();
  const [tasks, setTasks] = useState<Task[]>([]);
  const [leaves, setLeaves] = useState<LeaveRow[]>([]);
  const [accounts, setAccounts] = useState<AccountRow[]>([]);
  const [workstreams, setWorkstreams] = useState<Workstream[]>([]);
  const [ownerNames, setOwnerNames] = useState<Record<string, string>>({});
  const [editingTask, setEditingTask] = useState<Task | null>(null);
  const [modalOpen, setModalOpen] = useState(false);
  const [scope, setScope] = useState<'mine' | 'team'>('mine');
  const [loading, setLoading] = useState(true);

  const isLeadOrAdmin = profile?.role === 'Admin' || profile?.role === 'Lead';

  const loadData = useCallback(async () => {
    if (!profile) return;
    setLoading(true);
    let taskQuery = supabase.from('tasks').select('*').order('task_date', { ascending: false });
    let leaveQuery = supabase.from('leaves').select('*').order('leave_date', { ascending: false });
    if (scope === 'mine' || !isLeadOrAdmin) {
      taskQuery = taskQuery.eq('owner_id', profile.id);
      leaveQuery = leaveQuery.eq('user_id', profile.id);
    }
    const [{ data: tData }, { data: lData }] = await Promise.all([taskQuery, leaveQuery]);
    setTasks((tData ?? []) as Task[]);
    setLeaves((lData ?? []) as LeaveRow[]);
    setLoading(false);
  }, [profile, scope, isLeadOrAdmin]);

  useEffect(() => {
    if (!profileLoading && !hasSession) router.push('/login');
  }, [hasSession, profileLoading, router]);

  useEffect(() => {
    async function loadRefData() {
      const [{ data: acc }, { data: ws }, { data: profiles }] = await Promise.all([
        supabase.from('accounts').select('*').order('name'),
        supabase.from('workstreams').select('*').order('name'),
        supabase.from('profiles').select('id, name'),
      ]);
      setAccounts((acc ?? []) as AccountRow[]);
      setWorkstreams((ws ?? []) as Workstream[]);
      const names: Record<string, string> = {};
      (profiles ?? []).forEach((p: any) => { names[p.id] = p.name; });
      setOwnerNames(names);
    }
    loadRefData();
  }, []);

  useEffect(() => { if (profile) loadData(); }, [profile, loadData]);

  const activeWeekKey = useMemo(() => toLocalISO(getActiveReportingWeekStart()), []);

  const weekGroups = useMemo<WeekGroup[]>(() => {
    const map = new Map<string, WeekGroup>();
    const ensureGroup = (ws: Date) => {
      const key = toLocalISO(ws);
      let g = map.get(key);
      if (!g) {
        g = {
          weekKey: key,
          weekStart: ws,
          header: formatMonthWeekHeader(ws),
          tasks: [],
          leaves: [],
          totalHours: 0,
        };
        map.set(key, g);
      }
      return g;
    };

    // Always show the active reporting week (Mon/Tue -> previous week, Wed-Sun -> current week)
    ensureGroup(getActiveReportingWeekStart());

    for (const t of tasks) {
      const g = ensureGroup(startOfWeek(parseISODate(t.task_date)));
      g.tasks.push(t);
      g.totalHours += Number(t.hours || 0);
    }
    for (const l of leaves) {
      const g = ensureGroup(startOfWeek(parseISODate(l.leave_date)));
      g.leaves.push(l);
      g.totalHours += Number(l.hours || 0);
    }

    return Array.from(map.values()).sort((a, b) => b.weekKey.localeCompare(a.weekKey));
  }, [tasks, leaves]);

  if (profileLoading) return <p className="muted">Loading…</p>;
  if (!hasSession) return null;
  if (!profile) {
    return (
      <div className="card">
        <h2 style={{ marginBottom: 8 }}>Profile setup required</h2>
        <p style={{ color: 'var(--red)' }}>{profileError || 'Unable to load your profile.'}</p>
      </div>
    );
  }

  return (
    <div>
      <div className="toolbar">
        <div>
          <h1>Tasks</h1>
          <div className="muted">Week-wise Daily Status Tracker &amp; progress</div>
        </div>
        <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
          {isLeadOrAdmin && (
            <>
              <button className={scope === 'mine' ? 'primary' : 'ghost'} onClick={() => setScope('mine')}>My tasks</button>
              <button className={scope === 'team' ? 'primary' : 'ghost'} onClick={() => setScope('team')}>Whole team</button>
            </>
          )}
          <button
            className="primary"
            onClick={() => { setEditingTask(null); setModalOpen(true); }}
          >
            + Add New Task
          </button>
        </div>
      </div>

      {modalOpen && (
        <div className="modal-backdrop" onClick={() => { setModalOpen(false); setEditingTask(null); }}>
          <div className="modal-panel" onClick={(e) => e.stopPropagation()}>
            <TaskForm
              ownerId={profile.id}
              isLeadOrAdmin={isLeadOrAdmin}
              accounts={accounts}
              workstreams={workstreams}
              editingTask={editingTask}
              inModal
              onSaved={() => {
                setModalOpen(false);
                setEditingTask(null);
                loadData();
              }}
              onCancel={() => {
                setModalOpen(false);
                setEditingTask(null);
              }}
            />
          </div>
        </div>
      )}

      {loading ? (
        <div className="card"><p className="muted">Loading tasks…</p></div>
      ) : weekGroups.length === 0 ? (
        <div className="card"><p className="muted">No tasks or leaves logged yet. Click &ldquo;+ Add New Task&rdquo; above to get started.</p></div>
      ) : (
        weekGroups.map((group) => (
          <div key={group.weekKey} className="card">
            <div className="toolbar" style={{ marginBottom: 12 }}>
              <div style={{ display: 'flex', gap: 10, alignItems: 'center', flexWrap: 'wrap' }}>
                <h2 style={{ margin: 0 }}>{group.header}</h2>
                {group.weekKey === activeWeekKey && (
                  <span className="badge amber">Active Week</span>
                )}
              </div>
              <div style={{ display: 'flex', gap: 8, alignItems: 'center' }}>
                <span className="badge green">{group.tasks.length} tasks</span>
                {group.leaves.length > 0 && (
                  <span className="badge gray">{group.leaves.length} leave</span>
                )}
                <span className="muted">{group.totalHours}h total</span>
              </div>
            </div>
            <TaskList
              tasks={group.tasks}
              leaves={group.leaves}
              canEditAll={isLeadOrAdmin}
              currentUserId={profile.id}
              onEdit={(t) => {
                setEditingTask(t);
                setModalOpen(true);
              }}
              onChanged={loadData}
              showOwnerColumn={scope === 'team'}
              ownerNames={ownerNames}
            />
          </div>
        ))
      )}
    </div>
  );
}
