'use client';

import { useEffect, useState, useCallback, useMemo, useRef } from 'react';
import { useRouter } from 'next/navigation';
import { supabase } from '@/lib/supabaseClient';
import { addDays, formatMonthWeekHeader, getActiveReportingWeekStart, startOfWeek, toLocalISO } from '@/lib/date';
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
  const [editingTask, setEditingTask] = useState<Task | null>(null);
  const [modalOpen, setModalOpen] = useState(false);
  const [loading, setLoading] = useState(true);
  const carriedOverKeyRef = useRef<string | null>(null);
  const hasLoadedRef = useRef(false);

  const isLeadOrAdmin = profile?.role === 'Admin' || profile?.role === 'Lead';
  const activeWeekStart = useMemo(() => getActiveReportingWeekStart(), []);
  const activeWeekKey = useMemo(() => toLocalISO(activeWeekStart), [activeWeekStart]);
  const activeWeekEndKey = useMemo(() => toLocalISO(addDays(activeWeekStart, 6)), [activeWeekStart]);
  const prevWeekKey = useMemo(() => toLocalISO(addDays(activeWeekStart, -7)), [activeWeekStart]);

  const profileId = profile?.id ?? null;

  const loadData = useCallback(async () => {
    if (!profileId) return;
    if (!hasLoadedRef.current) setLoading(true);
    const [{ data: tData }, { data: lData }] = await Promise.all([
      supabase.from('tasks').select('*').eq('owner_id', profileId).order('task_date', { ascending: false }),
      supabase.from('leaves').select('*').eq('user_id', profileId).order('leave_date', { ascending: false }),
    ]);

    let loadedTasks = (tData ?? []) as Task[];
    const loadedLeaves = (lData ?? []) as LeaveRow[];

    const carryKey = `${profileId}:${activeWeekKey}`;
    const hasActiveWeekTasks = loadedTasks.some(
      (t) => t.task_date >= activeWeekKey && t.task_date <= activeWeekEndKey
    );

    if (!hasActiveWeekTasks && carriedOverKeyRef.current !== carryKey) {
      carriedOverKeyRef.current = carryKey;
      const priorTasks = loadedTasks.filter((t) => t.task_date < activeWeekKey);
      if (priorTasks.length > 0) {
        const latestPriorWeekKey = toLocalISO(startOfWeek(parseISODate(priorTasks[0].task_date)));
        const latestPriorWeekEnd = toLocalISO(addDays(startOfWeek(parseISODate(priorTasks[0].task_date)), 6));
        const prevWeekTasks = priorTasks.filter(
          (t) => t.task_date >= latestPriorWeekKey && t.task_date <= latestPriorWeekEnd
        );

        // Keep the latest state of each deliverable from the previous week, and carry forward non-completed ones
        const latestByDeliverable = new Map<string, Task>();
        for (const t of prevWeekTasks) {
          const key = `${t.deliverable_id ?? ''}::${t.deliverable_title}`;
          if (!latestByDeliverable.has(key)) {
            latestByDeliverable.set(key, t);
          }
        }

        const leaveDates = new Set(
          loadedLeaves
            .filter((l) => l.leave_date >= activeWeekKey && l.leave_date <= activeWeekEndKey && Number(l.hours) >= 8)
            .map((l) => l.leave_date)
        );
        const weekDates = [0, 1, 2, 3, 4]
          .map((offset) => toLocalISO(addDays(activeWeekStart, offset)))
          .filter((d) => !leaveDates.has(d));

        const toCopy = Array.from(latestByDeliverable.values())
          .filter((t) => t.status !== 'Completed')
          .flatMap((t) =>
            weekDates.map((d) => ({
              owner_id: profileId,
              reviewer: t.reviewer,
              account_id: t.account_id,
              workstream_id: t.workstream_id,
              deliverable_id: t.deliverable_id,
              deliverable_title: t.deliverable_title,
              deliverable_detail: t.deliverable_detail,
              ppt_title: t.ppt_title ?? null,
              show_in_ppt: t.show_in_ppt ?? true,
              task_date: d,
              hours: t.hours,
              status: t.status,
              percent_complete: t.percent_complete,
              planned_start_date: t.planned_start_date,
              actual_end_date: null,
            }))
          );

        if (toCopy.length > 0) {
          const { data: inserted } = await supabase.from('tasks').insert(toCopy).select('*');
          if (inserted && inserted.length > 0) {
            loadedTasks = [...(inserted as Task[]), ...loadedTasks];
          }
        }
      }
    }

    setTasks(loadedTasks);
    setLeaves(loadedLeaves);
    hasLoadedRef.current = true;
    setLoading(false);
  }, [profileId, activeWeekKey, activeWeekEndKey, activeWeekStart]);

  useEffect(() => {
    if (!profileLoading && !hasSession) router.push('/login');
  }, [hasSession, profileLoading, router]);

  useEffect(() => {
    async function loadRefData() {
      const [{ data: acc }, { data: ws }] = await Promise.all([
        supabase.from('accounts').select('*').order('name'),
        supabase.from('workstreams').select('*').order('name'),
      ]);
      setAccounts((acc ?? []) as AccountRow[]);
      setWorkstreams((ws ?? []) as Workstream[]);
    }
    loadRefData();
  }, []);

  useEffect(() => { if (profileId) loadData(); }, [profileId, loadData]);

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
    ensureGroup(activeWeekStart);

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
  }, [tasks, leaves, activeWeekStart]);

  // Map `${weekKey}::${deliverable_id}::${deliverable_title}` -> previous week's max percent_complete
  const prevWeekPctByTaskKey = useMemo(() => {
    const result = new Map<string, number>();
    for (let i = 0; i < weekGroups.length - 1; i++) {
      const curr = weekGroups[i];
      const prev = weekGroups[i + 1];
      const prevMax = new Map<string, number>();
      for (const pt of prev.tasks) {
        const dKey = `${pt.deliverable_id ?? ''}::${pt.deliverable_title}`;
        const existing = prevMax.get(dKey);
        if (existing === undefined || pt.percent_complete > existing) {
          prevMax.set(dKey, pt.percent_complete);
        }
      }
      for (const ct of curr.tasks) {
        const dKey = `${ct.deliverable_id ?? ''}::${ct.deliverable_title}`;
        const pPct = prevMax.get(dKey);
        if (pPct !== undefined) {
          result.set(ct.id, pPct);
        }
      }
    }
    return result;
  }, [weekGroups]);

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
        <button
          className="primary"
          onClick={() => { setEditingTask(null); setModalOpen(true); }}
        >
          + Add New Task
        </button>
      </div>

      {modalOpen && (
        <div className="modal-backdrop" onClick={() => { setModalOpen(false); setEditingTask(null); }}>
          <div className="modal-panel" onClick={(e) => e.stopPropagation()}>
            <TaskForm
              ownerId={profile.id}
              isLeadOrAdmin={isLeadOrAdmin}
              accounts={accounts}
              workstreams={workstreams}
              leaves={leaves}
              defaultAccountId={tasks[0]?.account_id ?? profile.default_account_id ?? ''}
              defaultWorkstreamId={tasks[0]?.workstream_id ?? profile.default_workstream_id ?? ''}
              defaultReviewer={tasks[0]?.reviewer ?? profile.default_reviewer ?? ''}
              editingTask={editingTask}
              previousPercent={editingTask ? prevWeekPctByTaskKey.get(editingTask.id) ?? null : null}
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
        weekGroups.map((group) => {
          const isLocked = group.weekKey < prevWeekKey;
          const distinctTaskCount = new Set(
            group.tasks.map((t) => `${t.deliverable_id ?? ''}::${t.deliverable_title}`)
          ).size;
          const overHours = group.totalHours > 40;
          return (
          <div key={group.weekKey} className="card">
            <div className="toolbar" style={{ marginBottom: 12, justifyContent: 'flex-start', gap: 10, flexWrap: 'wrap' }}>
              <h2 style={{ margin: 0 }}>{group.header}</h2>
              {group.weekKey === activeWeekKey && (
                <span className="badge amber">Active Week</span>
              )}
              {isLocked && (
                <span className="badge gray">Locked</span>
              )}
              <span className="badge green">{distinctTaskCount} {distinctTaskCount === 1 ? 'task' : 'tasks'}</span>
              {group.leaves.length > 0 && (
                <span className="badge gray">{group.leaves.length} leave</span>
              )}
              <span
                className={overHours ? 'badge amber' : 'muted'}
                title={overHours ? 'Exceeds 40h weekly capacity' : undefined}
              >
                {group.totalHours}h total{overHours ? ' (>40h)' : ''}
              </span>
            </div>
            <TaskList
              tasks={group.tasks}
              leaves={group.leaves}
              prevWeekPctByTaskId={prevWeekPctByTaskKey}
              locked={isLocked}
              canEditAll={isLeadOrAdmin}
              currentUserId={profile.id}
              onEdit={(t) => {
                setEditingTask(t);
                setModalOpen(true);
              }}
              onHoursUpdated={(id, kind, hours) => {
                if (kind === 'task') {
                  setTasks((prev) => prev.map((t) => (t.id === id ? { ...t, hours } : t)));
                } else {
                  setLeaves((prev) => prev.map((l) => (l.id === id ? { ...l, hours } : l)));
                }
              }}
              onChanged={loadData}
            />
          </div>
          );
        })
      )}
    </div>
  );
}
