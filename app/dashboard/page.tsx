'use client';

import { useEffect, useState, useCallback, useMemo, useRef } from 'react';
import { useRouter } from 'next/navigation';
import { supabase } from '@/lib/supabaseClient';
import { addDays, formatWeekLabel, getActiveReportingWeekStart, startOfWeek, toLocalISO } from '@/lib/date';
import { useProfile } from '@/lib/useProfile';
import { AccountRow, LeaveRow, Profile, Task, WeeklyManualMetrics, Workstream } from '@/lib/types';
import { formatPptHeadline } from '@/lib/pptFormat';
import WeeklyMetricsCard, { emptyMetrics } from '@/components/WeeklyMetricsCard';
import {
  exportDailyStatusTracker,
  exportLeaveTracker,
  exportWeeklyHealthTracker,
  exportWeeklyUpdatePpt,
  exportWeeklyValueAddsPpt,
  getPptWorkstreamName,
} from '@/lib/exports';

export default function DashboardPage() {
  const router = useRouter();
  const { profile, loading: profileLoading, hasSession, error: profileError } = useProfile();
  const [weekStart, setWeekStart] = useState(() => getActiveReportingWeekStart());
  const [autoSelectedWeek, setAutoSelectedWeek] = useState(false);
  const [tasks, setTasks] = useState<Task[]>([]);
  const [prevWeekTasks, setPrevWeekTasks] = useState<Task[]>([]);
  const [leaves, setLeaves] = useState<LeaveRow[]>([]);
  const [workstreams, setWorkstreams] = useState<Workstream[]>([]);
  const [accounts, setAccounts] = useState<AccountRow[]>([]);
  const [profiles, setProfiles] = useState<Pick<Profile, 'id' | 'name' | 'is_active' | 'tracker_id' | 'health_project_label' | 'ppt_display_name'>[]>([]);
  const [metrics, setMetrics] = useState<WeeklyManualMetrics>(() => emptyMetrics(formatWeekLabel(getActiveReportingWeekStart())));
  const [loading, setLoading] = useState(true);
  const [exporting, setExporting] = useState<string | null>(null);
  const [exportError, setExportError] = useState('');
  const hasLoadedRef = useRef(false);

  const profileId = profile?.id ?? null;
  const weekEnd = useMemo(() => addDays(weekStart, 4), [weekStart]);
  const weekLabel = useMemo(() => formatWeekLabel(weekStart), [weekStart]);
  const isLeadOrAdmin = profile?.role === 'Admin' || profile?.role === 'Lead';

  const load = useCallback(async () => {
    if (!hasLoadedRef.current) setLoading(true);
    const currStartISO = toLocalISO(weekStart);
    const currEndISO = toLocalISO(weekEnd);
    const prevStartISO = toLocalISO(addDays(weekStart, -7));

    const [{ data: t }, { data: prevT }, { data: lv }, { data: ws }, { data: acc }, { data: ppl }, { data: m }, { data: latestM }] = await Promise.all([
      supabase.from('tasks').select('*').gte('task_date', currStartISO).lte('task_date', currEndISO),
      supabase.from('tasks').select('*').gte('task_date', prevStartISO).lt('task_date', currStartISO).order('task_date', { ascending: false }),
      supabase.from('leaves').select('*').gte('leave_date', currStartISO).lte('leave_date', currEndISO),
      supabase.from('workstreams').select('*'),
      supabase.from('accounts').select('*'),
      supabase.from('profiles').select('id, name, is_active, tracker_id, health_project_label, ppt_display_name'),
      supabase.from('weekly_manual_metrics').select('*').eq('week_label', weekLabel).maybeSingle(),
      supabase.from('weekly_manual_metrics').select('*').order('updated_at', { ascending: false }).limit(1).maybeSingle(),
    ]);

    const weekTasks = (t ?? []) as Task[];
    if (weekTasks.length === 0 && !autoSelectedWeek) {
      setAutoSelectedWeek(true);
      const { data: latestTask } = await supabase
        .from('tasks')
        .select('task_date')
        .order('task_date', { ascending: false })
        .limit(1)
        .maybeSingle();
      if (latestTask?.task_date) {
        const [y, mo, d] = latestTask.task_date.split('-').map(Number);
        const latestWeekStart = startOfWeek(new Date(y, mo - 1, d));
        if (toLocalISO(latestWeekStart) !== currStartISO) {
          setWeekStart(latestWeekStart);
          return;
        }
      }
    }

    setTasks(weekTasks);
    setPrevWeekTasks((prevT ?? []) as Task[]);
    setLeaves((lv ?? []) as LeaveRow[]);
    setWorkstreams((ws ?? []) as Workstream[]);
    setAccounts((acc ?? []) as AccountRow[]);
    setProfiles((ppl ?? []) as any);
    if (m) {
      setMetrics(m as WeeklyManualMetrics);
    } else if (latestM) {
      const prev = latestM as WeeklyManualMetrics;
      setMetrics({
        ...prev,
        id: undefined,
        week_label: weekLabel,
        offshore_challenges: 'NA',
        additional_comments: '',
        value_adds: 'NA',
      });
    } else {
      setMetrics(emptyMetrics(weekLabel));
    }
    hasLoadedRef.current = true;
    setLoading(false);
  }, [weekStart, weekEnd, weekLabel, autoSelectedWeek]);

  useEffect(() => {
    if (!profileLoading && !hasSession) router.push('/login');
  }, [hasSession, profileLoading, router]);

  useEffect(() => { if (profileId) load(); }, [profileId, load]);

  // Combine current week's tasks with previous-week non-completed fallback for active resources
  // who have not logged entries for the selected week yet (used by both PPT preview & PPT exports).
  const pptEffectiveTasks = useMemo(() => {
    const activeIdsWithCurrTasks = new Set(tasks.map((t) => t.owner_id));
    const fallbackTasks: Task[] = [];
    for (const p of profiles) {
      if (p.is_active === false || activeIdsWithCurrTasks.has(p.id)) continue;
      const seenDeliv = new Set<string>();
      for (const pt of prevWeekTasks) {
        if (pt.owner_id !== p.id || pt.status === 'Completed') continue;
        const k = `${pt.deliverable_id ?? ''}::${pt.deliverable_title}`;
        if (!seenDeliv.has(k)) {
          seenDeliv.add(k);
          fallbackTasks.push(pt);
        }
      }
    }
    return [...tasks, ...fallbackTasks];
  }, [tasks, prevWeekTasks, profiles]);

  async function runExport(kind: 'daily' | 'health' | 'ppt' | 'valueadds' | 'leave') {
    setExporting(kind);
    setExportError('');
    try {
      let exportTasks = tasks;
      let exportLeaves = leaves;
      if (kind === 'daily') {
        const [{ data: allT, error: tErr }, { data: allL, error: lErr }] = await Promise.all([
          supabase.from('tasks').select('*').order('task_date', { ascending: true }),
          supabase.from('leaves').select('*').order('leave_date', { ascending: true }),
        ]);
        if (tErr) throw tErr;
        if (lErr) throw lErr;
        exportTasks = (allT ?? []) as Task[];
        exportLeaves = (allL ?? []) as LeaveRow[];
      } else if (kind === 'ppt' || kind === 'valueadds') {
        exportTasks = pptEffectiveTasks;
      }
      const ctx = {
        weekStartISO: toLocalISO(weekStart),
        weekEndISO: toLocalISO(weekEnd),
        weekLabel,
        tasks: exportTasks,
        leaves: exportLeaves,
        profiles,
        workstreams,
        accounts,
        metrics,
      };
      if (kind === 'daily') await exportDailyStatusTracker(ctx);
      if (kind === 'health') await exportWeeklyHealthTracker(ctx);
      if (kind === 'ppt') await exportWeeklyUpdatePpt(ctx);
      if (kind === 'valueadds') await exportWeeklyValueAddsPpt(ctx);
      if (kind === 'leave') await exportLeaveTracker(ctx);
    } catch (err: any) {
      setExportError(err?.message || 'Export failed');
    } finally {
      setExporting(null);
    }
  }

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

  // ---- Weekly Health Tracker style rollup: hours + utilization per resource ----
  const hoursByOwner: Record<string, number> = {};
  tasks.forEach((t) => { hoursByOwner[t.owner_id] = (hoursByOwner[t.owner_id] ?? 0) + Number(t.hours); });

  // ---- PPT-style rollup: matches PPT export (show_in_ppt = true + previous-week fallback) ----
  const pptWorkstreams = workstreams.filter((w) => w.show_in_ppt);
  const grouped = pptWorkstreams.map((w) => {
    const wsTasks = pptEffectiveTasks.filter((t) => t.workstream_id === w.id && t.show_in_ppt !== false);
    const byDeliverable = new Map<string, Task>();
    for (const t of wsTasks) {
      const key = (t.deliverable_id || t.deliverable_title).trim();
      const existing = byDeliverable.get(key);
      if (
        !existing ||
        t.status === 'Completed' ||
        (existing.status !== 'Completed' && t.task_date >= existing.task_date)
      ) {
        byDeliverable.set(key, t);
      }
    }
    const unique = Array.from(byDeliverable.values());
    return {
      workstream: w,
      displayName: getPptWorkstreamName(w.name),
      inProgress: unique.filter((t) => t.status === 'InProgress'),
      blocked: unique.filter((t) => t.status === 'Blocked'),
      completed: unique.filter((t) => t.status === 'Completed'),
    };
  }).filter((g) => g.inProgress.length + g.blocked.length + g.completed.length > 0);

  // Distinct deliverable counts for the KPI card (rather than raw daily rows)
  const distinctWeekDeliverables = new Map<string, Task>();
  for (const t of tasks) {
    const key = `${t.owner_id}::${t.deliverable_id ?? ''}::${t.deliverable_title}`;
    const existing = distinctWeekDeliverables.get(key);
    if (!existing || t.status === 'Completed' || (existing.status !== 'Completed' && t.task_date >= existing.task_date)) {
      distinctWeekDeliverables.set(key, t);
    }
  }
  const uniqueDeliverableList = Array.from(distinctWeekDeliverables.values());
  const completedDeliverableCount = uniqueDeliverableList.filter((t) => t.status === 'Completed').length;

  const visibleProfiles = profiles.filter((p) => p.is_active !== false || (hoursByOwner[p.id] ?? 0) > 0);
  const totalHours = Object.values(hoursByOwner).reduce((a, b) => a + b, 0);
  const avgUtilization = visibleProfiles.length ? (totalHours / visibleProfiles.length / 40) * 100 : 0;
  const profileNames: Record<string, string> = {};
  profiles.forEach((p) => { profileNames[p.id] = p.name; });
  const wsNames: Record<string, string> = {};
  workstreams.forEach((w) => { wsNames[w.id] = w.name; });

  return (
    <div>
      <div className="toolbar">
        <h1>Weekly Dashboard</h1>
        <div style={{ display: 'flex', gap: 8, alignItems: 'center' }}>
          <button className="ghost" onClick={() => { setAutoSelectedWeek(true); setWeekStart(addDays(weekStart, -7)); }}>← Prev week</button>
          <span className="muted">{toLocalISO(weekStart)} – {toLocalISO(weekEnd)}</span>
          <button className="ghost" onClick={() => { setAutoSelectedWeek(true); setWeekStart(addDays(weekStart, 7)); }}>Next week →</button>
        </div>
      </div>

      <div className="card">
        <div className="toolbar" style={{ marginBottom: exportError ? 10 : 0 }}>
          <div>
            <h2 style={{ marginBottom: 2 }}>Live Exports</h2>
            <p className="muted" style={{ margin: 0 }}>
              Generated directly from logged tasks &amp; weekly metrics for {toLocalISO(weekStart)} – {toLocalISO(weekEnd)}.
            </p>
          </div>
          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
            <button className="primary" disabled={loading || exporting !== null} onClick={() => runExport('daily')}>
              {exporting === 'daily' ? 'Generating…' : 'Daily Status (.xlsx)'}
            </button>
            <button className="primary" disabled={loading || exporting !== null} onClick={() => runExport('health')}>
              {exporting === 'health' ? 'Generating…' : 'Health Tracker (.xlsx)'}
            </button>
            <button className="primary" disabled={loading || exporting !== null} onClick={() => runExport('ppt')}>
              {exporting === 'ppt' ? 'Generating…' : 'Weekly Updates (.pptx)'}
            </button>
            <button className="primary" disabled={loading || exporting !== null} onClick={() => runExport('valueadds')}>
              {exporting === 'valueadds' ? 'Generating…' : 'Weekly ValueAdds (.pptx)'}
            </button>
            <button className="primary" disabled={loading || exporting !== null} onClick={() => runExport('leave')}>
              {exporting === 'leave' ? 'Generating…' : 'Leave Tracker (.xlsx)'}
            </button>
          </div>
        </div>
        {exportError && <p style={{ color: 'var(--red)', fontSize: 12.5, margin: 0 }}>{exportError}</p>}
      </div>

      <div className="grid-3">
        <div className="card stat">
          <div className="num">{totalHours}</div>
          <div className="label">Total hours logged</div>
        </div>
        <div className="card stat">
          <div className="num">{avgUtilization.toFixed(0)}%</div>
          <div className="label">Avg. utilization (of 40h)</div>
        </div>
        <div className="card stat">
          <div className="num">{completedDeliverableCount}/{uniqueDeliverableList.length}</div>
          <div className="label">Deliverables completed this week</div>
        </div>
      </div>

      <div className="card">
        <h2 style={{ marginBottom: 12 }}>Hours by resource <span className="muted">(feeds Weekly Health Tracker)</span></h2>
        {loading ? <p className="muted">Loading…</p> : (
          <table>
            <thead><tr><th>Resource</th><th>Hours</th><th>Utilization</th></tr></thead>
            <tbody>
              {visibleProfiles.map((p) => {
                const hrs = hoursByOwner[p.id] ?? 0;
                const util = (hrs / 40) * 100;
                return (
                  <tr key={p.id}>
                    <td>{p.name}</td>
                    <td>{hrs}</td>
                    <td>
                      <div className="progress-track" style={{ maxWidth: 140, display: 'inline-block', marginRight: 8 }}>
                        <div className="progress-fill" style={{ width: `${Math.min(util, 100)}%` }} />
                      </div>
                      {util.toFixed(0)}%
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        )}
      </div>

      <WeeklyMetricsCard
        weekLabel={weekLabel}
        userId={profile.id}
        canEdit={isLeadOrAdmin}
        metrics={metrics}
        tasks={pptEffectiveTasks}
        workstreams={workstreams}
        onSaved={setMetrics}
      />

      <div className="card">
        <h2 style={{ marginBottom: 12 }}>Daily Status preview <span className="muted">({tasks.length} entries this week)</span></h2>
        {loading ? <p className="muted">Loading…</p> : tasks.length === 0 ? (
          <p className="muted">No tasks logged for this week yet.</p>
        ) : (
          <table>
            <thead>
              <tr><th>Date</th><th>Resource</th><th>Workstream</th><th>Deliverable</th><th>Hours</th><th>Status</th></tr>
            </thead>
            <tbody>
              {tasks.map((t) => (
                <tr key={t.id}>
                  <td>{t.task_date}</td>
                  <td>{profileNames[t.owner_id] ?? '—'}</td>
                  <td>{(t.workstream_id && wsNames[t.workstream_id]) || '—'}</td>
                  <td>{t.deliverable_title}</td>
                  <td>{t.hours}</td>
                  <td>{t.status === 'InProgress' ? `In Progress (${t.percent_complete}%)` : t.status}</td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>

      <div className="card">
        <h2 style={{ marginBottom: 4 }}>PPT preview <span className="muted">by workstream</span></h2>
        <p className="muted" style={{ marginBottom: 14 }}>
          Workstreams hidden from PPT (e.g. Training) are left out automatically — manage that under Workstreams.
        </p>
        {grouped.length === 0 ? (
          <p className="muted">No tasks tagged with a PPT-visible workstream this week yet.</p>
        ) : grouped.map((g) => (
          <div key={g.workstream.id} style={{ marginBottom: 16 }}>
            <h3>{g.displayName}</h3>
            {g.inProgress.length > 0 && (
              <>
                <div className="muted" style={{ fontWeight: 600, margin: '6px 0 2px' }}>InProgress</div>
                <ul style={{ margin: 0, paddingLeft: 18 }}>
                  {g.inProgress.map((t) => (
                    <li key={t.id}>{formatPptHeadline(t.deliverable_title, t.status, t.ppt_title)} - {t.percent_complete}%</li>
                  ))}
                </ul>
              </>
            )}
            {g.blocked.length > 0 && (
              <>
                <div className="muted" style={{ fontWeight: 600, margin: '6px 0 2px', color: 'var(--red)' }}>Blocked</div>
                <ul style={{ margin: 0, paddingLeft: 18 }}>
                  {g.blocked.map((t) => (
                    <li key={t.id}>{formatPptHeadline(t.deliverable_title, t.status, t.ppt_title)} - {t.percent_complete}%</li>
                  ))}
                </ul>
              </>
            )}
            {g.completed.length > 0 && (
              <>
                <div className="muted" style={{ fontWeight: 600, margin: '6px 0 2px' }}>Completed</div>
                <ul style={{ margin: 0, paddingLeft: 18 }}>
                  {g.completed.map((t) => (
                    <li key={t.id}>{formatPptHeadline(t.deliverable_title, 'Completed', t.ppt_title)}</li>
                  ))}
                </ul>
              </>
            )}
          </div>
        ))}
      </div>
    </div>
  );
}
