'use client';

import { useEffect, useState, useCallback, useMemo } from 'react';
import { useRouter } from 'next/navigation';
import { supabase } from '@/lib/supabaseClient';
import { useProfile } from '@/lib/useProfile';
import { Task, Workstream } from '@/lib/types';

function startOfWeek(d: Date) {
  const date = new Date(d);
  const day = date.getDay();
  const diff = date.getDate() - day + (day === 0 ? -6 : 1); // Monday start
  date.setDate(diff);
  date.setHours(0, 0, 0, 0);
  return date;
}
function toISO(d: Date) { return d.toISOString().slice(0, 10); }

export default function DashboardPage() {
  const router = useRouter();
  const { profile, loading: profileLoading } = useProfile();
  const [weekStart, setWeekStart] = useState(() => startOfWeek(new Date()));
  const [tasks, setTasks] = useState<Task[]>([]);
  const [workstreams, setWorkstreams] = useState<Workstream[]>([]);
  const [profiles, setProfiles] = useState<{ id: string; name: string }[]>([]);
  const [loading, setLoading] = useState(true);

  const weekEnd = useMemo(() => {
    const d = new Date(weekStart); d.setDate(d.getDate() + 4); return d; // Mon-Fri
  }, [weekStart]);

  const load = useCallback(async () => {
    setLoading(true);
    const [{ data: t }, { data: ws }, { data: ppl }] = await Promise.all([
      supabase.from('tasks').select('*').gte('task_date', toISO(weekStart)).lte('task_date', toISO(weekEnd)),
      supabase.from('workstreams').select('*'),
      supabase.from('profiles').select('id, name'),
    ]);
    setTasks((t ?? []) as Task[]);
    setWorkstreams((ws ?? []) as Workstream[]);
    setProfiles((ppl ?? []) as any);
    setLoading(false);
  }, [weekStart, weekEnd]);

  useEffect(() => {
    if (!profileLoading && !profile) router.push('/login');
  }, [profile, profileLoading, router]);

  useEffect(() => { load(); }, [load]);

  if (profileLoading || !profile) return <p className="muted">Loading…</p>;

  // ---- Weekly Health Tracker style rollup: hours + utilization per resource ----
  const hoursByOwner: Record<string, number> = {};
  tasks.forEach((t) => { hoursByOwner[t.owner_id] = (hoursByOwner[t.owner_id] ?? 0) + Number(t.hours); });

  // ---- PPT-style rollup: tasks grouped by workstream, only where show_in_ppt = true ----
  const pptWorkstreams = workstreams.filter((w) => w.show_in_ppt);
  const grouped = pptWorkstreams.map((w) => ({
    workstream: w,
    inProgress: tasks.filter((t) => t.workstream_id === w.id && t.status !== 'Completed'),
    completed: tasks.filter((t) => t.workstream_id === w.id && t.status === 'Completed'),
  })).filter((g) => g.inProgress.length + g.completed.length > 0);

  const totalHours = Object.values(hoursByOwner).reduce((a, b) => a + b, 0);
  const avgUtilization = profiles.length ? (totalHours / profiles.length / 40) * 100 : 0;

  return (
    <div>
      <div className="toolbar">
        <h1>Weekly Dashboard</h1>
        <div style={{ display: 'flex', gap: 8, alignItems: 'center' }}>
          <button className="ghost" onClick={() => setWeekStart(new Date(weekStart.getTime() - 7 * 86400000))}>← Prev week</button>
          <span className="muted">{toISO(weekStart)} – {toISO(weekEnd)}</span>
          <button className="ghost" onClick={() => setWeekStart(new Date(weekStart.getTime() + 7 * 86400000))}>Next week →</button>
        </div>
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
          <div className="num">{tasks.filter((t) => t.status === 'Completed').length}/{tasks.length}</div>
          <div className="label">Tasks completed this week</div>
        </div>
      </div>

      <div className="card">
        <h2 style={{ marginBottom: 12 }}>Hours by resource <span className="muted">(feeds Weekly Health Tracker)</span></h2>
        {loading ? <p className="muted">Loading…</p> : (
          <table>
            <thead><tr><th>Resource</th><th>Hours</th><th>Utilization</th></tr></thead>
            <tbody>
              {profiles.map((p) => {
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

      <div className="card">
        <h2 style={{ marginBottom: 4 }}>PPT preview <span className="muted">by workstream</span></h2>
        <p className="muted" style={{ marginBottom: 14 }}>
          Workstreams hidden from PPT (e.g. Training) are left out automatically — manage that under Workstreams.
        </p>
        {grouped.length === 0 ? (
          <p className="muted">No tasks tagged with a PPT-visible workstream this week yet.</p>
        ) : grouped.map((g) => (
          <div key={g.workstream.id} style={{ marginBottom: 16 }}>
            <h3>{g.workstream.name}</h3>
            {g.inProgress.length > 0 && (
              <>
                <div className="muted" style={{ fontWeight: 600, margin: '6px 0 2px' }}>In Progress</div>
                <ul style={{ margin: 0, paddingLeft: 18 }}>
                  {g.inProgress.map((t) => (
                    <li key={t.id}>{t.deliverable_title} — {t.percent_complete}%</li>
                  ))}
                </ul>
              </>
            )}
            {g.completed.length > 0 && (
              <>
                <div className="muted" style={{ fontWeight: 600, margin: '6px 0 2px' }}>Completed</div>
                <ul style={{ margin: 0, paddingLeft: 18 }}>
                  {g.completed.map((t) => <li key={t.id}>{t.deliverable_title}</li>)}
                </ul>
              </>
            )}
          </div>
        ))}
      </div>
    </div>
  );
}
