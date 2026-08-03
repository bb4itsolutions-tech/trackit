'use client';

import { useEffect, useState, useCallback } from 'react';
import { useRouter } from 'next/navigation';
import { supabase } from '@/lib/supabaseClient';
import { useProfile } from '@/lib/useProfile';
import { AccountRow, Task, Workstream } from '@/lib/types';
import TaskForm from '@/components/TaskForm';
import TaskList from '@/components/TaskList';

export default function TasksPage() {
  const router = useRouter();
  const { profile, loading: profileLoading } = useProfile();
  const [tasks, setTasks] = useState<Task[]>([]);
  const [accounts, setAccounts] = useState<AccountRow[]>([]);
  const [workstreams, setWorkstreams] = useState<Workstream[]>([]);
  const [ownerNames, setOwnerNames] = useState<Record<string, string>>({});
  const [editingTask, setEditingTask] = useState<Task | null>(null);
  const [scope, setScope] = useState<'mine' | 'team'>('mine');
  const [loading, setLoading] = useState(true);

  const isLeadOrAdmin = profile?.role === 'Admin' || profile?.role === 'Lead';

  const loadTasks = useCallback(async () => {
    if (!profile) return;
    setLoading(true);
    let query = supabase.from('tasks').select('*').order('task_date', { ascending: false });
    if (scope === 'mine' || !isLeadOrAdmin) query = query.eq('owner_id', profile.id);
    const { data } = await query;
    setTasks((data ?? []) as Task[]);
    setLoading(false);
  }, [profile, scope, isLeadOrAdmin]);

  useEffect(() => {
    if (!profileLoading && !profile) router.push('/login');
  }, [profile, profileLoading, router]);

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

  useEffect(() => { loadTasks(); }, [loadTasks]);

  if (profileLoading || !profile) return <p className="muted">Loading…</p>;

  return (
    <div>
      <div className="toolbar">
        <h1>Tasks</h1>
        {isLeadOrAdmin && (
          <div style={{ display: 'flex', gap: 6 }}>
            <button className={scope === 'mine' ? 'primary' : 'ghost'} onClick={() => setScope('mine')}>My tasks</button>
            <button className={scope === 'team' ? 'primary' : 'ghost'} onClick={() => setScope('team')}>Whole team</button>
          </div>
        )}
      </div>

      <TaskForm
        ownerId={profile.id}
        accounts={accounts}
        workstreams={workstreams}
        editingTask={editingTask}
        onSaved={() => { setEditingTask(null); loadTasks(); }}
        onCancel={() => setEditingTask(null)}
      />

      <div className="card">
        {loading ? (
          <p className="muted">Loading tasks…</p>
        ) : (
          <TaskList
            tasks={tasks}
            accounts={accounts}
            workstreams={workstreams}
            canEditAll={isLeadOrAdmin}
            currentUserId={profile.id}
            onEdit={setEditingTask}
            onChanged={loadTasks}
            showOwnerColumn={scope === 'team'}
            ownerNames={ownerNames}
          />
        )}
      </div>
    </div>
  );
}
