'use client';

import { useEffect, useState, useCallback } from 'react';
import { useRouter } from 'next/navigation';
import { supabase } from '@/lib/supabaseClient';
import { useProfile } from '@/lib/useProfile';
import { Workstream } from '@/lib/types';

export default function WorkstreamsAdminPage() {
  const router = useRouter();
  const { profile, loading: profileLoading, hasSession, error: profileError } = useProfile();
  const [workstreams, setWorkstreams] = useState<Workstream[]>([]);
  const [newName, setNewName] = useState('');
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState('');

  const load = useCallback(async () => {
    setLoading(true);
    const { data } = await supabase.from('workstreams').select('*').order('name');
    setWorkstreams((data ?? []) as Workstream[]);
    setLoading(false);
  }, []);

  useEffect(() => {
    if (!profileLoading) {
      if (!hasSession) { router.push('/login'); return; }
      if (profile && profile.role !== 'Admin' && profile.role !== 'Lead') { router.push('/dashboard'); return; }
    }
  }, [profile, profileLoading, hasSession, router]);

  useEffect(() => { if (profile) load(); }, [profile, load]);

  async function toggle(w: Workstream) {
    setError('');
    const { error: err } = await supabase.from('workstreams').update({ show_in_ppt: !w.show_in_ppt }).eq('id', w.id);
    if (err) { setError(err.message); return; }
    load();
  }

  async function addWorkstream(e: React.FormEvent) {
    e.preventDefault();
    if (!newName.trim()) return;
    setError('');
    const { error: err } = await supabase.from('workstreams').insert({ name: newName.trim(), show_in_ppt: true });
    if (err) { setError(err.message); return; }
    setNewName('');
    load();
  }

  async function remove(id: string) {
    if (!confirm('Delete this workstream? Tasks tagged with it will keep the tag as "unknown" in the UI.')) return;
    setError('');
    const { error: err } = await supabase.from('workstreams').delete().eq('id', id);
    if (err) { setError(err.message); return; }
    load();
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

  return (
    <div>
      <h1 style={{ marginBottom: 6 }}>Workstreams</h1>
      <p className="muted" style={{ marginBottom: 18 }}>
        These are the tags people pick from when logging a task. Turn a workstream off here and it disappears
        from the generated PPT immediately — no need to touch individual tasks (e.g. Training is off by default).
      </p>

      <form onSubmit={addWorkstream} className="card" style={{ display: 'flex', gap: 10, alignItems: 'flex-end' }}>
        <div className="field" style={{ flex: 1, marginBottom: 0 }}>
          <label>Add a new workstream</label>
          <input value={newName} onChange={(e) => setNewName(e.target.value)} placeholder="e.g. Data Platform" />
        </div>
        <button className="primary" type="submit">Add</button>
      </form>

      {error && <p style={{ color: 'var(--red)', fontSize: 12.5, marginBottom: 12 }}>{error}</p>}

      <div className="card">
        {loading ? <p className="muted">Loading…</p> : (
          <table>
            <thead>
              <tr>
                <th>Workstream</th>
                <th>Shown in PPT?</th>
                <th></th>
              </tr>
            </thead>
            <tbody>
              {workstreams.map((w) => (
                <tr key={w.id}>
                  <td style={{ fontWeight: 600 }}>{w.name}</td>
                  <td>
                    <label style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 0, fontWeight: 400 }}>
                      <input type="checkbox" style={{ width: 'auto' }} checked={w.show_in_ppt} onChange={() => toggle(w)} />
                      {w.show_in_ppt ? <span className="badge green">Visible</span> : <span className="badge gray">Hidden</span>}
                    </label>
                  </td>
                  <td>
                    <button className="ghost danger" onClick={() => remove(w.id)}>Delete</button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>
    </div>
  );
}
