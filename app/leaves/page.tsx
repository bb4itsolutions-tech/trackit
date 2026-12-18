'use client';

import { useEffect, useState, useCallback, useRef } from 'react';
import { useRouter } from 'next/navigation';
import { supabase } from '@/lib/supabaseClient';
import { toLocalISO } from '@/lib/date';
import { useProfile } from '@/lib/useProfile';
import { LeaveRow } from '@/lib/types';

const LEAVE_TYPES = ['Sick', 'Planned', 'Half day', 'Holiday', 'Unplanned', 'Other'];

export default function LeavesPage() {
  const router = useRouter();
  const { profile, loading: profileLoading, hasSession, error: profileError } = useProfile();
  const [leaves, setLeaves] = useState<LeaveRow[]>([]);
  const [ownerNames, setOwnerNames] = useState<Record<string, string>>({});
  const [form, setForm] = useState({
    leave_date: toLocalISO(new Date()),
    hours: 8,
    leave_type: 'Planned',
  });
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState('');
  const hasLoadedRef = useRef(false);

  const profileId = profile?.id ?? null;
  const isLeadOrAdmin = profile?.role === 'Admin' || profile?.role === 'Lead';

  const loadLeaves = useCallback(async () => {
    if (!profileId) return;
    if (!hasLoadedRef.current) setLoading(true);
    let query = supabase.from('leaves').select('*').order('leave_date', { ascending: false });
    if (!isLeadOrAdmin) query = query.eq('user_id', profileId);
    const { data } = await query;
    setLeaves((data ?? []) as LeaveRow[]);
    hasLoadedRef.current = true;
    setLoading(false);
  }, [profileId, isLeadOrAdmin]);

  useEffect(() => {
    if (!profileLoading && !hasSession) router.push('/login');
  }, [hasSession, profileLoading, router]);

  useEffect(() => {
    async function loadNames() {
      const { data } = await supabase.from('profiles').select('id, name');
      const names: Record<string, string> = {};
      (data ?? []).forEach((p: any) => { names[p.id] = p.name; });
      setOwnerNames(names);
    }
    loadNames();
  }, []);

  useEffect(() => { if (profileId) loadLeaves(); }, [profileId, loadLeaves]);

  async function handleAdd(e: React.FormEvent) {
    e.preventDefault();
    if (!profile) return;
    setError('');
    const { error: err } = await supabase.from('leaves').insert({
      user_id: profile.id,
      leave_date: form.leave_date,
      hours: form.hours,
      leave_type: form.leave_type,
      status: isLeadOrAdmin ? 'Approved' : 'Requested',
    });
    if (err) { setError(err.message); return; }
    loadLeaves();
  }

  async function handleApprove(id: string) {
    if (!profile) return;
    setError('');
    const { error: err } = await supabase.from('leaves').update({ status: 'Approved', approved_by: profile.id }).eq('id', id);
    if (err) { setError(err.message); return; }
    loadLeaves();
  }

  async function handleDelete(id: string) {
    setError('');
    const { error: err } = await supabase.from('leaves').delete().eq('id', id);
    if (err) { setError(err.message); return; }
    loadLeaves();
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
      <h1 style={{ marginBottom: 18 }}>Leave</h1>

      <form onSubmit={handleAdd} className="card">
        <h3 style={{ marginBottom: 14 }}>Log leave</h3>
        <div className="grid-3">
          <div className="field">
            <label>Date</label>
            <input type="date" value={form.leave_date} onChange={(e) => setForm({ ...form, leave_date: e.target.value })} required />
          </div>
          <div className="field">
            <label>Hours</label>
            <input type="number" min="0" max="8" step="0.5" value={form.hours} onChange={(e) => setForm({ ...form, hours: Number(e.target.value) })} required />
          </div>
          <div className="field">
            <label>Type</label>
            <select value={form.leave_type} onChange={(e) => setForm({ ...form, leave_type: e.target.value })}>
              {LEAVE_TYPES.map((t) => <option key={t} value={t}>{t}</option>)}
            </select>
          </div>
        </div>
        {error && <p style={{ color: 'var(--red)', fontSize: 12.5, marginBottom: 10 }}>{error}</p>}
        <button className="primary" type="submit">
          {isLeadOrAdmin ? 'Add (auto-approved)' : 'Request leave'}
        </button>
      </form>

      <div className="card">
        {loading ? <p className="muted">Loading…</p> : leaves.length === 0 ? (
          <p className="muted">No leave logged yet.</p>
        ) : (
          <table>
            <thead>
              <tr>
                {isLeadOrAdmin && <th>Resource</th>}
                <th>Date</th>
                <th>Hours</th>
                <th>Type</th>
                <th>Status</th>
                <th></th>
              </tr>
            </thead>
            <tbody>
              {leaves.map((l) => (
                <tr key={l.id}>
                  {isLeadOrAdmin && <td>{ownerNames[l.user_id] ?? '—'}</td>}
                  <td>{l.leave_date}</td>
                  <td>{l.hours}</td>
                  <td>{l.leave_type}</td>
                  <td>
                    <span className={`badge ${l.status === 'Approved' ? 'green' : 'amber'}`}>{l.status}</span>
                  </td>
                  <td>
                    <div className="row-actions">
                      {isLeadOrAdmin && l.status === 'Requested' && (
                        <button className="ghost" onClick={() => handleApprove(l.id)}>Approve</button>
                      )}
                      {(isLeadOrAdmin || l.user_id === profile.id) && (
                        <button className="ghost danger" onClick={() => handleDelete(l.id)}>Delete</button>
                      )}
                    </div>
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
