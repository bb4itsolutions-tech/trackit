'use client';

import { useEffect, useState, useCallback, useRef } from 'react';
import { useRouter } from 'next/navigation';
import { supabase } from '@/lib/supabaseClient';
import { addDays, getActiveReportingWeekStart, toLocalISO } from '@/lib/date';
import { useProfile } from '@/lib/useProfile';
import { AccountRow, Profile, Role, Workstream } from '@/lib/types';

type Tab = 'team' | 'workstreams' | 'accounts';

export default function AdminPage() {
  const router = useRouter();
  const { profile, loading: profileLoading, hasSession, error: profileError } = useProfile();
  const [tab, setTab] = useState<Tab>('team');

  const [profiles, setProfiles] = useState<Profile[]>([]);
  const [workstreams, setWorkstreams] = useState<Workstream[]>([]);
  const [accounts, setAccounts] = useState<AccountRow[]>([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState('');
  const hasLoadedRef = useRef(false);
  const profileId = profile?.id ?? null;

  // Team modal state
  const [showAddUser, setShowAddUser] = useState(false);
  const [savingUser, setSavingUser] = useState(false);
  const [createdCreds, setCreatedCreds] = useState<{
    name: string;
    username: string;
    email: string;
    password: string;
  } | null>(null);
  const [userForm, setUserForm] = useState({
    name: '',
    username: '',
    password: '',
    role: 'Resource' as Role,
    tracker_id: '',
    health_project_label: '',
    ppt_display_name: '',
    default_account_id: '',
    default_workstream_id: '',
    default_reviewer: '',
  });

  // Workstream & account forms
  const [newWsName, setNewWsName] = useState('');
  const [newAccName, setNewAccName] = useState('');
  const [newAccProject, setNewAccProject] = useState('');

  const load = useCallback(async () => {
    if (!hasLoadedRef.current) setLoading(true);
    const [{ data: ppl }, { data: ws }, { data: acc }] = await Promise.all([
      supabase
        .from('profiles')
        .select('id, name, role, team, is_active, tracker_id, health_project_label, ppt_display_name, default_account_id, default_workstream_id, default_reviewer')
        .order('is_active', { ascending: false })
        .order('name'),
      supabase.from('workstreams').select('*').order('name'),
      supabase.from('accounts').select('*').order('name'),
    ]);
    setProfiles((ppl ?? []) as Profile[]);
    setWorkstreams((ws ?? []) as Workstream[]);
    setAccounts((acc ?? []) as AccountRow[]);
    hasLoadedRef.current = true;
    setLoading(false);
  }, []);

  useEffect(() => {
    if (!profileLoading) {
      if (!hasSession) { router.push('/login'); return; }
      if (profile && profile.role !== 'Admin' && profile.role !== 'Lead') {
        router.push('/dashboard');
      }
    }
  }, [profile, profileLoading, hasSession, router]);

  useEffect(() => { if (profileId) load(); }, [profileId, load]);

  function handleNameChange(name: string) {
    const clean = name.trim();
    const slug = clean.toLowerCase().replace(/\s+/g, '_');
    const title = clean.replace(/\s+/g, '');
    setUserForm((f) => ({
      ...f,
      name,
      username: slug ? `${slug}_2026` : '',
      password: title ? `${title}@2026` : '',
      tracker_id: title ? `${title}_2026` : '',
      health_project_label: title ? `TGS_${title}` : '',
      ppt_display_name: clean,
    }));
  }

  async function handleCreateUser(e: React.FormEvent) {
    e.preventDefault();
    setSavingUser(true);
    setError('');
    try {
      const { data: { session } } = await supabase.auth.getSession();
      const res = await fetch('/api/admin/users', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          Authorization: `Bearer ${session?.access_token ?? ''}`,
        },
        body: JSON.stringify(userForm),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Failed to create resource');
      setCreatedCreds({
        name: data.name,
        username: data.username,
        email: data.email,
        password: data.password,
      });
      setShowAddUser(false);
      setUserForm({
        name: '', username: '', password: '', role: 'Resource',
        tracker_id: '', health_project_label: '', ppt_display_name: '',
        default_account_id: '', default_workstream_id: '', default_reviewer: '',
      });
      load();
    } catch (err: any) {
      setError(err?.message || 'Failed to create resource');
    } finally {
      setSavingUser(false);
    }
  }

  async function handleToggleActive(p: Profile) {
    const nextActive = p.is_active === false;
    let removeActiveWeekTasks = false;
    if (!nextActive) {
      const ok = confirm(
        `Remove ${p.name} from active reporting?\n\nPast weeks will be preserved, and ${p.name} will be excluded from the Health Tracker, PPT, and future exports.`
      );
      if (!ok) return;
      removeActiveWeekTasks = confirm(
        `Also clear any tasks logged for ${p.name} in the current active week? (Recommended if they left before this week)`
      );
    }

    setError('');
    try {
      const { data: { session } } = await supabase.auth.getSession();
      const ws = getActiveReportingWeekStart();
      const res = await fetch('/api/admin/users', {
        method: 'PATCH',
        headers: {
          'Content-Type': 'application/json',
          Authorization: `Bearer ${session?.access_token ?? ''}`,
        },
        body: JSON.stringify({
          id: p.id,
          is_active: nextActive,
          remove_active_week_tasks: removeActiveWeekTasks,
          active_week_start: toLocalISO(ws),
          active_week_end: toLocalISO(addDays(ws, 6)),
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Failed to update resource');
      load();
    } catch (err: any) {
      setError(err?.message || 'Failed to update resource');
    }
  }

  async function toggleWorkstream(w: Workstream) {
    setError('');
    const { error: err } = await supabase.from('workstreams').update({ show_in_ppt: !w.show_in_ppt }).eq('id', w.id);
    if (err) { setError(err.message); return; }
    load();
  }

  async function addWorkstream(e: React.FormEvent) {
    e.preventDefault();
    if (!newWsName.trim()) return;
    setError('');
    const { error: err } = await supabase.from('workstreams').insert({ name: newWsName.trim(), show_in_ppt: true });
    if (err) { setError(err.message); return; }
    setNewWsName('');
    load();
  }

  async function removeWorkstream(id: string) {
    if (!confirm('Delete this workstream?')) return;
    setError('');
    const { error: err } = await supabase.from('workstreams').delete().eq('id', id);
    if (err) { setError(err.message); return; }
    load();
  }

  async function addAccount(e: React.FormEvent) {
    e.preventDefault();
    if (!newAccName.trim() || !newAccProject.trim()) return;
    setError('');
    const { error: err } = await supabase.from('accounts').insert({
      name: newAccName.trim(),
      project: newAccProject.trim(),
    });
    if (err) { setError(err.message); return; }
    setNewAccName('');
    setNewAccProject('');
    load();
  }

  async function removeAccount(id: string) {
    if (!confirm('Delete this account?')) return;
    setError('');
    const { error: err } = await supabase.from('accounts').delete().eq('id', id);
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

  const accNameById = new Map(accounts.map((a) => [a.id, `${a.name} (${a.project})`]));
  const wsNameById = new Map(workstreams.map((w) => [w.id, w.name]));

  return (
    <div>
      <div className="toolbar">
        <div>
          <h1>Admin</h1>
          <div className="muted">Manage team resources, workstreams, and accounts</div>
        </div>
        <div style={{ display: 'flex', gap: 6 }}>
          <button className={tab === 'team' ? 'primary' : 'ghost'} onClick={() => setTab('team')}>Team / Resources</button>
          <button className={tab === 'workstreams' ? 'primary' : 'ghost'} onClick={() => setTab('workstreams')}>Workstreams</button>
          <button className={tab === 'accounts' ? 'primary' : 'ghost'} onClick={() => setTab('accounts')}>Accounts</button>
        </div>
      </div>

      {error && (
        <div className="card" style={{ borderColor: 'var(--red)', color: 'var(--red)', marginBottom: 14 }}>
          {error}
        </div>
      )}

      {createdCreds && (
        <div className="card" style={{ borderColor: 'var(--teal)', background: 'var(--teal-soft)', marginBottom: 14 }}>
          <div className="toolbar" style={{ marginBottom: 4 }}>
            <strong>Resource Created: {createdCreds.name}</strong>
            <button className="ghost" onClick={() => setCreatedCreds(null)}>Dismiss</button>
          </div>
          <div style={{ fontSize: 13 }}>
            Username: <code>{createdCreds.username}</code> (or <code>{createdCreds.email}</code>) &nbsp;|&nbsp;
            Password: <code>{createdCreds.password}</code>
          </div>
        </div>
      )}

      {tab === 'team' && (
        <>
          <div className="toolbar" style={{ marginBottom: 10 }}>
            <span className="muted">
              Active resources appear in Weekly Health Tracker, PPT, and Daily Status exports. Removing keeps past history intact.
            </span>
            <button className="primary" onClick={() => setShowAddUser(true)}>+ Add Resource</button>
          </div>

          {showAddUser && (
            <div className="modal-backdrop" onClick={() => setShowAddUser(false)}>
              <div className="modal-panel" onClick={(e) => e.stopPropagation()}>
                <form onSubmit={handleCreateUser}>
                  <h3 style={{ marginBottom: 14 }}>Add New Resource</h3>
                  <div className="grid-2">
                    <div className="field">
                      <label>Name</label>
                      <input
                        value={userForm.name}
                        onChange={(e) => handleNameChange(e.target.value)}
                        placeholder="e.g. Ravi"
                        required
                      />
                    </div>
                    <div className="field">
                      <label>Role</label>
                      <select
                        value={userForm.role}
                        onChange={(e) => setUserForm((f) => ({ ...f, role: e.target.value as Role }))}
                      >
                        <option value="Resource">Resource</option>
                        <option value="Lead">Lead</option>
                        <option value="Admin">Admin</option>
                      </select>
                    </div>
                  </div>
                  <div className="grid-2">
                    <div className="field">
                      <label>Login Username</label>
                      <input
                        value={userForm.username}
                        onChange={(e) => setUserForm((f) => ({ ...f, username: e.target.value }))}
                        placeholder="e.g. ravi_2026"
                        required
                      />
                    </div>
                    <div className="field">
                      <label>Password</label>
                      <input
                        value={userForm.password}
                        onChange={(e) => setUserForm((f) => ({ ...f, password: e.target.value }))}
                        placeholder="e.g. Ravi@2026"
                        required
                      />
                    </div>
                  </div>
                  <div className="grid-3">
                    <div className="field">
                      <label>PPT Full Name</label>
                      <input
                        value={userForm.ppt_display_name}
                        onChange={(e) => setUserForm((f) => ({ ...f, ppt_display_name: e.target.value }))}
                        placeholder="e.g. Ravi Kumar"
                      />
                    </div>
                    <div className="field">
                      <label>Daily Tracker ID</label>
                      <input
                        value={userForm.tracker_id}
                        onChange={(e) => setUserForm((f) => ({ ...f, tracker_id: e.target.value }))}
                        placeholder="e.g. Ravi_2026"
                      />
                    </div>
                    <div className="field">
                      <label>Health Tracker Project Label</label>
                      <input
                        value={userForm.health_project_label}
                        onChange={(e) => setUserForm((f) => ({ ...f, health_project_label: e.target.value }))}
                        placeholder="e.g. TGS_Ravi"
                      />
                    </div>
                  </div>
                  <div className="grid-3">
                    <div className="field">
                      <label>Default Account</label>
                      <select
                        value={userForm.default_account_id}
                        onChange={(e) => setUserForm((f) => ({ ...f, default_account_id: e.target.value }))}
                      >
                        <option value="">— select —</option>
                        {accounts.map((a) => (
                          <option key={a.id} value={a.id}>{a.name} ({a.project})</option>
                        ))}
                      </select>
                    </div>
                    <div className="field">
                      <label>Default Workstream</label>
                      <select
                        value={userForm.default_workstream_id}
                        onChange={(e) => setUserForm((f) => ({ ...f, default_workstream_id: e.target.value }))}
                      >
                        <option value="">— select —</option>
                        {workstreams.map((w) => (
                          <option key={w.id} value={w.id}>{w.name}</option>
                        ))}
                      </select>
                    </div>
                    <div className="field">
                      <label>Default Reviewer</label>
                      <input
                        value={userForm.default_reviewer}
                        onChange={(e) => setUserForm((f) => ({ ...f, default_reviewer: e.target.value }))}
                        placeholder="e.g. Amit P"
                      />
                    </div>
                  </div>
                  <div style={{ display: 'flex', gap: 10 }}>
                    <button className="primary" type="submit" disabled={savingUser}>
                      {savingUser ? 'Creating…' : 'Create Resource & Login'}
                    </button>
                    <button type="button" className="ghost" onClick={() => setShowAddUser(false)}>Cancel</button>
                  </div>
                </form>
              </div>
            </div>
          )}

          <div className="card">
            {loading ? <p className="muted">Loading…</p> : (
              <div className="table-wrap">
                <table>
                  <thead>
                    <tr>
                      <th>Name</th>
                      <th>PPT Full Name</th>
                      <th>Role</th>
                      <th>Daily Tracker ID</th>
                      <th>Health Tracker Label</th>
                      <th>Defaults</th>
                      <th>Status</th>
                      <th></th>
                    </tr>
                  </thead>
                  <tbody>
                    {profiles.map((p) => {
                      const active = p.is_active !== false;
                      return (
                        <tr key={p.id}>
                          <td style={{ fontWeight: 600 }}>{p.name}</td>
                          <td>
                            <input
                              key={`${p.id}-${p.ppt_display_name ?? p.name}`}
                              type="text"
                              defaultValue={p.ppt_display_name ?? p.name}
                              onKeyDown={(e) => {
                                if (e.key === 'Enter') e.currentTarget.blur();
                              }}
                              onBlur={async (e) => {
                                const val = e.target.value.trim();
                                if (val && val !== (p.ppt_display_name ?? '')) {
                                  const { error: err } = await supabase
                                    .from('profiles')
                                    .update({ ppt_display_name: val })
                                    .eq('id', p.id);
                                  if (err) setError(err.message);
                                  else load();
                                }
                              }}
                              style={{ width: 165, padding: '4px 7px', fontSize: 12.5 }}
                              title="Edit full name shown in PPT footer (press Enter or click away to save)"
                            />
                          </td>
                          <td>{p.role}</td>
                          <td>{p.tracker_id || '—'}</td>
                          <td>{p.health_project_label || '—'}</td>
                          <td className="muted">
                            {[
                              p.default_account_id ? accNameById.get(p.default_account_id) : null,
                              p.default_workstream_id ? wsNameById.get(p.default_workstream_id) : null,
                              p.default_reviewer,
                            ].filter(Boolean).join(' · ') || '—'}
                          </td>
                          <td>
                            <span className={`badge ${active ? 'green' : 'gray'}`}>
                              {active ? 'Active' : 'Removed'}
                            </span>
                          </td>
                          <td>
                            {p.id !== profile.id && (
                              <button
                                className={active ? 'ghost danger' : 'ghost'}
                                onClick={() => handleToggleActive(p)}
                              >
                                {active ? 'Remove' : 'Reactivate'}
                              </button>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        </>
      )}

      {tab === 'workstreams' && (
        <>
          <form onSubmit={addWorkstream} className="card" style={{ display: 'flex', gap: 10, alignItems: 'flex-end' }}>
            <div className="field" style={{ flex: 1, marginBottom: 0 }}>
              <label>Add a new workstream</label>
              <input value={newWsName} onChange={(e) => setNewWsName(e.target.value)} placeholder="e.g. Data Platform" />
            </div>
            <button className="primary" type="submit">Add</button>
          </form>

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
                          <input type="checkbox" style={{ width: 'auto' }} checked={w.show_in_ppt} onChange={() => toggleWorkstream(w)} />
                          {w.show_in_ppt ? <span className="badge green">Visible</span> : <span className="badge gray">Hidden</span>}
                        </label>
                      </td>
                      <td>
                        <button className="ghost danger" onClick={() => removeWorkstream(w.id)}>Delete</button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        </>
      )}

      {tab === 'accounts' && (
        <>
          <form onSubmit={addAccount} className="card" style={{ display: 'flex', gap: 10, alignItems: 'flex-end', flexWrap: 'wrap' }}>
            <div className="field" style={{ flex: 1, minWidth: 180, marginBottom: 0 }}>
              <label>Account Name</label>
              <input value={newAccName} onChange={(e) => setNewAccName(e.target.value)} placeholder="e.g. DM" required />
            </div>
            <div className="field" style={{ flex: 1, minWidth: 160, marginBottom: 0 }}>
              <label>Project</label>
              <input value={newAccProject} onChange={(e) => setNewAccProject(e.target.value)} placeholder="e.g. AEG" required />
            </div>
            <button className="primary" type="submit">Add Account</button>
          </form>

          <div className="card">
            {loading ? <p className="muted">Loading…</p> : (
              <table>
                <thead>
                  <tr>
                    <th>Account</th>
                    <th>Project</th>
                    <th></th>
                  </tr>
                </thead>
                <tbody>
                  {accounts.map((a) => (
                    <tr key={a.id}>
                      <td style={{ fontWeight: 600 }}>{a.name}</td>
                      <td>{a.project}</td>
                      <td>
                        <button className="ghost danger" onClick={() => removeAccount(a.id)}>Delete</button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        </>
      )}
    </div>
  );
}
