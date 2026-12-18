'use client';

import { useEffect, useState } from 'react';
import { useRouter } from 'next/navigation';
import { isSupabaseConfigured, supabase } from '@/lib/supabaseClient';
import { useProfile } from '@/lib/useProfile';

export default function LoginPage() {
  const router = useRouter();
  const { profile, loading: profileLoading, hasSession, error: profileError } = useProfile();
  const [identifier, setIdentifier] = useState('');
  const [password, setPassword] = useState('');
  const [error, setError] = useState('');
  const [loading, setLoading] = useState(false);

  useEffect(() => {
    if (!profileLoading && profile) {
      router.replace('/dashboard');
    }
  }, [profile, profileLoading, router]);

  async function handleLogin(e: React.FormEvent) {
    e.preventDefault();
    if (!isSupabaseConfigured) {
      setError('Supabase environment variables are missing.');
      return;
    }
    const raw = identifier.trim();
    const email = raw.includes('@') ? raw : `${raw.toLowerCase()}@tgs.app`;
    setLoading(true);
    setError('');
    const { data, error: signInError } = await supabase.auth.signInWithPassword({ email, password });
    if (signInError) {
      setLoading(false);
      setError(signInError.message);
      return;
    }
    if (data.user) {
      const { data: prof, error: profErr } = await supabase
        .from('profiles')
        .select('id, is_active')
        .eq('id', data.user.id)
        .maybeSingle();
      if (profErr) {
        setLoading(false);
        setError(`Signed in, but failed to load profile: ${profErr.message}`);
        return;
      }
      if (!prof) {
        setLoading(false);
        setError(`Signed in, but no profile row exists for user ${data.user.id}. Ask an Admin to add your row in Supabase profiles.`);
        return;
      }
      if (prof.is_active === false) {
        await supabase.auth.signOut();
        setLoading(false);
        setError('Your account has been deactivated. Contact an Admin.');
        return;
      }
    }
    setLoading(false);
    router.push('/dashboard');
  }

  return (
    <div style={{ display: 'flex', minHeight: '100vh', alignItems: 'center', justifyContent: 'center', background: '#14213d' }}>
      <div className="card" style={{ width: 340 }}>
        <h1 style={{ fontSize: 20, marginBottom: 2 }}>TGS Tracker</h1>
        <p className="muted" style={{ marginBottom: 18 }}>Sign in with the account your admin created for you.</p>
        {!isSupabaseConfigured && (
          <p style={{ color: 'var(--red)', fontSize: 12.5, marginBottom: 12 }}>
            Supabase environment variables are not configured. Set NEXT_PUBLIC_SUPABASE_URL and NEXT_PUBLIC_SUPABASE_PUBLISHABLE_KEY (or NEXT_PUBLIC_SUPABASE_ANON_KEY).
          </p>
        )}
        <form onSubmit={handleLogin}>
          <div className="field">
            <label>Username or Email</label>
            <input
              type="text"
              value={identifier}
              onChange={(e) => setIdentifier(e.target.value)}
              placeholder="e.g. siva_2026 or email"
              autoComplete="username"
              required
            />
          </div>
          <div className="field">
            <label>Password</label>
            <input type="password" value={password} onChange={(e) => setPassword(e.target.value)} required />
          </div>
          {(error || (hasSession && profileError)) && (
            <p style={{ color: 'var(--red)', fontSize: 12.5, marginBottom: 12 }}>
              {error || profileError}
            </p>
          )}
          <button className="primary" type="submit" disabled={loading} style={{ width: '100%' }}>
            {loading ? 'Signing in…' : 'Sign in'}
          </button>
        </form>
      </div>
    </div>
  );
}
