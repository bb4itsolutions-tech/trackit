'use client';

import { useEffect, useState } from 'react';
import { supabase } from './supabaseClient';
import { Profile } from './types';

export function useProfile() {
  const [profile, setProfile] = useState<Profile | null>(null);
  const [loading, setLoading] = useState(true);
  const [hasSession, setHasSession] = useState(false);
  const [userId, setUserId] = useState<string | null>(null);
  const [error, setError] = useState('');

  useEffect(() => {
    let mounted = true;

    async function load() {
      const { data: { session }, error: sessionErr } = await supabase.auth.getSession();
      if (sessionErr) {
        if (mounted) {
          setProfile(null);
          setHasSession(false);
          setUserId(null);
          setError(sessionErr.message);
          setLoading(false);
        }
        return;
      }
      if (!session) {
        if (mounted) {
          setProfile(null);
          setHasSession(false);
          setUserId(null);
          setError('');
          setLoading(false);
        }
        return;
      }

      if (mounted) {
        setHasSession(true);
        setUserId(session.user.id);
      }

      const { data, error: profileErr } = await supabase
        .from('profiles')
        .select('id, name, role, team, is_active, tracker_id, health_project_label, default_account_id, default_workstream_id, default_reviewer')
        .eq('id', session.user.id)
        .maybeSingle();

      if (!mounted) return;
      if (profileErr) {
        setProfile(null);
        setError(profileErr.message);
      } else if (!data) {
        setProfile(null);
        setError(`No profile row found for user ${session.user.id}. Ask an Admin to add your row in the profiles table.`);
      } else if ((data as Profile).is_active === false) {
        await supabase.auth.signOut();
        if (!mounted) return;
        setProfile(null);
        setHasSession(false);
        setUserId(null);
        setError('Your account has been deactivated. Contact an Admin.');
      } else {
        setProfile((prev) => {
          const next = data as Profile;
          if (
            prev &&
            prev.id === next.id &&
            prev.name === next.name &&
            prev.role === next.role &&
            prev.team === next.team
          ) {
            return prev;
          }
          return next;
        });
        setError('');
      }
      setLoading(false);
    }

    load();

    const { data: listener } = supabase.auth.onAuthStateChange((event) => {
      if (event === 'TOKEN_REFRESHED') return;
      load();
    });
    return () => { mounted = false; listener.subscription.unsubscribe(); };
  }, []);

  return { profile, loading, hasSession, userId, error };
}
