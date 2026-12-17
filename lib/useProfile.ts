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
        .select('id, name, role, team')
        .eq('id', session.user.id)
        .maybeSingle();

      if (!mounted) return;
      if (profileErr) {
        setProfile(null);
        setError(profileErr.message);
      } else if (!data) {
        setProfile(null);
        setError(`No profile row found for user ${session.user.id}. Ask an Admin to add your row in the profiles table.`);
      } else {
        setProfile(data as Profile);
        setError('');
      }
      setLoading(false);
    }

    load();

    const { data: listener } = supabase.auth.onAuthStateChange(() => load());
    return () => { mounted = false; listener.subscription.unsubscribe(); };
  }, []);

  return { profile, loading, hasSession, userId, error };
}
