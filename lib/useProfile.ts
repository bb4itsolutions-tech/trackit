'use client';

import { useEffect, useState } from 'react';
import { supabase } from './supabaseClient';
import { Profile } from './types';

export function useProfile() {
  const [profile, setProfile] = useState<Profile | null>(null);
  const [loading, setLoading] = useState(true);

  useEffect(() => {
    let mounted = true;

    async function load() {
      const { data: { session } } = await supabase.auth.getSession();
      if (!session) {
        if (mounted) { setProfile(null); setLoading(false); }
        return;
      }
      const { data } = await supabase
        .from('profiles')
        .select('id, name, role, team')
        .eq('id', session.user.id)
        .single();
      if (mounted) { setProfile(data as Profile); setLoading(false); }
    }

    load();

    const { data: listener } = supabase.auth.onAuthStateChange(() => load());
    return () => { mounted = false; listener.subscription.unsubscribe(); };
  }, []);

  return { profile, loading };
}
