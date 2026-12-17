'use client';

import { useState } from 'react';
import Link from 'next/link';
import { usePathname, useRouter } from 'next/navigation';
import { useProfile } from '@/lib/useProfile';
import { supabase } from '@/lib/supabaseClient';

export default function Nav() {
  const pathname = usePathname();
  const router = useRouter();
  const { profile } = useProfile();
  const [collapsed, setCollapsed] = useState(false);

  if (pathname === '/login') return null;

  const isLeadOrAdmin = profile?.role === 'Admin' || profile?.role === 'Lead';

  const links = [
    { href: '/dashboard', label: 'Dashboard' },
    { href: '/tasks', label: 'Tasks' },
    { href: '/leaves', label: 'Leave' },
    ...(isLeadOrAdmin ? [{ href: '/admin/workstreams', label: 'Workstreams (admin)' }] : []),
  ];

  return (
    <aside className={`sidebar${collapsed ? ' collapsed' : ''}`}>
      <div className="sidebar-top">
        {!collapsed && <div className="brand">TGS Tracker</div>}
        <button
          type="button"
          className="sidebar-toggle"
          onClick={() => setCollapsed((c) => !c)}
          title={collapsed ? 'Expand sidebar' : 'Collapse sidebar'}
          aria-label={collapsed ? 'Expand sidebar' : 'Collapse sidebar'}
        >
          {collapsed ? '☰' : '«'}
        </button>
      </div>
      {!collapsed && (
        <>
          <div className="brand-sub">one entry, every export</div>
          <nav>
            {links.map((l) => (
              <Link key={l.href} href={l.href} className={pathname?.startsWith(l.href) ? 'active' : ''}>
                {l.label}
              </Link>
            ))}
          </nav>
          {profile && (
            <div className="role-pill">
              {profile.name} · {profile.role}
              <div style={{ marginTop: 8 }}>
                <button
                  className="ghost"
                  onClick={async () => {
                    await supabase.auth.signOut();
                    router.push('/login');
                  }}
                >
                  Sign out
                </button>
              </div>
            </div>
          )}
        </>
      )}
    </aside>
  );
}
