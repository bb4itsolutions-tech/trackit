import { NextRequest, NextResponse } from 'next/server';
import { createClient } from '@supabase/supabase-js';

function getClients(accessToken: string) {
  const url = process.env.NEXT_PUBLIC_SUPABASE_URL;
  const anonKey =
    process.env.NEXT_PUBLIC_SUPABASE_PUBLISHABLE_KEY ||
    process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY;
  const serviceKey = process.env.SUPABASE_SERVICE_ROLE_KEY;

  if (!url || !anonKey) {
    throw new Error('Supabase URL or anon key is missing.');
  }

  const callerClient = createClient(url, anonKey, {
    global: { headers: { Authorization: `Bearer ${accessToken}` } },
    auth: { persistSession: false, autoRefreshToken: false },
  });

  const adminClient = serviceKey
    ? createClient(url, serviceKey, {
        auth: { persistSession: false, autoRefreshToken: false },
      })
    : null;

  return { callerClient, adminClient };
}

async function verifyAdmin(req: NextRequest) {
  const auth = req.headers.get('authorization') || '';
  const token = auth.startsWith('Bearer ') ? auth.slice(7).trim() : '';
  if (!token) {
    return { error: 'Missing authorization token.', status: 401 as const };
  }

  const { callerClient, adminClient } = getClients(token);
  const { data: userData, error: userErr } = await callerClient.auth.getUser(token);
  if (userErr || !userData.user) {
    return { error: 'Invalid session.', status: 401 as const };
  }

  const { data: prof } = await callerClient
    .from('profiles')
    .select('id, role')
    .eq('id', userData.user.id)
    .maybeSingle();

  if (!prof || (prof.role !== 'Admin' && prof.role !== 'Lead')) {
    return { error: 'Only Admin or Lead users can manage resources.', status: 403 as const };
  }

  return { callerClient, adminClient };
}

export async function POST(req: NextRequest) {
  try {
    const check = await verifyAdmin(req);
    if ('error' in check) {
      return NextResponse.json({ error: check.error }, { status: check.status });
    }
    const { adminClient } = check;
    if (!adminClient) {
      return NextResponse.json(
        {
          error:
            'SUPABASE_SERVICE_ROLE_KEY is not configured on the server. Add it to .env.local and Vercel Environment Variables to create user logins.',
        },
        { status: 500 }
      );
    }

    const body = await req.json();
    const name = String(body.name || '').trim();
    const username = String(body.username || '')
      .trim()
      .toLowerCase()
      .replace(/\s+/g, '_');
    const password = String(body.password || '').trim();
    const role = body.role === 'Admin' || body.role === 'Lead' ? body.role : 'Resource';
    const trackerId = String(body.tracker_id || `${name}_2026`).trim();
    const healthLabel = String(body.health_project_label || `TGS_${name}`).trim();
    const pptDisplayName = String(body.ppt_display_name || name).trim();
    const defaultAccountId = body.default_account_id || null;
    const defaultWorkstreamId = body.default_workstream_id || null;
    const defaultReviewer = String(body.default_reviewer || '').trim() || null;

    if (!name || !username || !password) {
      return NextResponse.json({ error: 'Name, username, and password are required.' }, { status: 400 });
    }

    const email = username.includes('@') ? username : `${username}@tgs.app`;
    const { data: created, error: createErr } = await adminClient.auth.admin.createUser({
      email,
      password,
      email_confirm: true,
    });

    if (createErr || !created.user) {
      return NextResponse.json({ error: createErr?.message || 'Failed to create auth user.' }, { status: 400 });
    }

    const { error: profErr } = await adminClient.from('profiles').upsert({
      id: created.user.id,
      name,
      role,
      team: 'TGS',
      is_active: true,
      tracker_id: trackerId,
      health_project_label: healthLabel,
      ppt_display_name: pptDisplayName,
      default_account_id: defaultAccountId,
      default_workstream_id: defaultWorkstreamId,
      default_reviewer: defaultReviewer,
    });

    if (profErr) {
      await adminClient.auth.admin.deleteUser(created.user.id).catch(() => {});
      return NextResponse.json({ error: profErr.message }, { status: 400 });
    }

    return NextResponse.json({
      id: created.user.id,
      name,
      username: email.endsWith('@tgs.app') ? email.replace('@tgs.app', '') : email,
      email,
      password,
      role,
    });
  } catch (err: any) {
    return NextResponse.json({ error: err?.message || 'Server error' }, { status: 500 });
  }
}

export async function PATCH(req: NextRequest) {
  try {
    const check = await verifyAdmin(req);
    if ('error' in check) {
      return NextResponse.json({ error: check.error }, { status: check.status });
    }
    const { callerClient, adminClient } = check;
    const body = await req.json();
    const id = String(body.id || '').trim();
    const isActive = Boolean(body.is_active);
    const removeActiveWeekTasks = Boolean(body.remove_active_week_tasks);
    const activeWeekStart = body.active_week_start ? String(body.active_week_start) : null;
    const activeWeekEnd = body.active_week_end ? String(body.active_week_end) : null;

    if (!id) {
      return NextResponse.json({ error: 'User id is required.' }, { status: 400 });
    }

    const db = adminClient ?? callerClient;
    const { error: profErr } = await db
      .from('profiles')
      .update({ is_active: isActive })
      .eq('id', id);

    if (profErr) {
      return NextResponse.json({ error: profErr.message }, { status: 400 });
    }

    if (!isActive && removeActiveWeekTasks && activeWeekStart && activeWeekEnd) {
      await db
        .from('tasks')
        .delete()
        .eq('owner_id', id)
        .gte('task_date', activeWeekStart)
        .lte('task_date', activeWeekEnd);
    }

    if (adminClient) {
      await adminClient.auth.admin.updateUserById(id, {
        ban_duration: isActive ? 'none' : '876000h',
      });
    }

    return NextResponse.json({ ok: true, id, is_active: isActive });
  } catch (err: any) {
    return NextResponse.json({ error: err?.message || 'Server error' }, { status: 500 });
  }
}
