-- ============================================================
-- TGS Tracker — schema + row level security
-- Run this once in Supabase: Dashboard -> SQL Editor -> New query
-- ============================================================

-- ---------- Reference: profiles (one row per app user, linked to auth.users) ----------
create table if not exists profiles (
  id uuid primary key references auth.users(id) on delete cascade,
  name text not null,
  role text not null check (role in ('Admin', 'Lead', 'Resource')) default 'Resource',
  team text not null default 'default',
  created_at timestamptz not null default now()
);

-- ---------- Reference: accounts / projects ----------
create table if not exists accounts (
  id uuid primary key default gen_random_uuid(),
  name text not null,          -- e.g. "DM", "Data Platform", "GIS(Dev) - DM"
  project text not null,       -- e.g. "AEG", "GIS"
  created_at timestamptz not null default now()
);

-- ---------- Reference: workstreams (user-selected PPT/report grouping tags) ----------
create table if not exists workstreams (
  id uuid primary key default gen_random_uuid(),
  name text not null unique,   -- e.g. "DM", "GIS", "Training", "New Energy", "Data Platform"
  show_in_ppt boolean not null default true,
  created_at timestamptz not null default now()
);

insert into workstreams (name, show_in_ppt) values
  ('DM', true),
  ('Data Platform', true),
  ('GIS', true),
  ('New Energy', true),
  ('Training', false)
on conflict (name) do nothing;

-- ---------- Tasks (replaces Daily Status Tracker rows) ----------
create table if not exists tasks (
  id uuid primary key default gen_random_uuid(),
  owner_id uuid not null references profiles(id) on delete cascade,
  reviewer text,
  account_id uuid references accounts(id),
  workstream_id uuid references workstreams(id),
  deliverable_id text,
  deliverable_title text not null,
  deliverable_detail text,
  ppt_title text,
  task_date date not null,
  week_label text,                       -- e.g. "Week 1" (auto-derived on insert, see trigger below)
  hours numeric(4,1) not null default 0,
  status text not null check (status in ('InProgress', 'Completed', 'Blocked')) default 'InProgress',
  percent_complete int not null default 0 check (percent_complete between 0 and 100),
  planned_start_date date,
  actual_end_date date,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now(),
  updated_by uuid references profiles(id)
);

create index if not exists idx_tasks_owner_date on tasks(owner_id, task_date);
create index if not exists idx_tasks_workstream on tasks(workstream_id);

-- ---------- Leaves (replaces Leave Tracker grid) ----------
create table if not exists leaves (
  id uuid primary key default gen_random_uuid(),
  user_id uuid not null references profiles(id) on delete cascade,
  leave_date date not null,
  hours numeric(4,1) not null default 8,
  leave_type text not null check (leave_type in
    ('Sick', 'Planned', 'Half day', 'Holiday', 'Unplanned', 'Other')) default 'Planned',
  status text not null check (status in ('Requested', 'Approved')) default 'Requested',
  approved_by uuid references profiles(id),
  created_at timestamptz not null default now()
);

create index if not exists idx_leaves_user_date on leaves(user_id, leave_date);

-- ---------- Weekly manual metrics (one combined entry per week, filled by a Lead) ----------
create table if not exists weekly_manual_metrics (
  id uuid primary key default gen_random_uuid(),
  week_label text not null unique,          -- e.g. "2026-W31" or "31 Jul 2026"
  overall_status text not null check (overall_status in ('Green', 'Amber', 'Red')) default 'Green',
  client_deliverables int not null default 0,
  client_errors int not null default 0,
  internal_errors int not null default 0,
  escalations int not null default 0,
  client_moms int not null default 0,
  client_moms_missed int not null default 0,
  onsite_moms int not null default 0,
  onsite_moms_missed int not null default 0,
  client_meetings int not null default 0,
  onsite_offshore_meetings int not null default 0,
  offshore_challenges text default 'NA',
  additional_comments text,
  updated_by uuid references profiles(id),
  updated_at timestamptz not null default now()
);

-- ---------- Auto-fill week_label + updated_at on tasks ----------
create or replace function set_task_week_label()
returns trigger as $$
begin
  new.week_label := 'Week of ' || to_char(date_trunc('week', new.task_date), 'DD Mon YYYY');
  new.updated_at := now();
  return new;
end;
$$ language plpgsql;

drop trigger if exists trg_task_week_label on tasks;
create trigger trg_task_week_label
  before insert or update on tasks
  for each row execute function set_task_week_label();

-- ============================================================
-- Row Level Security
-- ============================================================
alter table profiles enable row level security;
alter table accounts enable row level security;
alter table workstreams enable row level security;
alter table tasks enable row level security;
alter table leaves enable row level security;
alter table weekly_manual_metrics enable row level security;

-- Helper: is the current user an Admin or Lead?
-- SECURITY DEFINER avoids RLS infinite recursion when policies on `profiles` call this function.
create or replace function is_admin_or_lead()
returns boolean as $$
  select exists (
    select 1 from public.profiles
    where id = auth.uid() and role in ('Admin', 'Lead')
  );
$$ language sql stable security definer set search_path = public;

create or replace function current_user_role()
returns text as $$
  select role from public.profiles where id = auth.uid();
$$ language sql stable security definer set search_path = public;

-- profiles: everyone can read all profiles (needed for dropdowns/leaderboards);
-- only Admin/Lead can insert/update/delete other people's rows; users can update their own row without changing their role.
drop policy if exists "profiles are viewable by all authenticated users" on profiles;
create policy "profiles are viewable by all authenticated users"
  on profiles for select using (auth.role() = 'authenticated');
drop policy if exists "users can update their own profile" on profiles;
create policy "users can update their own profile"
  on profiles for update
  using (auth.uid() = id)
  with check (
    auth.uid() = id
    and role = current_user_role()
  );
drop policy if exists "admins can manage all profiles" on profiles;
create policy "admins can manage all profiles"
  on profiles for all using (is_admin_or_lead());

-- accounts / workstreams: readable by everyone logged in; only Admin/Lead can edit
drop policy if exists "reference data readable" on accounts;
create policy "reference data readable" on accounts for select using (auth.role() = 'authenticated');
drop policy if exists "reference data editable by admin/lead" on accounts;
create policy "reference data editable by admin/lead" on accounts for all using (is_admin_or_lead());

drop policy if exists "workstreams readable" on workstreams;
create policy "workstreams readable" on workstreams for select using (auth.role() = 'authenticated');
drop policy if exists "workstreams editable by admin/lead" on workstreams;
create policy "workstreams editable by admin/lead" on workstreams for all using (is_admin_or_lead());

-- tasks: everyone can read all tasks (needed for team dashboards/PPT);
-- Resources can only insert/update/delete their OWN tasks;
-- Admin/Lead can edit anyone's.
drop policy if exists "tasks readable by all" on tasks;
create policy "tasks readable by all" on tasks for select using (auth.role() = 'authenticated');
drop policy if exists "owners manage their own tasks" on tasks;
create policy "owners manage their own tasks" on tasks for all
  using (auth.uid() = owner_id or is_admin_or_lead())
  with check (auth.uid() = owner_id or is_admin_or_lead());

-- leaves: same pattern as tasks
drop policy if exists "leaves readable by all" on leaves;
create policy "leaves readable by all" on leaves for select using (auth.role() = 'authenticated');
drop policy if exists "owners manage their own leaves" on leaves;
create policy "owners manage their own leaves" on leaves for all
  using (auth.uid() = user_id or is_admin_or_lead())
  with check (auth.uid() = user_id or is_admin_or_lead());

-- weekly_manual_metrics: readable by all, editable only by Admin/Lead
drop policy if exists "weekly metrics readable" on weekly_manual_metrics;
create policy "weekly metrics readable" on weekly_manual_metrics for select using (auth.role() = 'authenticated');
drop policy if exists "weekly metrics editable by admin/lead" on weekly_manual_metrics;
create policy "weekly metrics editable by admin/lead" on weekly_manual_metrics for all using (is_admin_or_lead());
