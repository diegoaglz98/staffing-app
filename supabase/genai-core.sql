-- GenAI Core workspace: its own tables, separate from Code Pod and from Org planning.
-- Run once in Supabase → SQL editor. Safe to re-run.

-- Org (one version, copied once from Org planning) ---------------------------------------
create table if not exists gc_versions (
  id uuid primary key default gen_random_uuid(),
  name text not null,
  created_at timestamptz default now()
);

create table if not exists gc_pods (
  id uuid primary key default gen_random_uuid(),
  name text not null,
  description text,
  sort_order int,
  created_at timestamptz default now()
);

create table if not exists gc_pod_links (
  id uuid primary key default gen_random_uuid(),
  pod_a uuid not null references gc_pods(id) on delete cascade,
  pod_b uuid not null references gc_pods(id) on delete cascade,
  created_at timestamptz default now(),
  unique (pod_a, pod_b)
);

create table if not exists gc_targets (
  id uuid primary key default gen_random_uuid(),
  name text not null unique,
  target int not null default 0,
  sort_order int,
  queues_per_week numeric,
  hc_per_queue numeric,
  attrition_pct numeric,
  performance_pct numeric,
  created_at timestamptz default now()
);

-- People = the org chart AND the Staff tab (one row per person)
create table if not exists gc_people (
  id uuid primary key default gen_random_uuid(),
  version_id uuid references gc_versions(id) on delete cascade,
  name text not null,
  position text,
  team_name text,
  parent_id uuid,
  in_chart boolean not null default false,
  sort_order int,
  notes text,
  ooo boolean not null default false,
  ooo_return_date date,
  flexed boolean not null default false,
  onboarding boolean not null default false,
  flex_notes text,
  emoji text,
  slack_user_id text,
  created_at timestamptz default now()
);
alter table gc_people add column if not exists is_sublead boolean not null default false;

-- Projects & assignments (same shape as Code Pod's, plus a pod) ---------------------------
create table if not exists gc_projects (like projects including all);
alter table gc_projects add column if not exists pod_id uuid references gc_pods(id) on delete set null;

create table if not exists gc_assignments (like assignments including all);
do $$ begin
  alter table gc_assignments add constraint gc_assignments_project_fk foreign key (project_id) references gc_projects(id) on delete cascade;
exception when duplicate_object then null; end $$;
do $$ begin
  alter table gc_assignments add constraint gc_assignments_staff_fk foreign key (staff_id) references gc_people(id) on delete cascade;
exception when duplicate_object then null; end $$;

-- Access: same as Code Pod's tables (the app's browser key can read/write) ----------------
do $$
declare t text;
begin
  foreach t in array array['gc_versions','gc_pods','gc_pod_links','gc_targets','gc_people','gc_projects','gc_assignments'] loop
    execute format('alter table %I enable row level security', t);
    execute format('drop policy if exists "app access" on %I', t);
    execute format('create policy "app access" on %I for all to anon, authenticated using (true) with check (true)', t);
  end loop;
end $$;
