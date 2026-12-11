-- RealiTrack cloud workspace schema
-- Apply this script once in the Supabase SQL Editor for the target project.

create table if not exists public.workspaces (
  user_id uuid primary key references auth.users (id) on delete cascade,
  data jsonb not null default '{"activities":[]}'::jsonb,
  updated_at timestamptz not null default now(),
  constraint workspaces_data_is_object check (jsonb_typeof(data) = 'object'),
  constraint workspaces_activities_is_array check (
    jsonb_typeof(data -> 'activities') = 'array'
  )
);

alter table public.workspaces enable row level security;

-- Remove previously-created policies with these names so this script is safe to re-run.
drop policy if exists "Users can read their own workspace" on public.workspaces;
drop policy if exists "Users can create their own workspace" on public.workspaces;
drop policy if exists "Users can update their own workspace" on public.workspaces;

create policy "Users can read their own workspace"
  on public.workspaces
  for select
  to authenticated
  using (auth.uid() = user_id);

create policy "Users can create their own workspace"
  on public.workspaces
  for insert
  to authenticated
  with check (auth.uid() = user_id);

create policy "Users can update their own workspace"
  on public.workspaces
  for update
  to authenticated
  using (auth.uid() = user_id)
  with check (auth.uid() = user_id);

revoke all on table public.workspaces from anon, public;
grant select, insert, update on table public.workspaces to authenticated;
