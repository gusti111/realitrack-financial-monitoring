-- RealiTrack v1.2.0 cloud workspace schema.
-- Run once in the Supabase SQL Editor for a new project.

create table if not exists public.workspaces (
  user_id uuid primary key references auth.users (id) on delete cascade,
  data jsonb not null default '{"activities":[]}'::jsonb,
  updated_at timestamptz not null default now(),
  revision integer not null default 1,
  constraint workspaces_revision_positive check (revision > 0),
  constraint workspaces_data_is_object check (jsonb_typeof(data) = 'object'),
  constraint workspaces_activities_is_array check (
    (jsonb_typeof(data -> 'activities') = 'array') is true
  ),
  constraint workspaces_max_activities check (
    case
      when jsonb_typeof(data -> 'activities') = 'array'
        then jsonb_array_length(data -> 'activities') <= 500
      else false
    end
  ),
  constraint workspaces_data_size_limit check (
    octet_length(data::text) <= 5242880
  )
);

alter table public.workspaces enable row level security;

drop policy if exists "Users can read their own workspace" on public.workspaces;
drop policy if exists "Users can create their own workspace" on public.workspaces;
drop policy if exists "Users can update their own workspace" on public.workspaces;

create policy "Users can read their own workspace"
  on public.workspaces
  for select
  to authenticated
  using ((select auth.uid()) = user_id);

create policy "Users can create their own workspace"
  on public.workspaces
  for insert
  to authenticated
  with check ((select auth.uid()) = user_id);

create policy "Users can update their own workspace"
  on public.workspaces
  for update
  to authenticated
  using ((select auth.uid()) = user_id)
  with check ((select auth.uid()) = user_id);

revoke all on table public.workspaces from anon, public;
grant usage on schema public to authenticated;
grant select, insert, update on table public.workspaces to authenticated;
