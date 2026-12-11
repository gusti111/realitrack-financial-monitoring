-- Initial personal workspace table and row-level security.
-- Later migrations tighten the JSON shape, add the payload limit, and
-- introduce revision-based concurrency protection.

create table public.workspaces (
  user_id uuid primary key references auth.users (id) on delete cascade,
  data jsonb not null default '{"activities":[]}'::jsonb,
  updated_at timestamptz not null default now(),
  constraint workspaces_data_is_object check (jsonb_typeof(data) = 'object'),
  constraint workspaces_activities_is_array check (
    jsonb_typeof(data -> 'activities') = 'array'
  ),
  constraint workspaces_max_activities check (
    jsonb_array_length(data -> 'activities') <= 500
  )
);

alter table public.workspaces enable row level security;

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
