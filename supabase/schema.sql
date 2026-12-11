-- RealiTrack v1.2.1 cloud workspace schema.
-- Canonical fresh-project schema. Existing projects should use the ordered
-- files in supabase/migrations instead of replaying this file.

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

create schema if not exists private;
revoke all on schema private from public, anon;
grant usage on schema private to authenticated;

create or replace function private.set_workspace_revision_fields()
returns trigger
language plpgsql
set search_path = ''
as $function$
begin
  if tg_op = 'INSERT' then
    new.revision := 1;
  else
    if old.revision >= 2147483647 then
      raise exception 'Workspace revision limit reached.'
        using errcode = '22003';
    end if;
    new.revision := old.revision + 1;
  end if;

  new.updated_at := pg_catalog.clock_timestamp();
  return new;
end;
$function$;

revoke all on function private.set_workspace_revision_fields() from public, anon;
grant execute on function private.set_workspace_revision_fields() to authenticated;

drop trigger if exists workspaces_set_revision_fields on public.workspaces;
create trigger workspaces_set_revision_fields
  before insert or update on public.workspaces
  for each row
  execute function private.set_workspace_revision_fields();

revoke all on table public.workspaces from anon, public;
revoke insert, update on table public.workspaces from authenticated;
grant usage on schema public to authenticated;
grant select on table public.workspaces to authenticated;
grant insert (user_id, data) on table public.workspaces to authenticated;
grant update (data) on table public.workspaces to authenticated;
