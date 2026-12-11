-- Let PostgreSQL own the revision and update timestamp.
-- Clients can only update the workspace JSON. The expected revision remains
-- part of the conditional WHERE clause, so stale snapshots cannot overwrite
-- a newer row and clients cannot forge a revision value.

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

-- Remove table-level insert/update and grant only the columns the client
-- is allowed to write. Revision and updated_at are server-managed fields.
revoke insert, update on table public.workspaces from authenticated;
grant insert (user_id, data) on table public.workspaces to authenticated;
grant update (data) on table public.workspaces to authenticated;
