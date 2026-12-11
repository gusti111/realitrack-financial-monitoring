-- Add optimistic concurrency control to each personal workspace row.
-- Revision is incremented only when an update matches the version last loaded.

alter table public.workspaces
  add column revision integer not null default 1,
  add constraint workspaces_revision_positive check (revision > 0);
