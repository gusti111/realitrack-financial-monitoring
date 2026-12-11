-- Limit each personal workspace to 5 MiB of JSONB text.
-- This mirrors the application-side JSON backup validation and protects
-- the exposed Data API from oversized direct writes.
alter table public.workspaces
  add constraint workspaces_data_size_limit
  check (octet_length(data::text) <= 5242880);
