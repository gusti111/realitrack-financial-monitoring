-- Require a real activities array and enforce the maximum length.
-- PostgreSQL CHECK constraints accept NULL, so IS TRUE is required here.

alter table public.workspaces
  drop constraint if exists workspaces_activities_is_array,
  drop constraint if exists workspaces_max_activities;

alter table public.workspaces
  add constraint workspaces_activities_is_array check (
    (jsonb_typeof(data -> 'activities') = 'array') is true
  ),
  add constraint workspaces_max_activities check (
    case
      when jsonb_typeof(data -> 'activities') = 'array'
        then jsonb_array_length(data -> 'activities') <= 500
      else false
    end
  );
