-- VibeMail Engine: the accounts table (CONTRACT.md 6.5 and 6.7).
-- One row per signed-in Microsoft user. The check of unit 2 needs it.
--
-- Idempotent: every statement can run again, and the second run changes nothing.
-- The engine sets id, created_at and updated_at itself, so no column has a default,
-- and the database has no triggers (6.7).

create table if not exists public.accounts (
  id                     uuid        not null,
  microsoft_user_id      text        not null,
  email                  text        not null,
  display_name           text,
  status                 text        not null,
  token_cache_ciphertext text,
  granted_scopes         text        not null,
  created_at             timestamptz not null,
  updated_at             timestamptz not null,
  constraint accounts_pkey primary key (id),
  constraint accounts_microsoft_user_id_key unique (microsoft_user_id),
  -- The engine alone decides this value, so the database checks it.
  constraint accounts_status_check check (status in ('active', 'reauth_required'))
);

-- Row Level Security is on and there are no policies (6.7). Through Supabase's Data API
-- nobody can read or write this table. The engine's role, service_role, is not bound by it.
alter table public.accounts enable row level security;

-- Supabase hands a new table to anon, authenticated and service_role. Take all of that
-- away, then give service_role the four rights the engine needs.
revoke all on table public.accounts from anon, authenticated, service_role;
grant select, insert, update, delete on table public.accounts to service_role;
