-- VibeMail Engine: the webhook_deliveries table (CONTRACT.md 6.6 and 6.7, D27).
-- One row for each account in a webhook delivery that is still being worked on.
-- The check of unit 4 needs it.
--
-- Idempotent: every statement can run again, and the second run changes nothing.
-- The engine generates id, so that it can delete exactly this row when the work is done.

create table if not exists public.webhook_deliveries (
  id          uuid        not null,
  account_id  uuid        not null,
  received_at timestamptz not null,
  constraint webhook_deliveries_pkey primary key (id),
  constraint webhook_deliveries_account_id_fkey foreign key (account_id)
    references public.accounts (id) on delete cascade
);

-- Not named in section 6, which leaves further indexes to the schema session. The engine
-- looks for an account's rows that are more than 5 minutes old (5.10), and the cascade
-- from accounts finds rows by account_id.
create index if not exists webhook_deliveries_account_received_idx
  on public.webhook_deliveries (account_id, received_at);

-- 6.7: Row Level Security on, no policies. Only service_role has rights.
alter table public.webhook_deliveries enable row level security;

revoke all on table public.webhook_deliveries from anon, authenticated, service_role;
grant select, insert, update, delete on table public.webhook_deliveries to service_role;
