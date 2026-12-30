-- VibeMail Engine: the mirror's tables (CONTRACT.md 6.1, 6.4, 6.6 and 6.7).
-- folders, sync_states and messages. The check of unit 3 needs them.
--
-- Idempotent: every statement can run again, and the second run changes nothing.
-- The columns that hold a Graph id are collate "C", so the database orders ids the way
-- JavaScript does (6.7). The engine sets every timestamp, and there are no triggers.

-- 6.4: one row per mail folder the folder round has reported, synced or not.
create table if not exists public.folders (
  id                text        collate "C" not null,
  account_id        uuid        not null,
  parent_folder_id  text        collate "C",
  display_name      text        not null,
  is_hidden         boolean     not null,
  well_known_name   text,
  synced            boolean     not null default false,
  synced_from       timestamptz,
  delta_link        text,
  initial_synced_at timestamptz,
  last_delta_at     timestamptz,
  updated_at        timestamptz not null,
  constraint folders_pkey primary key (account_id, id),
  constraint folders_account_id_fkey foreign key (account_id)
    references public.accounts (id) on delete cascade,
  -- The engine alone decides this value, so the database checks it: the names in 5.1, or null.
  constraint folders_well_known_name_check check (well_known_name in (
    'msgfolderroot', 'inbox', 'archive',
    'drafts', 'sentitems', 'deleteditems', 'junkemail', 'outbox', 'conversationhistory',
    'syncissues', 'conflicts', 'localfailures', 'serverfailures', 'scheduled', 'clutter',
    'searchfolders', 'recoverableitemsdeletions'))
);

-- 6.6: one row per account, created when mailbox setup starts.
create table if not exists public.sync_states (
  account_id              uuid        not null,
  root_folder_id          text,
  folders_delta_link      text,
  initial_synced_at       timestamptz,
  catch_up_requested_at   timestamptz,
  catch_up_started_at     timestamptz,
  subscription_id         text,
  subscription_expires_at timestamptz,
  client_state_hash       text,
  updated_at              timestamptz not null,
  constraint sync_states_pkey primary key (account_id),
  constraint sync_states_account_id_fkey foreign key (account_id)
    references public.accounts (id) on delete cascade,
  constraint sync_states_subscription_id_key unique (subscription_id)
);

-- 6.1: one row per message per account.
create table if not exists public.messages (
  id                       text        collate "C" not null,
  account_id               uuid        not null,
  conversation_id          text,
  internet_message_id      text,
  parent_folder_id         text        collate "C" not null,
  subject                  text,
  body_preview             text        not null,
  body_content_type        text        not null,
  body_content             text        not null,
  from_recipient           jsonb,
  sender                   jsonb,
  to_recipients            jsonb       not null,
  cc_recipients            jsonb       not null,
  bcc_recipients           jsonb       not null,
  reply_to                 jsonb       not null,
  received_date_time       timestamptz not null,
  sent_date_time           timestamptz,
  last_modified_date_time  timestamptz not null,
  is_read                  boolean     not null,
  has_attachments          boolean     not null,
  importance               text        not null,
  inference_classification text,
  flag_status              text        not null,
  categories               text[]      not null,
  web_link                 text,
  fetched_at               timestamptz not null,
  constraint messages_pkey primary key (account_id, id),
  constraint messages_account_id_fkey foreign key (account_id)
    references public.accounts (id) on delete cascade,
  constraint messages_folder_fkey foreign key (account_id, parent_folder_id)
    references public.folders (account_id, id) on delete cascade
);

-- The two indexes 6.1 names for the message list (4.2): all folders, and one folder.
create index if not exists messages_account_received_idx
  on public.messages (account_id, received_date_time desc, id desc);
create index if not exists messages_account_folder_received_idx
  on public.messages (account_id, parent_folder_id, received_date_time desc, id desc);

-- 6.7: Row Level Security on, no policies. Only service_role has rights.
alter table public.folders     enable row level security;
alter table public.sync_states enable row level security;
alter table public.messages    enable row level security;

revoke all on table public.folders     from anon, authenticated, service_role;
revoke all on table public.sync_states from anon, authenticated, service_role;
revoke all on table public.messages    from anon, authenticated, service_role;

grant select, insert, update, delete on table public.folders     to service_role;
grant select, insert, update, delete on table public.sync_states to service_role;
grant select, insert, update, delete on table public.messages    to service_role;
