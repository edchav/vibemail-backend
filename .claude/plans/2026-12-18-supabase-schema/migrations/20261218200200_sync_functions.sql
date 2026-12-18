-- VibeMail Engine: the three SQL functions (CONTRACT.md 6.8, with the write rule of 5.12).
-- The engine calls them with rpc(). The check of unit 3 needs them.
--
-- Idempotent: create or replace, and the revokes and grants can run again.
-- All three are security invoker with an empty search_path, so every table is written
-- with its schema. Built-in functions live in pg_catalog, which Postgres always searches.
--
-- Locks are taken in one order everywhere: the account's row in sync_states, then rows
-- in folders by id, then rows in messages. One call may wait for another, but two calls
-- should never each wait for the other. If Postgres still finds such a deadlock, it ends
-- one of the two calls with an error, and that call has stored nothing.

-- 6.8: writes each message under the rule in 5.12.
create or replace function public.upsert_messages(p_account_id uuid, p_messages jsonb)
returns void
language plpgsql
security invoker
set search_path = ''
as $$
declare
  v_synced_folders text[];
begin
  if p_messages is null or jsonb_typeof(p_messages) <> 'array' then
    raise exception 'upsert_messages: p_messages must be a JSON array'
      using errcode = 'invalid_parameter_value';
  end if;

  -- The write rule compares these three, so a message without one of them is an error
  -- and not a row that is silently left out.
  if exists (
    select 1
      from jsonb_array_elements(p_messages) as e(obj)
     cross join lateral jsonb_populate_record(null::public.messages, e.obj) as t
     where t.id is null or t.parent_folder_id is null or t.fetched_at is null
  ) then
    raise exception 'upsert_messages: every message needs id, parent_folder_id and fetched_at'
      using errcode = 'invalid_parameter_value';
  end if;

  -- 6.8: read the folders of these messages for share, in the order of their ids. A folder
  -- round that changes one of them at the same moment waits until this call is done. If the
  -- round got there first, this call waits instead, and then reads what the round stored.
  select coalesce(array_agg(l.id) filter (where l.synced), '{}')
    into v_synced_folders
    from (
      select f.id, f.synced
        from public.folders f
       where f.account_id = p_account_id
         and f.id in (
           select e.obj ->> 'parent_folder_id'
             from jsonb_array_elements(p_messages) as e(obj))
       order by f.id
         for share
    ) as l;

  with incoming as (
    -- One copy per id. If the list names a message twice, the copy fetched last counts,
    -- and of two fetched at the same moment the one that comes later in the list.
    select distinct on (t.id) t.*
      from jsonb_array_elements(p_messages) with ordinality as e(obj, ord)
     cross join lateral jsonb_populate_record(null::public.messages, e.obj) as t
     order by t.id, t.fetched_at desc, e.ord desc
  ),
  removed as (
    -- The folder has no row for this account, or is not synced: the message is not
    -- written, and its own row goes unless that row is the later copy (5.12).
    delete from public.messages m
     using incoming i
     where m.account_id = p_account_id
       and m.id = i.id
       and m.fetched_at <= i.fetched_at
       and i.parent_folder_id <> all (v_synced_folders)
  )
  insert into public.messages as m (
    account_id, id, conversation_id, internet_message_id, parent_folder_id, subject,
    body_preview, body_content_type, body_content, from_recipient, sender, to_recipients,
    cc_recipients, bcc_recipients, reply_to, received_date_time, sent_date_time,
    last_modified_date_time, is_read, has_attachments, importance,
    inference_classification, flag_status, categories, web_link, fetched_at)
  select
    p_account_id, i.id, i.conversation_id, i.internet_message_id, i.parent_folder_id, i.subject,
    i.body_preview, i.body_content_type, i.body_content, i.from_recipient, i.sender, i.to_recipients,
    i.cc_recipients, i.bcc_recipients, i.reply_to, i.received_date_time, i.sent_date_time,
    i.last_modified_date_time, i.is_read, i.has_attachments, i.importance,
    i.inference_classification, i.flag_status, i.categories, i.web_link, i.fetched_at
    from incoming i
   where i.parent_folder_id = any (v_synced_folders)
   order by i.id
  on conflict (account_id, id) do update set
    conversation_id          = excluded.conversation_id,
    internet_message_id      = excluded.internet_message_id,
    parent_folder_id         = excluded.parent_folder_id,
    subject                  = excluded.subject,
    body_preview             = excluded.body_preview,
    body_content_type        = excluded.body_content_type,
    body_content             = excluded.body_content,
    from_recipient           = excluded.from_recipient,
    sender                   = excluded.sender,
    to_recipients            = excluded.to_recipients,
    cc_recipients            = excluded.cc_recipients,
    bcc_recipients           = excluded.bcc_recipients,
    reply_to                 = excluded.reply_to,
    received_date_time       = excluded.received_date_time,
    sent_date_time           = excluded.sent_date_time,
    last_modified_date_time  = excluded.last_modified_date_time,
    is_read                  = excluded.is_read,
    has_attachments          = excluded.has_attachments,
    importance               = excluded.importance,
    inference_classification = excluded.inference_classification,
    flag_status              = excluded.flag_status,
    categories               = excluded.categories,
    web_link                 = excluded.web_link,
    fetched_at               = excluded.fetched_at
  -- 5.12: an older copy never replaces a newer one.
  where m.fetched_at <= excluded.fetched_at;
end;
$$;

-- 6.8: puts the given messages in place of a folder's messages, in one transaction.
create or replace function public.replace_folder_messages(
  p_account_id  uuid,
  p_folder_id   text,
  p_synced_from timestamptz,
  p_messages    jsonb)
returns void
language plpgsql
security invoker
set search_path = ''
as $$
begin
  if p_messages is null or jsonb_typeof(p_messages) <> 'array' then
    raise exception 'replace_folder_messages: p_messages must be a JSON array'
      using errcode = 'invalid_parameter_value';
  end if;

  -- The folder's row first. This write holds the row until the function ends, which is
  -- a stronger hold than for share: no other call can write this folder's messages, and
  -- no folder round can take the folder out of the sync, before this one is done.
  update public.folders f
     set synced_from = p_synced_from,
         updated_at  = now()
   where f.account_id = p_account_id
     and f.id = p_folder_id;

  delete from public.messages m
   where m.account_id = p_account_id
     and m.parent_folder_id = p_folder_id
     and not exists (
       select 1
         from jsonb_array_elements(p_messages) as e(obj)
        where e.obj ->> 'id' = m.id);

  perform public.upsert_messages(p_account_id, p_messages);
end;
$$;

-- 6.8: stores a whole folder tree, or nothing when another round has stored one since.
create or replace function public.store_folder_tree(
  p_account_id     uuid,
  p_old_link       text,
  p_new_link       text,
  p_root_folder_id text,
  p_folders        jsonb)
returns boolean
language plpgsql
security invoker
set search_path = ''
as $$
declare
  v_link text;
  v_now  constant timestamptz := now();
begin
  if p_folders is null or jsonb_typeof(p_folders) <> 'array' then
    raise exception 'store_folder_tree: p_folders must be a JSON array'
      using errcode = 'invalid_parameter_value';
  end if;

  select s.folders_delta_link
    into v_link
    from public.sync_states s
   where s.account_id = p_account_id
     for update;

  -- 6.6: the engine creates this row when mailbox setup starts. Without it there is
  -- no link to compare, so this is an error and not a quiet false.
  if not found then
    raise exception 'store_folder_tree: account % has no row in sync_states', p_account_id
      using errcode = 'no_data_found';
  end if;

  -- Another round has stored its tree since this one read the link. Either may be null.
  if v_link is distinct from p_old_link then
    return false;
  end if;

  -- Hold every folder of the account, by id, before any of them changes.
  perform 1
     from public.folders f
    where f.account_id = p_account_id
    order by f.id
      for update;

  -- Folders that are no longer in the tree go, and their messages go with them.
  delete from public.folders f
   where f.account_id = p_account_id
     and not exists (
       select 1
         from jsonb_populate_recordset(null::public.folders, p_folders) as t
        where t.id = f.id);

  -- The given folders are inserted or updated. A folder that is not synced loses its
  -- four sync fields, and a folder that is synced keeps them.
  insert into public.folders as f (
    account_id, id, parent_folder_id, display_name, is_hidden, well_known_name, synced, updated_at)
  select
    p_account_id, t.id, t.parent_folder_id, t.display_name, t.is_hidden, t.well_known_name, t.synced, v_now
    from jsonb_populate_recordset(null::public.folders, p_folders) as t
   order by t.id
  on conflict (account_id, id) do update set
    parent_folder_id  = excluded.parent_folder_id,
    display_name      = excluded.display_name,
    is_hidden         = excluded.is_hidden,
    well_known_name   = excluded.well_known_name,
    synced            = excluded.synced,
    synced_from       = case when excluded.synced then f.synced_from end,
    delta_link        = case when excluded.synced then f.delta_link end,
    initial_synced_at = case when excluded.synced then f.initial_synced_at end,
    last_delta_at     = case when excluded.synced then f.last_delta_at end,
    updated_at        = excluded.updated_at;

  -- In a statement of its own, after the one that updates the folders (6.8): a call
  -- that was writing messages into a folder at that moment has finished by now, and
  -- this statement sees what it wrote.
  delete from public.messages m
   using public.folders f
   where f.account_id = p_account_id
     and not f.synced
     and m.account_id = f.account_id
     and m.parent_folder_id = f.id;

  update public.sync_states s
     set root_folder_id     = p_root_folder_id,
         folders_delta_link = p_new_link,
         updated_at         = v_now
   where s.account_id = p_account_id;

  return true;
end;
$$;

-- 6.8: Postgres lets everyone execute a new function, and Supabase publishes functions
-- through its Data API. Only service_role may call these three.
revoke execute on function public.upsert_messages(uuid, jsonb)
  from public, anon, authenticated;
revoke execute on function public.replace_folder_messages(uuid, text, timestamptz, jsonb)
  from public, anon, authenticated;
revoke execute on function public.store_folder_tree(uuid, text, text, text, jsonb)
  from public, anon, authenticated;

grant execute on function public.upsert_messages(uuid, jsonb) to service_role;
grant execute on function public.replace_folder_messages(uuid, text, timestamptz, jsonb) to service_role;
grant execute on function public.store_folder_tree(uuid, text, text, text, jsonb) to service_role;
