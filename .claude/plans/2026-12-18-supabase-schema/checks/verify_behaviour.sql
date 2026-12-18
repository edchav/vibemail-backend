-- Behaviour check for the VibeMail schema. Not a migration.
-- It works as service_role, the role the engine uses, on two throwaway accounts.
-- If any check fails, the block stops with an error and leaves nothing behind.
-- If all pass, it deletes its two accounts, and the last line reports success.

do $verify$
declare
  a constant uuid := '00000000-0000-4000-8000-0000000000a1';
  b constant uuid := '00000000-0000-4000-8000-0000000000b2';
  long_ago constant timestamptz := '2000-01-01T00:00:00Z';
  base constant jsonb := jsonb_build_object(
    'conversation_id', 'conv-1',
    'internet_message_id', '<1@example.com>',
    'subject', 'Hello',
    'body_preview', 'Hi there',
    'body_content_type', 'html',
    'body_content', '<p>Hi there</p>',
    'from_recipient', jsonb_build_object('name', 'Sam Rivera', 'address', 'sam@example.com'),
    'sender', null,
    'to_recipients', jsonb_build_array(jsonb_build_object('name', null, 'address', 'alex@example.com')),
    'cc_recipients', '[]'::jsonb,
    'bcc_recipients', '[]'::jsonb,
    'reply_to', '[]'::jsonb,
    'received_date_time', '2026-12-14T09:30:12Z',
    'sent_date_time', null,
    'last_modified_date_time', '2026-12-14T09:30:13Z',
    'is_read', false,
    'has_attachments', false,
    'importance', 'normal',
    'inference_classification', 'focused',
    'flag_status', 'notFlagged',
    'categories', jsonb_build_array('Blue'),
    'web_link', null);
  v_ok   boolean;
  v_bool boolean;
  v_n    integer;
  v_text text;
  v_ids  text[];
  v_role text;
  v_sql  text;
begin
  -- Every check below is an assert, so first make sure this database honours them.
  begin
    assert false, 'probe';
    raise exception 'assert is switched off on this database, so this check would prove nothing';
  exception when assert_failure then null;
  end;

  set local role service_role;

  -- accounts: the engine's role can write, and the two constraints hold ----------------
  insert into public.accounts
    (id, microsoft_user_id, email, display_name, status, token_cache_ciphertext, granted_scopes, created_at, updated_at)
  values
    (a, 'verify-oid-a', 'a@example.com', 'A', 'active', 'v1.x.y.z', 'Mail.Read', now(), now()),
    (b, 'verify-oid-b', 'b@example.com', null, 'reauth_required', null, 'Mail.Read', now(), now());

  begin
    insert into public.accounts (id, microsoft_user_id, email, status, granted_scopes, created_at, updated_at)
    values ('00000000-0000-4000-8000-0000000000c3', 'verify-oid-c', 'c@example.com', 'bogus', 'Mail.Read', now(), now());
    raise exception 'accounts.status accepted a value outside its list';
  exception when check_violation then null;
  end;

  begin
    insert into public.accounts (id, microsoft_user_id, email, status, granted_scopes, created_at, updated_at)
    values ('00000000-0000-4000-8000-0000000000c3', 'verify-oid-a', 'c@example.com', 'active', 'Mail.Read', now(), now());
    raise exception 'accounts.microsoft_user_id accepted a duplicate';
  exception when unique_violation then null;
  end;

  -- store_folder_tree ----------------------------------------------------------------
  begin
    perform public.store_folder_tree(b, null, 'link-b', 'F-ROOT', '[]'::jsonb);
    raise exception 'store_folder_tree ran for an account that has no row in sync_states';
  exception when no_data_found then null;
  end;

  insert into public.sync_states (account_id, subscription_id, updated_at) values (a, 'verify-sub-1', long_ago);

  -- 6.6: one subscription belongs to one account
  begin
    insert into public.sync_states (account_id, subscription_id, updated_at) values (b, 'verify-sub-1', now());
    raise exception 'sync_states.subscription_id accepted a duplicate';
  exception when unique_violation then null;
  end;

  v_ok := public.store_folder_tree(a, null, 'link-1', 'F-ROOT', jsonb_build_array(
    jsonb_build_object('id', 'F-INBOX', 'parent_folder_id', 'F-ROOT', 'display_name', 'Inbox',
                       'is_hidden', false, 'well_known_name', 'inbox', 'synced', true),
    jsonb_build_object('id', 'F-SUB', 'parent_folder_id', 'F-INBOX', 'display_name', 'Projects',
                       'is_hidden', false, 'well_known_name', null, 'synced', true),
    jsonb_build_object('id', 'F-DELETED', 'parent_folder_id', 'F-ROOT', 'display_name', 'Deleted Items',
                       'is_hidden', false, 'well_known_name', 'deleteditems', 'synced', false)));
  assert v_ok, 'store_folder_tree: the first round should return true';
  select count(*) into v_n from public.folders where account_id = a and updated_at = now();
  assert v_n = 3, 'store_folder_tree: the first round should store 3 folders, stamped with the current time';
  select (folders_delta_link = 'link-1' and root_folder_id = 'F-ROOT' and updated_at = now()) into v_bool
    from public.sync_states where account_id = a;
  assert v_bool, 'store_folder_tree: the link, the root id and the current time should be stored';

  v_ok := public.store_folder_tree(a, null, 'link-2', 'F-ROOT', '[]'::jsonb);
  assert not v_ok, 'store_folder_tree: a round with a stale link should return false';
  select count(*) into v_n from public.folders where account_id = a;
  assert v_n = 3, 'store_folder_tree: a round with a stale link must write nothing';

  begin
    perform public.store_folder_tree(a, 'link-1', 'link-x', 'F-ROOT', jsonb_build_array(
      jsonb_build_object('id', 'F-BAD', 'parent_folder_id', 'F-ROOT', 'display_name', 'Bad',
                         'is_hidden', false, 'well_known_name', 'bogus', 'synced', false)));
    raise exception 'folders.well_known_name accepted a value outside its list';
  exception when check_violation then null;
  end;

  begin
    perform public.store_folder_tree(a, 'link-1', 'link-x', 'F-ROOT', null);
    raise exception 'store_folder_tree accepted null in place of the tree';
  exception when invalid_parameter_value then null;
  end;
  select count(*) into v_n from public.folders where account_id = a;
  assert v_n = 3, 'store_folder_tree: a call that fails must leave the folders as they were';

  -- upsert_messages: the write rule of 5.12 -------------------------------------------
  perform public.upsert_messages(a, jsonb_build_array(
    base || jsonb_build_object('id', 'M1', 'parent_folder_id', 'F-INBOX', 'fetched_at', '2026-12-14T10:00:02Z')));
  select (categories = array['Blue']
          and sender is null
          and from_recipient ->> 'address' = 'sam@example.com'
          and jsonb_array_length(to_recipients) = 1
          and cc_recipients = '[]'::jsonb
          and sent_date_time is null
          and received_date_time = '2026-12-14T09:30:12Z'::timestamptz
          and fetched_at = '2026-12-14T10:00:02Z'::timestamptz
          and not is_read)
    into v_bool from public.messages where account_id = a and id = 'M1';
  assert v_bool, 'upsert_messages: the row should hold what the message object held';

  perform public.upsert_messages(a, jsonb_build_array(
    base || jsonb_build_object('id', 'M1', 'parent_folder_id', 'F-INBOX', 'fetched_at', '2026-12-14T10:00:01Z', 'is_read', true)));
  select is_read into v_bool from public.messages where account_id = a and id = 'M1';
  assert not v_bool, 'upsert_messages: an older copy must not replace a newer one';

  perform public.upsert_messages(a, jsonb_build_array(
    base || jsonb_build_object('id', 'M1', 'parent_folder_id', 'F-INBOX', 'fetched_at', '2026-12-14T10:00:03Z', 'is_read', true)));
  select is_read into v_bool from public.messages where account_id = a and id = 'M1';
  assert v_bool, 'upsert_messages: a newer copy should replace an older one';

  perform public.upsert_messages(a, jsonb_build_array(
    base || jsonb_build_object('id', 'M1', 'parent_folder_id', 'F-INBOX', 'fetched_at', '2026-12-14T10:00:03Z', 'subject', 'Same moment')));
  select subject into v_text from public.messages where account_id = a and id = 'M1';
  assert v_text = 'Same moment', 'upsert_messages: a copy from the same moment should be written';

  perform public.upsert_messages(a, jsonb_build_array(
    base || jsonb_build_object('id', 'M-DEL', 'parent_folder_id', 'F-DELETED', 'fetched_at', '2026-12-14T10:00:02Z'),
    base || jsonb_build_object('id', 'M-UNK', 'parent_folder_id', 'F-UNKNOWN', 'fetched_at', '2026-12-14T10:00:02Z')));
  select count(*) into v_n from public.messages where account_id = a and id in ('M-DEL', 'M-UNK');
  assert v_n = 0, 'upsert_messages: a message in a folder that is unknown or not synced must not be written';

  perform public.upsert_messages(a, jsonb_build_array(
    base || jsonb_build_object('id', 'M1', 'parent_folder_id', 'F-DELETED', 'fetched_at', '2026-12-14T10:00:02Z')));
  select count(*) into v_n from public.messages where account_id = a and id = 'M1';
  assert v_n = 1, 'upsert_messages: an older copy in a folder that is not synced must not remove a newer row';

  perform public.upsert_messages(a, jsonb_build_array(
    base || jsonb_build_object('id', 'M1', 'parent_folder_id', 'F-DELETED', 'fetched_at', '2026-12-14T10:00:04Z')));
  select count(*) into v_n from public.messages where account_id = a and id = 'M1';
  assert v_n = 0, 'upsert_messages: a newer copy in a folder that is not synced should remove the row';

  perform public.upsert_messages(a, jsonb_build_array(
    base || jsonb_build_object('id', 'M1', 'parent_folder_id', 'F-UNKNOWN', 'fetched_at', '2026-12-14T10:00:04Z'),
    base || jsonb_build_object('id', 'M1', 'parent_folder_id', 'F-INBOX', 'fetched_at', '2026-12-14T10:00:05Z')));
  perform public.upsert_messages(a, jsonb_build_array(
    base || jsonb_build_object('id', 'M1', 'parent_folder_id', 'F-SUB', 'fetched_at', '2026-12-14T10:00:06Z')));
  select parent_folder_id into v_text from public.messages where account_id = a and id = 'M1';
  assert v_text = 'F-SUB', 'upsert_messages: a move to another synced folder should keep the row under its new folder';

  perform public.upsert_messages(a, jsonb_build_array(
    base || jsonb_build_object('id', 'M2', 'parent_folder_id', 'F-INBOX', 'fetched_at', '2026-12-14T10:00:01Z'),
    base || jsonb_build_object('id', 'M2', 'parent_folder_id', 'F-INBOX', 'fetched_at', '2026-12-14T10:00:07Z', 'is_read', true),
    base || jsonb_build_object('id', 'M3', 'parent_folder_id', 'F-INBOX', 'fetched_at', '2026-12-14T10:00:02Z')));
  select count(*) into v_n from public.messages where account_id = a and id = 'M2';
  select is_read into v_bool from public.messages where account_id = a and id = 'M2';
  assert v_n = 1 and v_bool, 'upsert_messages: of two copies in one call, the one fetched last should be stored';

  perform public.upsert_messages(a, jsonb_build_array(
    base || jsonb_build_object('id', 'M4', 'parent_folder_id', 'F-INBOX', 'fetched_at', '2026-12-14T10:00:02Z', 'subject', 'first'),
    base || jsonb_build_object('id', 'M4', 'parent_folder_id', 'F-INBOX', 'fetched_at', '2026-12-14T10:00:02Z', 'subject', 'second')));
  select subject into v_text from public.messages where account_id = a and id = 'M4';
  assert v_text = 'second', 'upsert_messages: of two copies fetched at the same moment, the later one in the list should be stored';

  begin
    perform public.upsert_messages(a, jsonb_build_array(
      base || jsonb_build_object('id', 'M-BAD', 'parent_folder_id', 'F-INBOX', 'fetchedAt', '2026-12-14T10:00:02Z')));
    raise exception 'upsert_messages accepted a message without fetched_at';
  exception when invalid_parameter_value then null;
  end;

  begin
    perform public.upsert_messages(a, null);
    raise exception 'upsert_messages accepted null in place of the list';
  exception when invalid_parameter_value then null;
  end;

  begin
    perform public.upsert_messages(a, base || jsonb_build_object('id', 'M-OBJ', 'parent_folder_id', 'F-INBOX', 'fetched_at', '2026-12-14T10:00:02Z'));
    raise exception 'upsert_messages accepted one object in place of the list';
  exception when invalid_parameter_value then null;
  end;

  begin
    perform public.upsert_messages(a, jsonb_build_array(
      jsonb_build_object('id', 'M-THIN', 'parent_folder_id', 'F-INBOX', 'fetched_at', '2026-12-14T10:00:02Z')));
    raise exception 'upsert_messages stored a message without its required fields';
  exception when not_null_violation then null;
  end;

  -- Postgres cannot store the NUL character, so such a message never reaches the function.
  begin
    perform public.upsert_messages(a, ('[{"id": "M-NUL", "parent_folder_id": "F-INBOX", "subject": "a\u0000b"}]')::jsonb);
    raise exception 'a message that holds the NUL character was accepted';
  exception when untranslatable_character then null;
  end;

  -- 6.7: ids are case-sensitive, and the database orders them the way JavaScript does
  perform public.upsert_messages(a, jsonb_build_array(
    base || jsonb_build_object('id', 'a1', 'parent_folder_id', 'F-SUB', 'fetched_at', '2026-12-14T10:00:02Z'),
    base || jsonb_build_object('id', 'A1', 'parent_folder_id', 'F-SUB', 'fetched_at', '2026-12-14T10:00:02Z'),
    base || jsonb_build_object('id', 'B1', 'parent_folder_id', 'F-SUB', 'fetched_at', '2026-12-14T10:00:02Z')));
  select array_agg(id order by id) into v_ids from public.messages where account_id = a and id in ('a1', 'A1', 'B1');
  assert v_ids = array['A1', 'B1', 'a1'], 'ids should be three separate rows, ordered A1, B1, a1';
  delete from public.messages where account_id = a and id in ('a1', 'A1', 'B1');

  perform public.upsert_messages(b, jsonb_build_array(
    base || jsonb_build_object('id', 'M1', 'parent_folder_id', 'F-INBOX', 'fetched_at', '2026-12-14T10:00:09Z')));
  select count(*) into v_n from public.messages where account_id = b;
  assert v_n = 0, 'upsert_messages: one account must not write into another account''s folder';
  select parent_folder_id into v_text from public.messages where account_id = a and id = 'M1';
  assert v_text = 'F-SUB', 'upsert_messages: a call for one account must not change another account''s row';

  -- replace_folder_messages ----------------------------------------------------------
  update public.folders
     set synced_from = '2026-12-01T00:00:00Z', delta_link = 'delta-inbox', initial_synced_at = now(),
         last_delta_at = now(), updated_at = long_ago
   where account_id = a and id = 'F-INBOX';
  update public.folders
     set synced_from = '2026-12-02T00:00:00Z', delta_link = 'delta-sub', initial_synced_at = now(), last_delta_at = now()
   where account_id = a and id = 'F-SUB';
  -- Two rows that are newer than anything the replacement brings: one it does not name, one it does.
  perform public.upsert_messages(a, jsonb_build_array(
    base || jsonb_build_object('id', 'M5', 'parent_folder_id', 'F-INBOX', 'fetched_at', '2027-01-01T00:00:00Z'),
    base || jsonb_build_object('id', 'M6', 'parent_folder_id', 'F-INBOX', 'fetched_at', '2027-01-01T00:00:00Z', 'subject', 'Newer')));

  begin
    perform public.replace_folder_messages(a, 'F-INBOX', '2026-12-10T00:00:00Z', null);
    raise exception 'replace_folder_messages accepted null in place of the list';
  exception when invalid_parameter_value then null;
  end;
  select count(*) into v_n from public.messages where account_id = a and parent_folder_id = 'F-INBOX';
  assert v_n = 5, 'replace_folder_messages: a call that fails must leave the folder as it was';

  perform public.replace_folder_messages(a, 'F-INBOX', '2026-12-10T00:00:00Z', jsonb_build_array(
    base || jsonb_build_object('id', 'M2', 'parent_folder_id', 'F-INBOX', 'fetched_at', '2026-12-14T10:00:08Z', 'subject', 'Replaced'),
    base || jsonb_build_object('id', 'M6', 'parent_folder_id', 'F-INBOX', 'fetched_at', '2026-12-14T10:00:08Z', 'subject', 'Older'),
    base || jsonb_build_object('id', 'M9', 'parent_folder_id', 'F-INBOX', 'fetched_at', '2026-12-14T10:00:08Z')));
  select array_agg(id order by id) into v_ids from public.messages where account_id = a and parent_folder_id = 'F-INBOX';
  assert v_ids = array['M2', 'M6', 'M9'], 'replace_folder_messages: the folder should hold exactly the given messages';
  select subject into v_text from public.messages where account_id = a and id = 'M2';
  assert v_text = 'Replaced', 'replace_folder_messages: a given message should be written as upsert_messages writes it';
  select subject into v_text from public.messages where account_id = a and id = 'M6';
  assert v_text = 'Newer', 'replace_folder_messages: a given message must not replace a newer row';
  select (synced_from = '2026-12-10T00:00:00Z'::timestamptz and delta_link = 'delta-inbox' and updated_at = now()) into v_bool
    from public.folders where account_id = a and id = 'F-INBOX';
  assert v_bool, 'replace_folder_messages: synced_from and updated_at should be set, and the old link kept';
  select count(*) into v_n from public.messages where account_id = a and parent_folder_id = 'F-SUB';
  assert v_n = 1, 'replace_folder_messages: another folder''s messages must stay';

  perform public.replace_folder_messages(a, 'F-NONE', '2026-12-10T00:00:00Z', jsonb_build_array(
    base || jsonb_build_object('id', 'M-NONE', 'parent_folder_id', 'F-NONE', 'fetched_at', '2026-12-14T10:00:08Z')));
  select count(*) into v_n from public.messages where account_id = a and id = 'M-NONE';
  assert v_n = 0, 'replace_folder_messages: nothing should be written for a folder that has no row';

  -- store_folder_tree, second round: F-DELETED leaves the tree, F-SUB stops being synced
  update public.sync_states set updated_at = long_ago where account_id = a;
  update public.folders set updated_at = long_ago where account_id = a;
  v_ok := public.store_folder_tree(a, 'link-1', 'link-3', 'F-ROOT-2', jsonb_build_array(
    jsonb_build_object('id', 'F-INBOX', 'parent_folder_id', 'F-ROOT-2', 'display_name', 'Posteingang',
                       'is_hidden', false, 'well_known_name', 'inbox', 'synced', true),
    jsonb_build_object('id', 'F-SUB', 'parent_folder_id', 'F-INBOX', 'display_name', 'Projects',
                       'is_hidden', true, 'well_known_name', null, 'synced', false)));
  assert v_ok, 'store_folder_tree: a round with the current link should return true';
  select array_agg(id order by id) into v_ids from public.folders where account_id = a;
  assert v_ids = array['F-INBOX', 'F-SUB'], 'store_folder_tree: a folder that left the tree should be deleted';
  select (not synced and is_hidden and synced_from is null and delta_link is null
          and initial_synced_at is null and last_delta_at is null and updated_at = now()) into v_bool
    from public.folders where account_id = a and id = 'F-SUB';
  assert v_bool, 'store_folder_tree: a folder that is not synced should lose its four sync fields';
  select count(*) into v_n from public.messages where account_id = a and parent_folder_id = 'F-SUB';
  assert v_n = 0, 'store_folder_tree: the messages of a folder that is not synced should be deleted';
  select (synced and display_name = 'Posteingang' and parent_folder_id = 'F-ROOT-2'
          and synced_from = '2026-12-10T00:00:00Z'::timestamptz and delta_link = 'delta-inbox'
          and initial_synced_at is not null and last_delta_at is not null and updated_at = now()) into v_bool
    from public.folders where account_id = a and id = 'F-INBOX';
  assert v_bool, 'store_folder_tree: a synced folder should be updated and keep its four sync fields';
  select count(*) into v_n from public.messages where account_id = a and parent_folder_id = 'F-INBOX';
  assert v_n = 3, 'store_folder_tree: the messages of a synced folder must stay';
  select (folders_delta_link = 'link-3' and root_folder_id = 'F-ROOT-2' and updated_at = now()) into v_bool
    from public.sync_states where account_id = a;
  assert v_bool, 'store_folder_tree: the new link, the root id and the current time should be stored';

  -- third round: F-SUB is synced again, and starts with empty sync fields
  v_ok := public.store_folder_tree(a, 'link-3', null, 'F-ROOT-2', jsonb_build_array(
    jsonb_build_object('id', 'F-INBOX', 'parent_folder_id', 'F-ROOT-2', 'display_name', 'Posteingang',
                       'is_hidden', false, 'well_known_name', 'inbox', 'synced', true),
    jsonb_build_object('id', 'F-SUB', 'parent_folder_id', 'F-INBOX', 'display_name', 'Projects',
                       'is_hidden', false, 'well_known_name', null, 'synced', true)));
  assert v_ok, 'store_folder_tree: the third round should return true';
  select (synced and synced_from is null and delta_link is null
          and initial_synced_at is null and last_delta_at is null) into v_bool
    from public.folders where account_id = a and id = 'F-SUB';
  assert v_bool, 'store_folder_tree: a folder that is synced again should start with empty sync fields';
  select (folders_delta_link is null) into v_bool from public.sync_states where account_id = a;
  assert v_bool, 'store_folder_tree: a null link should be stored as null';

  -- 6.7: the two public roles can do nothing -------------------------------------------
  foreach v_role in array array['anon', 'authenticated'] loop
    foreach v_sql in array array[
      'select 1 from public.accounts',
      'select 1 from public.folders',
      'select 1 from public.sync_states',
      'select 1 from public.messages',
      'select 1 from public.webhook_deliveries',
      'insert into public.webhook_deliveries (id, account_id, received_at) values (''00000000-0000-4000-8000-0000000000e5'', ''00000000-0000-4000-8000-0000000000a1'', now())',
      'update public.accounts set status = ''active''',
      'delete from public.messages',
      'select public.upsert_messages(''00000000-0000-4000-8000-0000000000a1'', ''[]'')',
      'select public.replace_folder_messages(''00000000-0000-4000-8000-0000000000a1'', ''F-INBOX'', now(), ''[]'')',
      'select public.store_folder_tree(''00000000-0000-4000-8000-0000000000a1'', null, null, null, ''[]'')'
    ] loop
      begin
        execute format('set local role %I', v_role);
        execute v_sql;
        raise exception '% was allowed to run: %', v_role, v_sql;
      exception when insufficient_privilege then null;
      end;
    end loop;
  end loop;

  -- cascade: everything that belongs to an account goes with it -------------------------
  insert into public.webhook_deliveries (id, account_id, received_at)
  values ('00000000-0000-4000-8000-0000000000d4', a, now());
  delete from public.accounts where id = a;
  select (select count(*) from public.folders where account_id = a)
       + (select count(*) from public.messages where account_id = a)
       + (select count(*) from public.sync_states where account_id = a)
       + (select count(*) from public.webhook_deliveries where account_id = a)
    into v_n;
  assert v_n = 0, 'deleting an account should remove its folders, messages, sync state and deliveries';

  delete from public.accounts where id = b;
  reset role;
end
$verify$;

select 'behaviour: all checks passed' as result;
