-- Race check, case 1, second session: a folder round that takes the Inbox out of the sync.
-- It has to wait for the writer, and then remove the message the writer stored.
create temp table _race (stored boolean, waited_seconds integer, messages_left bigint, folder_synced boolean);
do $race$
declare
  t0 constant timestamptz := clock_timestamp();
  v_stored boolean;
begin
  v_stored := public.store_folder_tree('00000000-0000-4000-8000-0000000000a1', 'link-1', 'link-2', 'F-ROOT', '[{"id": "F-INBOX", "parent_folder_id": "F-ROOT", "display_name": "Inbox", "is_hidden": false, "well_known_name": "inbox", "synced": false}]'::jsonb);
  insert into _race
  select v_stored,
         round(extract(epoch from clock_timestamp() - t0))::integer,
         (select count(*) from public.messages where account_id = '00000000-0000-4000-8000-0000000000a1'),
         (select synced from public.folders where account_id = '00000000-0000-4000-8000-0000000000a1' and id = 'F-INBOX');
end
$race$;
select * from _race;
