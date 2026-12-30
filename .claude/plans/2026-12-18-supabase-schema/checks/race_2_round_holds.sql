-- Race check, case 2, first session: a folder round that takes the Inbox out of the sync,
-- and keeps its transaction open for 8 seconds.
begin;
select public.store_folder_tree('00000000-0000-4000-8000-0000000000a1', 'link-3', 'link-4', 'F-ROOT', '[{"id": "F-INBOX", "parent_folder_id": "F-ROOT", "display_name": "Inbox", "is_hidden": false, "well_known_name": "inbox", "synced": false}]'::jsonb);
select pg_sleep(8);
commit;
select 'round: committed' as result;
