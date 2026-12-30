-- Race check, between the cases: the Inbox is synced again.
select public.store_folder_tree('00000000-0000-4000-8000-0000000000a1', 'link-2', 'link-3', 'F-ROOT', '[{"id": "F-INBOX", "parent_folder_id": "F-ROOT", "display_name": "Inbox", "is_hidden": false, "well_known_name": "inbox", "synced": true}]'::jsonb) as stored;
