-- Race check, step 1: one throwaway account with a synced Inbox. Not a migration.
insert into public.accounts (id, microsoft_user_id, email, display_name, status, token_cache_ciphertext, granted_scopes, created_at, updated_at)
values ('00000000-0000-4000-8000-0000000000a1', 'verify-oid-a', 'a@example.com', 'A', 'active', null, 'Mail.Read', now(), now());
insert into public.sync_states (account_id, updated_at) values ('00000000-0000-4000-8000-0000000000a1', now());
select public.store_folder_tree('00000000-0000-4000-8000-0000000000a1', null, 'link-1', 'F-ROOT', '[{"id": "F-INBOX", "parent_folder_id": "F-ROOT", "display_name": "Inbox", "is_hidden": false, "well_known_name": "inbox", "synced": true}]'::jsonb) as stored;
