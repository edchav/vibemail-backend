-- Removes everything the four migrations create, with all the data in it. Not a migration.
-- It deletes every account and all mirrored mail, so it runs only when the owner asks
-- (CONTRACT.md 8.4). It leaves the rest of the database alone, which
-- `supabase db reset --remote` would not.
drop function if exists public.store_folder_tree(uuid, text, text, text, jsonb);
drop function if exists public.replace_folder_messages(uuid, text, timestamptz, jsonb);
drop function if exists public.upsert_messages(uuid, jsonb);
drop table if exists public.webhook_deliveries;
drop table if exists public.messages;
drop table if exists public.sync_states;
drop table if exists public.folders;
drop table if exists public.accounts;
