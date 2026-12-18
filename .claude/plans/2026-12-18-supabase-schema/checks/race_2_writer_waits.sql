-- Race check, case 2, second session: a message for the Inbox. It has to wait for the
-- round, then find that the folder is no longer synced, and write nothing.
create temp table _race (waited_seconds integer, messages_left bigint, folder_synced boolean);
do $race$
declare
  t0 constant timestamptz := clock_timestamp();
begin
  perform public.upsert_messages('00000000-0000-4000-8000-0000000000a1', '[{"id": "M-RACE-2", "parent_folder_id": "F-INBOX", "conversation_id": null, "internet_message_id": null, "subject": "Race", "body_preview": "x", "body_content_type": "text", "body_content": "x", "from_recipient": null, "sender": null, "to_recipients": [], "cc_recipients": [], "bcc_recipients": [], "reply_to": [], "received_date_time": "2026-12-14T09:30:12Z", "sent_date_time": null, "last_modified_date_time": "2026-12-14T09:30:13Z", "is_read": false, "has_attachments": false, "importance": "normal", "inference_classification": null, "flag_status": "notFlagged", "categories": [], "web_link": null, "fetched_at": "2026-12-14T10:00:02Z"}]'::jsonb);
  insert into _race
  select round(extract(epoch from clock_timestamp() - t0))::integer,
         (select count(*) from public.messages where account_id = '00000000-0000-4000-8000-0000000000a1'),
         (select synced from public.folders where account_id = '00000000-0000-4000-8000-0000000000a1' and id = 'F-INBOX');
end
$race$;
select * from _race;
