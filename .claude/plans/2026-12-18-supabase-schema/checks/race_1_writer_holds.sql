-- Race check, case 1, first session: write a message and keep the transaction open for 8 seconds.
begin;
select public.upsert_messages('00000000-0000-4000-8000-0000000000a1', '[{"id": "M-RACE-1", "parent_folder_id": "F-INBOX", "conversation_id": null, "internet_message_id": null, "subject": "Race", "body_preview": "x", "body_content_type": "text", "body_content": "x", "from_recipient": null, "sender": null, "to_recipients": [], "cc_recipients": [], "bcc_recipients": [], "reply_to": [], "received_date_time": "2026-12-14T09:30:12Z", "sent_date_time": null, "last_modified_date_time": "2026-12-14T09:30:13Z", "is_read": false, "has_attachments": false, "importance": "normal", "inference_classification": null, "flag_status": "notFlagged", "categories": [], "web_link": null, "fetched_at": "2026-12-14T10:00:02Z"}]'::jsonb);
select pg_sleep(8);
commit;
select 'writer: committed' as result;
