/**
 * The message store on Supabase: the `messages` table (CONTRACT.md 6.1) and the SQL functions
 * `upsert_messages` and `replace_folder_messages` (6.8). Every query names the account (6.7), and
 * every write compares `fetched_at` in the statement itself (5.12).
 */
import type { Message, MessageSummary } from '../types/message';
import { done, everyRow, inUtc, quoted, rowsOf } from './client';
import type { DatabaseClient } from './client';
import {
  messageColumns,
  messageOfColumns,
  MESSAGES_PER_CALL,
  MESSAGES_PER_PAGE,
  summaryOfColumns,
} from './messages';
import type {
  MessageColumns,
  MessagePage,
  MessagePageRequest,
  MessageStore,
  MirroredMessage,
  SummaryColumns,
} from './messages';

/** The columns of a message without its body. */
const SUMMARY =
  'id, conversation_id, internet_message_id, parent_folder_id, subject, body_preview, from_recipient, sender, to_recipients, cc_recipients, bcc_recipients, reply_to, received_date_time, sent_date_time, last_modified_date_time, is_read, has_attachments, importance, inference_classification, flag_status, categories, web_link, fetched_at';
const WHOLE = `${SUMMARY}, body_content_type, body_content` as const;

const withTimesInUtc = <Row extends SummaryColumns>(row: Row): Row => ({
  ...row,
  received_date_time: inUtc(row.received_date_time),
  sent_date_time: inUtc(row.sent_date_time),
  last_modified_date_time: inUtc(row.last_modified_date_time),
  fetched_at: inUtc(row.fetched_at),
});

const summaryOf = (row: SummaryColumns): MessageSummary => summaryOfColumns(withTimesInUtc(row));
const messageOf = (row: MessageColumns): Message => messageOfColumns(withTimesInUtc(row));

export function createSupabaseMessageStore(client: DatabaseClient): MessageStore {
  return {
    async upsert(accountId: string, messages: Message[]): Promise<void> {
      for (let start = 0; start < messages.length; start += MESSAGES_PER_CALL) {
        await done(
          client.rpc('upsert_messages', {
            p_account_id: accountId,
            p_messages: messages.slice(start, start + MESSAGES_PER_CALL).map(messageColumns),
          }),
        );
      }
    },

    async replaceFolder(
      accountId: string,
      folderId: string,
      replacement: { syncedFrom: string; messages: Message[] },
    ): Promise<void> {
      if (replacement.messages.length > MESSAGES_PER_CALL) {
        throw new Error(`A folder is replaced by at most ${MESSAGES_PER_CALL} messages.`);
      }
      await done(
        client.rpc('replace_folder_messages', {
          p_account_id: accountId,
          p_folder_id: folderId,
          p_synced_from: replacement.syncedFrom,
          p_messages: replacement.messages.map(messageColumns),
        }),
      );
    },

    async remove(accountId: string, messageId: string, requestedAt: string): Promise<void> {
      await done(
        client
          .from('messages')
          .delete()
          .eq('account_id', accountId)
          .eq('id', messageId)
          .lte('fetched_at', requestedAt),
      );
    },

    async holds(accountId: string, messageId: string): Promise<boolean> {
      const rows = await rowsOf(
        client.from('messages').select('id').eq('account_id', accountId).eq('id', messageId),
      );
      return rows.length > 0;
    },

    async listFolder(accountId: string, folderId: string): Promise<MirroredMessage[]> {
      const rows = await everyRow(() =>
        client
          .from('messages')
          .select('id, is_read, last_modified_date_time')
          .eq('account_id', accountId)
          .eq('parent_folder_id', folderId),
      );
      return rows.map((row) => ({
        id: row.id,
        isRead: row.is_read,
        lastModifiedDateTime: inUtc(row.last_modified_date_time),
      }));
    },

    async page(accountId: string, request: MessagePageRequest): Promise<MessagePage> {
      const { folderId, after, limit } = request;
      if (!Number.isInteger(limit) || limit < 1 || limit > MESSAGES_PER_PAGE) {
        throw new Error(`A page of the message list holds 1 to ${MESSAGES_PER_PAGE} messages.`);
      }
      let page = client
        .from('messages')
        .select(SUMMARY)
        .eq('account_id', accountId)
        .order('received_date_time', { ascending: false })
        .order('id', { ascending: false })
        .limit(limit + 1);
      if (folderId !== null) {
        page = page.eq('parent_folder_id', folderId);
      }
      if (after !== null) {
        // Received earlier, or at the same moment with a lower id.
        const { receivedDateTime, id } = after;
        page = page
          .lte('received_date_time', receivedDateTime)
          .or(`received_date_time.lt.${quoted(receivedDateTime)},id.lt.${quoted(id)}`);
      }
      const rows = await rowsOf(page);
      return { messages: rows.slice(0, limit).map(summaryOf), more: rows.length > limit };
    },

    async get(accountId: string, messageId: string): Promise<Message | null> {
      const [row] = await rowsOf(
        client.from('messages').select(WHOLE).eq('account_id', accountId).eq('id', messageId),
      );
      return row === undefined ? null : messageOf(row);
    },

    async setRead(
      accountId: string,
      messageId: string,
      confirmed: { isRead: boolean; requestedAt: string },
    ): Promise<MessageSummary | null> {
      const [written] = await rowsOf(
        client
          .from('messages')
          .update({ is_read: confirmed.isRead, fetched_at: confirmed.requestedAt })
          .eq('account_id', accountId)
          .eq('id', messageId)
          .lte('fetched_at', confirmed.requestedAt)
          .select(SUMMARY),
      );
      if (written !== undefined) {
        return summaryOf(written);
      }
      // The mirror holds a later copy, or none.
      const [held] = await rowsOf(
        client.from('messages').select(SUMMARY).eq('account_id', accountId).eq('id', messageId),
      );
      return held === undefined ? null : summaryOf(held);
    },
  };
}
