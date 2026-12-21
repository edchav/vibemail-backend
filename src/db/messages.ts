/**
 * The message store: the part of the `messages` table that the sync uses (CONTRACT.md 6.1).
 * The reads behind the API come with the endpoints that need them.
 *
 * Server code reaches the table only through this interface (7.2). The in-memory version is in
 * `mirror.memory.ts`. The version on Supabase comes with the table, and has to pass the same
 * tests (`tests/helpers/mirror-store-suite.ts`).
 *
 * Every write follows the write rule (5.12), and the condition is part of the write itself:
 * `upsert` is the SQL function `upsert_messages`, `replaceFolder` is `replace_folder_messages`
 * (6.8), and `remove` is one `delete` that compares `fetched_at`. Every method works on one
 * account only.
 */
import type { Message, Recipient } from '../types/message';

/** One row of `messages`. Written by hand until the generated types arrive (7.2). */
export interface MessageRow {
  id: string;
  account_id: string;
  conversation_id: string | null;
  internet_message_id: string | null;
  parent_folder_id: string;
  subject: string | null;
  body_preview: string;
  body_content_type: 'html' | 'text';
  body_content: string;
  from_recipient: Recipient | null;
  sender: Recipient | null;
  to_recipients: Recipient[];
  cc_recipients: Recipient[];
  bcc_recipients: Recipient[];
  reply_to: Recipient[];
  received_date_time: string;
  sent_date_time: string | null;
  last_modified_date_time: string;
  is_read: boolean;
  has_attachments: boolean;
  importance: 'low' | 'normal' | 'high';
  inference_classification: 'focused' | 'other' | null;
  flag_status: 'notFlagged' | 'complete' | 'flagged';
  categories: string[];
  web_link: string | null;
  fetched_at: string;
}

/** A message under its column names, without `account_id`: one element of `p_messages` (6.8). */
export type MessageColumns = Omit<MessageRow, 'account_id'>;

/** The most messages one call of an SQL function takes (6.8). */
export const MESSAGES_PER_CALL = 50;

const copyOf = (recipient: Recipient): Recipient => ({
  name: recipient.name,
  address: recipient.address,
});

/** Turns a message into its columns (6.1). Nothing in the result is shared with the message. */
export function messageColumns(message: Message): MessageColumns {
  return {
    id: message.id,
    conversation_id: message.conversationId,
    internet_message_id: message.internetMessageId,
    parent_folder_id: message.parentFolderId,
    subject: message.subject,
    body_preview: message.bodyPreview,
    body_content_type: message.body.contentType,
    body_content: message.body.content,
    from_recipient: message.from === null ? null : copyOf(message.from),
    sender: message.sender === null ? null : copyOf(message.sender),
    to_recipients: message.toRecipients.map(copyOf),
    cc_recipients: message.ccRecipients.map(copyOf),
    bcc_recipients: message.bccRecipients.map(copyOf),
    reply_to: message.replyTo.map(copyOf),
    received_date_time: message.receivedDateTime,
    sent_date_time: message.sentDateTime,
    last_modified_date_time: message.lastModifiedDateTime,
    is_read: message.isRead,
    has_attachments: message.hasAttachments,
    importance: message.importance,
    inference_classification: message.inferenceClassification,
    flag_status: message.flagStatus,
    categories: [...message.categories],
    web_link: message.webLink,
    fetched_at: message.fetchedAt,
  };
}

/** What a folder setup compares with Graph's baseline (5.6, step 2). */
export interface MirroredMessage {
  id: string;
  isRead: boolean;
  lastModifiedDateTime: string;
}

export interface MessageStore {
  /**
   * Writes each message under the write rule (5.12). A message is inserted when the mirror has
   * no row for it, and replaces its row when that row was not requested later than this copy.
   * A message whose folder is unknown or not synced is not written, and a row the mirror holds
   * for it is deleted unless it was requested later.
   */
  upsert(accountId: string, messages: Message[]): Promise<void>;

  /**
   * In one transaction: deletes the folder's messages that are not among the given ones,
   * writes the given ones as `upsert` does, and sets the folder's `synced_from` (5.10, a lost
   * baseline). It takes at most 50 messages.
   */
  replaceFolder(
    accountId: string,
    folderId: string,
    replacement: { syncedFrom: string; messages: Message[] },
  ): Promise<void>;

  /**
   * Deletes the message's row, unless its copy was requested later than `requestedAt`: the
   * moment the engine sent the request whose answer led to this removal (5.12).
   */
  remove(accountId: string, messageId: string, requestedAt: string): Promise<void>;

  /** Whether the mirror holds the message, in whichever folder. */
  holds(accountId: string, messageId: string): Promise<boolean>;

  /** Every message the mirror holds in one folder, ordered by id. */
  listFolder(accountId: string, folderId: string): Promise<MirroredMessage[]>;
}
