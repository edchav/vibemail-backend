/**
 * The message store: the `messages` table (CONTRACT.md 6.1), as the sync writes it and as the
 * API reads it.
 *
 * Server code reaches the table only through this interface (7.2). The in-memory version is in
 * `mirror.memory.ts`. The version on Supabase comes with the table, and has to pass the same
 * tests (`tests/helpers/mirror-store-suite.ts`).
 *
 * Every write follows the write rule (5.12), and the condition is part of the write itself:
 * `upsert` is the SQL function `upsert_messages`, `replaceFolder` is `replace_folder_messages`
 * (6.8), `remove` is one `delete` that compares `fetched_at`, and `setRead` is one `update`
 * that does. Every method works on one account only. Every time is ISO 8601 in UTC and ends
 * in `Z`.
 */
import type { Message, MessageSummary, Recipient } from '../types/message';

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

/** The columns of a message without its body: what the message list reads (4.2). */
export type SummaryColumns = Omit<MessageColumns, 'body_content_type' | 'body_content'>;

/**
 * Turns the columns of a row into a message of the list (6.3). Nothing in the result is shared
 * with the row.
 */
export function summaryOfColumns(row: SummaryColumns): MessageSummary {
  return {
    id: row.id,
    conversationId: row.conversation_id,
    internetMessageId: row.internet_message_id,
    parentFolderId: row.parent_folder_id,
    subject: row.subject,
    bodyPreview: row.body_preview,
    from: row.from_recipient === null ? null : copyOf(row.from_recipient),
    sender: row.sender === null ? null : copyOf(row.sender),
    toRecipients: row.to_recipients.map(copyOf),
    ccRecipients: row.cc_recipients.map(copyOf),
    bccRecipients: row.bcc_recipients.map(copyOf),
    replyTo: row.reply_to.map(copyOf),
    receivedDateTime: row.received_date_time,
    sentDateTime: row.sent_date_time,
    lastModifiedDateTime: row.last_modified_date_time,
    isRead: row.is_read,
    hasAttachments: row.has_attachments,
    importance: row.importance,
    inferenceClassification: row.inference_classification,
    flagStatus: row.flag_status,
    categories: [...row.categories],
    webLink: row.web_link,
    fetchedAt: row.fetched_at,
  };
}

/** Turns the columns of a row into the whole message (6.3). */
export function messageOfColumns(row: MessageColumns): Message {
  return {
    ...summaryOfColumns(row),
    body: { contentType: row.body_content_type, content: row.body_content },
  };
}

/** What a folder setup compares with Graph's baseline (5.6, step 2). */
export interface MirroredMessage {
  id: string;
  isRead: boolean;
  lastModifiedDateTime: string;
}

/** The most messages one page of the message list holds (4.2). */
export const MESSAGES_PER_PAGE = 50;

/** The place of one message in the message list (4.2). */
export interface MessagePosition {
  receivedDateTime: string;
  id: string;
}

export interface MessagePageRequest {
  /** One folder of the account, or null for all of them. */
  folderId: string | null;
  /** The place of the last message of the page before, or null for the first page. */
  after: MessagePosition | null;
  /** The most messages the page holds: 1 to 50. */
  limit: number;
}

export interface MessagePage {
  messages: MessageSummary[];
  /** Whether a message comes after the last one of this page. */
  more: boolean;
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

  /**
   * One page of the message list (4.2): the account's messages without their bodies, by
   * `received_date_time` descending and then by `id` descending, from the message that comes
   * after the given place on. A place is compared as a moment and an id, and it need not be
   * that of a message the mirror still holds. The mirror holds the messages of synced folders
   * only (5.1), so no folder has to be left out.
   *
   * On Supabase this is one `select` that names the columns of the list, so that no body is
   * read, with `account_id` in its filter (6.7) and one row more than `limit`, which tells
   * whether more follow. The place goes into an `or` filter, in which the id has to be quoted:
   * an id may hold any character. It rejects a `limit` outside 1 to 50.
   */
  page(accountId: string, request: MessagePageRequest): Promise<MessagePage>;

  /** One message with its body (4.6). Null when the mirror does not hold it. */
  get(accountId: string, messageId: string): Promise<Message | null>;

  /**
   * Writes a read state that the provider has confirmed (4.4): sets `is_read`, and sets
   * `fetched_at` to the moment the engine sent its request, unless the row's copy was requested
   * later than that (5.12). Every other column stays as it is, `last_modified_date_time`
   * included. It returns the row as it is stored afterwards, without its body, whether or not
   * it was written. Null when the mirror does not hold the message: this never creates a row.
   *
   * On Supabase the write is one `update` that compares `fetched_at` in its filter (6.7). When
   * it changed no row, the row is read once more, to tell a later copy from a missing message.
   */
  setRead(
    accountId: string,
    messageId: string,
    confirmed: { isRead: boolean; requestedAt: string },
  ): Promise<MessageSummary | null>;
}
