/**
 * Graph's JSON for a message, a folder or a subscription, turned into the engine's own shapes
 * (CONTRACT.md 6.3, 7.6). Each function returns null for an entry that cannot be used.
 *
 * The course has this step in src/sync/normalize.ts. Here it belongs to the provider: the sync
 * never sees Graph's JSON (rule 1 of src/types/provider.ts).
 */
import type { Message, Recipient } from '../../types/message';
import type { FolderChange, MessageChange, Watch } from '../../types/provider';

type Json = Record<string, unknown>;

export function isRecord(value: unknown): value is Json {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

const text = (value: unknown): string | null => (typeof value === 'string' ? value : null);

/** An id is kept as it came: opaque and case-sensitive (3.1). */
export function idOf(entry: Json): string | null {
  return typeof entry.id === 'string' && entry.id !== '' ? entry.id : null;
}

const UTC_TIME = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d+)?Z$/;

/** A time in UTC: as Graph wrote it when that is UTC already, and the same moment otherwise. */
function utc(value: unknown): string | null {
  if (typeof value !== 'string') {
    return null;
  }
  const time = Date.parse(value);
  if (Number.isNaN(time)) {
    return null;
  }
  return UTC_TIME.test(value) ? value : new Date(time).toISOString();
}

function oneOf<Value extends string>(value: unknown, known: readonly Value[]): Value | null {
  return known.find((candidate) => candidate === value) ?? null;
}

function recipient(value: unknown): Recipient {
  const address = isRecord(value) && isRecord(value.emailAddress) ? value.emailAddress : {};
  return { name: text(address.name), address: text(address.address) };
}

const recipients = (value: unknown): Recipient[] =>
  Array.isArray(value) ? value.map(recipient) : [];

function body(value: unknown): Message['body'] {
  if (!isRecord(value)) {
    return { contentType: 'text', content: '' };
  }
  const kind = typeof value.contentType === 'string' ? value.contentType.toLowerCase() : '';
  return { contentType: kind === 'html' ? 'html' : 'text', content: text(value.content) ?? '' };
}

/** `fetchedAt` is when the engine sent the request that brought the entry (5.12). */
export function messageFrom(entry: unknown, fetchedAt: string): Message | null {
  if (!isRecord(entry)) {
    return null;
  }
  const id = idOf(entry);
  const parentFolderId = text(entry.parentFolderId);
  const receivedDateTime = utc(entry.receivedDateTime);
  const lastModifiedDateTime = utc(entry.lastModifiedDateTime);
  if (
    id === null ||
    parentFolderId === null ||
    parentFolderId === '' ||
    receivedDateTime === null ||
    lastModifiedDateTime === null
  ) {
    return null;
  }
  const flag = isRecord(entry.flag) ? entry.flag : {};
  return {
    id,
    conversationId: text(entry.conversationId),
    internetMessageId: text(entry.internetMessageId),
    parentFolderId,
    subject: text(entry.subject),
    bodyPreview: text(entry.bodyPreview) ?? '',
    body: body(entry.body),
    from: isRecord(entry.from) ? recipient(entry.from) : null,
    sender: isRecord(entry.sender) ? recipient(entry.sender) : null,
    toRecipients: recipients(entry.toRecipients),
    ccRecipients: recipients(entry.ccRecipients),
    bccRecipients: recipients(entry.bccRecipients),
    replyTo: recipients(entry.replyTo),
    receivedDateTime,
    sentDateTime: utc(entry.sentDateTime),
    lastModifiedDateTime,
    isRead: entry.isRead === true,
    hasAttachments: entry.hasAttachments === true,
    importance: oneOf(entry.importance, ['low', 'normal', 'high'] as const) ?? 'normal',
    inferenceClassification: oneOf(entry.inferenceClassification, ['focused', 'other'] as const),
    flagStatus:
      oneOf(flag.flagStatus, ['notFlagged', 'complete', 'flagged'] as const) ?? 'notFlagged',
    categories: Array.isArray(entry.categories)
      ? entry.categories.filter((category): category is string => typeof category === 'string')
      : [],
    webLink: text(entry.webLink),
    fetchedAt,
  };
}

/** One entry of the folder listing (5.5). */
export function folderChangeFrom(entry: unknown): FolderChange | null {
  if (!isRecord(entry)) {
    return null;
  }
  const id = idOf(entry);
  if (id === null) {
    return null;
  }
  if ('@removed' in entry) {
    return { id, removed: true };
  }
  // Graph may list a changed folder with its id and only what changed. What is missing is passed
  // on as null, for the sync to keep as it has it.
  return {
    id,
    removed: false,
    parentFolderId: text(entry.parentFolderId),
    displayName: text(entry.displayName),
    isHidden: typeof entry.isHidden === 'boolean' ? entry.isHidden : null,
  };
}

/** One entry of a folder's change listing (5.6, 5.10). */
export function messageChangeFrom(entry: unknown): MessageChange | null {
  if (!isRecord(entry)) {
    return null;
  }
  const id = idOf(entry);
  if (id === null) {
    return null;
  }
  if ('@removed' in entry) {
    return { id, removed: true };
  }
  return {
    id,
    removed: false,
    isRead: typeof entry.isRead === 'boolean' ? entry.isRead : null,
    lastModifiedDateTime: utc(entry.lastModifiedDateTime),
  };
}

/** A subscription of Graph as the engine's watch: its id, and its expiry in UTC (5.4). */
export function watchFrom(entry: unknown): Watch | null {
  if (!isRecord(entry)) {
    return null;
  }
  const id = idOf(entry);
  const expiresAt = utc(entry.expirationDateTime);
  return id === null || expiresAt === null ? null : { id, expiresAt };
}
