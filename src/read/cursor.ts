/**
 * The cursors of the two lists (CONTRACT.md 3.1). A cursor marks a place in a list: the last
 * item of a page, by what the list is ordered by. It is no page number, so an item is never
 * returned twice when something new arrives between two pages. It does not expire, and it
 * grants nothing: every query still filters by the account of the JWT.
 *
 * To a client a cursor is opaque. To the engine it is text that anybody may have written, so
 * it is read as strictly as any other input: what comes out of it goes into a query of the
 * store (6.7). A cursor that cannot be read is a `VALIDATION_ERROR`, which is its caller's to
 * answer.
 *
 * The text is a short JSON list in base64url. Its first part names the list, so that a cursor
 * of one list cannot be read as a cursor of the other.
 *
 * Where this differs from the course's repository (D29): the course reads its messages inside
 * the function file `api/v1/messages.ts`. Here a function file only builds its handler from
 * `src/` (8.5), so the endpoints that read the mirror have a folder of their own, next to
 * `send/`.
 */
import type { MessagePosition } from '../db/messages';

/** No id of Graph's comes near this length. */
const ID_MAX_LENGTH = 1_024;
// What no id holds, because no database holds it: Postgres stores no U+0000 in a text, and half
// of a surrogate pair is no text at all. A store that was asked for such an id could only fail.
const NOT_IN_AN_ID = /[\u0000\p{Surrogate}]/u;

const MESSAGES = 'm';
const FOLDERS = 'f';

const BASE64URL = /^[A-Za-z0-9_-]+$/;
// A moment as the mirror holds one: ISO 8601 in UTC, with or without a fraction of a second.
const MOMENT = /^(\d{4})-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d{1,9})?Z$/;

const encode = (parts: readonly string[]): string =>
  Buffer.from(JSON.stringify(parts), 'utf8').toString('base64url');

/** The parts of a cursor of this list, or null when the text is no such cursor. */
function decode(text: string, list: string, parts: number): unknown[] | null {
  if (!BASE64URL.test(text)) {
    return null;
  }
  let value: unknown;
  try {
    value = JSON.parse(Buffer.from(text, 'base64url').toString('utf8'));
  } catch {
    return null;
  }
  if (!Array.isArray(value) || value.length !== parts + 1 || value[0] !== list) {
    return null;
  }
  return value.slice(1);
}

/**
 * Whether the value can be the id of a message or of a folder. An id is opaque (3.1), so nearly
 * any text can be one. For a value that cannot, no store is asked: in a path or in `folderId`
 * it names nothing that a mirror holds, and a cursor with it cannot be read.
 */
export const isId = (value: unknown): value is string =>
  typeof value === 'string' && value !== '' && value.length <= ID_MAX_LENGTH && !NOT_IN_AN_ID.test(value);

/**
 * Whether the text is a moment that exists. A date such as the 30th of February has the right
 * form, and a database refuses it: it is refused here, where the answer is a `400`.
 */
function isMoment(value: unknown): value is string {
  if (typeof value !== 'string') {
    return false;
  }
  const match = MOMENT.exec(value);
  if (match === null || match[1] === '0000') {
    return false;
  }
  const time = Date.parse(value);
  // A day that its month does not have is read as a day of the next month.
  return Number.isFinite(time) && new Date(time).toISOString().slice(0, 19) === value.slice(0, 19);
}

/** The cursor for the page that follows a message (4.2). */
export function messageCursor(place: MessagePosition): string {
  return encode([MESSAGES, place.receivedDateTime, place.id]);
}

/** The place that a cursor of the message list marks. Null when the text cannot be read. */
export function readMessageCursor(text: string): MessagePosition | null {
  const parts = decode(text, MESSAGES, 2);
  if (parts === null) {
    return null;
  }
  const [receivedDateTime, id] = parts;
  return isMoment(receivedDateTime) && isId(id) ? { receivedDateTime, id } : null;
}

/** The cursor for the page that follows a folder (4.7). */
export function folderCursor(folderId: string): string {
  return encode([FOLDERS, folderId]);
}

/** The id that a cursor of the folder list marks. Null when the text cannot be read. */
export function readFolderCursor(text: string): string | null {
  const parts = decode(text, FOLDERS, 1);
  if (parts === null) {
    return null;
  }
  const [id] = parts;
  return isId(id) ? id : null;
}
