/**
 * What the endpoints of the read layer share of a request (CONTRACT.md 3.1): the page size and
 * the cursor of a list, and the id of a message in a path. All input is checked before any
 * other work, and a request that breaks a rule is answered with every problem it has.
 */
import { ApiError, noSuchRoute } from '../middleware/error';
import type { ErrorDetail } from '../middleware/error';
import { isId } from './cursor';

/** Notes one problem of a request: where it is, and what is wrong there. */
export type Report = (path: string, message: string) => void;

/** The answer to a request that breaks a rule: `400` with its problems (3.1). */
export const invalidRequest = (problems: ErrorDetail[]): ApiError =>
  new ApiError('VALIDATION_ERROR', 'The request is not valid.', problems);

/** The answer for an id that the account's mirror does not hold (4.4, 4.6). */
export const messageNotFound = (): ApiError =>
  new ApiError('MESSAGE_NOT_FOUND', 'The account has no message with this id.');

// Digits alone: no sign, no fraction, no exponent and no space.
const DIGITS = /^[0-9]{1,3}$/;

/**
 * `pageSize` (3.1): an integer from 1 to `most`. A request that leaves it out gets pages of
 * the list's usual size.
 */
export function pageSizeOf(
  query: URLSearchParams,
  usual: number,
  most: number,
  report: Report,
): number {
  const text = query.get('pageSize');
  if (text === null) {
    return usual;
  }
  const size = DIGITS.test(text) ? Number(text) : 0;
  if (size < 1 || size > most) {
    report('pageSize', `must be an integer from 1 to ${most}`);
    return usual;
  }
  return size;
}

/**
 * The place that `cursor` marks, read by the reader of the list. Null for a request without
 * one, which asks for the first page. A cursor that cannot be read is a problem (3.1).
 */
export function cursorOf<Place>(
  query: URLSearchParams,
  read: (text: string) => Place | null,
  report: Report,
): Place | null {
  const text = query.get('cursor');
  if (text === null) {
    return null;
  }
  const place = read(text);
  if (place === null) {
    report('cursor', 'cannot be read');
  }
  return place;
}

const ONE_MESSAGE = '/api/v1/messages/';

/**
 * Whether the path is that of one message (4.4, 4.6): `/api/v1/messages/` and one more part,
 * which is the id. Whatever that part says, it is an id: ids are opaque (3.1).
 */
export function isMessagePath(pathname: string): boolean {
  const part = pathname.startsWith(ONE_MESSAGE) ? pathname.slice(ONE_MESSAGE.length) : '';
  return part !== '' && !part.includes('/');
}

/**
 * The id of the message that the path of a request names (8.5). No function file has a
 * parameter in its name, so the function for one message takes the id from the path itself:
 * `/api/v1/messages/{id}`, with the id percent-encoded (3.1). Any other path is no route.
 *
 * An id that cannot be decoded, or that cannot be an id at all, is one that no mirror holds:
 * the answer is `MESSAGE_NOT_FOUND`, and the store is not asked for it.
 */
export function messageIdOf(request: Request): string {
  const { pathname } = new URL(request.url);
  if (!isMessagePath(pathname)) {
    throw noSuchRoute();
  }
  const segment = pathname.slice(ONE_MESSAGE.length);
  let id: string;
  try {
    id = decodeURIComponent(segment);
  } catch {
    throw messageNotFound();
  }
  if (!isId(id)) {
    throw messageNotFound();
  }
  return id;
}
