/**
 * Mark as read (CONTRACT.md 4.4): `PATCH /api/v1/messages/{id}`. It sets the read state of one
 * message in Outlook first and then in the mirror, so the mirror never shows a state that
 * Outlook does not have. If the provider refuses or fails, the row is not changed, and the
 * wrapper of the endpoint answers the failure under its own code (3.4).
 *
 * The handler works with the provider interface (7.6) and knows nothing of Microsoft Graph.
 */
import type { MessageStore } from '../db/messages';
import { readDeclaredJsonBody } from '../middleware/body';
import type { AccountHandler } from '../middleware/endpoint';
import type { ErrorDetail } from '../middleware/error';
import { dataResponse } from '../middleware/response';
import type { Mailbox } from '../types/provider';
import { invalidRequest, messageIdOf, messageNotFound } from './request';

export interface MarkReadOptions {
  messages: Pick<MessageStore, 'holds' | 'setRead' | 'remove'>;
  /** The account's mailbox for this request: one unit of work for the UI (3.3, 3.4). */
  mailbox: (accountId: string) => Pick<Mailbox, 'markRead'>;
}

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === 'object' && value !== null && !Array.isArray(value);

/** The read state that the body asks for. The body is exactly `{ "isRead": boolean }` (4.4). */
function readStateFrom(body: unknown): boolean {
  if (!isRecord(body)) {
    throw invalidRequest([{ path: '', message: 'must be an object' }]);
  }
  const problems: ErrorDetail[] = [];
  const isRead = Object.prototype.hasOwnProperty.call(body, 'isRead') ? body.isRead : undefined;
  if (isRead === undefined) {
    problems.push({ path: 'isRead', message: 'is required' });
  } else if (typeof isRead !== 'boolean') {
    problems.push({ path: 'isRead', message: 'must be a boolean' });
  }
  for (const name of Object.keys(body)) {
    if (name !== 'isRead') {
      problems.push({ path: name, message: 'is not a known property' });
    }
  }
  if (problems.length > 0 || typeof isRead !== 'boolean') {
    throw invalidRequest(problems);
  }
  return isRead;
}

export function createMarkReadHandler(options: MarkReadOptions): AccountHandler {
  return async (request, accountId) => {
    // The body is checked before any other work (3.1): no mirror is read for a request that is
    // refused, and no mailbox is opened.
    const isRead = readStateFrom(await readDeclaredJsonBody(request));
    const messageId = messageIdOf(request);

    // Step 1: the engine does not ask the provider about an id that the account's mirror does
    // not hold. A message of another account is not in this one's mirror (C-4).
    if (!(await options.messages.holds(accountId, messageId))) {
      throw messageNotFound();
    }

    // Step 2: Outlook first. A failure ends the request here, and the row stays as it is.
    const result = await options.mailbox(accountId).markRead(messageId, isRead);
    if (result.status === 'gone') {
      // The provider no longer has the message, so the mirror lets go of it too (3.4).
      await options.messages.remove(accountId, messageId, result.requestedAt);
      throw messageNotFound();
    }

    // Steps 3 and 4: the state that the provider confirmed goes into the row under the write
    // rule (5.12), and the answer is the row as it is stored then, without its body.
    const stored = await options.messages.setRead(accountId, messageId, {
      isRead: result.isRead,
      requestedAt: result.requestedAt,
    });
    if (stored === null) {
      // The message left the mirror while the provider was asked. This never creates a row.
      throw messageNotFound();
    }
    return dataResponse(stored);
  };
}
