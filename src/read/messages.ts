/**
 * The two endpoints that read messages (CONTRACT.md 4.2, 4.6): the list, which leaves the
 * bodies out, and one message with its body. Both read the account's mirror and never call
 * Graph. The JWT check has named the account before either runs (3.2), and every query of the
 * store is for that account alone (6.7).
 */
import type { FolderStore } from '../db/folders';
import { MESSAGES_PER_PAGE } from '../db/messages';
import type { MessageStore } from '../db/messages';
import type { AccountHandler } from '../middleware/endpoint';
import { ApiError } from '../middleware/error';
import type { ErrorDetail } from '../middleware/error';
import { dataResponse } from '../middleware/response';
import { isId, messageCursor, readMessageCursor } from './cursor';
import { cursorOf, invalidRequest, messageIdOf, messageNotFound, pageSizeOf } from './request';

/** How many messages a page holds when the request does not say (4.2). */
const USUAL_PAGE_SIZE = 20;

export interface MessageListOptions {
  folders: Pick<FolderStore, 'get'>;
  messages: Pick<MessageStore, 'page'>;
}

/** `GET /api/v1/messages` (4.2). */
export function createMessageListHandler(options: MessageListOptions): AccountHandler {
  return async (request, accountId) => {
    const query = new URL(request.url).searchParams;

    // The whole query is checked before any other work (3.1), in the order of the table in
    // 4.2. Parameters that the contract does not name are ignored.
    const problems: ErrorDetail[] = [];
    const report = (path: string, message: string): void => {
      problems.push({ path, message });
    };
    const folderId = query.get('folderId');
    if (folderId === '') {
      report('folderId', 'must not be empty');
    }
    const pageSize = pageSizeOf(query, USUAL_PAGE_SIZE, MESSAGES_PER_PAGE, report);
    const after = cursorOf(query, readMessageCursor, report);
    if (problems.length > 0) {
      throw invalidRequest(problems);
    }

    if (folderId !== null) {
      // A folder of another account is no folder of this one: the store is asked for this
      // account alone (C-4). Text that cannot be an id names no folder at all.
      const folder = isId(folderId) ? await options.folders.get(accountId, folderId) : null;
      if (folder === null || !folder.synced) {
        throw new ApiError('FOLDER_NOT_FOUND', 'The account has no synced folder with this id.');
      }
    }

    const page = await options.messages.page(accountId, { folderId, after, limit: pageSize });
    // The cursor stands for the last message of the page. There is none when nothing follows.
    const last = page.messages[page.messages.length - 1];
    const nextCursor =
      page.more && last !== undefined
        ? messageCursor({ receivedDateTime: last.receivedDateTime, id: last.id })
        : null;
    return dataResponse(page.messages, { pageSize, nextCursor });
  };
}

export interface OneMessageOptions {
  messages: Pick<MessageStore, 'get'>;
}

/** `GET /api/v1/messages/{id}` (4.6). */
export function createMessageHandler(options: OneMessageOptions): AccountHandler {
  return async (request, accountId) => {
    const message = await options.messages.get(accountId, messageIdOf(request));
    if (message === null) {
      throw messageNotFound();
    }
    return dataResponse(message);
  };
}
