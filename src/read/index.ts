/**
 * The read layer (CONTRACT.md 4.2, 4.4, 4.6, 4.7): the endpoints that show the UI the account's
 * mirror, and the one that sets a message's read state. Each is a handler for one account,
 * which the JWT check names before the handler runs (3.2).
 */
import type { FolderStore } from '../db/folders';
import type { MessageStore } from '../db/messages';
import type { SyncStateStore } from '../db/sync-states';
import type { AccountHandler } from '../middleware/endpoint';
import type { Mailbox } from '../types/provider';
import { createFolderListHandler } from './folders';
import { createMarkReadHandler } from './mark-read';
import { createMessageHandler, createMessageListHandler } from './messages';

export interface ReadOptions {
  folders: Pick<FolderStore, 'get' | 'pageSynced'>;
  messages: Pick<MessageStore, 'page' | 'get' | 'holds' | 'setRead' | 'remove'>;
  syncStates: Pick<SyncStateStore, 'get'>;
  /** The account's mailbox for one request of the UI: a call to Graph is not repeated (3.4). */
  mailbox: (accountId: string) => Pick<Mailbox, 'markRead'>;
}

export interface ReadHandlers {
  /** `GET /api/v1/messages` (4.2). */
  listMessages: AccountHandler;
  /** `GET /api/v1/messages/{id}` (4.6). */
  getMessage: AccountHandler;
  /** `PATCH /api/v1/messages/{id}` (4.4). */
  markRead: AccountHandler;
  /** `GET /api/v1/folders` (4.7). */
  listFolders: AccountHandler;
}

export function createReadHandlers(options: ReadOptions): ReadHandlers {
  return {
    listMessages: createMessageListHandler(options),
    getMessage: createMessageHandler(options),
    markRead: createMarkReadHandler(options),
    listFolders: createFolderListHandler(options),
  };
}
