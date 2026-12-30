/**
 * The stores of the mirror in memory, for `npm test` (CONTRACT.md 7.2): the sync state, the
 * folders and the messages. They are made together because the three SQL functions of 6.8
 * reach across the three tables, so the stores have to share their rows. The rows have the
 * shape of the tables, and the rules are those of the versions on Supabase.
 */
import type { Message, MessageSummary } from '../types/message';
import { FOLDERS_PER_PAGE } from './folders';
import type {
  FolderPage,
  FolderPageRequest,
  FolderRow,
  FolderStore,
  FolderTree,
  StoredFolder,
} from './folders';
import {
  MESSAGES_PER_CALL,
  MESSAGES_PER_PAGE,
  messageColumns,
  messageOfColumns,
  summaryOfColumns,
} from './messages';
import type {
  MessagePage,
  MessagePageRequest,
  MessagePosition,
  MessageRow,
  MessageStore,
  MirroredMessage,
} from './messages';
import {
  CATCH_UP_CLAIM_MS,
  isSubscriptionId,
  SUBSCRIPTIONS_PER_CALL,
} from './sync-states';
import type {
  NewSubscription,
  StoredSubscription,
  SyncState,
  SyncStateRow,
  SyncStateStore,
} from './sync-states';

export interface InMemoryMirror {
  syncStates: SyncStateStore & {
    /** A copy of every row, for a test that looks at what is stored. */
    rows(): SyncStateRow[];
  };
  folders: FolderStore & { rows(): FolderRow[] };
  messages: MessageStore & { rows(): MessageRow[] };
}

/** Two times are the same moment, however each is spelled. */
const sameMoment = (first: string | null, second: string): boolean =>
  first !== null && Date.parse(first) === Date.parse(second);

/** `updated_at` is the moment of the write, by the store's own clock. */
const timeOfWrite = (): string => new Date().toISOString();

const notLaterThan = (first: string, second: string): boolean =>
  Date.parse(first) <= Date.parse(second);

// The database orders ids as text, byte by byte, and so does this (6.7).
const byId = (first: { id: string }, second: { id: string }): number =>
  first.id < second.id ? -1 : first.id > second.id ? 1 : 0;

// The order of the message list (4.2): the newest first, and among the messages of one moment
// the higher id first.
const newestFirst = (first: MessageRow, second: MessageRow): number => {
  const later = Date.parse(second.received_date_time) - Date.parse(first.received_date_time);
  return later !== 0 ? later : byId(second, first);
};

/** Whether the row comes after the place in the message list. */
const comesAfter = (row: MessageRow, place: MessagePosition): boolean => {
  const received = Date.parse(row.received_date_time);
  const of = Date.parse(place.receivedDateTime);
  return received < of || (received === of && row.id < place.id);
};

const isPageSize = (limit: number, most: number): boolean =>
  Number.isInteger(limit) && limit >= 1 && limit <= most;

const storedFolder = (row: FolderRow): StoredFolder => ({
  id: row.id,
  parentFolderId: row.parent_folder_id,
  displayName: row.display_name,
  isHidden: row.is_hidden,
  wellKnownName: row.well_known_name,
  synced: row.synced,
  syncedFrom: row.synced_from,
  deltaLink: row.delta_link,
  initialSyncedAt: row.initial_synced_at,
  lastDeltaAt: row.last_delta_at,
});

const copyOfMessage = (row: MessageRow): MessageRow => ({
  ...row,
  from_recipient: row.from_recipient === null ? null : { ...row.from_recipient },
  sender: row.sender === null ? null : { ...row.sender },
  to_recipients: row.to_recipients.map((recipient) => ({ ...recipient })),
  cc_recipients: row.cc_recipients.map((recipient) => ({ ...recipient })),
  bcc_recipients: row.bcc_recipients.map((recipient) => ({ ...recipient })),
  reply_to: row.reply_to.map((recipient) => ({ ...recipient })),
  categories: [...row.categories],
});

export function createInMemoryMirror(): InMemoryMirror {
  const syncStates = new Map<string, SyncStateRow>();
  // Both by account first: no method can reach the rows of an account it was not given (6.7).
  const folders = new Map<string, Map<string, FolderRow>>();
  const messages = new Map<string, Map<string, MessageRow>>();

  const foldersOf = (accountId: string): Map<string, FolderRow> => {
    let rows = folders.get(accountId);
    if (rows === undefined) {
      rows = new Map();
      folders.set(accountId, rows);
    }
    return rows;
  };

  const messagesOf = (accountId: string): Map<string, MessageRow> => {
    let rows = messages.get(accountId);
    if (rows === undefined) {
      rows = new Map();
      messages.set(accountId, rows);
    }
    return rows;
  };

  // The foreign key from `messages` to `folders` deletes on cascade (6.1).
  const deleteMessagesOf = (accountId: string, folderId: string): void => {
    const rows = messagesOf(accountId);
    for (const row of [...rows.values()]) {
      if (row.parent_folder_id === folderId) {
        rows.delete(row.id);
      }
    }
  };

  /** What `upsert_messages` does with one message (6.8). */
  const write = (accountId: string, message: Message): void => {
    const rows = messagesOf(accountId);
    const held = rows.get(message.id);
    const olderHeld = held === undefined || notLaterThan(held.fetched_at, message.fetchedAt);
    const folder = foldersOf(accountId).get(message.parentFolderId);
    if (folder === undefined || !folder.synced) {
      if (held !== undefined && olderHeld) {
        rows.delete(message.id);
      }
      return;
    }
    if (olderHeld) {
      rows.set(message.id, { account_id: accountId, ...messageColumns(message) });
    }
  };

  return {
    syncStates: {
      async create(accountId: string): Promise<void> {
        if (syncStates.has(accountId)) {
          return;
        }
        syncStates.set(accountId, {
          account_id: accountId,
          root_folder_id: null,
          folders_delta_link: null,
          initial_synced_at: null,
          catch_up_requested_at: null,
          catch_up_started_at: null,
          subscription_id: null,
          subscription_expires_at: null,
          client_state_hash: null,
          updated_at: timeOfWrite(),
        });
      },

      async get(accountId: string): Promise<SyncState | null> {
        const row = syncStates.get(accountId);
        if (row === undefined) {
          return null;
        }
        return {
          rootFolderId: row.root_folder_id,
          foldersDeltaLink: row.folders_delta_link,
          initialSyncedAt: row.initial_synced_at,
          catchUpRequestedAt: row.catch_up_requested_at,
          catchUpStartedAt: row.catch_up_started_at,
          subscriptionId: row.subscription_id,
          subscriptionExpiresAt: row.subscription_expires_at,
        };
      },

      async completeMailboxSetup(accountId: string, now: string): Promise<void> {
        const row = syncStates.get(accountId);
        if (row === undefined) {
          return;
        }
        row.initial_synced_at = now;
        row.catch_up_requested_at = now;
        row.updated_at = timeOfWrite();
      },

      async requestCatchUp(accountId: string, now: string): Promise<void> {
        const row = syncStates.get(accountId);
        if (row === undefined) {
          return;
        }
        row.catch_up_requested_at = now;
        row.updated_at = timeOfWrite();
      },

      async claimCatchUp(accountId: string, now: string): Promise<boolean> {
        const row = syncStates.get(accountId);
        if (row === undefined) {
          return false;
        }
        const started = row.catch_up_started_at;
        if (started !== null && Date.parse(started) >= Date.parse(now) - CATCH_UP_CLAIM_MS) {
          return false;
        }
        row.catch_up_started_at = now;
        row.updated_at = timeOfWrite();
        return true;
      },

      async releaseCatchUp(accountId: string, startedAt: string): Promise<void> {
        const row = syncStates.get(accountId);
        if (row === undefined || !sameMoment(row.catch_up_started_at, startedAt)) {
          return;
        }
        row.catch_up_started_at = null;
        row.updated_at = timeOfWrite();
      },

      async clearCatchUpRequest(accountId: string, requestedAt: string): Promise<void> {
        const row = syncStates.get(accountId);
        if (row === undefined || !sameMoment(row.catch_up_requested_at, requestedAt)) {
          return;
        }
        row.catch_up_requested_at = null;
        row.updated_at = timeOfWrite();
      },

      async findSubscriptions(subscriptionIds: string[]): Promise<StoredSubscription[]> {
        if (subscriptionIds.length > SUBSCRIPTIONS_PER_CALL) {
          throw new Error(`One call looks for at most ${SUBSCRIPTIONS_PER_CALL} subscriptions.`);
        }
        if (!subscriptionIds.every(isSubscriptionId)) {
          throw new Error('What was to be looked for has not the form of a subscription id.');
        }
        const wanted = new Set(subscriptionIds);
        const found: StoredSubscription[] = [];
        for (const row of syncStates.values()) {
          if (row.subscription_id !== null && wanted.has(row.subscription_id)) {
            found.push({
              subscriptionId: row.subscription_id,
              accountId: row.account_id,
              clientStateHash: row.client_state_hash,
            });
          }
        }
        return found;
      },

      async storeSubscription(accountId: string, subscription: NewSubscription): Promise<boolean> {
        if (!isSubscriptionId(subscription.subscriptionId)) {
          throw new Error('What was to be stored has not the form of a subscription id.');
        }
        const row = syncStates.get(accountId);
        if (row === undefined) {
          return false;
        }
        const held = row.subscription_id;
        if (held !== null && !subscription.replaces.includes(held)) {
          return false;
        }
        // The column is unique (6.6).
        for (const other of syncStates.values()) {
          if (other !== row && other.subscription_id === subscription.subscriptionId) {
            throw new Error('Another account holds this subscription already.');
          }
        }
        row.subscription_id = subscription.subscriptionId;
        row.subscription_expires_at = subscription.expiresAt;
        row.client_state_hash = subscription.clientStateHash;
        if (row.initial_synced_at !== null) {
          row.catch_up_requested_at = subscription.now;
        }
        row.updated_at = timeOfWrite();
        return true;
      },

      async storeSubscriptionExpiry(
        accountId: string,
        subscriptionId: string,
        expiresAt: string,
      ): Promise<void> {
        const row = syncStates.get(accountId);
        if (row === undefined || row.subscription_id !== subscriptionId) {
          return;
        }
        row.subscription_expires_at = expiresAt;
        row.updated_at = timeOfWrite();
      },

      async clearSubscription(accountId: string, subscriptionId: string): Promise<void> {
        const row = syncStates.get(accountId);
        if (row === undefined || row.subscription_id !== subscriptionId) {
          return;
        }
        row.subscription_id = null;
        row.subscription_expires_at = null;
        row.client_state_hash = null;
        row.updated_at = timeOfWrite();
      },

      rows(): SyncStateRow[] {
        return [...syncStates.values()].map((row) => ({ ...row }));
      },
    },

    folders: {
      async list(accountId: string): Promise<StoredFolder[]> {
        return [...foldersOf(accountId).values()].sort(byId).map(storedFolder);
      },

      async get(accountId: string, folderId: string): Promise<StoredFolder | null> {
        const row = foldersOf(accountId).get(folderId);
        return row === undefined ? null : storedFolder(row);
      },

      async pageSynced(accountId: string, request: FolderPageRequest): Promise<FolderPage> {
        if (!isPageSize(request.limit, FOLDERS_PER_PAGE)) {
          throw new Error(`A page of the folder list holds 1 to ${FOLDERS_PER_PAGE} folders.`);
        }
        const { afterId, limit } = request;
        const listed = [...foldersOf(accountId).values()]
          .filter((row) => row.synced && (afterId === null || row.id > afterId))
          .sort(byId);
        return {
          folders: listed.slice(0, limit).map((row) => storedFolder(row)),
          more: listed.length > limit,
        };
      },

      // `store_folder_tree` (6.8).
      async storeTree(accountId: string, tree: FolderTree): Promise<boolean> {
        const state = syncStates.get(accountId);
        if (state === undefined || state.folders_delta_link !== tree.oldLink) {
          return false;
        }
        const now = timeOfWrite();
        const rows = foldersOf(accountId);
        const inTree = new Set(tree.folders.map((folder) => folder.id));
        for (const id of [...rows.keys()]) {
          if (!inTree.has(id)) {
            rows.delete(id);
            deleteMessagesOf(accountId, id);
          }
        }
        for (const folder of tree.folders) {
          const held = folder.synced ? rows.get(folder.id) : undefined;
          rows.set(folder.id, {
            id: folder.id,
            account_id: accountId,
            parent_folder_id: folder.parentFolderId,
            display_name: folder.displayName,
            is_hidden: folder.isHidden,
            well_known_name: folder.wellKnownName,
            synced: folder.synced,
            // A synced folder keeps these four. A folder that is not synced loses them.
            synced_from: held?.synced_from ?? null,
            delta_link: held?.delta_link ?? null,
            initial_synced_at: held?.initial_synced_at ?? null,
            last_delta_at: held?.last_delta_at ?? null,
            updated_at: now,
          });
          if (!folder.synced) {
            deleteMessagesOf(accountId, folder.id);
          }
        }
        state.root_folder_id = tree.rootFolderId;
        state.folders_delta_link = tree.newLink;
        state.updated_at = now;
        return true;
      },

      async beginSetup(
        accountId: string,
        folderId: string,
        setup: { syncedFrom: string },
      ): Promise<boolean> {
        const row = foldersOf(accountId).get(folderId);
        if (row === undefined || !row.synced || row.initial_synced_at !== null) {
          return false;
        }
        row.synced_from = setup.syncedFrom;
        row.updated_at = timeOfWrite();
        return true;
      },

      async completeSetup(
        accountId: string,
        folderId: string,
        setup: { syncedFrom: string; deltaLink: string; now: string },
      ): Promise<boolean> {
        const row = foldersOf(accountId).get(folderId);
        if (row === undefined || !row.synced || !sameMoment(row.synced_from, setup.syncedFrom)) {
          return false;
        }
        row.delta_link = setup.deltaLink;
        row.initial_synced_at = setup.now;
        row.updated_at = timeOfWrite();
        return true;
      },

      async storeDeltaLink(
        accountId: string,
        folderId: string,
        round: { previousLink: string; deltaLink: string; now: string },
      ): Promise<boolean> {
        const row = foldersOf(accountId).get(folderId);
        if (row === undefined || row.delta_link !== round.previousLink) {
          return false;
        }
        row.delta_link = round.deltaLink;
        row.last_delta_at = round.now;
        row.updated_at = timeOfWrite();
        return true;
      },

      async remove(accountId: string, folderId: string): Promise<void> {
        if (foldersOf(accountId).delete(folderId)) {
          deleteMessagesOf(accountId, folderId);
        }
      },

      rows(): FolderRow[] {
        return [...folders.values()].flatMap((rows) =>
          [...rows.values()].sort(byId).map((row) => ({ ...row })),
        );
      },
    },

    messages: {
      // `upsert_messages` (6.8). In memory nothing limits the size of one call.
      async upsert(accountId: string, given: Message[]): Promise<void> {
        for (const message of given) {
          write(accountId, message);
        }
      },

      // `replace_folder_messages` (6.8).
      async replaceFolder(
        accountId: string,
        folderId: string,
        replacement: { syncedFrom: string; messages: Message[] },
      ): Promise<void> {
        if (replacement.messages.length > MESSAGES_PER_CALL) {
          throw new Error(`A folder is replaced by at most ${MESSAGES_PER_CALL} messages.`);
        }
        const given = new Set(replacement.messages.map((message) => message.id));
        const rows = messagesOf(accountId);
        for (const row of [...rows.values()]) {
          if (row.parent_folder_id === folderId && !given.has(row.id)) {
            rows.delete(row.id);
          }
        }
        for (const message of replacement.messages) {
          write(accountId, message);
        }
        const folder = foldersOf(accountId).get(folderId);
        if (folder !== undefined) {
          folder.synced_from = replacement.syncedFrom;
          folder.updated_at = timeOfWrite();
        }
      },

      async remove(accountId: string, messageId: string, requestedAt: string): Promise<void> {
        const rows = messagesOf(accountId);
        const held = rows.get(messageId);
        if (held !== undefined && notLaterThan(held.fetched_at, requestedAt)) {
          rows.delete(messageId);
        }
      },

      async holds(accountId: string, messageId: string): Promise<boolean> {
        return messagesOf(accountId).has(messageId);
      },

      async listFolder(accountId: string, folderId: string): Promise<MirroredMessage[]> {
        return [...messagesOf(accountId).values()]
          .filter((row) => row.parent_folder_id === folderId)
          .sort(byId)
          .map((row) => ({
            id: row.id,
            isRead: row.is_read,
            lastModifiedDateTime: row.last_modified_date_time,
          }));
      },

      async page(accountId: string, request: MessagePageRequest): Promise<MessagePage> {
        if (!isPageSize(request.limit, MESSAGES_PER_PAGE)) {
          throw new Error(`A page of the message list holds 1 to ${MESSAGES_PER_PAGE} messages.`);
        }
        const { folderId, after, limit } = request;
        const listed = [...messagesOf(accountId).values()]
          .filter((row) => folderId === null || row.parent_folder_id === folderId)
          .filter((row) => after === null || comesAfter(row, after))
          .sort(newestFirst);
        return {
          messages: listed.slice(0, limit).map((row) => summaryOfColumns(row)),
          more: listed.length > limit,
        };
      },

      async get(accountId: string, messageId: string): Promise<Message | null> {
        const row = messagesOf(accountId).get(messageId);
        return row === undefined ? null : messageOfColumns(row);
      },

      async setRead(
        accountId: string,
        messageId: string,
        confirmed: { isRead: boolean; requestedAt: string },
      ): Promise<MessageSummary | null> {
        const row = messagesOf(accountId).get(messageId);
        if (row === undefined) {
          return null;
        }
        if (notLaterThan(row.fetched_at, confirmed.requestedAt)) {
          row.is_read = confirmed.isRead;
          row.fetched_at = confirmed.requestedAt;
        }
        return summaryOfColumns(row);
      },

      rows(): MessageRow[] {
        return [...messages.values()].flatMap((rows) =>
          [...rows.values()].sort(byId).map(copyOfMessage),
        );
      },
    },
  };
}
