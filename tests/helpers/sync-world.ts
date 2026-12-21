/**
 * What a test of the sync starts from: the world of the mailbox tests (Microsoft and Graph faked
 * at the HTTP boundary, one account signed in), the stores of the mirror in memory, and the sync
 * for a unit of work. Nothing here uses a network or a database.
 */
import type { FolderRow } from '../../src/db/folders';
import type { MessageRow } from '../../src/db/messages';
import { createInMemoryMirror } from '../../src/db/mirror.memory';
import type { InMemoryMirror } from '../../src/db/mirror.memory';
import type { SyncStateRow } from '../../src/db/sync-states';
import { createSync } from '../../src/sync';
import type { Sync } from '../../src/sync';
import type { MailboxOptions } from '../../src/types/provider';
import type { FakeGraph } from './fake-graph';
import { createGraphWorld } from './graph-world';
import type { GraphWorld } from './graph-world';

export interface SyncWorld extends GraphWorld {
  mirror: InMemoryMirror;
  /** The sync for a new unit of work (3.3). It is background work unless the test says otherwise. */
  sync(mode?: MailboxOptions['mode']): Sync;
}

/** Two worlds can share one mirror: two accounts, each with a mailbox of its own. */
export async function createSyncWorld(
  mirror: InMemoryMirror = createInMemoryMirror(),
): Promise<SyncWorld> {
  const world = await createGraphWorld();
  return {
    ...world,
    mirror,
    sync: (mode = 'background') =>
      createSync({
        accountId: world.accountId,
        mailbox: world.mailbox(mode),
        accounts: world.accounts,
        syncStates: mirror.syncStates,
        folders: mirror.folders,
        messages: mirror.messages,
      }),
  };
}

/** What a test looks at in the stores, for the account of one world. */
export interface SyncLook {
  /** The row of one message, if the mirror holds it. */
  row(id: string): MessageRow | undefined;
  /** The ids of the messages in the mirror, ordered by id. */
  mirrored(): string[];
  /** The ids of the messages the mirror holds in one folder, ordered by id. */
  mirroredIn(folderId: string): string[];
  folder(id: string): FolderRow;
  /** The ids of the folders in the store, ordered by id. */
  folders(): string[];
  state(): SyncStateRow;
}

export function lookInto(world: SyncWorld): SyncLook {
  const { mirror, accountId } = world;
  const messages = (): MessageRow[] =>
    mirror.messages.rows().filter((row) => row.account_id === accountId);
  const folders = (): FolderRow[] =>
    mirror.folders.rows().filter((row) => row.account_id === accountId);
  return {
    row: (id) => messages().find((row) => row.id === id),
    mirrored: () => messages().map((row) => row.id),
    mirroredIn: (folderId) =>
      messages()
        .filter((row) => row.parent_folder_id === folderId)
        .map((row) => row.id),
    folder: (id) => {
      const row = folders().find((one) => one.id === id);
      if (row === undefined) {
        throw new Error(`The store holds no folder ${id}.`);
      }
      return row;
    },
    folders: () => folders().map((row) => row.id),
    state: () => {
      const row = mirror.syncStates.rows().find((one) => one.account_id === accountId);
      if (row === undefined) {
        throw new Error('The account has no sync state.');
      }
      return row;
    },
  };
}

/** Real time that passes, for a test that needs two moments apart. */
export const pause = (milliseconds: number): Promise<void> =>
  new Promise((resolve) => {
    setTimeout(resolve, milliseconds);
  });

/** The failure a piece of work ends with. */
export async function failureOf(work: Promise<unknown>): Promise<unknown> {
  try {
    await work;
  } catch (error) {
    return error;
  }
  throw new Error('Expected a failure, and there was none.');
}

/** Under fake timers: lets the time pass until the work has ended, whatever it waits for. */
export async function throughTheWaits<T>(work: Promise<T>): Promise<T> {
  let over = false;
  const end = (): void => {
    over = true;
  };
  work.then(end, end);
  while (!over) {
    await jest.advanceTimersByTimeAsync(1_000);
  }
  return work;
}

const FIRST_MAIL = Date.parse('2026-12-01T00:00:00Z');

/** When the message with this number was received: one a minute, a higher number is newer. */
export const receivedAt = (number: number): string =>
  new Date(FIRST_MAIL + number * 60_000).toISOString().replace('.000Z', 'Z');

/**
 * Puts messages into a folder, numbered from `first` on. Returns their ids, the oldest first.
 * An id says where the message arrived and which number it has.
 */
export function addMail(graph: FakeGraph, folderId: string, count: number, first = 1): string[] {
  const ids: string[] = [];
  for (let number = first; number < first + count; number += 1) {
    ids.push(
      graph.addMessage(folderId, {
        id: `${folderId}-mail-${String(number).padStart(4, '0')}`,
        receivedDateTime: receivedAt(number),
      }),
    );
  }
  return ids;
}

/** The folders whose newest messages were asked for (5.6, step 1), from the request `from` on. */
export const firstLoads = (graph: FakeGraph, from = 0): string[] =>
  graph.requests
    .slice(from)
    .filter((request) => /^\/v1\.0\/me\/mailFolders\/[^/]+\/messages$/.test(request.path))
    .map((request) => decodeURIComponent(request.path.split('/')[4] ?? ''));

/** The messages that were fetched one by one (5.7, step 1), from the request `from` on. */
export const messageFetches = (graph: FakeGraph, from = 0): string[] =>
  graph.requests
    .slice(from)
    .filter((request) => /^\/v1\.0\/me\/messages\/[^/]+$/.test(request.path))
    .map((request) => decodeURIComponent(request.path.split('/')[4] ?? ''));

/** How often the changes to the folder tree were asked for (5.5), from the request `from` on. */
export const folderListings = (graph: FakeGraph, from = 0): number =>
  graph.requests.slice(from).filter((request) => request.path === '/v1.0/me/mailFolders/delta')
    .length;
