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
import { createInMemoryWebhookDeliveries } from '../../src/db/webhook-deliveries.memory';
import type { InMemoryWebhookDeliveries } from '../../src/db/webhook-deliveries.memory';
import { createSync } from '../../src/sync';
import type { Notifications, Sync } from '../../src/sync';
import type { MailboxOptions } from '../../src/types/provider';
import type { FakeGraph } from './fake-graph';
import { createGraphWorld } from './graph-world';
import type { GraphWorld } from './graph-world';

export interface SyncWorld extends GraphWorld {
  mirror: InMemoryMirror;
  /** The deliveries that the webhook has noted and not finished yet (4.8). */
  deliveries: InMemoryWebhookDeliveries;
  /** The sync for a new unit of work (3.3). It is background work unless the test says otherwise. */
  sync(mode?: MailboxOptions['mode']): Sync;
}

/** Two worlds can share their stores: two accounts, each with a mailbox of its own. */
export async function createSyncWorld(
  mirror: InMemoryMirror = createInMemoryMirror(),
  deliveries: InMemoryWebhookDeliveries = createInMemoryWebhookDeliveries(),
): Promise<SyncWorld> {
  const world = await createGraphWorld();
  return {
    ...world,
    mirror,
    deliveries,
    sync: (mode = 'background') =>
      createSync({
        accountId: world.accountId,
        mailbox: world.mailbox(mode),
        accounts: world.accounts,
        syncStates: mirror.syncStates,
        folders: mirror.folders,
        messages: mirror.messages,
        deliveries,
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

/** The first sign-in of the world's account, and the catch-up that follows it (5.3). */
export async function signInAndCatchUp(world: SyncWorld): Promise<void> {
  await world.sync().setUpMailbox();
  expect(await world.sync().runCatchUp()).toEqual({ status: 'completed' });
}

/** The id of the subscription that the store holds for the account. */
export function storedSubscription(look: SyncLook): string {
  const id = look.state().subscription_id;
  if (id === null) {
    throw new Error('The account has no subscription in the store.');
  }
  return id;
}

/** Microsoft no longer honours the account's grant, and the engine knows it (3.3). */
export async function needNewSignIn(world: SyncWorld): Promise<void> {
  const stored = await world.accounts.getTokens(world.accountId);
  if (stored === null) {
    throw new Error('The account is not in the store.');
  }
  expect(await world.accounts.markReauthRequired(world.accountId, stored.updatedAt)).toBe(true);
}

/** What a delivery holds for an account when all its items name messages that changed (5.8). */
export const changed = (...messageIds: string[]): Notifications => ({
  messageIds,
  unreadable: 0,
  reauthorizationRequired: false,
  removedSubscriptionId: null,
  missed: false,
});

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

/** How many seconds of the faked clock a piece of work gets before a test gives it up. */
const LONGEST_WORK_S = 600;

/**
 * Under fake timers: lets the faked clock run until the work has ended. The work may wait for
 * timers of that clock and for promises. What takes real time, as a file, a thread or the
 * network does, is not waited for: the clock runs ahead of it.
 *
 * It gives up in three cases, so that a failure ends a run and does not hang it:
 *
 * - The test that waits is over. Jest does not end the body of a test that ran out of its time,
 *   and that body would go on turning the clock of the tests that follow it. `test` is the test
 *   that waits: the one that runs at the call, unless the caller knows better.
 * - The work has not ended after ten minutes of the faked clock.
 * - The clock is not faked, or no longer. Jest then lets no time pass and returns at once, and
 *   a loop of such turns would never let anything else run. A turn in which the clock was set
 *   back, as `jest.setSystemTime` can do, is taken for this case as well.
 *
 * It looks between two turns of the clock, a second each, and cannot give up inside one. A
 * timer that fires again and again without the clock getting on, as an interval of 0
 * milliseconds does, keeps a turn from ending, and the run with it. Such a turn ends only when
 * the timers of the clock are cleared, which a test file can do in an `afterEach`.
 */
export async function throughTheWaits<T>(
  work: Promise<T>,
  test: string | undefined = expect.getState().currentTestName,
): Promise<T> {
  let over = false;
  const end = (): void => {
    over = true;
  };
  work.then(end, end);
  for (let seconds = 0; !over; seconds += 1) {
    if (expect.getState().currentTestName !== test) {
      throw new Error('The test that waited for this work is over, and the work has not ended.');
    }
    if (seconds === LONGEST_WORK_S) {
      throw new Error(
        'The work did not end in ten minutes of the faked clock. ' +
          'It may wait for something that this clock does not drive.',
      );
    }
    // The clock that Jest drives, whether `Date` is faked with it or not.
    const before = jest.now();
    await jest.advanceTimersByTimeAsync(1_000);
    // More than a second is in order: another wait may be turning the same clock.
    if (jest.now() - before < 1_000) {
      throw new Error('The clock is not faked: no time passed while the work was waited for.');
    }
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
