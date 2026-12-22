/**
 * The sync: what keeps an account's mirror in line with its mailbox (CONTRACT.md section 5).
 */
import type { StoredFolder } from '../db/folders';
import { DELIVERY_CUT_OFF_MS } from '../db/webhook-deliveries';
import { runFolderRound } from './folders';
import { runDeltaRound, setUpFolder } from './messages';
import { handleNotifications } from './notifications';
import type { Notifications } from './notifications';
import { ensureSubscription, renewSubscription } from './subscription';
import { grantHasEnded, timeNow } from './work';
import type { SyncFailure, SyncOptions, Work } from './work';

export type { Notifications } from './notifications';
export type { SyncFailure, SyncMailbox, SyncOptions } from './work';

export type CatchUpResult =
  | {
      status: 'not-run';
      reason: 'reauth-required' | 'not-set-up' | 'not-requested' | 'already-running';
    }
  | { status: 'completed' }
  | { status: 'incomplete'; failures: SyncFailure[] };

export interface Sync {
  setUpMailbox(): Promise<void>;
  /** At a later sign-in (5.11): makes sure the account has a live subscription. */
  repair(): Promise<void>;
  runFolderRound(): Promise<void>;
  /**
   * Handles the items that one delivery of the webhook holds for the account (5.8, 5.9). When it
   * resolves, every item is handled (4.8): its work is done, or a catch-up is requested for it.
   * It returns the steps that failed. It rejects when an item is not handled, which is when the
   * store could not be read or the request for the catch-up could not be written: the row that
   * notes the delivery then has to stay.
   */
  handleNotifications(items: Notifications): Promise<SyncFailure[]>;
  runCatchUp(): Promise<CatchUpResult>;
}

const isInbox = (folder: StoredFolder): boolean => folder.wellKnownName === 'inbox';

/**
 * The look that comes before a catch-up (5.10). A delivery of the webhook whose row is older
 * than any function runs was cut off before its work was done: a catch-up is requested for it,
 * and only then are the rows deleted.
 */
async function lookForCutOffDeliveries(work: Work): Promise<void> {
  const before = new Date(Date.now() - DELIVERY_CUT_OFF_MS).toISOString();
  if (!(await work.deliveries.hasOlderThan(work.accountId, before))) {
    return;
  }
  await work.syncStates.requestCatchUp(work.accountId, timeNow());
  await work.deliveries.removeOlderThan(work.accountId, before);
}

/** Steps 3 and 4 of a catch-up (5.10). Returns the steps that failed. */
async function bringUpToDate(work: Work): Promise<SyncFailure[]> {
  const failures: SyncFailure[] = [];
  try {
    await runFolderRound(work, { partOfCatchUp: true });
  } catch (error) {
    // The folders the store knows are brought up to date all the same.
    failures.push({ step: 'folders', folderId: null, error });
    if (grantHasEnded(error)) {
      return failures;
    }
  }
  const synced = (await work.folders.list(work.accountId)).filter((folder) => folder.synced);
  const inboxFirst = [...synced.filter(isInbox), ...synced.filter((folder) => !isInbox(folder))];
  for (const folder of inboxFirst) {
    try {
      if (folder.initialSyncedAt === null || folder.deltaLink === null) {
        await setUpFolder(work, folder.id);
      } else {
        await runDeltaRound(work, folder.id, folder.deltaLink);
      }
    } catch (error) {
      // A failure in one folder does not stop the others.
      failures.push({ step: 'folder', folderId: folder.id, error });
      if (grantHasEnded(error)) {
        return failures;
      }
    }
  }
  return failures;
}

export function createSync(options: SyncOptions): Sync {
  const work: Work = { ...options, folderSearches: new Map(), subscriptionIsFresh: false };
  const { accountId } = work;
  return {
    async setUpMailbox() {
      await work.syncStates.create(accountId);
      const state = await work.syncStates.get(accountId);
      if (state === null) {
        throw new Error('The sync state of the account could not be created.');
      }
      if (state.initialSyncedAt !== null) {
        return;
      }
      await runFolderRound(work, { partOfCatchUp: false });
      await ensureSubscription(work);
      const folders = await work.folders.list(accountId);
      const inbox = folders.find((folder) => folder.wellKnownName === 'inbox');
      if (inbox === undefined || !inbox.synced) {
        throw new Error('The mailbox has no Inbox that can be synced.');
      }
      await setUpFolder(work, inbox.id);
      await work.syncStates.completeMailboxSetup(accountId, timeNow());
    },

    repair: () => ensureSubscription(work),

    runFolderRound: () => runFolderRound(work, { partOfCatchUp: false }),

    handleNotifications: (items) => handleNotifications(work, items),

    async runCatchUp() {
      // Whatever state the account is in: the request then waits until a catch-up can run.
      await lookForCutOffDeliveries(work);

      const account = await work.accounts.getTokens(accountId);
      if (account?.status === 'reauth_required') {
        return { status: 'not-run', reason: 'reauth-required' };
      }
      const state = await work.syncStates.get(accountId);
      if (account === null || state === null || state.initialSyncedAt === null) {
        return { status: 'not-run', reason: 'not-set-up' };
      }
      if (state.catchUpRequestedAt === null) {
        return { status: 'not-run', reason: 'not-requested' };
      }

      // Step 1: the claim.
      const startedAt = timeNow();
      if (!(await work.syncStates.claimCatchUp(accountId, startedAt))) {
        return { status: 'not-run', reason: 'already-running' };
      }
      let remembered: string | null = null;
      const failures: SyncFailure[] = [];
      try {
        // Step 2. A failure here does not stop the catch-up, unless it is the end of the grant.
        try {
          await renewSubscription(work);
        } catch (error) {
          failures.push({ step: 'subscription', folderId: null, error });
        }
        if (!failures.some((failure) => grantHasEnded(failure.error))) {
          // This comes last in step 2: creating a subscription requests a catch-up, and this
          // one is already the answer. A request made from here on is not this one's to clear.
          remembered = (await work.syncStates.get(accountId))?.catchUpRequestedAt ?? null;
          failures.push(...(await bringUpToDate(work)));
        }
      } finally {
        // Step 5. The store releases the claim only while it is still this catch-up's.
        await work.syncStates.releaseCatchUp(accountId, startedAt);
      }
      if (failures.length > 0) {
        return { status: 'incomplete', failures };
      }
      if (remembered !== null) {
        await work.syncStates.clearCatchUpRequest(accountId, remembered);
      }
      return { status: 'completed' };
    },
  };
}
