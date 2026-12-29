/**
 * The sync: what keeps an account's mirror in line with its mailbox (CONTRACT.md section 5).
 */
import type { StoredFolder } from '../db/folders';
import type { SyncState } from '../db/sync-states';
import { DELIVERY_CUT_OFF_MS } from '../db/webhook-deliveries';
import { runFolderRound } from './folders';
import { runDeltaRound, setUpFolder } from './messages';
import { handleNotifications } from './notifications';
import type { Notifications } from './notifications';
import { ensureSubscription, renewSubscription } from './subscription';
import { grantHasEnded, timeNow } from './work';
import type { SubscriptionOutcome, SyncFailure, SyncOptions, Work } from './work';

export type { Notifications } from './notifications';
export type { SyncFailure, SyncMailbox, SyncOptions } from './work';

export type CatchUpResult =
  | {
      status: 'not-run';
      reason: 'reauth-required' | 'not-set-up' | 'not-requested' | 'already-running';
    }
  | { status: 'completed' }
  | { status: 'incomplete'; failures: SyncFailure[] };

/**
 * What the daily run did for one account (5.13). The run counts every account under exactly one
 * of its four counts, and this says which.
 */
export type DailyResult =
  // The account needs a new sign-in, or its mailbox setup has not completed.
  | { status: 'skipped'; reason: 'reauth-required' | 'not-set-up' }
  // The subscription was extended, and everything else succeeded.
  | { status: 'renewed' }
  // The subscription was created anew, and everything else succeeded.
  | { status: 'recreated' }
  // Any step failed.
  | { status: 'failed'; failures: SyncFailure[] };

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
  /**
   * What the daily run does for the account (5.13). Step 1: it renews the subscription, or
   * creates one. Step 2: it runs the catch-up that is requested, or else a folder round and the
   * catch-up that this round requests. An account that needs a new sign-in, or whose mailbox
   * setup has not completed, is skipped. When it is found so at the start, nothing is sent for
   * it and nothing is written. When other work marks it between the two steps, it counts as
   * skipped all the same, as long as nothing of this work has failed, although step 1 was done
   * for it. It rejects only when the store cannot say at the start whether the account is one
   * of those.
   */
  runDailySteps(): Promise<DailyResult>;
}

const isInbox = (folder: StoredFolder): boolean => folder.wellKnownName === 'inbox';

/** Whether work can be done for the account now, and its sync state when it can. */
type Standing =
  | { ready: false; reason: 'reauth-required' | 'not-set-up' }
  | { ready: true; state: SyncState };

/**
 * What a catch-up and the daily run ask before they do anything for an account (5.10, 5.13):
 * that it does not need a new sign-in, and that its mailbox setup has completed. An account
 * that the store does not know has no mailbox that is set up.
 */
async function standingOf(work: Work): Promise<Standing> {
  const account = await work.accounts.getTokens(work.accountId);
  if (account?.status === 'reauth_required') {
    return { ready: false, reason: 'reauth-required' };
  }
  const state = await work.syncStates.get(work.accountId);
  if (account === null || state === null || state.initialSyncedAt === null) {
    return { ready: false, reason: 'not-set-up' };
  }
  return { ready: true, state };
}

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

/** A catch-up (5.10): it runs when one is requested and the account is in a state for it. */
async function runCatchUp(work: Work): Promise<CatchUpResult> {
  const { accountId } = work;
  // Whatever state the account is in: the request then waits until a catch-up can run.
  await lookForCutOffDeliveries(work);

  const standing = await standingOf(work);
  if (!standing.ready) {
    return { status: 'not-run', reason: standing.reason };
  }
  if (standing.state.catchUpRequestedAt === null) {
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
}

/** The two steps of the daily run for one account (5.13). */
async function runDailySteps(work: Work): Promise<DailyResult> {
  // The accounts that the run skips. Nothing is done for them, not even the look for deliveries
  // that were cut off: that look comes before a catch-up (5.10), and the next sign-in has one.
  const standing = await standingOf(work);
  if (!standing.ready) {
    return { status: 'skipped', reason: standing.reason };
  }
  const failures: SyncFailure[] = [];

  // Step 1: the subscription. That it failed does not keep the folders from being refreshed:
  // a change to them has to show up at the next daily run at the latest (5.5). Only the end of
  // the grant ends the work, because every further request would fail the same way.
  let subscription: SubscriptionOutcome | null = null;
  try {
    subscription = await renewSubscription(work);
  } catch (error) {
    failures.push({ step: 'subscription', folderId: null, error });
    if (grantHasEnded(error)) {
      return { status: 'failed', failures };
    }
  }

  // Step 2: folders and gaps. A catch-up leaves its own renewal out when step 1 has renewed or
  // created the subscription (5.10, step 2). After a step 1 that failed it tries the renewal
  // once more, and what it meets is reported as well.
  try {
    let catchUp = await runCatchUp(work);
    if (catchUp.status === 'not-run' && catchUp.reason === 'not-requested') {
      let refreshed = true;
      try {
        await runFolderRound(work, { partOfCatchUp: false });
      } catch (error) {
        failures.push({ step: 'folders', folderId: null, error });
        refreshed = false;
      }
      if (refreshed) {
        // The round requests a catch-up when a folder that is synced is not loaded yet (5.5).
        catchUp = await runCatchUp(work);
      }
    }
    if (catchUp.status === 'incomplete') {
      failures.push(...catchUp.failures);
    } else if (catchUp.status === 'not-run' && failures.length === 0) {
      // Other work has found in the meantime that the account needs a new sign-in, or the
      // account is gone. It counts as skipped, although step 1 was done for it: nothing of this
      // work has failed. A catch-up that other work is running is left to that work, and is no
      // failure of this run.
      if (catchUp.reason === 'reauth-required' || catchUp.reason === 'not-set-up') {
        return { status: 'skipped', reason: catchUp.reason };
      }
    }
  } catch (error) {
    // The store failed where no single step of the catch-up can be named. What step 1 has
    // found is reported with it. What the catch-up had found in its own steps by then is not:
    // a catch-up that had begun stays requested, and the next one meets the same steps.
    failures.push({ step: 'catch-up', folderId: null, error });
  }

  if (failures.length > 0) {
    return { status: 'failed', failures };
  }
  // Created anew in step 1, or by the catch-up of step 2: other work can take the subscription
  // that step 1 extended out of the store before the catch-up looks at it.
  const created = subscription === 'created' || work.freshSubscription === 'created';
  return { status: created ? 'recreated' : 'renewed' };
}

export function createSync(options: SyncOptions): Sync {
  const work: Work = { ...options, folderSearches: new Map(), freshSubscription: null };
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

    runCatchUp: () => runCatchUp(work),

    runDailySteps: () => runDailySteps(work),
  };
}
