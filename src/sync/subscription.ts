/**
 * The subscription of an account (CONTRACT.md 5.4): the one thing that makes Microsoft tell the
 * engine about changes in the mailbox. It is created in mailbox setup (5.3), kept or created at
 * a later sign-in (5.11), and renewed by a catch-up (5.10) and by the daily run (5.13).
 */
import { createHash, randomBytes } from 'node:crypto';

import { grantHasEnded, timeNow } from './work';
import type { SubscriptionOutcome, Work } from './work';

const sha256 = (text: string): string => createHash('sha256').update(text).digest('hex');

/** Times are compared as moments: Graph writes more digits of a second than the engine does. */
const isAhead = (moment: string | null): boolean =>
  moment !== null && Date.parse(moment) > Date.now();

/** How often a new subscription is offered to the store while other work keeps storing its own. */
const STORE_ATTEMPTS = 3;

/** Deletes a subscription at Graph that the account does not need. That it stays is no failure. */
async function stopQuietly(work: Work, watchId: string): Promise<void> {
  try {
    await work.mailbox.stopWatch(watchId);
  } catch (error) {
    if (grantHasEnded(error)) {
      throw error;
    }
    // A subscription that is left over delivers items that the webhook drops, and the next
    // creation deletes it.
  }
}

/**
 * Takes the subscriptions that this unit of work deleted at Graph out of the store once more,
 * after the creation has failed, wherever it failed. Whatever else the store names by then
 * stays, the unit's own new one included. Each is tried, whatever the store answers for
 * another, and no failure of the store leaves this function: the failure that led here is the
 * one to report. A store that stays down fails the caller's next write.
 */
async function clearDeleted(work: Work, deleted: string[]): Promise<void> {
  for (const id of deleted) {
    try {
      await work.syncStates.clearSubscription(work.accountId, id);
    } catch {
      // The next one is tried all the same.
    }
  }
}

/**
 * Creates a subscription and stores it. `gone` names the subscriptions of the account that
 * Graph no longer has, as far as the caller knows: the new one may take their place in the
 * store.
 */
async function createSubscription(work: Work, gone: string[]): Promise<void> {
  const { accountId } = work;
  // 32 random bytes. Graph repeats them in every notification. The engine keeps their hash.
  const secret = randomBytes(32).toString('hex');
  const replaces = [...gone];
  /** The subscriptions that this unit of work has deleted at Graph to make room for its own. */
  const deleted: string[] = [];

  try {
    let created = await work.mailbox.createWatch({ secret });
    if (created.status === 'already-exists') {
      // Graph already has a subscription with the same change types and resource.
      for (const watch of await work.mailbox.listWatches()) {
        await work.mailbox.stopWatch(watch.id);
        deleted.push(watch.id);
        // The store must not go on naming it, not even until the new one is stored: were the
        // work cut off before that, the next sign-in would keep a dead id whose expiry is still
        // ahead.
        await work.syncStates.clearSubscription(accountId, watch.id);
      }
      replaces.push(...deleted);
      created = await work.mailbox.createWatch({ secret });
      if (created.status === 'already-exists') {
        throw new Error('Graph still has a subscription after every one it listed was deleted.');
      }
    }
    const { watch } = created;

    for (let attempt = 0; attempt < STORE_ATTEMPTS; attempt += 1) {
      const stored = await work.syncStates.storeSubscription(accountId, {
        subscriptionId: watch.id,
        expiresAt: watch.expiresAt,
        clientStateHash: sha256(secret),
        replaces,
        now: timeNow(),
      });
      if (stored) {
        work.freshSubscription = 'created';
        return;
      }

      // Other work stored a subscription of the account in the meantime. Graph holds one of the
      // two: the stored one, and then this one has been deleted to make room for it, or this
      // one, and then the stored one was deleted before this one could be created. Deleting
      // this one unasked could therefore delete the only one there is. Graph is asked instead.
      const state = await work.syncStates.get(accountId);
      if (state === null) {
        throw new Error('The account has no sync state.');
      }
      const held = state.subscriptionId;
      if (held === null) {
        continue;
      }
      const other = await work.mailbox.renewWatch(held);
      if (other.status === 'renewed') {
        await work.syncStates.storeSubscriptionExpiry(accountId, held, other.watch.expiresAt);
        // The account had no live one when this work began, and the one it holds now was
        // created since, by other work.
        work.freshSubscription = 'created';
        await stopQuietly(work, watch.id);
        return;
      }
      replaces.push(held);
    }
    throw new Error('The stored subscription changed again and again while a new one was stored.');
  } catch (error) {
    // The creation ends here in a failure. Other work may have stored one of the deleted ones
    // since: it had it from Graph before the deletion. And the store may have failed to take
    // one out right after its deletion. Either way the store must not go on naming one that
    // is gone: with none stored the next sign-in creates one, and it would keep a stored one
    // whose expiry is still ahead.
    await clearDeleted(work, deleted);
    throw error;
  }
}

/** The account's sync state, which every routine here starts from. */
async function stateOf(work: Work): Promise<{ id: string | null; live: boolean }> {
  const state = await work.syncStates.get(work.accountId);
  if (state === null) {
    throw new Error('The account has no sync state.');
  }
  return {
    id: state.subscriptionId,
    live: state.subscriptionId !== null && isAhead(state.subscriptionExpiresAt),
  };
}

/**
 * Makes sure the account has a live subscription (5.4): one that is stored and has not run out
 * is kept, and nothing is sent to Graph for it. Otherwise one is created.
 */
export async function ensureSubscription(work: Work): Promise<void> {
  const { id, live } = await stateOf(work);
  if (live) {
    return;
  }
  await createSubscription(work, id === null ? [] : [id]);
}

/**
 * Takes a subscription that Graph no longer has out of the store, and makes sure the account
 * has a live one. The store is cleared first: a dead id whose expiry is still ahead would be
 * kept by the next sign-in if the creation failed. And a subscription that other work has
 * stored in the meantime is kept: a creation would meet it at Graph and delete it.
 */
export async function replaceSubscription(work: Work, goneId: string): Promise<void> {
  await work.syncStates.clearSubscription(work.accountId, goneId);
  await ensureSubscription(work);
}

/**
 * Step 1 of the daily run and step 2 of a catch-up (5.13, 5.10): renews the subscription, or
 * creates the one that is missing. The renewal is left out when this unit of work has renewed
 * or created the subscription already. The store is read all the same: what this unit of work
 * did spares a renewal and never a subscription, because other work may have deleted the one it
 * made, and failed before it had a new one.
 *
 * It returns what was done, for the counts of the daily run (5.13): the stored subscription was
 * extended, or the account got one that was created anew. When the renewal is left out, that
 * is what this unit of work did before.
 */
export async function renewSubscription(work: Work): Promise<SubscriptionOutcome> {
  const { id, live } = await stateOf(work);
  if (id === null || !live) {
    await createSubscription(work, id === null ? [] : [id]);
    return 'created';
  }
  if (work.freshSubscription !== null) {
    return work.freshSubscription;
  }
  const renewed = await work.mailbox.renewWatch(id);
  if (renewed.status === 'gone') {
    await replaceSubscription(work, id);
    return 'created';
  }
  await work.syncStates.storeSubscriptionExpiry(work.accountId, id, renewed.watch.expiresAt);
  work.freshSubscription = 'renewed';
  return 'renewed';
}
