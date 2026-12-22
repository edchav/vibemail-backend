/**
 * What one delivery of the webhook holds for an account, and what the sync does with it
 * (CONTRACT.md 5.8, 5.9). The webhook reads Graph's items, checks them and sorts them by
 * account (4.8). What reaches the sync is in the engine's own words: the ids of the messages
 * that changed, and the lifecycle events that came.
 */
import { applyAll } from './messages';
import { renewSubscription, replaceSubscription } from './subscription';
import { grantHasEnded, timeNow } from './work';
import type { SyncFailure, Work } from './work';

export interface Notifications {
  /** The messages that change notifications named (5.8). One message can be named more than once. */
  messageIds: string[];
  /**
   * How many change notifications named no message. Each counts as a message that could not be
   * fetched (5.7, step 7): something changed, and only a catch-up can find out what.
   */
  unreadable: number;
  /** A `reauthorizationRequired` event came (5.9). */
  reauthorizationRequired: boolean;
  /** The subscription that a `subscriptionRemoved` event says Graph has removed, or null. */
  removedSubscriptionId: string | null;
  /** A `missed` event came: Graph could not deliver some notifications. */
  missed: boolean;
}

const holdsNothing = (items: Notifications): boolean =>
  items.messageIds.length === 0 &&
  items.unreadable === 0 &&
  !items.reauthorizationRequired &&
  items.removedSubscriptionId === null &&
  !items.missed;

/**
 * Handles the items of one delivery for the account: the lifecycle events first, because they
 * are about the subscription that every later notification depends on, then the messages. The
 * catch-up that this work requests is the caller's to run, after it has deleted the row that
 * notes the delivery (4.8, step 5).
 *
 * It resolves with the steps that failed once every item is handled: its work is done, or a
 * catch-up is requested for it. It rejects when an item is not handled, which is when the store
 * could not be read or the request for the catch-up could not be written.
 */
export async function handleNotifications(
  work: Work,
  items: Notifications,
): Promise<SyncFailure[]> {
  const { accountId } = work;
  if (holdsNothing(items)) {
    return [];
  }
  const account = await work.accounts.getTokens(accountId);
  if (account === null) {
    // The account is gone, and its mirror with it.
    return [];
  }
  if (account.status === 'reauth_required') {
    // Without a grant the engine can only record what came (5.8 step 1, 5.9). The catch-up
    // waits for the next sign-in, and repair creates the subscription that is missing (5.11).
    if (items.removedSubscriptionId !== null) {
      await work.syncStates.clearSubscription(accountId, items.removedSubscriptionId);
    }
    await work.syncStates.requestCatchUp(accountId, timeNow());
    return [];
  }

  const failures: SyncFailure[] = [];
  try {
    if (items.removedSubscriptionId !== null) {
      await replaceSubscription(work, items.removedSubscriptionId);
    } else if (items.reauthorizationRequired) {
      // One PATCH both reauthorises and renews. The engine never calls `reauthorize`.
      await renewSubscription(work);
    }
  } catch (error) {
    failures.push({ step: 'subscription', folderId: null, error });
  }

  // Once the grant has ended, every further request would fail the same way.
  if (!failures.some((failure) => grantHasEnded(failure.error))) {
    // Several items for one message need only one fetch (5.8, step 2).
    for (const error of await applyAll(work, [...new Set(items.messageIds)])) {
      failures.push({ step: 'message', folderId: null, error });
    }
  }
  if (items.unreadable > 0) {
    failures.push({
      step: 'message',
      folderId: null,
      error: new Error('A change notification named no message.'),
    });
  }

  // What failed is left to a catch-up, and so is what Graph could not deliver (5.7 step 7, 5.9).
  if (failures.length > 0 || items.missed) {
    await work.syncStates.requestCatchUp(accountId, timeNow());
  }
  return failures;
}
