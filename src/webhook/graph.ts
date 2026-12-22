/**
 * The receiver of Microsoft Graph's change notifications (CONTRACT.md 4.8), served at
 * `/webhook/graph` and not under `/api/v1`.
 *
 * Microsoft calls it in three forms: the validation handshake when a subscription is created,
 * change notifications (5.8) and lifecycle events (5.9). A delivery is checked, noted in the
 * database and answered `202` before anything is asked of Graph, because Microsoft allows the
 * answer 3 seconds and does not send an accepted delivery again. The work follows the answer.
 *
 * Two things are placed differently than in the course's repository, whose layout this project
 * follows (D29). There, `api/webhook/gmail.ts` holds the HTTP and `src/webhook/gmail.ts` the
 * logic. Here the whole handler is built in `src/`, from the stores, the mailboxes and the
 * `waitUntil` that it is given, so that a test can call it with a `Request` and needs no
 * database and no network (7.2). The function file only has to put the real ones in (8.5). And
 * what the sync does with a delivery's items is in `src/sync/notifications.ts`, because it
 * needs what a unit of work keeps to itself.
 */
import { createHash, randomUUID, timingSafeEqual } from 'node:crypto';

import type { AccountStore } from '../db/accounts';
import type { FolderStore } from '../db/folders';
import type { MessageStore } from '../db/messages';
import { isSubscriptionId, SUBSCRIPTIONS_PER_CALL } from '../db/sync-states';
import type { StoredSubscription, SyncStateStore } from '../db/sync-states';
import type { WebhookDeliveryStore } from '../db/webhook-deliveries';
import { readJsonBody } from '../middleware/body';
import { ApiError, withErrors } from '../middleware/error';
import type { Handler } from '../middleware/error';
import { consoleLog, failureFields } from '../middleware/log';
import type { Log } from '../middleware/log';
import { createSync } from '../sync';
import type { Notifications, SyncFailure, SyncMailbox } from '../sync';

export interface GraphWebhookOptions {
  /** Read for one thing: an account that needs a new sign-in cannot be synced (5.8). */
  accounts: Pick<AccountStore, 'getTokens'>;
  syncStates: SyncStateStore;
  folders: FolderStore;
  messages: MessageStore;
  deliveries: WebhookDeliveryStore;
  /** The mailbox of an account for one unit of background work (3.3): a new one at every call. */
  mailbox: (accountId: string) => SyncMailbox;
  /** Keeps the function alive until the work that follows the answer has ended (8.5). */
  waitUntil: (work: Promise<unknown>) => void;
  log?: Log;
}

/** An item that names a subscription and carries a `clientState`: one that can be checked. */
interface Candidate {
  subscriptionId: string;
  clientState: string;
  item: Record<string, unknown>;
}

/** A SHA-256 in hexadecimal, as the store holds it (6.6). */
const HASH = /^[0-9a-f]{64}$/i;

/** The name of a lifecycle event is a short word. Anything else is not written to the log. */
const EVENT_NAME = /^[A-Za-z][A-Za-z0-9]{0,39}$/;

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === 'object' && value !== null && !Array.isArray(value);

const isList = (value: unknown): value is unknown[] => Array.isArray(value);

const hasProperty = (record: Record<string, unknown>, name: string): boolean =>
  Object.prototype.hasOwnProperty.call(record, name);

/** No id of Graph's comes near this length. A longer text is not put into an address. */
export const MESSAGE_ID_MAX_LENGTH = 1_024;

/** Whether the text can be percent-encoded. One that holds half of a surrogate pair cannot. */
function canBeEncoded(text: string): boolean {
  try {
    encodeURIComponent(text);
    return true;
  } catch {
    return false;
  }
}

/**
 * Whether the text can name a message. An id is opaque (3.1), and the provider sends it as one
 * percent-encoded segment of a path. Two texts cannot be one: `.` is the folder itself and `..`
 * the one above, so the request would go to another address than that of a message. Neither
 * can a text that cannot be percent-encoded: no address can carry it.
 */
const isMessageId = (value: unknown): value is string =>
  typeof value === 'string' &&
  value !== '' &&
  value !== '.' &&
  value !== '..' &&
  value.length <= MESSAGE_ID_MAX_LENGTH &&
  canBeEncoded(value);

/**
 * The item as one that can be checked, or null. An id that has not the form of a subscription's
 * id belongs to no subscription, and is never looked for: anyone can send one.
 */
function candidateFrom(item: unknown): Candidate | null {
  if (!isRecord(item)) {
    return null;
  }
  const { subscriptionId, clientState } = item;
  if (
    typeof subscriptionId !== 'string' ||
    !isSubscriptionId(subscriptionId) ||
    typeof clientState !== 'string'
  ) {
    return null;
  }
  return { subscriptionId, clientState, item };
}

/**
 * Whether this is the `clientState` whose hash the store holds (4.8, step 2). The two hashes are
 * compared in constant time, so that the time a wrong `clientState` takes says nothing about
 * the right one. The hash is computed for a subscription the store does not know as well. That
 * keeps the two cases close in time, not equal: the comparison runs only for a known one. A
 * stored value that is no hash matches nothing.
 */
function isClientStateOf(clientState: string, storedHash: string | null): boolean {
  const given = createHash('sha256').update(clientState).digest();
  if (storedHash === null || !HASH.test(storedHash)) {
    return false;
  }
  return timingSafeEqual(given, Buffer.from(storedHash, 'hex'));
}

/** What one delivery holds for one account. */
interface Sorted {
  /** What the sync has to handle (5.8, 5.9). */
  items: Notifications;
  /** How many lifecycle events have a name the engine does not act on (4.8). */
  ignored: number;
  /** The first of those names that may be written to the log (3.7). */
  ignoredName: string | null;
}

const nothingYet = (): Sorted => ({
  items: {
    messageIds: [],
    unreadable: 0,
    reauthorizationRequired: false,
    removedSubscriptionId: null,
    missed: false,
  },
  ignored: 0,
  ignoredName: null,
});

/**
 * Runs the work in a later turn of the event loop, so that no part of it begins before the
 * handler has returned its answer. The promise never rejects: nothing that happens after the
 * answer may end the function, or change what was answered.
 */
function afterTheAnswer(work: () => Promise<unknown>): Promise<void> {
  return new Promise<void>((resolve) => {
    setImmediate(() => {
      work().then(
        () => resolve(),
        () => resolve(),
      );
    });
  });
}

export function createGraphWebhook(options: GraphWebhookOptions): Handler {
  const log = options.log ?? consoleLog;

  /** The stored subscriptions with these ids, by id: one group of ids after the other (6.7). */
  async function findSubscriptions(ids: string[]): Promise<Map<string, StoredSubscription>> {
    const found = new Map<string, StoredSubscription>();
    for (let from = 0; from < ids.length; from += SUBSCRIPTIONS_PER_CALL) {
      const group = ids.slice(from, from + SUBSCRIPTIONS_PER_CALL);
      for (const subscription of await options.syncStates.findSubscriptions(group)) {
        found.set(subscription.subscriptionId, subscription);
      }
    }
    return found;
  }

  /** Puts an item that passed the check among what its account has to handle (4.8, 5.8, 5.9). */
  function sort(candidate: Candidate, sorted: Sorted): void {
    const { item } = candidate;
    const { items } = sorted;
    const { lifecycleEvent } = item;
    // An item is a lifecycle event when it has the property, whatever else it holds. A null
    // there is no value: such an item is a change notification, because ignoring it would lose
    // a change that nothing asks for again.
    if (hasProperty(item, 'lifecycleEvent') && lifecycleEvent !== null) {
      if (lifecycleEvent === 'reauthorizationRequired') {
        items.reauthorizationRequired = true;
      } else if (lifecycleEvent === 'subscriptionRemoved') {
        items.removedSubscriptionId = candidate.subscriptionId;
      } else if (lifecycleEvent === 'missed') {
        items.missed = true;
      } else {
        // Any other value is ignored (4.8). It is counted here and logged once for its account:
        // one delivery can hold thousands of them.
        sorted.ignored += 1;
        if (
          sorted.ignoredName === null &&
          typeof lifecycleEvent === 'string' &&
          EVENT_NAME.test(lifecycleEvent)
        ) {
          sorted.ignoredName = lifecycleEvent;
        }
      }
      return;
    }
    // A change notification, whatever its `changeType`: only the message it names counts.
    const { resourceData } = item;
    const messageId = isRecord(resourceData) ? resourceData.id : undefined;
    if (isMessageId(messageId)) {
      items.messageIds.push(messageId);
    } else {
      items.unreadable += 1;
    }
  }

  const logFailure = (event: string, accountId: string, failure: SyncFailure): void => {
    log('warn', event, {
      accountId,
      step: failure.step,
      ...(failure.folderId === null ? {} : { folderId: failure.folderId }),
      ...failureFields(failure.error),
    });
  };

  /**
   * Step 5 of 4.8 for one account: one unit of work (3.3). It never rejects. When something
   * fails that leaves an item unhandled, the row of the delivery stays, and the look that comes
   * before a later catch-up finds it (5.10).
   */
  async function handleItems(accountId: string, rowId: string, items: Notifications): Promise<void> {
    try {
      const sync = createSync({
        accountId,
        mailbox: options.mailbox(accountId),
        accounts: options.accounts,
        syncStates: options.syncStates,
        folders: options.folders,
        messages: options.messages,
        deliveries: options.deliveries,
      });
      for (const failure of await sync.handleNotifications(items)) {
        logFailure('webhook-step-failed', accountId, failure);
      }
      // Every item is handled now: its work is done, or a catch-up is requested for it. The
      // request is the sign of what is left to do from here on, so the row goes first.
      await options.deliveries.remove(rowId);
      const result = await sync.runCatchUp();
      if (result.status === 'incomplete') {
        for (const failure of result.failures) {
          logFailure('catch-up-step-failed', accountId, failure);
        }
      }
    } catch (error) {
      log('error', 'webhook-work-failed', { accountId, ...failureFields(error) });
    }
  }

  // Public: Microsoft calls this endpoint, and Microsoft has no JWT of the engine's. Each item
  // of a delivery is checked by its `clientState` instead (4.8, step 2).
  async function receiveDelivery(request: Request): Promise<Response> {
    if (request.method !== 'POST') {
      throw new ApiError('NOT_FOUND', 'No such route.');
    }

    // The validation handshake: the token goes back as it came, as plain text. Graph waits 10
    // seconds for it, so nothing else is done: the body is not read, and neither the store nor
    // Graph is touched.
    const validationToken = new URL(request.url).searchParams.get('validationToken');
    if (validationToken !== null) {
      return new Response(validationToken, {
        status: 200,
        headers: {
          'Content-Type': 'text/plain; charset=utf-8',
          // The token is the caller's own text. No browser may take it for a page.
          'X-Content-Type-Options': 'nosniff',
        },
      });
    }

    // Step 1: the shape.
    const body = await readJsonBody(request);
    const delivered = isRecord(body) ? body.value : undefined;
    if (!isList(delivered)) {
      throw new ApiError('VALIDATION_ERROR', 'The request body must hold a list of notifications.', [
        { path: 'value', message: 'must be an array' },
      ]);
    }

    // Step 2: each item is checked by itself. One that does not pass is dropped, and changes
    // nothing of the answer: a forged request learns nothing.
    let dropped = 0;
    const candidates: Candidate[] = [];
    for (const item of delivered) {
      const candidate = candidateFrom(item);
      if (candidate === null) {
        dropped += 1;
      } else {
        candidates.push(candidate);
      }
    }
    const subscriptions = await findSubscriptions([
      ...new Set(candidates.map((candidate) => candidate.subscriptionId)),
    ]);
    const byAccount = new Map<string, Sorted>();
    for (const candidate of candidates) {
      const subscription = subscriptions.get(candidate.subscriptionId);
      const passes = isClientStateOf(candidate.clientState, subscription?.clientStateHash ?? null);
      if (subscription === undefined || !passes) {
        dropped += 1;
        continue;
      }
      let sorted = byAccount.get(subscription.accountId);
      if (sorted === undefined) {
        sorted = nothingYet();
        byAccount.set(subscription.accountId, sorted);
      }
      sort(candidate, sorted);
    }
    for (const [accountId, { ignored, ignoredName }] of byAccount) {
      if (ignored > 0) {
        // The count, and one name at most: of a value that is no short name, nothing (3.7).
        log('warn', 'webhook-lifecycle-ignored', { accountId, ignored, lifecycleEvent: ignoredName });
      }
    }
    if (dropped > 0) {
      // Without their contents (3.7).
      log('warn', 'webhook-items-dropped', { dropped });
    }
    if (byAccount.size === 0) {
      return new Response(null, { status: 202 });
    }

    // Step 3: the delivery is noted, with one row for each account, in one statement. From here
    // on the rows are the only sign that there is work to finish (D27).
    const receivedAt = new Date().toISOString();
    const rows = [...byAccount].map(([accountId, { items }]) => ({
      delivery: { id: randomUUID(), accountId, receivedAt },
      items,
    }));
    await options.deliveries.note(rows.map((row) => row.delivery));

    // Steps 4 and 5: the answer, and after it the work, with the accounts side by side.
    const work = afterTheAnswer(() =>
      Promise.all(
        rows.map((row) => handleItems(row.delivery.accountId, row.delivery.id, row.items)),
      ),
    );
    try {
      options.waitUntil(work);
    } catch (error) {
      // The delivery is noted, so it is accepted all the same: any other answer would make
      // Microsoft send it again. If the work is cut off now, its row is found later (5.10).
      log('error', 'webhook-wait-failed', failureFields(error));
    }
    return new Response(null, { status: 202 });
  }

  return withErrors(receiveDelivery, log);
}
