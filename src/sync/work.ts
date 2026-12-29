/**
 * What the routines of the sync share during one unit of work (CONTRACT.md 3.3): the account,
 * its mailbox at the provider, and the stores.
 */
import type { AccountStore } from '../db/accounts';
import type { FolderStore } from '../db/folders';
import type { MessageStore } from '../db/messages';
import type { SyncStateStore } from '../db/sync-states';
import type { WebhookDeliveryStore } from '../db/webhook-deliveries';
import { ProviderError } from '../types/provider';
import type { Mailbox } from '../types/provider';

/**
 * The operations of the provider that the sync uses (7.6): the five that read the mailbox, and
 * the four that keep its subscription.
 */
export type SyncMailbox = Pick<
  Mailbox,
  | 'findWellKnownFolder'
  | 'listFolderChanges'
  | 'listMessages'
  | 'listMessageChanges'
  | 'getMessage'
  | 'createWatch'
  | 'renewWatch'
  | 'listWatches'
  | 'stopWatch'
>;

export interface SyncOptions {
  accountId: string;
  /** The account's mailbox for this unit of work. Background work uses the mode `background`. */
  mailbox: SyncMailbox;
  /**
   * Read to see whether the account needs a new sign-in, or is gone: before a catch-up (5.10),
   * before the items of a delivery (5.8, 5.9) and before the steps of the daily run (5.13).
   */
  accounts: Pick<AccountStore, 'getTokens'>;
  syncStates: SyncStateStore;
  folders: FolderStore;
  messages: MessageStore;
  /** Read and cleared by the look for deliveries of the webhook that were cut off (5.10). */
  deliveries: Pick<WebhookDeliveryStore, 'hasOlderThan' | 'removeOlderThan'>;
}

/** One step of the sync that failed, for the caller's log (3.7). */
export interface SyncFailure {
  /**
   * `catch-up` is the catch-up of the daily run as a whole (5.13): the store failed where no
   * single step of it could be named.
   */
  step: 'subscription' | 'folders' | 'folder' | 'message' | 'catch-up';
  /** The folder whose messages could not be brought up to date. Null for the other steps. */
  folderId: string | null;
  error: unknown;
}

/**
 * What a unit of work did for the account's subscription (5.13): it extended the stored one, or
 * the account got one that was created anew, because it had none, its own had run out, or
 * Graph no longer knew it. "Created anew" is said of the account: other work that ran at the
 * same moment may have created the one that the account ends with.
 */
export type SubscriptionOutcome = 'renewed' | 'created';

/** A unit of work under way: what it was given, and what it has found out so far. */
export interface Work extends SyncOptions {
  /**
   * The folder rounds that were run because the store did not know a folder, by the id of that
   * folder. Within one unit of work the same folder is looked for only once (5.7, step 3).
   */
  folderSearches: Map<string, Promise<void>>;
  /**
   * What this unit of work has done so far for the account's subscription: extended it, or
   * seen the account get one that was created anew, in the sense of `SubscriptionOutcome`.
   * Once it has done either, a catch-up of the same work leaves its own renewal out (5.10,
   * step 2), as long as the store still names a live one. Null while it has done neither. A
   * subscription that was found live and kept does not count: nothing was sent to Graph for it.
   */
  freshSubscription: SubscriptionOutcome | null;
}

/** The current moment, in the form the stores take: ISO 8601 in UTC. */
export const timeNow = (): string => new Date().toISOString();

/**
 * Microsoft no longer honours the account's grant. Every further request of this unit of work
 * would fail the same way, so the work ends its remaining steps.
 */
export const grantHasEnded = (error: unknown): boolean =>
  error instanceof ProviderError && error.code === 'REAUTH_REQUIRED';
