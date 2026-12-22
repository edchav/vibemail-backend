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
  /** Read for one thing: a catch-up never runs for an account that needs a new sign-in (5.10). */
  accounts: Pick<AccountStore, 'getTokens'>;
  syncStates: SyncStateStore;
  folders: FolderStore;
  messages: MessageStore;
  /** Read and cleared by the look for deliveries of the webhook that were cut off (5.10). */
  deliveries: Pick<WebhookDeliveryStore, 'hasOlderThan' | 'removeOlderThan'>;
}

/** One step of the sync that failed, for the caller's log (3.7). */
export interface SyncFailure {
  step: 'subscription' | 'folders' | 'folder' | 'message';
  /** The folder whose messages could not be brought up to date. Null for the other steps. */
  folderId: string | null;
  error: unknown;
}

/** A unit of work under way: what it was given, and what it has found out so far. */
export interface Work extends SyncOptions {
  /**
   * The folder rounds that were run because the store did not know a folder, by the id of that
   * folder. Within one unit of work the same folder is looked for only once (5.7, step 3).
   */
  folderSearches: Map<string, Promise<void>>;
  /**
   * This unit of work has renewed the account's subscription, or created it. A catch-up of the
   * same work then leaves its own renewal out (5.10, step 2), as long as the store still names
   * a live one. A subscription that was found live and kept does not count: nothing was sent
   * to Graph for it.
   */
  subscriptionIsFresh: boolean;
}

/** The current moment, in the form the stores take: ISO 8601 in UTC. */
export const timeNow = (): string => new Date().toISOString();

/**
 * Microsoft no longer honours the account's grant. Every further request of this unit of work
 * would fail the same way, so the work ends its remaining steps.
 */
export const grantHasEnded = (error: unknown): boolean =>
  error instanceof ProviderError && error.code === 'REAUTH_REQUIRED';
