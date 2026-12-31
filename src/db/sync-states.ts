/**
 * The sync state store: the part of the `sync_states` table that the sync uses (CONTRACT.md
 * 6.6). An account has one row, created when its mailbox setup starts (5.3). The row also holds
 * the account's subscription at Graph (5.4): its id, its expiry, and the hash of the `clientState`
 * that its notifications carry. The `clientState` itself is never stored.
 *
 * Server code reaches the table only through this interface (7.2). The version on Supabase is in
 * `sync-states.supabase.ts` and the one in memory, for the tests, in `mirror.memory.ts`. Both
 * pass the same tests (`tests/helpers/mirror-store-suite.ts`).
 *
 * Every write carries its condition in the statement that makes it (6.7), and changes nothing
 * for an account that has no row. Every time is ISO 8601 in UTC and ends in `Z`. The caller
 * gives the times that the steps of a catch-up compare (5.10). `updated_at` is the store's own.
 */
import type { RowOf } from './rows';

/** One row of `sync_states`. */
export type SyncStateRow = RowOf<'sync_states'>;

/** What the sync reads of an account's row. */
export interface SyncState {
  /** Graph's id for the root of the folder tree. Stored with the tree (`FolderStore`). */
  rootFolderId: string | null;
  /** The link of the last folder round. Stored with the tree as well. */
  foldersDeltaLink: string | null;
  /** When mailbox setup completed (5.3). Null means it has not. */
  initialSyncedAt: string | null;
  /** Set while a catch-up is requested (5.10). */
  catchUpRequestedAt: string | null;
  /** Set while a catch-up is running (5.10). */
  catchUpStartedAt: string | null;
  /** Graph's id of the account's subscription (5.4). Null while the account has none. */
  subscriptionId: string | null;
  /** When that subscription runs out, unless it is renewed before. */
  subscriptionExpiresAt: string | null;
}

/** The columns of the sync state: neither the hash, which only the webhook reads, nor the store's own. */
export type SyncStateColumns = Omit<
  SyncStateRow,
  'account_id' | 'client_state_hash' | 'updated_at'
>;

/** Turns the columns of a row into the sync state. */
export const syncStateOfColumns = (row: SyncStateColumns): SyncState => ({
  rootFolderId: row.root_folder_id,
  foldersDeltaLink: row.folders_delta_link,
  initialSyncedAt: row.initial_synced_at,
  catchUpRequestedAt: row.catch_up_requested_at,
  catchUpStartedAt: row.catch_up_started_at,
  subscriptionId: row.subscription_id,
  subscriptionExpiresAt: row.subscription_expires_at,
});

/** A subscription as the webhook looks it up: whose it is, and what its items must carry (4.8). */
export interface StoredSubscription {
  subscriptionId: string;
  accountId: string;
  /** The SHA-256 hash of the subscription's `clientState`, in hexadecimal. */
  clientStateHash: string | null;
}

/** A subscription that Graph has just created (5.4). */
export interface NewSubscription {
  subscriptionId: string;
  expiresAt: string;
  /** The SHA-256 hash of its `clientState`, in hexadecimal. */
  clientStateHash: string;
  /**
   * The subscriptions it may take the place of: ids that the caller knows Graph no longer has.
   * Two pieces of work can create a subscription for one account at the same moment, and the
   * one that is stored second must not write over the one that is live.
   */
  replaces: string[];
  now: string;
}

/** The most subscriptions one call looks for: their ids travel in the address of the query. */
export const SUBSCRIPTIONS_PER_CALL = 100;

/** The longest id of a subscription. Graph's are GUIDs of 36 characters. */
export const SUBSCRIPTION_ID_MAX_LENGTH = 64;

const SUBSCRIPTION_ID = new RegExp(`^[0-9A-Za-z-]{1,${SUBSCRIPTION_ID_MAX_LENGTH}}$`);

/**
 * Whether a text has the form of a subscription's id: letters, digits and hyphens, and no more
 * than `SUBSCRIPTION_ID_MAX_LENGTH` of them. The webhook looks for ids that anyone can send
 * (4.8), and an id travels in the address of the query (6.7). With this form no id can mean
 * anything to the database client or outgrow the address, and one hundred of them fit. The
 * webhook drops an item whose id has another form, and the store refuses to look for one or to
 * store one, so nothing can be stored that the webhook would not find.
 */
export const isSubscriptionId = (text: string): boolean => SUBSCRIPTION_ID.test(text);

/** A catch-up that started longer ago than this was cut off, and its claim is free (5.10). */
export const CATCH_UP_CLAIM_MS = 5 * 60 * 1000;

export interface SyncStateStore {
  /** Creates the account's row, empty. An account that has one keeps it as it is. */
  create(accountId: string): Promise<void>;

  /** Null when the account has no row. */
  get(accountId: string): Promise<SyncState | null>;

  /** Sets `initial_synced_at` and requests a catch-up, in one statement (5.3, step 4). */
  completeMailboxSetup(accountId: string, now: string): Promise<void>;

  /** Requests a catch-up: sets `catch_up_requested_at` (5.10). */
  requestCatchUp(accountId: string, now: string): Promise<void>;

  /**
   * Claims the account's catch-up: sets `catch_up_started_at` to `now`, but only while it is
   * empty or more than 5 minutes before `now` (5.10, step 1). Returns whether it did.
   */
  claimCatchUp(accountId: string, now: string): Promise<boolean>;

  /**
   * Gives a claim back: clears `catch_up_started_at`, but only while it is still `startedAt`.
   * A catch-up that ran so long that another has taken over leaves the newer claim alone.
   */
  releaseCatchUp(accountId: string, startedAt: string): Promise<void>;

  /**
   * Clears `catch_up_requested_at`, but only while it is still `requestedAt`. A request made
   * while the catch-up was running therefore stays (5.10, step 5).
   */
  clearCatchUpRequest(accountId: string, requestedAt: string): Promise<void>;

  /**
   * The subscriptions with these ids, each with its account: at most `SUBSCRIPTIONS_PER_CALL`
   * ids in one call. An id that no account holds is left out of the answer. It rejects when
   * one of the ids has not the form of an id (`isSubscriptionId`): the caller sorts those out.
   *
   * The webhook calls it before it answers Microsoft, which waits 3 seconds (4.8). It has to
   * answer or fail well within that time. The Supabase client has no time limit of its own
   * (`abortSignal`), and it repeats a read that fails, after 1, 2 and 4 seconds, unless it is
   * told not to (`retry(false)`).
   */
  findSubscriptions(subscriptionIds: string[]): Promise<StoredSubscription[]>;

  /**
   * Stores a new subscription, but only while the account holds none or one of `replaces`.
   * Returns whether it did. For an account that has completed mailbox setup the same write
   * requests a catch-up: changes may have gone unseen while there was no subscription (5.4).
   * It rejects when another account holds the subscription, and when its id has not the form
   * of an id (`isSubscriptionId`). An entry of `replaces` that has not that form names nothing
   * an account can hold. It is passed over, and never becomes part of a filter.
   *
   * One `update` of the Supabase client cannot make one column depend on another, so there
   * this takes two: first the one for an account that is still in mailbox setup, then the one
   * for an account that has completed it, which also requests the catch-up. In the other order
   * an account that completes its setup between the two would be passed over by both.
   */
  storeSubscription(accountId: string, subscription: NewSubscription): Promise<boolean>;

  /**
   * Stores the expiry of a renewal, but only while the account still holds that subscription.
   * An id that has not the form of an id matches none: nothing changes, and nothing is rejected.
   */
  storeSubscriptionExpiry(
    accountId: string,
    subscriptionId: string,
    expiresAt: string,
  ): Promise<void>;

  /**
   * Clears the id, the expiry and the hash, but only while the account still holds that
   * subscription. A newer one that other work has stored in the meantime stays. An id that has
   * not the form of an id matches none: nothing changes, and nothing is rejected. The ids that
   * are cleared after a `409` come as Graph lists them (5.4).
   */
  clearSubscription(accountId: string, subscriptionId: string): Promise<void>;
}
