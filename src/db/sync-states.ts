/**
 * The sync state store: the part of the `sync_states` table that the sync uses (CONTRACT.md
 * 6.6). An account has one row, created when its mailbox setup starts (5.3). The columns of the
 * subscription are not read or written here yet: the webhook is the first to need them.
 *
 * Server code reaches the table only through this interface (7.2). The in-memory version is in
 * `mirror.memory.ts`. The version on Supabase comes with the table, and has to pass the same
 * tests (`tests/helpers/mirror-store-suite.ts`).
 *
 * Every write is one statement with its condition in it (6.7), and changes nothing for an
 * account that has no row. Every time is ISO 8601 in UTC and ends in `Z`. The caller gives the
 * times that the steps of a catch-up compare (5.10). `updated_at` is the store's own.
 */

/** One row of `sync_states`. Written by hand until the generated types arrive (7.2). */
export interface SyncStateRow {
  account_id: string;
  root_folder_id: string | null;
  folders_delta_link: string | null;
  initial_synced_at: string | null;
  catch_up_requested_at: string | null;
  catch_up_started_at: string | null;
  subscription_id: string | null;
  subscription_expires_at: string | null;
  client_state_hash: string | null;
  updated_at: string;
}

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
}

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
}
