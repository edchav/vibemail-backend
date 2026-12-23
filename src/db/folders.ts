/**
 * The folder store: the `folders` table (CONTRACT.md 6.4), one row for each mail folder a
 * folder round has reported, synced or not.
 *
 * Server code reaches the table only through this interface (7.2). The in-memory version is in
 * `mirror.memory.ts`. The version on Supabase comes with the table, and has to pass the same
 * tests (`tests/helpers/mirror-store-suite.ts`).
 *
 * `storeTree` is the SQL function `store_folder_tree` (6.8). Every other write is one statement
 * with its condition in it (6.7). Every method works on one account only. Every time is ISO
 * 8601 in UTC and ends in `Z`.
 */
import type { WellKnownFolderName } from '../types/provider';

/** One row of `folders`. Written by hand until the generated types arrive (7.2). */
export interface FolderRow {
  id: string;
  account_id: string;
  parent_folder_id: string | null;
  display_name: string;
  is_hidden: boolean;
  well_known_name: WellKnownFolderName | null;
  synced: boolean;
  synced_from: string | null;
  delta_link: string | null;
  initial_synced_at: string | null;
  last_delta_at: string | null;
  updated_at: string;
}

/** A folder as the folder round describes it: the keys of `p_folders` (6.8). */
export interface TreeFolder {
  id: string;
  /** As Graph gives it. For a top-level folder that is the id of the root. */
  parentFolderId: string | null;
  displayName: string;
  isHidden: boolean;
  wellKnownName: WellKnownFolderName | null;
  /** Decided by the rule in 5.1. */
  synced: boolean;
}

/** A stored folder: what the round said of it, and what its setup and delta rounds left. */
export interface StoredFolder extends TreeFolder {
  /** The start of the folder's window (5.2). Null until a setup has loaded its first 50. */
  syncedFrom: string | null;
  /** The link of the folder's message delta, whole. */
  deltaLink: string | null;
  /** When the folder's setup finished. Null means the folder is not set up. */
  initialSyncedAt: string | null;
  lastDeltaAt: string | null;
}

/** The most folders one page of the folder list holds (4.7). */
export const FOLDERS_PER_PAGE = 100;

export interface FolderPageRequest {
  /** The id of the last folder of the page before, or null for the first page. */
  afterId: string | null;
  /** The most folders the page holds: 1 to 100. */
  limit: number;
}

export interface FolderPage {
  folders: StoredFolder[];
  /** Whether a folder comes after the last one of this page. */
  more: boolean;
}

/** The result of one folder round (5.5). */
export interface FolderTree {
  /** The link the round read before it asked Graph for changes. Null when there was none. */
  oldLink: string | null;
  /** The link Graph returned at the end of the round, whole and unchanged. */
  newLink: string;
  rootFolderId: string | null;
  /** Every folder of the account, not only the ones that changed. */
  folders: TreeFolder[];
}

export interface FolderStore {
  /** Every folder of the account, ordered by id. */
  list(accountId: string): Promise<StoredFolder[]>;

  /** Null when the account has no folder with this id. */
  get(accountId: string, folderId: string): Promise<StoredFolder | null>;

  /**
   * One page of the folder list (4.7): the account's synced folders in the order of their ids,
   * from the folder that comes after `afterId` on.
   *
   * On Supabase this is one `select` with `account_id` in its filter (6.7) and one row more
   * than `limit`, which tells whether more follow. It rejects a `limit` outside 1 to 100.
   */
  pageSynced(accountId: string, request: FolderPageRequest): Promise<FolderPage>;

  /**
   * Stores a whole tree in one transaction, with its root and its link. Folders that are not
   * in the tree are deleted with their messages. A folder that is not synced loses its messages
   * and what its setup stored. A folder that is synced keeps both.
   *
   * It writes nothing and returns false when the account's stored link is not `oldLink`:
   * another round has stored its tree since this one read the state.
   */
  storeTree(accountId: string, tree: FolderTree): Promise<boolean>;

  /**
   * Sets the folder's `synced_from`, but only while the folder is synced and not set up (5.6,
   * step 1). Returns whether it did.
   */
  beginSetup(
    accountId: string,
    folderId: string,
    setup: { syncedFrom: string },
  ): Promise<boolean>;

  /**
   * Stores the folder's delta link and sets its `initial_synced_at`, but only if the folder is
   * still synced and still has this `syncedFrom` (5.6, step 3). Returns whether it did.
   */
  completeSetup(
    accountId: string,
    folderId: string,
    setup: { syncedFrom: string; deltaLink: string; now: string },
  ): Promise<boolean>;

  /**
   * Stores the link of a finished delta round and sets `last_delta_at`, but only while the
   * folder still has the link the round started from (5.10). Returns whether it did.
   */
  storeDeltaLink(
    accountId: string,
    folderId: string,
    round: { previousLink: string; deltaLink: string; now: string },
  ): Promise<boolean>;

  /** Deletes the folder's row, and its messages go with it (5.10). */
  remove(accountId: string, folderId: string): Promise<void>;
}
