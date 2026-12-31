/**
 * The folder store: the `folders` table (CONTRACT.md 6.4), one row for each mail folder a
 * folder round has reported, synced or not.
 *
 * Server code reaches the table only through this interface (7.2). The version on Supabase is in
 * `folders.supabase.ts` and the one in memory, for the tests, in `mirror.memory.ts`. Both pass
 * the same tests (`tests/helpers/mirror-store-suite.ts`).
 *
 * `storeTree` is the SQL function `store_folder_tree` (6.8). Every other write is one statement
 * with its condition in it (6.7). Every method works on one account only. Every time is ISO
 * 8601 in UTC and ends in `Z`.
 */
import type { WellKnownFolderName } from '../types/provider';
import type { RowOf } from './rows';
import { storableText } from './text';

/** One row of `folders`. */
export type FolderRow = RowOf<'folders', { well_known_name: WellKnownFolderName | null }>;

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

/** A folder under its column names: one element of `p_folders` (6.8). */
export type TreeColumns = Pick<
  FolderRow,
  'id' | 'parent_folder_id' | 'display_name' | 'is_hidden' | 'well_known_name' | 'synced'
>;

/** Turns a folder of the tree into its columns (6.4). */
export const treeColumns = (folder: TreeFolder): TreeColumns => ({
  id: folder.id,
  parent_folder_id: folder.parentFolderId,
  display_name: storableText(folder.displayName),
  is_hidden: folder.isHidden,
  well_known_name: folder.wellKnownName,
  synced: folder.synced,
});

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

/** The columns of a stored folder. */
export type FolderColumns = Omit<FolderRow, 'account_id' | 'updated_at'>;

/** Turns the columns of a row into the stored folder. */
export const folderOfColumns = (row: FolderColumns): StoredFolder => ({
  id: row.id,
  parentFolderId: row.parent_folder_id,
  displayName: row.display_name,
  isHidden: row.is_hidden,
  wellKnownName: row.well_known_name,
  synced: row.synced,
  syncedFrom: row.synced_from,
  deltaLink: row.delta_link,
  initialSyncedAt: row.initial_synced_at,
  lastDeltaAt: row.last_delta_at,
});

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
