/**
 * The folder store on Supabase: the `folders` table (CONTRACT.md 6.4) and the SQL function
 * `store_folder_tree` (6.8). Every query names the account (6.7).
 */
import { done, everyRow, flagOf, inUtc, rowsOf, wasRefusedWith } from './client';
import type { DatabaseClient } from './client';
import { folderOfColumns, FOLDERS_PER_PAGE, treeColumns } from './folders';
import type {
  FolderColumns,
  FolderPage,
  FolderPageRequest,
  FolderStore,
  FolderTree,
  StoredFolder,
} from './folders';

const COLUMNS =
  'id, parent_folder_id, display_name, is_hidden, well_known_name, synced, synced_from, delta_link, initial_synced_at, last_delta_at';

/** What `store_folder_tree` raises for an account without a sync state: `no_data_found`. */
const NO_SYNC_STATE = 'P0002';

const timeOfWrite = (): string => new Date().toISOString();

const folderOf = (row: FolderColumns): StoredFolder =>
  folderOfColumns({
    ...row,
    synced_from: inUtc(row.synced_from),
    initial_synced_at: inUtc(row.initial_synced_at),
    last_delta_at: inUtc(row.last_delta_at),
  });

export function createSupabaseFolderStore(client: DatabaseClient): FolderStore {
  return {
    async list(accountId: string): Promise<StoredFolder[]> {
      const rows = await everyRow(() =>
        client.from('folders').select(COLUMNS).eq('account_id', accountId),
      );
      return rows.map(folderOf);
    },

    async get(accountId: string, folderId: string): Promise<StoredFolder | null> {
      const [row] = await rowsOf(
        client.from('folders').select(COLUMNS).eq('account_id', accountId).eq('id', folderId),
      );
      return row === undefined ? null : folderOf(row);
    },

    async pageSynced(accountId: string, request: FolderPageRequest): Promise<FolderPage> {
      const { afterId, limit } = request;
      if (!Number.isInteger(limit) || limit < 1 || limit > FOLDERS_PER_PAGE) {
        throw new Error(`A page of the folder list holds 1 to ${FOLDERS_PER_PAGE} folders.`);
      }
      const page = client
        .from('folders')
        .select(COLUMNS)
        .eq('account_id', accountId)
        .eq('synced', true)
        .order('id')
        .limit(limit + 1);
      const rows = await rowsOf(afterId === null ? page : page.gt('id', afterId));
      return { folders: rows.slice(0, limit).map(folderOf), more: rows.length > limit };
    },

    async storeTree(accountId: string, tree: FolderTree): Promise<boolean> {
      try {
        return await flagOf(
          client.rpc('store_folder_tree', {
            p_account_id: accountId,
            p_old_link: tree.oldLink,
            p_new_link: tree.newLink,
            p_root_folder_id: tree.rootFolderId,
            p_folders: tree.folders.map(treeColumns),
          }),
        );
      } catch (error) {
        // An account without a sync state holds no link that could be the old one.
        if (wasRefusedWith(NO_SYNC_STATE, error)) {
          return false;
        }
        throw error;
      }
    },

    async beginSetup(
      accountId: string,
      folderId: string,
      setup: { syncedFrom: string },
    ): Promise<boolean> {
      const written = await rowsOf(
        client
          .from('folders')
          .update({ synced_from: setup.syncedFrom, updated_at: timeOfWrite() })
          .eq('account_id', accountId)
          .eq('id', folderId)
          .eq('synced', true)
          .is('initial_synced_at', null)
          .select('id'),
      );
      return written.length > 0;
    },

    async completeSetup(
      accountId: string,
      folderId: string,
      setup: { syncedFrom: string; deltaLink: string; now: string },
    ): Promise<boolean> {
      const written = await rowsOf(
        client
          .from('folders')
          .update({
            delta_link: setup.deltaLink,
            initial_synced_at: setup.now,
            updated_at: timeOfWrite(),
          })
          .eq('account_id', accountId)
          .eq('id', folderId)
          .eq('synced', true)
          .eq('synced_from', setup.syncedFrom)
          .select('id'),
      );
      return written.length > 0;
    },

    async storeDeltaLink(
      accountId: string,
      folderId: string,
      round: { previousLink: string; deltaLink: string; now: string },
    ): Promise<boolean> {
      const written = await rowsOf(
        client
          .from('folders')
          .update({
            delta_link: round.deltaLink,
            last_delta_at: round.now,
            updated_at: timeOfWrite(),
          })
          .eq('account_id', accountId)
          .eq('id', folderId)
          .eq('delta_link', round.previousLink)
          .select('id'),
      );
      return written.length > 0;
    },

    // The foreign key of `messages` deletes the folder's messages with it (6.1).
    async remove(accountId: string, folderId: string): Promise<void> {
      await done(client.from('folders').delete().eq('account_id', accountId).eq('id', folderId));
    },
  };
}
