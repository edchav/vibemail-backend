/**
 * The folder list (CONTRACT.md 4.7): `GET /api/v1/folders`. It returns the account's synced
 * folders as a flat list in the order of their ids, which the UI builds its tree from. It reads
 * the account's mirror and never calls Graph.
 */
import { FOLDERS_PER_PAGE } from '../db/folders';
import type { FolderStore, StoredFolder } from '../db/folders';
import type { SyncStateStore } from '../db/sync-states';
import type { AccountHandler } from '../middleware/endpoint';
import type { ErrorDetail } from '../middleware/error';
import { dataResponse } from '../middleware/response';
import type { Folder } from '../types/folder';
import { folderCursor, readFolderCursor } from './cursor';
import { cursorOf, invalidRequest, pageSizeOf } from './request';

export interface FolderListOptions {
  folders: Pick<FolderStore, 'pageSynced'>;
  syncStates: Pick<SyncStateStore, 'get'>;
}

/**
 * A stored folder as the API shows it (6.3). A top-level folder has no parent in the API: in
 * the mailbox its parent is the root of the tree, which is never listed (5.1).
 */
function folderOf(stored: StoredFolder, rootFolderId: string | null): Folder {
  const { parentFolderId, wellKnownName } = stored;
  return {
    id: stored.id,
    parentFolderId: parentFolderId === null || parentFolderId === rootFolderId ? null : parentFolderId,
    displayName: stored.displayName,
    // The two folders that the API names. Every other synced folder is one of the user's own.
    wellKnownName: wellKnownName === 'inbox' || wellKnownName === 'archive' ? wellKnownName : null,
    syncedAt: stored.initialSyncedAt,
  };
}

export function createFolderListHandler(options: FolderListOptions): AccountHandler {
  return async (request, accountId) => {
    const query = new URL(request.url).searchParams;

    // The whole query is checked before any other work (3.1), in the order of the table in 4.7.
    const problems: ErrorDetail[] = [];
    const report = (path: string, message: string): void => {
      problems.push({ path, message });
    };
    const pageSize = pageSizeOf(query, FOLDERS_PER_PAGE, FOLDERS_PER_PAGE, report);
    const afterId = cursorOf(query, readFolderCursor, report);
    if (problems.length > 0) {
      throw invalidRequest(problems);
    }

    const [state, page] = await Promise.all([
      options.syncStates.get(accountId),
      options.folders.pageSynced(accountId, { afterId, limit: pageSize }),
    ]);
    const rootFolderId = state?.rootFolderId ?? null;
    const last = page.folders[page.folders.length - 1];
    return dataResponse(
      page.folders.map((folder) => folderOf(folder, rootFolderId)),
      { pageSize, nextCursor: page.more && last !== undefined ? folderCursor(last.id) : null },
    );
  };
}
