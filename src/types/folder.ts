/**
 * A folder as the API returns it (CONTRACT.md 6.3). Only synced folders are returned (4.7).
 */
export type Folder = {
  id: string;
  parentFolderId: string | null; // null for a top-level folder
  displayName: string;
  wellKnownName: 'inbox' | 'archive' | null;
  syncedAt: string | null; // null while the first 50 messages are loading
};
