/**
 * The folder round (CONTRACT.md 5.5). Graph has no change notifications for folders, so the
 * engine refreshes the folder tree itself: it reads what has changed, works out the new tree in
 * memory, and stores all of it in one write. A round that fails has changed nothing.
 */
import type { TreeFolder } from '../db/folders';
import type { FolderChange, WellKnownFolderName } from '../types/provider';
import { timeNow } from './work';
import type { Work } from './work';

/**
 * The part each well-known folder has in the sync (5.1). The engine asks Graph for every name
 * here, because Graph does not say on a folder which one it is. Two of Microsoft's names are left
 * out on purpose, `clutter` and `scheduled`: asking for them most likely makes Outlook create the
 * folders (D38).
 */
const ROLE: Record<WellKnownFolderName, 'root' | 'synced' | 'excluded'> = {
  msgfolderroot: 'root',
  inbox: 'synced',
  archive: 'synced',
  drafts: 'excluded',
  sentitems: 'excluded',
  deleteditems: 'excluded',
  junkemail: 'excluded',
  outbox: 'excluded',
  conversationhistory: 'excluded',
  syncissues: 'excluded',
  conflicts: 'excluded',
  localfailures: 'excluded',
  serverfailures: 'excluded',
  searchfolders: 'excluded',
  recoverableitemsdeletions: 'excluded',
};

const NAMES = Object.keys(ROLE) as WellKnownFolderName[];

/** A round that another round overtakes starts again. The third time it has failed (step 4). */
const ATTEMPTS = 3;

interface Listing {
  changes: FolderChange[];
  /** The link that the next round starts from. */
  link: string;
  /** The listing was read without a link, so it names every folder there is. */
  whole: boolean;
}

/** Step 2: the changes since the stored link, or every folder when there is no usable link. */
async function readChanges(work: Work, storedLink: string | null): Promise<Listing> {
  let whole = storedLink === null;
  let cursor = storedLink;
  let changes: FolderChange[] = [];
  for (;;) {
    const page = await work.mailbox.listFolderChanges({ cursor });
    if (page.status === 'cursor-expired') {
      if (whole) {
        throw new Error('Graph ended the listing of the folders before its last page.');
      }
      // The link is no longer valid: read every folder there is, without a link.
      whole = true;
      cursor = null;
      changes = [];
      continue;
    }
    changes.push(...page.changes);
    if (page.status === 'complete') {
      return { changes, link: page.syncCursor, whole };
    }
    cursor = page.nextCursor;
  }
}

/** Asks Graph for every well-known folder (5.1). */
async function resolveNames(
  work: Work,
): Promise<{ rootFolderId: string | null; nameOf: Map<string, WellKnownFolderName> }> {
  // All at once: the mailbox keeps no more than four requests in flight (3.4).
  const answers = await Promise.allSettled(
    NAMES.map((name) => work.mailbox.findWellKnownFolder(name)),
  );
  const nameOf = new Map<string, WellKnownFolderName>();
  let rootFolderId: string | null = null;
  for (const [at, name] of NAMES.entries()) {
    const answer = answers[at];
    if (answer === undefined || answer.status === 'rejected') {
      const reason: unknown = answer?.reason;
      throw reason ?? new Error(`Graph gave no answer for the folder ${name}.`);
    }
    if (answer.value === null) {
      continue;
    }
    if (ROLE[name] === 'root') {
      rootFolderId = answer.value;
    } else {
      nameOf.set(answer.value, name);
    }
  }
  return { rootFolderId, nameOf };
}

/** One attempt at a round. False when another round stored its tree first. */
async function attempt(work: Work, partOfCatchUp: boolean): Promise<boolean> {
  const { accountId } = work;

  // Step 1: the link and the root first, and the folders after them.
  const state = await work.syncStates.get(accountId);
  if (state === null) {
    throw new Error('The account has no sync state, so its folders cannot be stored.');
  }
  const before = await work.folders.list(accountId);

  // Step 2.
  const listing = await readChanges(work, state.foldersDeltaLink);

  // Step 3: the changes, applied to the folders from step 1.
  const tree = new Map<string, TreeFolder>();
  for (const folder of before) {
    tree.set(folder.id, {
      id: folder.id,
      parentFolderId: folder.parentFolderId,
      displayName: folder.displayName,
      isHidden: folder.isHidden,
      wellKnownName: folder.wellKnownName,
      synced: false,
    });
  }
  const listed = new Set<string>();
  let added = false;
  for (const change of listing.changes) {
    if (change.removed) {
      tree.delete(change.id);
      continue;
    }
    // Graph may describe a folder that has changed by what changed alone. What an entry does not
    // say stays as the tree has it, which is the store's folder or an earlier entry of this listing.
    const known = tree.get(change.id);
    const displayName = change.displayName ?? known?.displayName ?? null;
    if (displayName === null) {
      throw new Error('Graph lists a folder that the store does not know, without its name.');
    }
    added = added || known === undefined;
    listed.add(change.id);
    tree.set(change.id, {
      id: change.id,
      parentFolderId: change.parentFolderId ?? known?.parentFolderId ?? null,
      displayName,
      isHidden: change.isHidden ?? known?.isHidden ?? false,
      wellKnownName: known?.wellKnownName ?? null,
      synced: false,
    });
  }
  if (listing.whole) {
    // A folder from step 1 that a listing of every folder does not contain is gone as well.
    for (const id of [...tree.keys()]) {
      if (!listed.has(id)) {
        tree.delete(id);
      }
    }
  }

  let rootFolderId = state.rootFolderId;
  if (added || rootFolderId === null) {
    const resolved = await resolveNames(work);
    if (resolved.rootFolderId === null) {
      throw new Error('Graph names no root for the folders of the mailbox.');
    }
    rootFolderId = resolved.rootFolderId;
    for (const folder of tree.values()) {
      folder.wellKnownName = resolved.nameOf.get(folder.id) ?? null;
    }
  }

  // The rule of 5.1: every folder on the path up to the root, the folder itself included, is
  // known, is not hidden and is not excluded.
  const isSynced = (folder: TreeFolder): boolean => {
    const seen = new Set<string>();
    let current: TreeFolder | undefined = folder;
    for (;;) {
      if (current === undefined || seen.has(current.id) || current.isHidden) {
        return false;
      }
      if (current.wellKnownName !== null && ROLE[current.wellKnownName] !== 'synced') {
        return false;
      }
      if (current.parentFolderId === rootFolderId) {
        return true;
      }
      if (current.parentFolderId === null) {
        return false;
      }
      seen.add(current.id);
      current = tree.get(current.parentFolderId);
    }
  };
  const folders = [...tree.values()].map((folder) => ({ ...folder, synced: isSynced(folder) }));

  // Step 4.
  const wasStored = await work.folders.storeTree(accountId, {
    oldLink: state.foldersDeltaLink,
    newLink: listing.link,
    rootFolderId,
    folders,
  });
  if (!wasStored) {
    return false;
  }

  // Step 5. A catch-up sets up the folders that its own round finds, so that round asks for none.
  if (!partOfCatchUp && state.initialSyncedAt !== null) {
    const after = await work.folders.list(accountId);
    if (after.some((folder) => folder.synced && folder.initialSyncedAt === null)) {
      await work.syncStates.requestCatchUp(accountId, timeNow());
    }
  }
  return true;
}

/** Brings the stored folder tree in line with the mailbox. It rejects when the round has failed. */
export async function runFolderRound(
  work: Work,
  options: { partOfCatchUp: boolean },
): Promise<void> {
  for (let attempts = 1; attempts <= ATTEMPTS; attempts += 1) {
    if (await attempt(work, options.partOfCatchUp)) {
      return;
    }
  }
  throw new Error('Another folder round stored its tree first, three times in a row.');
}
