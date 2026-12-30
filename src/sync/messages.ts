/**
 * The messages of the mirror: loading a folder for the first time (CONTRACT.md 5.6), bringing
 * it up to date through its delta link (5.10), and applying an id (5.7), which is the one path
 * by which a notification or a delta entry changes the mirror.
 */
import type { StoredFolder } from '../db/folders';
import type { ListMessagesResult, MessageChangesRequest } from '../types/provider';
import { runFolderRound } from './folders';
import { grantHasEnded, timeNow } from './work';
import type { Work } from './work';

/** How many of its newest messages a folder's setup loads (5.6). */
const FIRST_MESSAGES = 50;

/** The start of the window of a folder that held fewer messages than that: everything counts (5.2). */
const EVERYTHING = '1970-01-01T00:00:00Z';

/** How many ids are applied at one time. The mailbox sends no more requests at once (3.4). */
const APPLIES_AT_ONCE = 4;

type FirstMessages = Extract<ListMessagesResult, { status: 'page' }>;

const sameMoment = (first: string, second: string | null): boolean =>
  second !== null && Date.parse(first) === Date.parse(second);

/** The start of a folder's window, from the answer to the request for its newest messages (5.2). */
function windowOf(first: FirstMessages): string {
  if (first.messages.length < FIRST_MESSAGES && first.nextCursor === null) {
    return EVERYTHING;
  }
  let oldest: string | null = null;
  for (const message of first.messages) {
    if (oldest === null || Date.parse(message.receivedDateTime) < Date.parse(oldest)) {
      oldest = message.receivedDateTime;
    }
  }
  if (oldest === null) {
    throw new Error('Graph returned none of the messages of a folder, and says there are more.');
  }
  return oldest;
}

/** Step 3 of 5.7: the folder among the account's folders, after a folder round if need be. */
async function findFolder(work: Work, folderId: string): Promise<StoredFolder | null> {
  const known = await work.folders.get(work.accountId, folderId);
  if (known !== null) {
    return known;
  }
  // Within one unit of work the same folder is looked for only once.
  let search = work.folderSearches.get(folderId);
  if (search === undefined) {
    search = runFolderRound(work, { partOfCatchUp: false });
    work.folderSearches.set(folderId, search);
  }
  await search;
  return work.folders.get(work.accountId, folderId);
}

/**
 * Applies an id (5.7): reads the message as it is now, wherever it is now, and stores it or
 * removes its row. It rejects when a step fails. The request for a catch-up that step 7 asks
 * for is its caller's: a delta round keeps its link, and a delivery requests one (5.8).
 */
async function applyId(work: Work, messageId: string): Promise<void> {
  const { accountId } = work;
  const found = await work.mailbox.getMessage(messageId);
  if (found.status === 'gone') {
    await work.messages.remove(accountId, messageId, found.requestedAt);
    return;
  }
  const { message } = found;
  const folder = await findFolder(work, message.parentFolderId);
  if (folder === null || !folder.synced) {
    // A folder that is still unknown counts as not synced.
    await work.messages.remove(accountId, messageId, message.fetchedAt);
    return;
  }
  const outsideTheWindow =
    folder.syncedFrom === null ||
    Date.parse(message.receivedDateTime) < Date.parse(folder.syncedFrom);
  if (outsideTheWindow && !(await work.messages.holds(accountId, message.id))) {
    // The folder is not loaded yet and its setup will load it, or the message is outside the
    // mirror (5.2).
    return;
  }
  await work.messages.upsert(accountId, [message]);
}

/**
 * Applies every id, four at a time, and returns what failed. It takes up no further id once the
 * grant has ended: every request after that would fail the same way.
 */
export async function applyAll(work: Work, ids: string[]): Promise<unknown[]> {
  const failures: unknown[] = [];
  let next = 0;
  let ended = false;
  const applyInTurn = async (): Promise<void> => {
    while (!ended && next < ids.length) {
      const id = ids[next];
      next += 1;
      try {
        await applyId(work, id);
      } catch (error) {
        failures.push(error);
        ended = ended || grantHasEnded(error);
      }
    }
  };
  await Promise.all(Array.from({ length: APPLIES_AT_ONCE }, applyInTurn));
  return failures;
}

/**
 * Applies every id. It rejects when one of them could not be handled: with the end of the grant
 * if that is among the failures, because that ends the work that would come after it as well.
 */
async function applyEach(work: Work, ids: string[]): Promise<void> {
  const failures = await applyAll(work, ids);
  if (failures.length > 0) {
    throw failures.find(grantHasEnded) ?? failures[0];
  }
}

/**
 * Steps 2 and 3 of 5.6: reads the baseline of the folder's changes, brings the mirror in line
 * with it, and stores its link. It rejects when the folder could not be finished.
 */
async function buildBaseline(work: Work, folderId: string, syncedFrom: string): Promise<void> {
  const { accountId } = work;

  // What the baseline says of each message. A later entry of a message replaces an earlier one.
  const listed = new Map<string, { isRead: boolean | null; lastModifiedDateTime: string | null }>();
  let request: MessageChangesRequest = { folderId, since: syncedFrom };
  let deltaLink: string;
  for (;;) {
    const page = await work.mailbox.listMessageChanges(request);
    if (page.status === 'folder-gone') {
      await work.folders.remove(accountId, folderId);
      return;
    }
    if (page.status === 'cursor-expired') {
      throw new Error('Graph ended the listing of a baseline before its last page.');
    }
    for (const change of page.changes) {
      if (change.removed) {
        listed.delete(change.id);
      } else {
        listed.set(change.id, change);
      }
    }
    if (page.status === 'complete') {
      deltaLink = page.syncCursor;
      break;
    }
    request = { folderId, cursor: page.nextCursor };
  }

  // The mirror decides which messages are read again, and not the answer to step 1: a setup
  // that was cut off may have left messages behind.
  const held = await work.messages.listFolder(accountId, folderId);
  const heldById = new Map(held.map((message) => [message.id, message]));
  const toApply: string[] = [];
  for (const [id, change] of listed) {
    const mirrored = heldById.get(id);
    if (
      mirrored === undefined ||
      mirrored.isRead !== change.isRead ||
      !sameMoment(mirrored.lastModifiedDateTime, change.lastModifiedDateTime)
    ) {
      toApply.push(id);
    }
  }
  for (const mirrored of held) {
    if (!listed.has(mirrored.id)) {
      toApply.push(mirrored.id);
    }
  }
  await applyEach(work, toApply);

  const finished = await work.folders.completeSetup(accountId, folderId, {
    syncedFrom,
    deltaLink,
    now: timeNow(),
  });
  if (!finished) {
    throw new Error('Other work changed the folder while it was being set up.');
  }
}

/**
 * Folder setup (5.6): loads one synced folder for the first time. It rejects when a step fails.
 * The folder then stays without its setup, and the next setup starts again at step 1.
 */
export async function setUpFolder(work: Work, folderId: string): Promise<void> {
  const { accountId } = work;
  const first = await work.mailbox.listMessages({ folderId, limit: FIRST_MESSAGES });
  if (first.status === 'folder-gone') {
    await work.folders.remove(accountId, folderId);
    return;
  }
  await work.messages.upsert(accountId, first.messages);
  const syncedFrom = windowOf(first);
  if (!(await work.folders.beginSetup(accountId, folderId, { syncedFrom }))) {
    // Other work has set the folder up in the meantime: nothing is left to do.
    return;
  }
  await buildBaseline(work, folderId, syncedFrom);
}

/**
 * A lost baseline (5.10): Graph no longer knows the folder's delta link. The folder's newest
 * messages take the place of its messages, and a new baseline is built. Until that one is
 * stored the folder keeps its old link, so a reload that fails is started again.
 */
async function reloadFolder(work: Work, folderId: string): Promise<void> {
  const { accountId } = work;
  const first = await work.mailbox.listMessages({ folderId, limit: FIRST_MESSAGES });
  if (first.status === 'folder-gone') {
    await work.folders.remove(accountId, folderId);
    return;
  }
  const syncedFrom = windowOf(first);
  await work.messages.replaceFolder(accountId, folderId, { syncedFrom, messages: first.messages });
  await buildBaseline(work, folderId, syncedFrom);
}

/**
 * A delta round (5.10): brings a folder that is set up in line with what has changed since its
 * stored link. It rejects when an entry could not be handled. The folder then keeps its link,
 * and the next round gets the same entries again.
 */
export async function runDeltaRound(
  work: Work,
  folderId: string,
  deltaLink: string,
): Promise<void> {
  const { accountId } = work;

  // A message is applied once, however often the listing names it.
  const ids = new Set<string>();
  let request: MessageChangesRequest = { folderId, cursor: deltaLink };
  let newLink: string;
  for (let pages = 0; ; pages += 1) {
    const page = await work.mailbox.listMessageChanges(request);
    if (page.status === 'folder-gone') {
      await work.folders.remove(accountId, folderId);
      return;
    }
    if (page.status === 'cursor-expired') {
      if (pages === 0) {
        await reloadFolder(work, folderId);
        return;
      }
      throw new Error('Graph ended the listing of the changes to a folder before its last page.');
    }
    for (const change of page.changes) {
      ids.add(change.id);
    }
    if (page.status === 'complete') {
      newLink = page.syncCursor;
      break;
    }
    request = { folderId, cursor: page.nextCursor };
  }

  await applyEach(work, [...ids]);
  // The store writes this only while the folder still has the link that the round started from.
  await work.folders.storeDeltaLink(accountId, folderId, {
    previousLink: deltaLink,
    deltaLink: newLink,
    now: timeNow(),
  });
}
