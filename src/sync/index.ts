/**
 * The sync: what keeps an account's mirror in line with its mailbox (CONTRACT.md section 5).
 */
import type { StoredFolder } from '../db/folders';
import { runFolderRound } from './folders';
import { applyId, runDeltaRound, setUpFolder } from './messages';
import { grantHasEnded, timeNow } from './work';
import type { SyncOptions, Work } from './work';

export type { SyncMailbox, SyncOptions } from './work';

/** One step of a catch-up that failed, for the caller's log (3.7). */
export interface SyncFailure {
  step: 'folders' | 'folder';
  /** The folder whose messages could not be brought up to date. Null for the folder round. */
  folderId: string | null;
  error: unknown;
}

export type CatchUpResult =
  | {
      status: 'not-run';
      reason: 'reauth-required' | 'not-set-up' | 'not-requested' | 'already-running';
    }
  | { status: 'completed' }
  | { status: 'incomplete'; failures: SyncFailure[] };

export interface Sync {
  setUpMailbox(): Promise<void>;
  runFolderRound(): Promise<void>;
  applyId(messageId: string): Promise<void>;
  runCatchUp(): Promise<CatchUpResult>;
}

const isInbox = (folder: StoredFolder): boolean => folder.wellKnownName === 'inbox';

/** Steps 3 and 4 of a catch-up (5.10). Returns the steps that failed. */
async function bringUpToDate(work: Work): Promise<SyncFailure[]> {
  const failures: SyncFailure[] = [];
  try {
    await runFolderRound(work, { partOfCatchUp: true });
  } catch (error) {
    // The folders the store knows are brought up to date all the same.
    failures.push({ step: 'folders', folderId: null, error });
    if (grantHasEnded(error)) {
      return failures;
    }
  }
  const synced = (await work.folders.list(work.accountId)).filter((folder) => folder.synced);
  const inboxFirst = [...synced.filter(isInbox), ...synced.filter((folder) => !isInbox(folder))];
  for (const folder of inboxFirst) {
    try {
      if (folder.initialSyncedAt === null || folder.deltaLink === null) {
        await setUpFolder(work, folder.id);
      } else {
        await runDeltaRound(work, folder.id, folder.deltaLink);
      }
    } catch (error) {
      // A failure in one folder does not stop the others.
      failures.push({ step: 'folder', folderId: folder.id, error });
      if (grantHasEnded(error)) {
        return failures;
      }
    }
  }
  return failures;
}

export function createSync(options: SyncOptions): Sync {
  const work: Work = { ...options, folderSearches: new Map() };
  const { accountId } = work;
  return {
    async setUpMailbox() {
      await work.syncStates.create(accountId);
      const state = await work.syncStates.get(accountId);
      if (state === null) {
        throw new Error('The sync state of the account could not be created.');
      }
      if (state.initialSyncedAt !== null) {
        return;
      }
      await runFolderRound(work, { partOfCatchUp: false });
      const folders = await work.folders.list(accountId);
      const inbox = folders.find((folder) => folder.wellKnownName === 'inbox');
      if (inbox === undefined || !inbox.synced) {
        throw new Error('The mailbox has no Inbox that can be synced.');
      }
      await setUpFolder(work, inbox.id);
      await work.syncStates.completeMailboxSetup(accountId, timeNow());
    },

    runFolderRound: () => runFolderRound(work, { partOfCatchUp: false }),

    async applyId(messageId) {
      try {
        await applyId(work, messageId);
      } catch (error) {
        await work.syncStates.requestCatchUp(accountId, timeNow());
        throw error;
      }
    },

    async runCatchUp() {
      const account = await work.accounts.getTokens(accountId);
      if (account?.status === 'reauth_required') {
        return { status: 'not-run', reason: 'reauth-required' };
      }
      const state = await work.syncStates.get(accountId);
      if (account === null || state === null || state.initialSyncedAt === null) {
        return { status: 'not-run', reason: 'not-set-up' };
      }
      if (state.catchUpRequestedAt === null) {
        return { status: 'not-run', reason: 'not-requested' };
      }

      // Step 1: the claim.
      const startedAt = timeNow();
      if (!(await work.syncStates.claimCatchUp(accountId, startedAt))) {
        return { status: 'not-run', reason: 'already-running' };
      }
      let remembered: string | null = null;
      let failures: SyncFailure[];
      try {
        // Step 2. A request that is made from here on is not this catch-up's to clear.
        remembered = (await work.syncStates.get(accountId))?.catchUpRequestedAt ?? null;
        failures = await bringUpToDate(work);
      } finally {
        // Step 5. The store releases the claim only while it is still this catch-up's.
        await work.syncStates.releaseCatchUp(accountId, startedAt);
      }
      if (failures.length > 0) {
        return { status: 'incomplete', failures };
      }
      if (remembered !== null) {
        await work.syncStates.clearCatchUpRequest(accountId, remembered);
      }
      return { status: 'completed' };
    },
  };
}
