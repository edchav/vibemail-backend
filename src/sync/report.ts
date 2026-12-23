/**
 * What a caller of the sync writes to its log (CONTRACT.md 3.7). The sync itself writes no log:
 * it returns the steps that failed, and the handler that ran it says so in its own log.
 */
import { failureFields } from '../middleware/log';
import type { Log } from '../middleware/log';
import type { SyncFailure } from './work';

/** One line for one step that failed: the account, the step, the folder, and the failure. */
export function logSyncFailure(
  log: Log,
  event: string,
  accountId: string,
  failure: SyncFailure,
): void {
  log('warn', event, {
    accountId,
    step: failure.step,
    ...(failure.folderId === null ? {} : { folderId: failure.folderId }),
    ...failureFields(failure.error),
  });
}
