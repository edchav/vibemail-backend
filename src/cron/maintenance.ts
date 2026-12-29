/**
 * The daily run (CONTRACT.md 5.13) and the cron endpoint that does it (4.9), served at
 * `/api/cron/maintenance`. Vercel calls the endpoint once a day (8.5).
 *
 * The run takes the accounts one after another. For each one that is active and whose mailbox
 * setup has completed, it renews the subscription, so that it does not run out, and refreshes
 * the folder tree, which the provider cannot push. Every other account is skipped. The run
 * reads messages only inside a catch-up that something has requested: nothing here asks for
 * messages on a schedule (5.10). What it does for one account is in `src/sync/index.ts`, with
 * the other routines of the sync, because it needs what a unit of work keeps to itself.
 *
 * Two things differ from the course's repository, whose layout this project follows (D29).
 * There, `api/cron/renew-watch.ts` holds the HTTP and `src/cron/renewWatch.ts` the job. Here
 * the whole handler is built in `src/`, from the stores and the mailboxes that it is given, so
 * that a test can call it with a `Request` and needs no database and no network (7.2). The
 * function file only has to put the real ones in (8.5). And the file is named after its
 * function file, as the course's is, which makes it `maintenance`: the run does more than
 * renew (D24).
 */
import type { AccountStore } from '../db/accounts';
import type { FolderStore } from '../db/folders';
import type { MessageStore } from '../db/messages';
import type { SyncStateStore } from '../db/sync-states';
import type { WebhookDeliveryStore } from '../db/webhook-deliveries';
import { sameText } from '../middleware/constant-time';
import { ApiError, noSuchRoute, withErrors } from '../middleware/error';
import type { Handler } from '../middleware/error';
import { consoleLog, failureFields } from '../middleware/log';
import type { Log } from '../middleware/log';
import { dataResponse } from '../middleware/response';
import { createSync } from '../sync';
import type { SyncMailbox } from '../sync';
import { logSyncFailure } from '../sync/report';

export interface DailyRunOptions {
  /**
   * Listed once, when a run starts. The state of an account is read when its turn comes,
   * because it can have changed by then.
   */
  accounts: Pick<AccountStore, 'listIds' | 'getTokens'>;
  syncStates: SyncStateStore;
  folders: FolderStore;
  messages: MessageStore;
  deliveries: Pick<WebhookDeliveryStore, 'hasOlderThan' | 'removeOlderThan'>;
  /** The mailbox of an account for one unit of background work (3.3): a new one at every call. */
  mailbox: (accountId: string) => SyncMailbox;
  log?: Log;
}

/** What a run ends with (5.13). Every account counts under exactly one of the four. */
export interface DailyRunCounts {
  /** The subscription was extended, and everything else succeeded. */
  renewed: number;
  /** The subscription was created anew, and everything else succeeded. */
  recreated: number;
  /** Any step failed. */
  failed: number;
  /** The account needs a new sign-in, or its mailbox setup has not completed. */
  skipped: number;
}

/**
 * The daily run. It resolves with the four counts when every account has had its turn, and
 * rejects when the accounts cannot be listed. A failure on one account is logged and counted,
 * and the run goes on to the next account.
 *
 * Vercel may start a run twice, and two runs may overlap: every step is safe to repeat. A run
 * that failed is not repeated. The next day's run does the work.
 */
export function createDailyRun(options: DailyRunOptions): () => Promise<DailyRunCounts> {
  const log = options.log ?? consoleLog;
  const { accounts, syncStates, folders, messages, deliveries } = options;

  /** The count that the account goes under. What failed is written to the log here. */
  async function handle(accountId: string): Promise<keyof DailyRunCounts> {
    try {
      // One account in the daily run is one unit of work (3.3).
      const sync = createSync({
        accountId,
        mailbox: options.mailbox(accountId),
        accounts,
        syncStates,
        folders,
        messages,
        deliveries,
      });
      const result = await sync.runDailySteps();
      if (result.status === 'failed') {
        for (const failure of result.failures) {
          logSyncFailure(log, 'daily-run-step-failed', accountId, failure);
        }
      }
      return result.status;
    } catch (error) {
      log('error', 'daily-run-account-failed', { accountId, ...failureFields(error) });
      return 'failed';
    }
  }

  return async () => {
    const counts: DailyRunCounts = { renewed: 0, recreated: 0, failed: 0, skipped: 0 };
    for (const accountId of await accounts.listIds()) {
      counts[await handle(accountId)] += 1;
    }
    // The one line of a run. Nothing else is logged about an account's mail (5.13).
    log('info', 'daily-run-finished', { ...counts });
    return counts;
  };
}

export interface CronHandlerOptions extends DailyRunOptions {
  /** `CRON_SECRET` (8.1). Vercel sends it with every call of the schedule. */
  cronSecret: string;
}

/**
 * `POST /api/cron/maintenance` (4.9). The request has to carry the header
 * `Authorization: Bearer <CRON_SECRET>`, to the letter, as Vercel sends it. Everything else in
 * the request is ignored: the body is not read, and neither is the query.
 *
 * The endpoint carries no JWT, because Vercel calls it and no user does, and no answer of it
 * allows an origin: it is not for a browser (3.2).
 */
export function createCronHandler(options: CronHandlerOptions): Handler {
  const log = options.log ?? consoleLog;
  const run = createDailyRun(options);
  const expected = `Bearer ${options.cronSecret}`;

  return withErrors(async (request) => {
    if (request.method !== 'POST') {
      throw noSuchRoute();
    }
    // Step 1. With a wrong or missing secret the request ends here: nothing has been read, and
    // nothing is changed.
    if (!sameText(request.headers.get('authorization') ?? '', expected)) {
      throw new ApiError('UNAUTHENTICATED', 'The request does not carry the right secret.');
    }
    // Steps 2 and 3. The answer waits for the run, and is `200` even when an account failed:
    // the counts say how many did (A24). A run that could not go through the accounts rejects,
    // and the wrapper answers `500 INTERNAL_ERROR`.
    return dataResponse(await run());
  }, log);
}
