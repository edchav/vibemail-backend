/**
 * What a test of the daily run starts from: accounts that have signed in, each at a faked
 * Microsoft of its own and with a mailbox of its own, on one mirror and one store of deliveries
 * in memory, and the cron endpoint that Vercel calls for all of them (CONTRACT.md 4.9, 5.13).
 * Each account is in the account store of its own world, and the daily run is given them as
 * one store. Nothing here uses a network or a database.
 */
import { randomBytes } from 'node:crypto';

import { createCronHandler, createDailyRun } from '../../src/cron/maintenance';
import type { CronHandlerOptions, DailyRunCounts } from '../../src/cron/maintenance';
import { createInMemoryMirror } from '../../src/db/mirror.memory';
import type { InMemoryMirror } from '../../src/db/mirror.memory';
import { createInMemoryWebhookDeliveries } from '../../src/db/webhook-deliveries.memory';
import type { InMemoryWebhookDeliveries } from '../../src/db/webhook-deliveries.memory';
import type { SyncMailbox } from '../../src/sync';
import { createSyncWorld } from './sync-world';
import type { SyncWorld } from './sync-world';
import type { LoggedLine } from './webhook-world';

/** Where Vercel calls the cron endpoint of the tests' engine (4.9). */
const CRON_URL = 'https://engine.example.com/api/cron/maintenance';

/** The mailbox of an id that is no account: whatever is asked of it fails. */
function mailboxOfNoAccount(): SyncMailbox {
  return new Proxy({} as SyncMailbox, {
    get: () => (): never => {
      throw new Error('The test has no mailbox for this account.');
    },
  });
}

/** What a test sends to the cron endpoint in place of what Vercel sends. */
export interface CronCall {
  method?: string;
  /** The whole `Authorization` header. Null sends none. Left out, it is the one Vercel sends. */
  authorization?: string | null;
  /** Starts with `?`. */
  query?: string;
  body?: string | Uint8Array;
  headers?: Record<string, string>;
}

export interface CronWorld {
  /**
   * The accounts of the engine, in the order of their ids, which is the order in which the
   * daily run takes them. None has a mailbox that is set up: a test does that for the ones
   * that are to have one.
   */
  accounts: SyncWorld[];
  mirror: InMemoryMirror;
  deliveries: InMemoryWebhookDeliveries;
  /** What `CRON_SECRET` holds in the engine of the tests. */
  secret: string;
  /** The daily run by itself (5.13). */
  run(): Promise<DailyRunCounts>;
  /** What the daily run and the endpoint wrote to the log. */
  logged: LoggedLine[];
  /** A call of the endpoint as Vercel makes it, but for what `sent` says. */
  call(sent?: CronCall): Promise<Response>;
  /** Everything in the stores, as text: for a test that says nothing was written. */
  stored(): string;
}

/**
 * `change` lets a test put something else in the place of a store, of the mailboxes or of the
 * secret.
 */
export async function createCronWorld(
  numberOfAccounts = 2,
  change: (options: CronHandlerOptions) => CronHandlerOptions = (options) => options,
): Promise<CronWorld> {
  const mirror = createInMemoryMirror();
  const deliveries = createInMemoryWebhookDeliveries();
  const worlds: SyncWorld[] = [];
  for (let made = 0; made < numberOfAccounts; made += 1) {
    worlds.push(await createSyncWorld(mirror, deliveries));
  }
  worlds.sort((one, other) => (one.accountId < other.accountId ? -1 : 1));
  const worldOf = (accountId: string): SyncWorld | undefined =>
    worlds.find((world) => world.accountId === accountId);

  // No secret is written down anywhere: every world has one of its own.
  const secret = randomBytes(24).toString('base64url');
  const logged: LoggedLine[] = [];

  const options = change({
    // Each account is in the store of its own world. The daily run sees them as one store.
    accounts: {
      listIds: async () =>
        (await Promise.all(worlds.map((world) => world.accounts.listIds()))).flat().sort(),
      getTokens: async (accountId) =>
        (await worldOf(accountId)?.accounts.getTokens(accountId)) ?? null,
    },
    syncStates: mirror.syncStates,
    folders: mirror.folders,
    messages: mirror.messages,
    deliveries,
    // One unit of work for one account in the daily run (3.3): background work. As the
    // provider's own factory does, this one makes a mailbox for any id: that an id is no
    // account shows only when something is asked of its mailbox.
    mailbox: (accountId) => worldOf(accountId)?.mailbox('background') ?? mailboxOfNoAccount(),
    cronSecret: secret,
    log: (level, event, fields = {}) => {
      logged.push({ level, event, fields });
    },
  });
  const cron = createCronHandler(options);

  return {
    accounts: worlds,
    mirror,
    deliveries,
    secret,
    run: createDailyRun(options),
    logged,
    call(sent = {}) {
      const authorization = sent.authorization === undefined ? `Bearer ${secret}` : sent.authorization;
      return cron(
        new Request(`${CRON_URL}${sent.query ?? ''}`, {
          method: sent.method ?? 'POST',
          headers: {
            ...(authorization === null ? {} : { authorization }),
            ...sent.headers,
          },
          ...(sent.body === undefined ? {} : { body: sent.body }),
        }),
      );
    },
    stored: () =>
      JSON.stringify([
        mirror.syncStates.rows(),
        mirror.folders.rows(),
        mirror.messages.rows(),
        deliveries.rows(),
        ...worlds.map((world) => world.accounts.rows()),
      ]),
  };
}
