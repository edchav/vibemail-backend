/**
 * What a test of the webhook starts from: two accounts, each signed in at a faked Microsoft of
 * its own and with a mailbox of its own, on the same stores in memory, and the webhook that
 * Microsoft calls for both (CONTRACT.md 4.8). Each faked Graph checks the webhook's address
 * with the validation handshake before it creates a subscription. Nothing here uses a network
 * or a database.
 */
import { createInMemoryMirror } from '../../src/db/mirror.memory';
import type { InMemoryMirror } from '../../src/db/mirror.memory';
import { createInMemoryWebhookDeliveries } from '../../src/db/webhook-deliveries.memory';
import type { InMemoryWebhookDeliveries } from '../../src/db/webhook-deliveries.memory';
import type { Handler } from '../../src/middleware/error';
import type { LogFields, LogLevel } from '../../src/middleware/log';
import { createGraphWebhook } from '../../src/webhook/graph';
import type { GraphWebhookOptions } from '../../src/webhook/graph';
import { WEBHOOK_URL } from './graph-world';
import { createSyncWorld } from './sync-world';
import type { SyncWorld } from './sync-world';

export interface LoggedLine {
  level: LogLevel;
  event: string;
  fields: LogFields;
}

export interface WebhookWorld {
  /** Two accounts behind the one webhook. */
  first: SyncWorld;
  second: SyncWorld;
  mirror: InMemoryMirror;
  deliveries: InMemoryWebhookDeliveries;
  /** The webhook as its function file exports it (8.5). */
  webhook: Handler;
  /** What the webhook wrote to its log. */
  logged: LoggedLine[];
  /** Every piece of work the webhook gave to `waitUntil`, in order. */
  handedOver: Promise<unknown>[];
  /** Resolves when the work that was given to `waitUntil` has ended. */
  settled(): Promise<void>;
  /** A request to the webhook with this body as it is. The query starts with `?`. */
  post(body: string | Uint8Array | null, query?: string): Promise<Response>;
  /** A delivery from Microsoft with these items. */
  deliver(...items: unknown[]): Promise<Response>;
  /** Everything in the stores, as text: for a test that says nothing was written. */
  stored(): string;
}

/**
 * `change` lets a test put something else in the place of a store, of the mailboxes or of
 * `waitUntil`.
 */
export async function createWebhookWorld(
  change: (options: GraphWebhookOptions) => GraphWebhookOptions = (options) => options,
): Promise<WebhookWorld> {
  const mirror = createInMemoryMirror();
  const deliveries = createInMemoryWebhookDeliveries();
  const first = await createSyncWorld(mirror, deliveries);
  const second = await createSyncWorld(mirror, deliveries);
  const worlds = [first, second];
  const worldOf = (accountId: string): SyncWorld | undefined =>
    worlds.find((world) => world.accountId === accountId);

  const logged: LoggedLine[] = [];
  const handedOver: Promise<unknown>[] = [];
  let waitedFor = 0;

  const webhook = createGraphWebhook(
    change({
      accounts: {
        getTokens: async (accountId) =>
          (await worldOf(accountId)?.accounts.getTokens(accountId)) ?? null,
      },
      syncStates: mirror.syncStates,
      folders: mirror.folders,
      messages: mirror.messages,
      deliveries,
      mailbox: (accountId) => {
        const world = worldOf(accountId);
        if (world === undefined) {
          throw new Error('The test has no mailbox for this account.');
        }
        // One unit of work for one account after a delivery (3.3): background work.
        return world.mailbox('background');
      },
      waitUntil: (work) => {
        handedOver.push(work);
      },
      log: (level, event, fields = {}) => {
        logged.push({ level, event, fields });
      },
    }),
  );
  first.graph.webhook = webhook;
  second.graph.webhook = webhook;

  const post: WebhookWorld['post'] = (body, query = '') =>
    webhook(
      new Request(`${WEBHOOK_URL}${query}`, {
        method: 'POST',
        headers: { 'content-type': 'application/json' },
        body,
      }),
    );

  return {
    first,
    second,
    mirror,
    deliveries,
    webhook,
    logged,
    handedOver,
    async settled() {
      while (waitedFor < handedOver.length) {
        waitedFor += 1;
        await handedOver[waitedFor - 1];
      }
    },
    post,
    deliver: (...items) => post(JSON.stringify({ value: items })),
    stored: () =>
      JSON.stringify([
        mirror.syncStates.rows(),
        mirror.folders.rows(),
        mirror.messages.rows(),
        deliveries.rows(),
        first.accounts.rows(),
        second.accounts.rows(),
      ]),
  };
}

/** A store in which every operation fails, and says in `touched` that it was asked. */
export function untouchable<T extends object>(store: T, touched: string[]): T {
  const copy: Record<string, unknown> = {};
  for (const name of Object.keys(store)) {
    copy[name] = (): never => {
      touched.push(name);
      throw new Error('This request must not touch the store.');
    };
  }
  return copy as T;
}
