import { randomUUID } from 'node:crypto';

import { createSync } from '../../src/sync';
import type { DailyResult, Sync } from '../../src/sync';
import { graphError } from '../helpers/fake-graph';
import type { GraphRequest } from '../helpers/fake-graph';
import {
  addMail,
  changed,
  createSyncWorld,
  lookInto,
  needNewSignIn,
  signInAndCatchUp,
  storedSubscription,
} from '../helpers/sync-world';
import type { SyncWorld } from '../helpers/sync-world';

// What the sync makes of a store that fails (CONTRACT.md 4.8, 5.3, 5.10, 5.13). The stores answer
// over a network: any call of them takes a while, and any of them can fail. The work may then
// fail, name the step that failed, or get it done in another way. What it must not do is to end as
// if all were well, because nothing would look for what is missing then: a mailbox setup is done
// again only when it has failed (5.3), and a catch-up runs only when one is requested (5.10). Nor
// may the work end before its calls have. The platform keeps the function for no longer (4.8).
//
// So each test does one kind of work as often as this work calls a store, and another call fails
// each time. Between them, the kinds of work come to every place in `src/sync/` that calls a
// store. A new place needs a kind of work that comes to it. Microsoft is faked at the HTTP
// boundary (2.2) and the stores are in memory. No test here uses a network or a database.

const refused = { status: 403, body: graphError('ErrorAccessDenied') };

/** The first request of a baseline (5.6, step 2). */
const isBaseline = (request: GraphRequest): boolean =>
  request.path.endsWith('/messages/delta') && request.query.$filter !== undefined;

/** The folder whose messages a request asks about, in either spelling of the path. */
const folderIn = (request: GraphRequest): string | null => {
  const found = /\/mailFolders(?:\/([^/]+)|\('([^']+)'\))\/messages/.exec(
    decodeURIComponent(request.path),
  );
  return found === null ? null : (found[1] ?? found[2] ?? null);
};

const requestCatchUp = (world: SyncWorld): Promise<void> =>
  world.mirror.syncStates.requestCatchUp(world.accountId, new Date().toISOString());

/** The answer of a store. It knows whether somebody has waited for it. */
class Answer<Value> extends Promise<Value> {
  isAwaited = false;

  override then<Done = Value, Failed = never>(
    onDone?: ((value: Value) => Done | PromiseLike<Done>) | null,
    onFailed?: ((reason: unknown) => Failed | PromiseLike<Failed>) | null,
  ): Promise<Done | Failed> {
    this.isAwaited = true;
    return super.then(onDone, onFailed);
  }
}

/** A call of a store that the work has made. */
interface StoreCall {
  name: string;
  answer: Answer<unknown>;
}

/**
 * The sync of a world whose stores fail at one call: the one with this number, from 1 on. None
 * fails at 0. `calls` holds the calls that were made, in their order. `meanwhile` is what other
 * work does before the first call of a name reaches the store.
 */
function syncThatFailsAt(
  world: SyncWorld,
  failing: number,
  meanwhile: Partial<Record<string, () => Promise<void>>> = {},
): { sync: Sync; calls: StoreCall[] } {
  const calls: StoreCall[] = [];
  const counted = <Store extends object>(name: string, store: Store): Store =>
    new Proxy(store, {
      get(target, property, receiver) {
        const value: unknown = Reflect.get(target, property, receiver);
        if (typeof value !== 'function') {
          return value;
        }
        const operation = value as (...given: unknown[]) => unknown;
        return (...given: unknown[]): Promise<unknown> => {
          const called = `${name}.${String(property)}`;
          const fails = calls.length + 1 === failing;
          const others = calls.some((call) => call.name === called) ? undefined : meanwhile[called];
          const answer = new Answer<unknown>((resolve, reject) => {
            if (fails) {
              reject(new Error('The database gave no answer.'));
            } else if (others !== undefined) {
              resolve(others().then(() => operation.apply(target, given)));
            } else {
              resolve(operation.apply(target, given));
            }
          });
          // A failure that nobody waits for is this test's to report. It must not end the run.
          Promise.prototype.then.call(answer, undefined, () => undefined);
          calls.push({ name: called, answer });
          return answer;
        };
      },
    });
  const sync = createSync({
    accountId: world.accountId,
    mailbox: world.mailbox('background'),
    accounts: counted('accounts', world.accounts),
    syncStates: counted('syncStates', world.mirror.syncStates),
    folders: counted('folders', world.mirror.folders),
    messages: counted('messages', world.mirror.messages),
    deliveries: counted('deliveries', world.deliveries),
  });
  return { sync, calls };
}

const notWaitedFor = (calls: StoreCall[]): string[] =>
  calls.filter(({ answer }) => !answer.isAwaited).map(({ name }) => name);

/** An account that is signed in, with five folders that are loaded. */
async function loaded(): Promise<{ world: SyncWorld; mail: string[] }> {
  const world = await createSyncWorld();
  const { graph } = world;
  const mail = addMail(graph, 'inbox-id', 6);
  graph.addFolder({ id: 'receipts', displayName: 'Receipts' });
  // More than 50, so its window starts after every message of the Inbox was received.
  addMail(graph, 'receipts', 51, 100);
  graph.addFolder({ id: 'gone', displayName: 'Gone' });
  graph.addFolder({ id: 'lost', displayName: 'Lost' });
  await signInAndCatchUp(world);
  return { world, mail };
}

/** Graph removes the account's subscription. Returns its id. */
function loseSubscription(world: SyncWorld): string {
  const id = storedSubscription(lookInto(world));
  world.graph.removeSubscription(id);
  return id;
}

/** One message is read, one is deleted, one goes into the bin, and one into another folder. */
function changeFour({ graph }: SyncWorld, mail: string[]): string[] {
  graph.changeMessage(mail[0], { isRead: true });
  graph.removeMessage(mail[1]);
  graph.moveMessage(mail[2], 'deleteditems-id');
  graph.moveMessage(mail[3], 'receipts');
  return mail.slice(0, 4);
}

describe('a call of a store', () => {
  /** What a kind of work comes to when one call of the stores fails in it. */
  interface Attempt {
    calls: StoreCall[];
    /** What the stores hold once the work, and what is due after it, are done. */
    left: unknown;
  }

  /** What is due after the work, on stores that are well again: a catch-up, if one is requested. */
  const afterwards = async (world: SyncWorld, calls: StoreCall[]): Promise<Attempt> => {
    const look = lookInto(world);
    const claimed = look.state().catch_up_started_at;
    if (claimed !== null) {
      // The claim could not be released. It has run out by the time of the next catch-up.
      await world.mirror.syncStates.releaseCatchUp(world.accountId, claimed);
    }
    await world.sync().runCatchUp();
    const { subscription_id: subscription } = look.state();
    return {
      calls,
      left: {
        isSubscribed: world.graph.subscriptions().some(({ id }) => id === subscription),
        folders: look.folders().map((id) => ({
          id,
          isLoaded: look.folder(id).initial_synced_at !== null,
          messages: look.mirroredIn(id).map((message) => [message, look.row(message)?.is_read]),
        })),
      },
    };
  };

  const deliver = async (
    world: SyncWorld,
    failing: number,
    items: ReturnType<typeof changed>,
  ): Promise<StoreCall[]> => {
    const { sync, calls } = syncThatFailsAt(world, failing);
    try {
      await sync.handleNotifications(items);
    } catch {
      // The row of the delivery stays, and leads to a catch-up later (4.8, 5.10).
      await requestCatchUp(world);
    }
    return calls;
  };

  it.each<[string, (failing: number) => Promise<Attempt>]>([
    [
      'the mailbox setup of a sign-in',
      async (failing) => {
        const world = await createSyncWorld();
        addMail(world.graph, 'inbox-id', 3);
        addMail(world.graph, 'archive-id', 2);
        const { sync, calls } = syncThatFailsAt(world, failing);
        try {
          await sync.setUpMailbox();
        } catch {
          // The sign-in fails, and the next one starts again at step 1 (5.3).
          await world.sync().setUpMailbox();
        }
        return afterwards(world, calls);
      },
    ],
    [
      'a delivery about messages that have changed',
      async (failing) => {
        const { world, mail } = await loaded();
        const calls = await deliver(world, failing, changed(...changeFour(world, mail)));
        return afterwards(world, calls);
      },
    ],
    [
      'a delivery about a message in a new folder',
      async (failing) => {
        const { world } = await loaded();
        world.graph.addFolder({ id: 'travel', displayName: 'Travel' });
        const [ticket] = addMail(world.graph, 'travel', 2);
        return afterwards(world, await deliver(world, failing, changed(ticket)));
      },
    ],
    [
      'a delivery that says that the subscription is gone',
      async (failing) => {
        const { world } = await loaded();
        const removedSubscriptionId = loseSubscription(world);
        const calls = await deliver(world, failing, { ...changed(), removedSubscriptionId });
        return afterwards(world, calls);
      },
    ],
    [
      'a delivery that says so, and Graph takes no new subscription',
      async (failing) => {
        const { world } = await loaded();
        const { graph } = world;
        const removedSubscriptionId = loseSubscription(world);
        // Graph still holds one of an earlier run. It goes first, and then the new one is refused.
        graph.addSubscription();
        const goOn = graph.intercept(({ method, path }) =>
          method === 'POST' && path === '/v1.0/subscriptions' && graph.subscriptions().length === 0
            ? refused
            : undefined,
        );
        const calls = await deliver(world, failing, { ...changed(), removedSubscriptionId });
        goOn();
        return afterwards(world, calls);
      },
    ],
    [
      'a delivery for an account that needs a new sign-in',
      async (failing) => {
        const { world, mail } = await loaded();
        const { accounts, accountId } = world;
        const [account] = accounts.rows();
        const removedSubscriptionId = loseSubscription(world);
        await needNewSignIn(world);
        const calls = await deliver(world, failing, {
          ...changed(...changeFour(world, mail)),
          removedSubscriptionId,
        });
        // The sign-in below requests a catch-up in any case. So the request that the delivery leads
        // to is looked for before it (4.8 step 5, 5.8).
        expect(lookInto(world).state().catch_up_requested_at).not.toBeNull();
        // The next sign-in requests a catch-up, makes the account active and repairs (4.1).
        await requestCatchUp(world);
        await accounts.saveSignIn({
          accountId,
          microsoftUserId: account.microsoft_user_id,
          email: account.email,
          displayName: account.display_name,
          tokenCacheCiphertext: account.token_cache_ciphertext ?? '',
          grantedScopes: account.granted_scopes,
        });
        await world.sync().repair();
        return afterwards(world, calls);
      },
    ],
    [
      'the repair of a sign-in, while other work repairs as well',
      async (failing) => {
        const { world } = await loaded();
        await world.mirror.syncStates.clearSubscription(world.accountId, loseSubscription(world));
        // The other work stores its subscription first (5.4).
        const { sync, calls } = syncThatFailsAt(world, failing, {
          'syncStates.storeSubscription': () => world.sync().repair(),
        });
        try {
          await sync.repair();
        } catch {
          // The sign-in fails, and the next one repairs again (5.11).
          await world.sync().repair();
        }
        return afterwards(world, calls);
      },
    ],
    [
      'a catch-up',
      async (failing) => {
        const { world, mail } = await loaded();
        const { graph } = world;
        // The setup of a new folder was cut off, and a message that it had stored is gone now.
        graph.addFolder({ id: 'travel', displayName: 'Travel' });
        const [ticket] = addMail(graph, 'travel', 2);
        const goOn = graph.intercept((request) =>
          isBaseline(request) && folderIn(request) === 'travel' ? refused : undefined,
        );
        await requestCatchUp(world);
        expect(await world.sync().runCatchUp()).toMatchObject({ status: 'incomplete' });
        goOn();
        graph.removeMessage(ticket);
        // Graph no longer knows the links of two folders. And four folders are gone, each at
        // another request: the changes, the reload, the first messages and the baseline.
        const unknown = ['archive-id', 'lost'].map((id) => lookInto(world).folder(id).delta_link);
        graph.addFolder({ id: 'gone-new', displayName: 'Gone and new' });
        graph.addFolder({ id: 'gone-soon', displayName: 'Gone soon' });
        graph.intercept((request) => {
          if (unknown.includes(request.url)) {
            return { status: 410, body: graphError('SyncStateNotFound') };
          }
          const folderId = folderIn(request) ?? '';
          return ['gone', 'lost', 'gone-new'].includes(folderId) ||
            (folderId === 'gone-soon' && isBaseline(request))
            ? { status: 404, body: graphError('ErrorItemNotFound') }
            : undefined;
        });
        changeFour(world, mail);
        // Nothing is requested any more. What leads to the catch-up is a delivery of ten minutes
        // ago, whose work was cut off (5.10).
        await world.mirror.syncStates.clearCatchUpRequest(
          world.accountId,
          lookInto(world).state().catch_up_requested_at ?? '',
        );
        expect(lookInto(world).state().catch_up_requested_at).toBeNull();
        await world.deliveries.note([
          {
            id: randomUUID(),
            accountId: world.accountId,
            receivedAt: new Date(Date.now() - 10 * 60_000).toISOString(),
          },
        ]);
        const { sync, calls } = syncThatFailsAt(world, failing);
        await sync.runCatchUp().catch(() => undefined);
        return afterwards(world, calls);
      },
    ],
  ])(
    'is waited for, and its failure loses nothing: %s',
    async (_work, attempt) => {
      const whole = await attempt(0);
      expect(whole.left).toMatchObject({ isSubscribed: true });
      expect(notWaitedFor(whole.calls)).toEqual([]);

      const lost: string[] = [];
      for (let failing = 1; failing <= whole.calls.length; failing += 1) {
        const { calls, left } = await attempt(failing);
        if (JSON.stringify(left) !== JSON.stringify(whole.left)) {
          lost.push(`${calls[failing - 1].name}, call ${failing} of ${whole.calls.length}`);
        }
      }
      expect(lost).toEqual([]);
    },
    60_000,
  );

  // Nobody asks again before the next day, so its four counts have to say what became of it. In
  // this engine a failed call of a store fails its step, and the account counts as failed even when
  // the catch-up then does that step again and succeeds. An engine that repeated the call within
  // the step, and got its answer then, would have done every step and could count the account as
  // renewed (5.13). The contract leaves that open, and these two tests do not.
  it.each<[string, (world: SyncWorld) => Promise<void>]>([
    ['with a catch-up that is requested', requestCatchUp],
    ['with a folder round that finds a new folder', async () => undefined],
  ])(
    'is waited for by the daily run as well, and an account at which one failed counts as failed (5.13): %s',
    async (_what, prepare) => {
      const attempt = async (
        failing: number,
      ): Promise<{ calls: StoreCall[]; result: DailyResult | 'rejected' }> => {
        const { world, mail } = await loaded();
        world.graph.addFolder({ id: 'travel', displayName: 'Travel' });
        addMail(world.graph, 'travel', 2);
        changeFour(world, mail);
        await prepare(world);
        const { sync, calls } = syncThatFailsAt(world, failing);
        // The run over every account counts one whose steps reject as failed too.
        const result = await sync.runDailySteps().catch(() => 'rejected' as const);
        return { calls, result };
      };
      const whole = await attempt(0);
      expect(whole.result).toEqual({ status: 'renewed' });
      expect(notWaitedFor(whole.calls)).toEqual([]);

      const unsaid: string[] = [];
      for (let failing = 1; failing <= whole.calls.length; failing += 1) {
        const { calls, result } = await attempt(failing);
        if (result !== 'rejected' && result.status !== 'failed') {
          unsaid.push(`${calls[failing - 1].name}, call ${failing}: ${result.status}`);
        }
      }
      expect(unsaid).toEqual([]);
    },
    60_000,
  );
});
