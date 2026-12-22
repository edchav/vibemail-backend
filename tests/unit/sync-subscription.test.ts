import { createHash, randomUUID } from 'node:crypto';

import type { SyncStateStore } from '../../src/db/sync-states';
import { createSync } from '../../src/sync';
import type { CatchUpResult, SyncFailure } from '../../src/sync';
import { ProviderError } from '../../src/types/provider';
import { graphError } from '../helpers/fake-graph';
import type { GraphRequest } from '../helpers/fake-graph';
import { WEBHOOK_URL } from '../helpers/graph-world';
import {
  addMail,
  changed,
  createSyncWorld,
  failureOf,
  firstLoads,
  lookInto,
  pause,
} from '../helpers/sync-world';
import type { SyncLook, SyncWorld } from '../helpers/sync-world';

// The subscription of an account (CONTRACT.md 5.4) as the sync keeps it: created in mailbox
// setup (5.3), kept or created by repair at a later sign-in (5.11), renewed or created by a
// catch-up (5.10, step 2). And the look for deliveries of the webhook that were cut off, which
// comes before a catch-up (5.10). Microsoft is faked at the HTTP boundary (2.2) and the stores
// are in memory. No test here uses a network or a database.

const SUBSCRIPTIONS = '/v1.0/subscriptions';
const FOLDER_TREE = '/v1.0/me/mailFolders/delta';
const INBOX_MESSAGES = '/v1.0/me/mailFolders/inbox-id/messages';
const MINUTE = 60_000;
const SIX_DAYS_MS = 6 * 24 * 60 * MINUTE;

const refused = { status: 403, body: graphError('ErrorAccessDenied') };
const exists = { status: 409, body: graphError('ExtensionError') };

/** The engine's own failure when Graph answers the creation that follows the deletions with 409 too. */
const STILL_REFUSED = 'Graph still has a subscription after every one it listed was deleted.';

/** The engine's own failure when the stored subscription is another one at each of its attempts. */
const GAVE_UP = 'The stored subscription changed again and again while a new one was stored.';

const sha256 = (text: string): string => createHash('sha256').update(text).digest('hex');

const isAboutSubscriptions = (request: GraphRequest): boolean =>
  request.path.startsWith(SUBSCRIPTIONS);

const isCreation = (request: GraphRequest): boolean =>
  request.method === 'POST' && request.path === SUBSCRIPTIONS;

const isRenewal = (request: GraphRequest): boolean =>
  request.method === 'PATCH' && isAboutSubscriptions(request);

/** The requests about subscriptions as method and path, from the request `from` on. */
const subscriptionRequests = (world: SyncWorld, from = 0): string[] =>
  world.graph.requests
    .slice(from)
    .filter(isAboutSubscriptions)
    .map((request) => `${request.method} ${request.path}`);

/** The `clientState` that a creation sent to Graph. */
const clientStateIn = (request: GraphRequest | undefined): string => {
  const body = request?.body;
  if (typeof body !== 'object' || body === null || !('clientState' in body)) {
    throw new Error('The request carries no clientState.');
  }
  return String(body.clientState);
};

const minutesFromNow = (minutes: number): string =>
  new Date(Date.now() + minutes * MINUTE).toISOString();

const requestCatchUp = (world: SyncWorld): Promise<void> =>
  world.mirror.syncStates.requestCatchUp(world.accountId, new Date().toISOString());

/** The first sign-in, and the catch-up that follows it. */
async function signInAndCatchUp(world: SyncWorld): Promise<void> {
  await world.sync().setUpMailbox();
  expect(await world.sync().runCatchUp()).toEqual({ status: 'completed' });
}

/** The id of the subscription that the store holds for the account. */
function storedSubscription(look: SyncLook): string {
  const id = look.state().subscription_id;
  if (id === null) {
    throw new Error('The account has no subscription in the store.');
  }
  return id;
}

/** The account has lost its subscription: the store holds none, and neither does Graph. */
async function loseSubscription(world: SyncWorld): Promise<void> {
  const id = storedSubscription(lookInto(world));
  await world.mirror.syncStates.clearSubscription(world.accountId, id);
  world.graph.removeSubscription(id);
}

function failuresOf(result: CatchUpResult): SyncFailure[] {
  if (result.status !== 'incomplete') {
    throw new Error(`Expected a catch-up that is incomplete, and it is ${result.status}.`);
  }
  return result.failures;
}

/** The words of a store that a test makes fail. */
const NO_ANSWER = 'The store did not answer.';

/**
 * A sync of the account that tells the test of every request to take a subscription out of the
 * store, before the store gets it. `before` is given the number of the request, counted from 1,
 * and may throw in the store's place, or take its time. `cleared` lists every such request by
 * the id it named, the failed ones included.
 */
function syncWithItsClearsWatched(
  ofWorld: SyncWorld,
  before: (call: number) => void | Promise<void>,
): { sync: ReturnType<typeof createSync>; cleared: string[] } {
  const { mirror, accountId } = ofWorld;
  const cleared: string[] = [];
  const sync = createSync({
    accountId,
    mailbox: ofWorld.mailbox('background'),
    accounts: ofWorld.accounts,
    syncStates: {
      ...mirror.syncStates,
      clearSubscription: async (account, subscriptionId) => {
        cleared.push(subscriptionId);
        await before(cleared.length);
        return mirror.syncStates.clearSubscription(account, subscriptionId);
      },
    },
    folders: mirror.folders,
    messages: mirror.messages,
    deliveries: ofWorld.deliveries,
  });
  return { sync, cleared };
}

/**
 * A sync of the account whose store of the sync states does what `store` says, where it says
 * anything, and what the world's own store does everywhere else.
 */
function syncWith(
  ofWorld: SyncWorld,
  store: Partial<SyncStateStore>,
): ReturnType<typeof createSync> {
  const { mirror, accountId } = ofWorld;
  return createSync({
    accountId,
    mailbox: ofWorld.mailbox('background'),
    accounts: ofWorld.accounts,
    syncStates: { ...mirror.syncStates, ...store },
    folders: mirror.folders,
    messages: mirror.messages,
    deliveries: ofWorld.deliveries,
  });
}

/** The store does not answer the request with this number, and answers every other one. */
const failsAt =
  (number: number) =>
  (call: number): void => {
    if (call === number) {
      throw new Error(NO_ANSWER);
    }
  };

let world: SyncWorld;
let look: SyncLook;

beforeEach(async () => {
  world = await createSyncWorld();
  look = lookInto(world);
});

describe('the subscription in mailbox setup (5.3, 5.4)', () => {
  it('is created after the folder round, and before the Inbox is loaded', async () => {
    const { graph } = world;
    addMail(graph, 'inbox-id', 3);

    await world.sync().setUpMailbox();

    const created = graph.requests.findIndex(isCreation);
    const earlier = graph.requests.slice(0, created);
    const later = graph.requests.slice(created + 1);
    expect(earlier[0]?.path).toBe(FOLDER_TREE);
    expect(earlier.every((request) => !request.path.includes('/messages'))).toBe(true);
    expect(later.length).toBeGreaterThan(0);
    expect(later.every((request) => request.path.includes('/messages'))).toBe(true);
    expect(subscriptionRequests(world)).toEqual([`POST ${SUBSCRIPTIONS}`]);
  });

  it('is for the whole mailbox, at the address of the webhook', async () => {
    const { graph } = world;

    await world.sync().setUpMailbox();

    expect(graph.subscriptions()).toEqual([
      expect.objectContaining({
        changeType: 'created,updated,deleted',
        resource: 'me/messages',
        notificationUrl: WEBHOOK_URL,
        lifecycleNotificationUrl: WEBHOOK_URL,
        immutableIds: true,
      }),
    ]);
  });

  it('stores the id and the expiry that Graph answered', async () => {
    const { graph } = world;
    const before = Date.now();

    await world.sync().setUpMailbox();

    const [held] = graph.subscriptions();
    const state = look.state();
    expect(state.subscription_id).toBe(held.id);
    expect(Date.parse(state.subscription_expires_at ?? '')).toBe(
      Date.parse(held.expirationDateTime),
    );
    expect(Date.parse(state.subscription_expires_at ?? '')).toBeGreaterThanOrEqual(
      before + SIX_DAYS_MS,
    );
  });

  it('sends 32 random bytes as its clientState, and stores their hash alone', async () => {
    const { graph, mirror, accounts } = world;

    await world.sync().setUpMailbox();

    const clientState = clientStateIn(graph.requests.find(isCreation));
    expect(clientState).toMatch(/^[0-9a-f]{64}$/);
    expect(look.state().client_state_hash).toBe(sha256(clientState));
    const stored = JSON.stringify([
      mirror.syncStates.rows(),
      mirror.folders.rows(),
      accounts.rows(),
      world.deliveries.rows(),
    ]);
    expect(stored).not.toContain(clientState);
  });

  it('gives every subscription a clientState of its own', async () => {
    const other = await createSyncWorld(world.mirror, world.deliveries);

    await world.sync().setUpMailbox();
    await other.sync().setUpMailbox();
    await loseSubscription(world);
    await world.sync().repair();

    const sent = [
      ...world.graph.requests.filter(isCreation),
      ...other.graph.requests.filter(isCreation),
    ].map(clientStateIn);
    expect(sent).toHaveLength(3);
    expect(new Set(sent).size).toBe(3);
  });

  it('requests no catch-up for the subscription of an account that is still in setup', async () => {
    const { graph } = world;
    graph.intercept((request) => (request.path === INBOX_MESSAGES ? refused : undefined));

    await failureOf(world.sync().setUpMailbox());

    expect(look.state()).toMatchObject({
      subscription_id: graph.subscriptions()[0]?.id,
      initial_synced_at: null,
      catch_up_requested_at: null,
    });
  });

  it('fails when the subscription cannot be created, and the next sign-in completes it (T2.5)', async () => {
    const { graph } = world;
    addMail(graph, 'inbox-id', 3);
    const stop = graph.intercept((request) => (isCreation(request) ? refused : undefined));

    const failure = await failureOf(world.sync().setUpMailbox());

    expect(failure).toBeInstanceOf(ProviderError);
    expect(failure).toMatchObject({ code: 'PROVIDER_FORBIDDEN' });
    expect(look.state()).toMatchObject({
      subscription_id: null,
      subscription_expires_at: null,
      client_state_hash: null,
      initial_synced_at: null,
      catch_up_requested_at: null,
    });
    // The Inbox comes after the subscription, so nothing of it was asked for.
    expect(firstLoads(graph)).toEqual([]);

    stop();
    await world.sync().setUpMailbox();

    expect(look.state().initial_synced_at).not.toBeNull();
    expect(look.state().subscription_id).toBe(graph.subscriptions()[0]?.id);
    expect(look.mirrored()).toHaveLength(3);
  });

  it('keeps the subscription of a setup that failed after it, and creates no second one', async () => {
    const { graph } = world;
    const stop = graph.intercept((request) =>
      request.path === INBOX_MESSAGES ? refused : undefined,
    );
    await failureOf(world.sync().setUpMailbox());
    const first = storedSubscription(look);
    stop();

    await world.sync().setUpMailbox();

    expect(look.state().subscription_id).toBe(first);
    expect(look.state().initial_synced_at).not.toBeNull();
    expect(subscriptionRequests(world)).toEqual([`POST ${SUBSCRIPTIONS}`]);
  });

  it('two first sign-ins that overlap end with the one subscription that Graph holds (T2.5)', async () => {
    const { graph } = world;
    addMail(graph, 'inbox-id', 3);

    await Promise.all([world.sync().setUpMailbox(), world.sync().setUpMailbox()]);

    const atGraph = graph.subscriptions();
    expect(atGraph).toHaveLength(1);
    expect(look.state()).toMatchObject({
      subscription_id: atGraph[0].id,
      client_state_hash: sha256(atGraph[0].clientState ?? ''),
    });
    expect(look.state().initial_synced_at).not.toBeNull();
    expect(look.mirrored()).toHaveLength(3);
  });

  it('sends nothing more once mailbox setup is complete', async () => {
    const { graph } = world;
    await world.sync().setUpMailbox();
    const before = graph.requests.length;

    await world.sync().setUpMailbox();

    expect(graph.requests).toHaveLength(before);
  });
});

describe('a subscription that Graph has already (5.4)', () => {
  it('is deleted with every other one that Graph lists, and a new one is created', async () => {
    const { graph } = world;
    const earlier = graph.addSubscription();
    // One for other change types is in nobody's way, and Graph lists it all the same.
    const other = graph.addSubscription({ changeType: 'created' });

    await world.sync().setUpMailbox();

    expect(subscriptionRequests(world)).toEqual([
      `POST ${SUBSCRIPTIONS}`,
      `GET ${SUBSCRIPTIONS}`,
      `DELETE ${SUBSCRIPTIONS}/${earlier}`,
      `DELETE ${SUBSCRIPTIONS}/${other}`,
      `POST ${SUBSCRIPTIONS}`,
    ]);
    const held = graph.subscriptions();
    expect(held).toHaveLength(1);
    expect(held[0].id).not.toBe(earlier);
    expect(held[0].id).not.toBe(other);
    expect(look.state().subscription_id).toBe(held[0].id);
    expect(look.state().initial_synced_at).not.toBeNull();
  });

  it('stores the hash of the clientState that the subscription in the end has', async () => {
    const { graph } = world;
    graph.addSubscription();

    await world.sync().setUpMailbox();

    const [held] = graph.subscriptions();
    expect(held.clientState).toMatch(/^[0-9a-f]{64}$/);
    expect(look.state().client_state_hash).toBe(sha256(held.clientState ?? ''));
  });

  it('is a failure when Graph still refuses after every listed one is deleted', async () => {
    const { graph } = world;
    graph.intercept((request) => (isCreation(request) ? exists : undefined));

    const failure = await failureOf(world.sync().setUpMailbox());

    // The engine's own failure, in its own words: nothing that broke on the way.
    expect(failure).toBeInstanceOf(Error);
    expect(failure).not.toBeInstanceOf(ProviderError);
    expect(failure).toMatchObject({ message: STILL_REFUSED });
    expect(subscriptionRequests(world)).toEqual([
      `POST ${SUBSCRIPTIONS}`,
      `GET ${SUBSCRIPTIONS}`,
      `POST ${SUBSCRIPTIONS}`,
    ]);
    expect(look.state()).toMatchObject({ subscription_id: null, initial_synced_at: null });
  });

  it('takes a subscription that it deleted at Graph out of the store when its own creation is refused afterwards', async () => {
    const { graph, mirror, accountId } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);
    let creations = 0;
    let other = '';
    graph.intercept(async (request) => {
      if (!isCreation(request)) {
        return undefined;
      }
      creations += 1;
      if (creations === 1) {
        // Another piece of work has created a subscription, and stores it at this moment.
        other = graph.addSubscription();
        await mirror.syncStates.storeSubscription(accountId, {
          subscriptionId: other,
          expiresAt: minutesFromNow(60),
          clientStateHash: 'ab'.repeat(32),
          replaces: [],
          now: new Date().toISOString(),
        });
        return undefined;
      }
      // The creation that follows the deletion cannot be made.
      return refused;
    });

    const failure = await failureOf(world.sync().repair());

    expect(failure).toMatchObject({ code: 'PROVIDER_FORBIDDEN' });
    expect(graph.subscriptions()).toEqual([]);
    // The store would otherwise name a subscription that is gone, with its expiry still ahead,
    // and the next sign-in would keep it.
    expect(look.state()).toMatchObject({
      subscription_id: null,
      subscription_expires_at: null,
      client_state_hash: null,
    });
  });

  it('takes a subscription that it deleted at Graph out of the store when the next one it lists cannot be deleted', async () => {
    const { graph, mirror, accountId } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);
    let creations = 0;
    let other = '';
    let stays = '';
    graph.intercept(async (request) => {
      if (isCreation(request)) {
        creations += 1;
        if (creations === 1) {
          // Another piece of work has created a subscription, and stores it at this moment.
          other = graph.addSubscription();
          await mirror.syncStates.storeSubscription(accountId, {
            subscriptionId: other,
            expiresAt: minutesFromNow(60),
            clientStateHash: 'ab'.repeat(32),
            replaces: [],
            now: new Date().toISOString(),
          });
          // Graph lists one more, for other change types.
          stays = graph.addSubscription({ changeType: 'created' });
        }
        return undefined;
      }
      // The second one that Graph lists cannot be deleted.
      const isDeletionOfTheSecond =
        request.method === 'DELETE' && request.path === `${SUBSCRIPTIONS}/${stays}`;
      return isDeletionOfTheSecond ? refused : undefined;
    });

    const failure = await failureOf(world.sync().repair());

    expect(failure).toMatchObject({ code: 'PROVIDER_FORBIDDEN' });
    // The work ends at the deletion that failed: nothing is created after it.
    expect(creations).toBe(1);
    expect(graph.subscriptions().map((subscription) => subscription.id)).toEqual([stays]);
    // The first one is gone at Graph by then, and the store names it no longer.
    expect(look.state()).toMatchObject({
      subscription_id: null,
      subscription_expires_at: null,
      client_state_hash: null,
    });
  });

  it('keeps a listed one in the store when it cannot be deleted at Graph', async () => {
    const { graph, mirror, accountId } = world;
    await signInAndCatchUp(world);
    const old = storedSubscription(look);
    // By the store's clock it has run out. Graph still holds it.
    await mirror.syncStates.storeSubscriptionExpiry(accountId, old, minutesFromNow(-1));
    graph.intercept((request) => (request.method === 'DELETE' ? refused : undefined));

    const failure = await failureOf(world.sync().repair());

    expect(failure).toMatchObject({ code: 'PROVIDER_FORBIDDEN' });
    // Graph goes on delivering for it, and the webhook knows those items by this row.
    expect(graph.subscriptions().map((subscription) => subscription.id)).toEqual([old]);
    expect(look.state().subscription_id).toBe(old);
  });

  it('has taken every one it deleted out of the store before it creates its own', async () => {
    const { graph, mirror, accountId } = world;
    // Graph lists one for other change types before the account's own.
    graph.addSubscription({ changeType: 'created' });
    await signInAndCatchUp(world);
    const old = storedSubscription(look);
    // By the store's clock it has run out. Graph still holds it.
    await mirror.syncStates.storeSubscriptionExpiry(accountId, old, minutesFromNow(-1));
    // The creation that follows the deletions gets no answer for now.
    const held = graph.holdFirst(
      (request) => isCreation(request) && graph.subscriptions().length === 0,
    );

    const repair = world.sync().repair();
    await held.arrived;

    // Were the work cut off here, the next sign-in would keep a subscription that is gone.
    expect(look.state()).toMatchObject({
      subscription_id: null,
      subscription_expires_at: null,
      client_state_hash: null,
    });

    held.release();
    await repair;
    const atGraph = graph.subscriptions();
    expect(atGraph).toHaveLength(1);
    expect(look.state().subscription_id).toBe(atGraph[0].id);
  });

  it('tries once more to take a deleted one out of the store when the store failed at first', async () => {
    const { graph, mirror, accountId } = world;
    await signInAndCatchUp(world);
    const old = storedSubscription(look);
    // By the store's clock it has run out. Graph still holds it.
    await mirror.syncStates.storeSubscriptionExpiry(accountId, old, minutesFromNow(-1));
    let clears = 0;
    const sync = createSync({
      accountId,
      mailbox: world.mailbox('background'),
      accounts: world.accounts,
      syncStates: {
        ...mirror.syncStates,
        clearSubscription: async (account, subscriptionId) => {
          clears += 1;
          if (clears === 1) {
            throw new Error('The store did not answer.');
          }
          return mirror.syncStates.clearSubscription(account, subscriptionId);
        },
      },
      folders: mirror.folders,
      messages: mirror.messages,
      deliveries: world.deliveries,
    });

    const failure = await failureOf(sync.repair());

    expect(failure).toMatchObject({ message: 'The store did not answer.' });
    // The subscription is gone at Graph by then, whatever the store did.
    expect(graph.subscriptions()).toEqual([]);
    expect(look.state()).toMatchObject({
      subscription_id: null,
      subscription_expires_at: null,
      client_state_hash: null,
    });
  });

  it('is a failure when a listed one cannot be deleted, and nothing is created then', async () => {
    const { graph } = world;
    const earlier = graph.addSubscription();
    graph.intercept((request) => (request.method === 'DELETE' ? refused : undefined));

    const failure = await failureOf(world.sync().setUpMailbox());

    expect(failure).toMatchObject({ code: 'PROVIDER_FORBIDDEN' });
    expect(subscriptionRequests(world)).toEqual([
      `POST ${SUBSCRIPTIONS}`,
      `GET ${SUBSCRIPTIONS}`,
      `DELETE ${SUBSCRIPTIONS}/${earlier}`,
    ]);
    expect(look.state().subscription_id).toBeNull();
  });

  it('takes the one it deleted out of the store again when Microsoft ends the grant at the next deletion', async () => {
    const { graph, mirror, accounts, accountId } = world;
    await signInAndCatchUp(world);
    const own = storedSubscription(look);
    // By the store's clock it has run out. Graph still holds it.
    await mirror.syncStates.storeSubscriptionExpiry(accountId, own, minutesFromNow(-1));
    // Graph lists one more after it, for other change types.
    const next = graph.addSubscription({ changeType: 'created' });
    graph.intercept(async (request) => {
      if (request.method !== 'DELETE' || request.path !== `${SUBSCRIPTIONS}/${next}`) {
        return undefined;
      }
      if (!graph.refusesEveryToken) {
        // Other work had the account's own from Graph before the deletion, and stores it now.
        await mirror.syncStates.storeSubscription(accountId, {
          subscriptionId: own,
          expiresAt: minutesFromNow(60),
          clientStateHash: 'ab'.repeat(32),
          replaces: [],
          now: new Date().toISOString(),
        });
        graph.refusesEveryToken = true;
      }
      return undefined;
    });
    const before = graph.requests.length;

    const failure = await failureOf(world.sync().repair());

    // The caller ends the work of the account on this error, so it has to be this one.
    expect(failure).toBeInstanceOf(ProviderError);
    expect(failure).toMatchObject({ code: 'REAUTH_REQUIRED' });
    expect((await accounts.getTokens(accountId))?.status).toBe('reauth_required');
    // The deletion was tried, and once more with a new token. Nothing came after it.
    expect(graph.requests.slice(before).map((request) => `${request.method} ${request.path}`)).toEqual([
      `POST ${SUBSCRIPTIONS}`,
      `GET ${SUBSCRIPTIONS}`,
      `DELETE ${SUBSCRIPTIONS}/${own}`,
      `DELETE ${SUBSCRIPTIONS}/${next}`,
      `DELETE ${SUBSCRIPTIONS}/${next}`,
    ]);
    expect(graph.subscriptions().map((subscription) => subscription.id)).toEqual([next]);
    // The account's own is gone at Graph, whatever other work stored in the meantime.
    expect(look.state()).toMatchObject({
      subscription_id: null,
      subscription_expires_at: null,
      client_state_hash: null,
    });
  });

  it('leaves its own new one in the store when the store took it and did not answer', async () => {
    const { graph, mirror, accountId } = world;
    await signInAndCatchUp(world);
    const old = storedSubscription(look);
    // By the store's clock it has run out. Graph still holds it, so it is deleted.
    await mirror.syncStates.storeSubscriptionExpiry(accountId, old, minutesFromNow(-1));
    const sync = syncWith(world, {
      storeSubscription: async (account, subscription) => {
        // The write arrives, and its answer is lost on the way back.
        await mirror.syncStates.storeSubscription(account, subscription);
        throw new Error(NO_ANSWER);
      },
    });

    const failure = await failureOf(sync.repair());

    expect(failure).toMatchObject({ message: NO_ANSWER });
    // What this work takes out of the store after a failure is what it deleted, and not what
    // it created. Graph holds the new one alone, and the store names it: its notifications are
    // accepted.
    const atGraph = graph.subscriptions();
    expect(atGraph).toHaveLength(1);
    expect(atGraph[0].id).not.toBe(old);
    expect(look.state()).toMatchObject({
      subscription_id: atGraph[0].id,
      client_state_hash: sha256(atGraph[0].clientState ?? ''),
    });
  });

  describe('when its own creation is refused after other work has stored a deleted one again', () => {
    /**
     * Graph lists one for other change types before the account's own, which has run out by the
     * store's clock. Both are deleted, and each deletion is followed by a request to take that
     * one out of the store. Other work stores the account's own again while the creation that
     * follows is refused. The third request to take one out is therefore the first one after the
     * refusal, and it names the other one. `before` is what the store does with each request.
     */
    const repairThatMeetsBoth = async (
      before: (call: number) => void | Promise<void>,
    ): Promise<{
      failure: unknown;
      cleared: string[];
      another: string;
      own: string;
    }> => {
      const { graph, mirror, accountId } = world;
      const another = graph.addSubscription({ changeType: 'created' });
      await signInAndCatchUp(world);
      const own = storedSubscription(look);
      await mirror.syncStates.storeSubscriptionExpiry(accountId, own, minutesFromNow(-1));
      let creations = 0;
      graph.intercept(async (request) => {
        if (!isCreation(request)) {
          return undefined;
        }
        creations += 1;
        if (creations === 1) {
          return undefined;
        }
        // Other work had the account's own from Graph before the deletion, and stores it now.
        await mirror.syncStates.storeSubscription(accountId, {
          subscriptionId: own,
          expiresAt: minutesFromNow(60),
          clientStateHash: 'ab'.repeat(32),
          replaces: [],
          now: new Date().toISOString(),
        });
        return refused;
      });
      const { sync, cleared } = syncWithItsClearsWatched(world, before);
      return { failure: await failureOf(sync.repair()), cleared, another, own };
    };

    it('fails with what Graph answered when the store then fails, not with the failure of the store', async () => {
      const { failure } = await repairThatMeetsBoth(failsAt(3));

      // The log names Graph's code and request id by this error (3.7).
      expect(failure).toBeInstanceOf(ProviderError);
      expect(failure).toMatchObject({ code: 'PROVIDER_FORBIDDEN' });
    });

    it('goes on to take the stored one out when the store fails for the one before it', async () => {
      const { cleared, another, own } = await repairThatMeetsBoth(failsAt(3));

      expect(cleared).toEqual([another, own, another, own]);
      expect(world.graph.subscriptions()).toEqual([]);
      expect(look.state()).toMatchObject({
        subscription_id: null,
        subscription_expires_at: null,
        client_state_hash: null,
      });
    });

    it('has taken the stored one out by the time its failure leaves, however long the store takes', async () => {
      // A unit of work that has ended may be given no more time (4.8).
      const { failure, cleared, another, own } = await repairThatMeetsBoth(async (call) => {
        if (call > 2) {
          await pause(5);
        }
      });

      expect(failure).toMatchObject({ code: 'PROVIDER_FORBIDDEN' });
      expect(cleared).toEqual([another, own, another, own]);
      expect(look.state()).toMatchObject({
        subscription_id: null,
        subscription_expires_at: null,
        client_state_hash: null,
      });
    });
  });
});

describe('repair at a later sign-in (5.11)', () => {
  beforeEach(async () => {
    addMail(world.graph, 'inbox-id', 3);
    await signInAndCatchUp(world);
  });

  it('sends no Graph request with a live subscription and nothing requested (T2.4)', async () => {
    const { graph } = world;
    const state = look.state();
    const before = graph.requests.length;

    // One unit of work, as in the callback: repair, and after the response the catch-up.
    const sync = world.sync();
    await sync.repair();
    const result = await sync.runCatchUp();

    expect(result).toEqual({ status: 'not-run', reason: 'not-requested' });
    expect(graph.requests).toHaveLength(before);
    expect(look.state()).toEqual(state);
  });

  it('keeps a subscription that runs out in a minute', async () => {
    const { graph, mirror, accountId } = world;
    const id = storedSubscription(look);
    await mirror.syncStates.storeSubscriptionExpiry(accountId, id, minutesFromNow(1));
    const before = graph.requests.length;

    await world.sync().repair();

    expect(graph.requests).toHaveLength(before);
    expect(look.state().subscription_id).toBe(id);
  });

  it('creates a subscription for an account that has none, and requests a catch-up with it', async () => {
    const { graph } = world;
    await loseSubscription(world);
    const before = graph.requests.length;
    const startedAt = Date.now();

    await world.sync().repair();

    expect(subscriptionRequests(world, before)).toEqual([`POST ${SUBSCRIPTIONS}`]);
    const [held] = graph.subscriptions();
    const state = look.state();
    expect(state.subscription_id).toBe(held.id);
    expect(state.client_state_hash).toBe(sha256(held.clientState ?? ''));
    // Changes may have gone unseen while there was no subscription.
    expect(Date.parse(state.catch_up_requested_at ?? '')).toBeGreaterThanOrEqual(startedAt);
  });

  it('creates a new subscription when the stored one has run out', async () => {
    const { graph, mirror, accountId } = world;
    const old = storedSubscription(look);
    // By the store's word it ran out a second ago, and Graph has dropped it.
    await mirror.syncStates.storeSubscriptionExpiry(
      accountId,
      old,
      new Date(Date.now() - 1_000).toISOString(),
    );
    graph.removeSubscription(old);
    const before = graph.requests.length;

    await world.sync().repair();

    expect(subscriptionRequests(world, before)).toEqual([`POST ${SUBSCRIPTIONS}`]);
    const [held] = graph.subscriptions();
    expect(held.id).not.toBe(old);
    const state = look.state();
    expect(state.subscription_id).toBe(held.id);
    expect(Date.parse(state.subscription_expires_at ?? '')).toBeGreaterThan(Date.now());
    expect(state.catch_up_requested_at).not.toBeNull();
  });

  it('takes the place of a stored one that has run out, although Graph still has it', async () => {
    const { graph, mirror, accountId } = world;
    const old = storedSubscription(look);
    await mirror.syncStates.storeSubscriptionExpiry(accountId, old, minutesFromNow(-1));
    const before = graph.requests.length;

    await world.sync().repair();

    expect(subscriptionRequests(world, before)).toEqual([
      `POST ${SUBSCRIPTIONS}`,
      `GET ${SUBSCRIPTIONS}`,
      `DELETE ${SUBSCRIPTIONS}/${old}`,
      `POST ${SUBSCRIPTIONS}`,
    ]);
    const held = graph.subscriptions();
    expect(held.map((subscription) => subscription.id)).toEqual([look.state().subscription_id]);
    expect(held[0].id).not.toBe(old);
  });

  it('rejects when the subscription cannot be created, and leaves the account without one', async () => {
    const { graph } = world;
    await loseSubscription(world);
    graph.intercept((request) => (isCreation(request) ? refused : undefined));

    const failure = await failureOf(world.sync().repair());

    expect(failure).toMatchObject({ code: 'PROVIDER_FORBIDDEN' });
    expect(look.state()).toMatchObject({ subscription_id: null, catch_up_requested_at: null });
  });
});

describe('the subscription step of a catch-up (5.10, step 2)', () => {
  let inbox: string[];

  beforeEach(async () => {
    inbox = addMail(world.graph, 'inbox-id', 3);
    await world.sync().setUpMailbox();
  });

  it('renews the subscription before it reads folders or messages (T3.18)', async () => {
    const { graph } = world;
    const id = storedSubscription(look);
    const before = graph.requests.length;
    const startedAt = Date.now();

    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'completed' });
    const sent = graph.requests.slice(before);
    expect(`${sent[0]?.method} ${sent[0]?.path}`).toBe(`PATCH ${SUBSCRIPTIONS}/${id}`);
    expect(sent[1]?.path).toBe(FOLDER_TREE);
    expect(subscriptionRequests(world, before)).toHaveLength(1);
    const asked = sent[0]?.body as { expirationDateTime: string };
    expect(Object.keys(asked)).toEqual(['expirationDateTime']);
    expect(Date.parse(asked.expirationDateTime)).toBeGreaterThanOrEqual(startedAt + SIX_DAYS_MS);
    expect(Date.parse(asked.expirationDateTime)).toBeLessThanOrEqual(Date.now() + SIX_DAYS_MS);
    expect(look.state().subscription_id).toBe(id);
  });

  it('stores the expiry that Graph returns, whatever it asked for', async () => {
    const { graph } = world;
    const id = storedSubscription(look);
    const granted = '2026-12-24T08:30:00.0000000Z';
    graph.intercept((request) =>
      isRenewal(request)
        ? { status: 200, body: { id, resource: 'me/messages', expirationDateTime: granted } }
        : undefined,
    );

    await world.sync().runCatchUp();

    expect(Date.parse(look.state().subscription_expires_at ?? '')).toBe(Date.parse(granted));
    expect(look.state().subscription_id).toBe(id);
  });

  it('requests no catch-up with a renewal: it ends with nothing requested', async () => {
    await world.sync().runCatchUp();

    expect(look.state()).toMatchObject({
      catch_up_requested_at: null,
      catch_up_started_at: null,
    });
  });

  it('leaves the renewal out when the same unit of work has created the subscription (T3.18)', async () => {
    const other = await createSyncWorld();
    const sync = other.sync();
    await sync.setUpMailbox();
    const before = other.graph.requests.length;

    const result = await sync.runCatchUp();

    expect(result).toEqual({ status: 'completed' });
    expect(subscriptionRequests(other, before)).toEqual([]);
    expect(other.graph.requests[before]?.path).toBe(FOLDER_TREE);
  });

  it('leaves the renewal out when the same unit of work has renewed it already (T3.18)', async () => {
    const { graph } = world;
    const sync = world.sync();
    await sync.runCatchUp();
    await requestCatchUp(world);
    const before = graph.requests.length;

    const result = await sync.runCatchUp();

    expect(result).toEqual({ status: 'completed' });
    expect(subscriptionRequests(world, before)).toEqual([]);
  });

  it('creates the subscription again when other work took it away, although this unit of work created one', async () => {
    const other = await createSyncWorld();
    const inOther = lookInto(other);
    const sync = other.sync();
    await sync.setUpMailbox();
    // Other work met this subscription at Graph, deleted it, and failed before it had a new one.
    await loseSubscription(other);
    const before = other.graph.requests.length;

    const result = await sync.runCatchUp();

    // What this unit of work has done already spares a renewal, and never a subscription.
    expect(result).toEqual({ status: 'completed' });
    expect(subscriptionRequests(other, before)).toEqual([`POST ${SUBSCRIPTIONS}`]);
    expect(other.graph.subscriptions().map((subscription) => subscription.id)).toEqual([
      storedSubscription(inOther),
    ]);
    expect(inOther.state().catch_up_requested_at).toBeNull();
  });

  it('creates it again at a repair too, in the unit of work that created the one that is gone', async () => {
    const other = await createSyncWorld();
    const inOther = lookInto(other);
    const sync = other.sync();
    await sync.setUpMailbox();
    await loseSubscription(other);
    const before = other.graph.requests.length;

    await sync.repair();

    expect(subscriptionRequests(other, before)).toEqual([`POST ${SUBSCRIPTIONS}`]);
    expect(other.graph.subscriptions().map((subscription) => subscription.id)).toEqual([
      storedSubscription(inOther),
    ]);
  });

  it('renews although repair has kept the subscription in the same unit of work', async () => {
    const { graph } = world;
    const id = storedSubscription(look);
    const sync = world.sync();
    await sync.repair();
    const before = graph.requests.length;

    await sync.runCatchUp();

    expect(subscriptionRequests(world, before)).toEqual([`PATCH ${SUBSCRIPTIONS}/${id}`]);
  });

  it('creates the subscription that is missing, and still ends with nothing requested (T3.12)', async () => {
    const { graph } = world;
    await world.sync().runCatchUp();
    await loseSubscription(world);
    await requestCatchUp(world);
    const before = graph.requests.length;

    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'completed' });
    const sent = graph.requests.slice(before);
    expect(`${sent[0]?.method} ${sent[0]?.path}`).toBe(`POST ${SUBSCRIPTIONS}`);
    expect(subscriptionRequests(world, before)).toHaveLength(1);
    // The creation requested a catch-up, and this one is the answer to it.
    expect(look.state()).toMatchObject({
      subscription_id: graph.subscriptions()[0]?.id,
      catch_up_requested_at: null,
      catch_up_started_at: null,
    });
  });

  it('creates a new subscription when the stored one has run out', async () => {
    const { graph, mirror, accountId } = world;
    const old = storedSubscription(look);
    await mirror.syncStates.storeSubscriptionExpiry(accountId, old, minutesFromNow(-1));
    graph.removeSubscription(old);
    const before = graph.requests.length;

    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'completed' });
    expect(subscriptionRequests(world, before)).toEqual([`POST ${SUBSCRIPTIONS}`]);
    expect(look.state().subscription_id).toBe(graph.subscriptions()[0]?.id);
    expect(look.state().subscription_id).not.toBe(old);
  });

  it('creates a new subscription when Graph no longer knows the stored one', async () => {
    const { graph } = world;
    const old = storedSubscription(look);
    graph.removeSubscription(old);
    const before = graph.requests.length;

    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'completed' });
    expect(subscriptionRequests(world, before)).toEqual([
      `PATCH ${SUBSCRIPTIONS}/${old}`,
      `POST ${SUBSCRIPTIONS}`,
    ]);
    const [held] = graph.subscriptions();
    expect(look.state()).toMatchObject({
      subscription_id: held.id,
      client_state_hash: sha256(held.clientState ?? ''),
      catch_up_requested_at: null,
    });
  });

  it('keeps a subscription that other work stored while Graph answered that the old one is gone', async () => {
    const { graph, mirror, accountId } = world;
    const old = storedSubscription(look);
    let other = '';
    graph.intercept(async (request) => {
      if (isRenewal(request) && other === '') {
        // Graph has dropped the old one, and another piece of work has put a new one in its place.
        graph.removeSubscription(old);
        other = graph.addSubscription();
        await mirror.syncStates.storeSubscription(accountId, {
          subscriptionId: other,
          expiresAt: minutesFromNow(60),
          clientStateHash: 'cd'.repeat(32),
          replaces: [old],
          now: new Date().toISOString(),
        });
      }
      return undefined;
    });
    const before = graph.requests.length;

    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'completed' });
    // Nothing was created: a creation would have met the new one, and deleted it.
    expect(subscriptionRequests(world, before)).toEqual([`PATCH ${SUBSCRIPTIONS}/${old}`]);
    expect(graph.subscriptions().map((subscription) => subscription.id)).toEqual([other]);
    expect(look.state().subscription_id).toBe(other);
  });

  it('leaves the account without a subscription when the stored one is gone and no new one can be made', async () => {
    const { graph } = world;
    const old = storedSubscription(look);
    graph.removeSubscription(old);
    graph.intercept((request) => (isCreation(request) ? refused : undefined));
    const requested = look.state().catch_up_requested_at;

    const result = await world.sync().runCatchUp();

    expect(failuresOf(result)).toEqual([
      {
        step: 'subscription',
        folderId: null,
        error: expect.objectContaining({ code: 'PROVIDER_FORBIDDEN' }),
      },
    ]);
    // A dead id with an expiry that is still ahead would be kept by the next sign-in.
    expect(look.state()).toMatchObject({
      subscription_id: null,
      subscription_expires_at: null,
      client_state_hash: null,
      catch_up_requested_at: requested,
    });
  });

  it('goes on to the folders when the renewal fails, and stays requested', async () => {
    const { graph } = world;
    graph.changeMessage(inbox[1], { isRead: true });
    graph.intercept((request) => (isRenewal(request) ? refused : undefined));
    const requested = look.state().catch_up_requested_at;
    const id = storedSubscription(look);
    const expiry = look.state().subscription_expires_at;

    const result = await world.sync().runCatchUp();

    expect(failuresOf(result)).toEqual([
      {
        step: 'subscription',
        folderId: null,
        error: expect.objectContaining({ code: 'PROVIDER_FORBIDDEN' }),
      },
    ]);
    // A failure here does not stop the catch-up.
    expect(look.row(inbox[1])?.is_read).toBe(true);
    expect(requested).not.toBeNull();
    expect(look.state()).toMatchObject({
      subscription_id: id,
      subscription_expires_at: expiry,
      catch_up_requested_at: requested,
      catch_up_started_at: null,
    });
  });

  it('ends its remaining steps when Microsoft no longer honours the grant', async () => {
    const { graph, accounts, accountId } = world;
    graph.changeMessage(inbox[1], { isRead: true });
    graph.refusesEveryToken = true;
    const requested = look.state().catch_up_requested_at;
    const id = storedSubscription(look);
    const before = graph.requests.length;

    const result = await world.sync().runCatchUp();

    expect(failuresOf(result)).toEqual([
      {
        step: 'subscription',
        folderId: null,
        error: expect.objectContaining({ code: 'REAUTH_REQUIRED' }),
      },
    ]);
    // The renewal was tried, and once more with a new token. Nothing came after it.
    expect(
      graph.requests.slice(before).map((request) => `${request.method} ${request.path}`),
    ).toEqual([`PATCH ${SUBSCRIPTIONS}/${id}`, `PATCH ${SUBSCRIPTIONS}/${id}`]);
    expect((await accounts.getTokens(accountId))?.status).toBe('reauth_required');
    expect(look.row(inbox[1])?.is_read).toBe(false);
    expect(look.state()).toMatchObject({
      catch_up_requested_at: requested,
      catch_up_started_at: null,
    });
  });

  it('ends its remaining steps when the grant ends at a deletion, although the store then fails as well', async () => {
    const { graph, mirror, accounts, accountId } = world;
    const own = storedSubscription(look);
    // By the store's clock it has run out. Graph still holds it, and lists one more after it.
    await mirror.syncStates.storeSubscriptionExpiry(accountId, own, minutesFromNow(-1));
    const next = graph.addSubscription({ changeType: 'created' });
    graph.intercept((request) => {
      if (request.method === 'DELETE' && request.path === `${SUBSCRIPTIONS}/${next}`) {
        graph.refusesEveryToken = true;
      }
      return undefined;
    });
    // The account's own is deleted and taken out of the store. The second request to take it
    // out is the one that follows the end of the grant.
    const { sync } = syncWithItsClearsWatched(world, failsAt(2));
    const before = graph.requests.length;

    const result = await sync.runCatchUp();

    expect(failuresOf(result)).toEqual([
      {
        step: 'subscription',
        folderId: null,
        error: expect.objectContaining({ code: 'REAUTH_REQUIRED' }),
      },
    ]);
    // The deletion was tried, and once more with a new token. Nothing came after it.
    expect(
      graph.requests.slice(before).map((request) => `${request.method} ${request.path}`),
    ).toEqual([
      `POST ${SUBSCRIPTIONS}`,
      `GET ${SUBSCRIPTIONS}`,
      `DELETE ${SUBSCRIPTIONS}/${own}`,
      `DELETE ${SUBSCRIPTIONS}/${next}`,
      `DELETE ${SUBSCRIPTIONS}/${next}`,
    ]);
    expect((await accounts.getTokens(accountId))?.status).toBe('reauth_required');
  });

  it('sends nothing about the subscription when another catch-up holds the claim (T3.12)', async () => {
    const { graph, mirror, accountId } = world;
    expect(await mirror.syncStates.claimCatchUp(accountId, minutesFromNow(-4))).toBe(true);
    const before = graph.requests.length;

    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'not-run', reason: 'already-running' });
    expect(graph.requests).toHaveLength(before);
  });

  it('of two catch-ups at the same moment, only the one that runs renews (T3.12)', async () => {
    const { graph } = world;
    const before = graph.requests.length;

    const results = await Promise.all([world.sync().runCatchUp(), world.sync().runCatchUp()]);

    expect(results.map((result) => result.status).sort()).toEqual(['completed', 'not-run']);
    expect(subscriptionRequests(world, before)).toHaveLength(1);
    expect(look.state()).toMatchObject({
      catch_up_requested_at: null,
      catch_up_started_at: null,
    });
  });

  it('does not touch the subscription when no catch-up is requested', async () => {
    const { graph } = world;
    await world.sync().runCatchUp();
    const before = graph.requests.length;

    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'not-run', reason: 'not-requested' });
    expect(graph.requests).toHaveLength(before);
  });
});

describe('deliveries of the webhook that were cut off (5.10, T3.16)', () => {
  let inbox: string[];

  const noteDelivery = async (of: SyncWorld, minutesAgo: number, more = 0): Promise<string> => {
    const id = randomUUID();
    await of.deliveries.note([
      {
        id,
        accountId: of.accountId,
        receivedAt: new Date(Date.now() - minutesAgo * MINUTE - more).toISOString(),
      },
    ]);
    return id;
  };

  beforeEach(async () => {
    inbox = addMail(world.graph, 'inbox-id', 3);
    await signInAndCatchUp(world);
  });

  it('a delivery that is more than 5 minutes old leads to a catch-up, and its row is deleted', async () => {
    const { graph } = world;
    // Its work was cut off before anything was fetched: the change never reached the mirror.
    graph.changeMessage(inbox[2], { isRead: true });
    await noteDelivery(world, 5, 1);
    expect(look.state().catch_up_requested_at).toBeNull();

    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'completed' });
    expect(look.row(inbox[2])?.is_read).toBe(true);
    expect(world.deliveries.rows()).toEqual([]);
    expect(look.state().catch_up_requested_at).toBeNull();
  });

  it('a delivery that is less than 5 minutes old is work under way, and is left alone', async () => {
    const { graph } = world;
    graph.changeMessage(inbox[2], { isRead: true });
    // 4 minutes and 50 seconds: close to the limit, and still on this side of it.
    const id = await noteDelivery(world, 4, 50_000);
    const before = graph.requests.length;

    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'not-run', reason: 'not-requested' });
    expect(graph.requests).toHaveLength(before);
    expect(world.deliveries.rows().map((row) => row.id)).toEqual([id]);
    expect(look.state().catch_up_requested_at).toBeNull();
  });

  it('deletes the old rows and leaves the newer ones of the same account', async () => {
    await noteDelivery(world, 9);
    await noteDelivery(world, 6);
    const under = await noteDelivery(world, 1);

    await world.sync().runCatchUp();

    expect(world.deliveries.rows().map((row) => row.id)).toEqual([under]);
  });

  it('leaves the rows of another account alone', async () => {
    const other = await createSyncWorld(world.mirror, world.deliveries);
    await signInAndCatchUp(other);
    const ofOther = await noteDelivery(other, 9);
    await noteDelivery(world, 9);

    await world.sync().runCatchUp();

    expect(world.deliveries.rows().map((row) => row.id)).toEqual([ofOther]);
    expect(lookInto(other).state().catch_up_requested_at).toBeNull();
  });

  it('for an account that needs a new sign-in, the request is made and waits for it', async () => {
    const { graph, accounts, accountId } = world;
    const stored = await accounts.getTokens(accountId);
    if (stored === null) {
      throw new Error('The account is not in the store.');
    }
    await accounts.markReauthRequired(accountId, stored.updatedAt);
    await noteDelivery(world, 9);
    const before = graph.requests.length;

    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'not-run', reason: 'reauth-required' });
    expect(graph.requests).toHaveLength(before);
    expect(look.state().catch_up_requested_at).not.toBeNull();
    expect(world.deliveries.rows()).toEqual([]);
  });

  it('keeps the rows when the request for the catch-up cannot be written', async () => {
    const { mirror, accountId } = world;
    const id = await noteDelivery(world, 9);
    const broken = new Error('The store is not reachable.');
    const sync = createSync({
      accountId,
      mailbox: world.mailbox('background'),
      accounts: world.accounts,
      syncStates: {
        ...mirror.syncStates,
        requestCatchUp: async () => {
          throw broken;
        },
      },
      folders: mirror.folders,
      messages: mirror.messages,
      deliveries: world.deliveries,
    });

    const failure = await failureOf(sync.runCatchUp());

    expect(failure).toBe(broken);
    // The row is still the only sign that there is work to finish.
    expect(world.deliveries.rows().map((row) => row.id)).toEqual([id]);
  });

  it('a look that finds nothing requests nothing', async () => {
    const result = await world.sync().runCatchUp();

    expect(result).toEqual({ status: 'not-run', reason: 'not-requested' });
    expect(look.state().catch_up_requested_at).toBeNull();
  });
});

describe('two pieces of work that create the subscription at the same moment (5.4)', () => {
  it('end with the store naming the subscription that Graph holds, whichever stores last', async () => {
    const { graph, mirror, accountId } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);

    // The first piece of work gets its subscription from Graph, and is then held up before it
    // stores it. The second meets that subscription at Graph, deletes it and creates its own.
    let letTheFirstStore = (): void => undefined;
    const held = new Promise<void>((resolve) => {
      letTheFirstStore = resolve;
    });
    let firstHasItsSubscription = (): void => undefined;
    const created = new Promise<void>((resolve) => {
      firstHasItsSubscription = resolve;
    });
    const first = createSync({
      accountId,
      mailbox: world.mailbox('background'),
      accounts: world.accounts,
      syncStates: {
        ...mirror.syncStates,
        storeSubscription: async (account, subscription) => {
          firstHasItsSubscription();
          await held;
          return mirror.syncStates.storeSubscription(account, subscription);
        },
      },
      folders: mirror.folders,
      messages: mirror.messages,
      deliveries: world.deliveries,
    });

    const repairOfTheFirst = first.repair();
    await created;
    await world.sync().repair();
    const ofTheSecond = storedSubscription(look);
    letTheFirstStore();
    await repairOfTheFirst;

    const atGraph = graph.subscriptions();
    expect(atGraph.map((subscription) => subscription.id)).toEqual([ofTheSecond]);
    expect(look.state()).toMatchObject({
      subscription_id: ofTheSecond,
      client_state_hash: sha256(atGraph[0].clientState ?? ''),
    });
  });

  /**
   * A sync whose first store of a subscription comes after another piece of work's store.
   * `afterItsStore` is what that other work does next, before this sync looks at the store.
   */
  const syncThatStoresSecond = (
    storedFirst: () => Promise<void>,
    afterItsStore: () => Promise<void> = async () => undefined,
  ): ReturnType<typeof createSync> => {
    const { mirror, accountId } = world;
    let stores = 0;
    return createSync({
      accountId,
      mailbox: world.mailbox('background'),
      accounts: world.accounts,
      syncStates: {
        ...mirror.syncStates,
        storeSubscription: async (account, subscription) => {
          stores += 1;
          if (stores > 1) {
            return mirror.syncStates.storeSubscription(account, subscription);
          }
          await storedFirst();
          const stored = await mirror.syncStates.storeSubscription(account, subscription);
          await afterItsStore();
          return stored;
        },
      },
      folders: mirror.folders,
      messages: mirror.messages,
      deliveries: world.deliveries,
    });
  };

  /**
   * A repair of an account that has no subscription. It has its subscription from Graph, and is
   * held up before it stores it. `store` lets it go on, and resolves when the repair has ended.
   */
  const repairHeldBeforeItsStore = async (): Promise<{
    ofTheFirst: string;
    store: () => Promise<void>;
  }> => {
    const { graph } = world;
    const earlier = graph.subscriptions().map((subscription) => subscription.id);
    let firstIsAtTheStore = (): void => undefined;
    const atTheStore = new Promise<void>((resolve) => {
      firstIsAtTheStore = resolve;
    });
    let letTheFirstStore = (): void => undefined;
    const released = new Promise<void>((resolve) => {
      letTheFirstStore = resolve;
    });
    const first = syncThatStoresSecond(async () => {
      firstIsAtTheStore();
      await released;
    });
    const repairOfTheFirst = first.repair();
    await atTheStore;
    const [ofTheFirst] = graph
      .subscriptions()
      .map((subscription) => subscription.id)
      .filter((id) => !earlier.includes(id));
    return {
      ofTheFirst,
      store: () => {
        letTheFirstStore();
        return repairOfTheFirst;
      },
    };
  };

  /**
   * Two repairs of an account that has no subscription. The first has its subscription from
   * Graph and is held up before it stores it. The second deletes that subscription at Graph.
   * Only then does the first store it: right before the second creates its own, which
   * `secondCreation` can answer in the place of Graph. With `another`, Graph has one more
   * subscription, for other change types, and lists it before or after the first repair's.
   */
  const repairWhileTheOtherStoresLate = async (
    secondCreation?: { status: number; body: unknown },
    another?: 'before' | 'after',
  ): Promise<{ ofTheFirst: string; another: string; second: Promise<void> }> => {
    const addAnother = (): string => world.graph.addSubscription({ changeType: 'created' });
    const listedBefore = another === 'before' ? addAnother() : '';
    const { ofTheFirst, store } = await repairHeldBeforeItsStore();
    const listedAfter = another === 'after' ? addAnother() : '';
    let creations = 0;
    world.graph.intercept(async (request) => {
      if (!isCreation(request)) {
        return undefined;
      }
      creations += 1;
      if (creations !== 2) {
        return undefined;
      }
      // The second has deleted the first's subscription and is about to create its own.
      await store();
      return secondCreation;
    });
    return { ofTheFirst, another: listedBefore || listedAfter, second: world.sync().repair() };
  };

  it('stores its own at once when the subscription it deleted at Graph is stored only afterwards', async () => {
    const { graph } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);
    const before = graph.requests.length;

    const { ofTheFirst, second } = await repairWhileTheOtherStoresLate();
    await second;

    const atGraph = graph.subscriptions();
    expect(atGraph).toHaveLength(1);
    expect(atGraph[0].id).not.toBe(ofTheFirst);
    expect(look.state()).toMatchObject({
      subscription_id: atGraph[0].id,
      client_state_hash: sha256(atGraph[0].clientState ?? ''),
    });
    // It names the one it deleted as gone, so the store takes its own without a question to
    // Graph.
    expect(subscriptionRequests(world, before)).toEqual([
      `POST ${SUBSCRIPTIONS}`,
      `POST ${SUBSCRIPTIONS}`,
      `GET ${SUBSCRIPTIONS}`,
      `DELETE ${SUBSCRIPTIONS}/${ofTheFirst}`,
      `POST ${SUBSCRIPTIONS}`,
    ]);
  });

  it('takes the subscription it deleted out of the store again when its own creation then fails', async () => {
    const { graph } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);

    const { ofTheFirst, second } = await repairWhileTheOtherStoresLate(refused);
    const failure = await failureOf(second);

    expect(failure).toMatchObject({ code: 'PROVIDER_FORBIDDEN' });
    expect(graph.subscriptions()).toEqual([]);
    // The first stored its subscription after the second had deleted it at Graph. Left in the
    // store, with its expiry still ahead, the next sign-in would keep it, and the work that
    // stored it would not renew it.
    expect(look.state().subscription_id).not.toBe(ofTheFirst);
    expect(look.state()).toMatchObject({
      subscription_id: null,
      subscription_expires_at: null,
      client_state_hash: null,
    });
  });

  describe.each<['before' | 'after']>([['before'], ['after']])(
    'when it deleted two, and Graph listed the other one %s the one that is stored afterwards',
    (place) => {
      it('stores its own at once as well', async () => {
        const { graph } = world;
        await signInAndCatchUp(world);
        await loseSubscription(world);
        const before = graph.requests.length;

        const { ofTheFirst, another, second } = await repairWhileTheOtherStoresLate(
          undefined,
          place,
        );
        await second;

        const atGraph = graph.subscriptions();
        expect(atGraph).toHaveLength(1);
        expect(look.state().subscription_id).toBe(atGraph[0].id);
        // Every one it deleted is named as gone, so the store takes its own without a question
        // to Graph.
        const deletions = place === 'before' ? [another, ofTheFirst] : [ofTheFirst, another];
        expect(subscriptionRequests(world, before)).toEqual([
          `POST ${SUBSCRIPTIONS}`,
          `POST ${SUBSCRIPTIONS}`,
          `GET ${SUBSCRIPTIONS}`,
          ...deletions.map((id) => `DELETE ${SUBSCRIPTIONS}/${id}`),
          `POST ${SUBSCRIPTIONS}`,
        ]);
      });

      it('takes that one out of the store again as well when its own creation then fails', async () => {
        const { graph } = world;
        await signInAndCatchUp(world);
        await loseSubscription(world);

        const { ofTheFirst, second } = await repairWhileTheOtherStoresLate(refused, place);
        const failure = await failureOf(second);

        expect(failure).toMatchObject({ code: 'PROVIDER_FORBIDDEN' });
        expect(graph.subscriptions()).toEqual([]);
        expect(look.state().subscription_id).not.toBe(ofTheFirst);
        expect(look.state()).toMatchObject({
          subscription_id: null,
          subscription_expires_at: null,
          client_state_hash: null,
        });
      });
    },
  );

  it('takes the subscription it deleted out of the store again when Graph refuses its own with 409 as well', async () => {
    const { graph } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);

    const { ofTheFirst, second } = await repairWhileTheOtherStoresLate(exists);
    const failure = await failureOf(second);

    expect(failure).toMatchObject({ message: STILL_REFUSED });
    expect(graph.subscriptions()).toEqual([]);
    expect(look.state().subscription_id).not.toBe(ofTheFirst);
    expect(look.state()).toMatchObject({
      subscription_id: null,
      subscription_expires_at: null,
      client_state_hash: null,
    });
  });

  it('leaves a subscription in the store that other work created after the listed ones were deleted', async () => {
    const { graph, mirror, accountId } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);
    const earlier = graph.addSubscription();
    let creations = 0;
    let theirs = '';
    graph.intercept(async (request) => {
      if (!isCreation(request)) {
        return undefined;
      }
      creations += 1;
      if (creations === 2) {
        // Other work creates its subscription and stores it right before this work's second
        // creation arrives. Graph then answers that creation with 409 by itself.
        theirs = graph.addSubscription({ clientState: 'ef'.repeat(32) });
        await mirror.syncStates.storeSubscription(accountId, {
          subscriptionId: theirs,
          expiresAt: minutesFromNow(60),
          clientStateHash: sha256('ef'.repeat(32)),
          replaces: [],
          now: new Date().toISOString(),
        });
      }
      return undefined;
    });
    const before = graph.requests.length;

    const failure = await failureOf(world.sync().repair());

    expect(failure).toMatchObject({ message: STILL_REFUSED });
    expect(subscriptionRequests(world, before)).toEqual([
      `POST ${SUBSCRIPTIONS}`,
      `GET ${SUBSCRIPTIONS}`,
      `DELETE ${SUBSCRIPTIONS}/${earlier}`,
      `POST ${SUBSCRIPTIONS}`,
    ]);
    // Graph holds the other work's subscription, and the store goes on naming it: this work
    // takes out only what it deleted itself.
    expect(graph.subscriptions().map((subscription) => subscription.id)).toEqual([theirs]);
    expect(look.state()).toMatchObject({
      subscription_id: theirs,
      client_state_hash: sha256('ef'.repeat(32)),
    });
  });

  it('takes the subscription it deleted out of the store again when the next one it lists cannot be deleted', async () => {
    const { graph } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);
    const { ofTheFirst, store } = await repairHeldBeforeItsStore();
    // Graph lists one more after it, for other change types, and that one cannot be deleted.
    const stays = graph.addSubscription({ changeType: 'created' });
    graph.intercept(async (request) => {
      if (request.method !== 'DELETE' || request.path !== `${SUBSCRIPTIONS}/${stays}`) {
        return undefined;
      }
      // The second has deleted the first's subscription by now. Only here does the first store it.
      await store();
      return refused;
    });

    const failure = await failureOf(world.sync().repair());

    expect(failure).toMatchObject({ code: 'PROVIDER_FORBIDDEN' });
    expect(graph.subscriptions().map((subscription) => subscription.id)).toEqual([stays]);
    // The first stored a subscription that Graph no longer has. The work ends at the deletion
    // that failed and creates nothing in its place, so the store must not go on naming it.
    expect(look.state().subscription_id).not.toBe(ofTheFirst);
    expect(look.state()).toMatchObject({
      subscription_id: null,
      subscription_expires_at: null,
      client_state_hash: null,
    });
  });

  it('takes the subscription it deleted out of the store again when the store fails as its own is stored', async () => {
    await signInAndCatchUp(world);
    await loseSubscription(world);
    const { ofTheFirst, store } = await repairHeldBeforeItsStore();
    const second = syncThatStoresSecond(async () => {
      // The second has deleted the first's subscription and created its own. Only here does the
      // first store it, and the store then does not answer the second.
      await store();
      throw new Error(NO_ANSWER);
    });

    const failure = await failureOf(second.repair());

    expect(failure).toMatchObject({ message: NO_ANSWER });
    // The first stored a subscription that Graph no longer has. The second ends without one of
    // its own in the store, so the store must not go on naming that one: with none stored, the
    // next sign-in creates one, and it would keep a stored one whose expiry is ahead.
    expect(look.state().subscription_id).not.toBe(ofTheFirst);
    expect(look.state()).toMatchObject({
      subscription_id: null,
      subscription_expires_at: null,
      client_state_hash: null,
    });
  });

  /** Other work stores a subscription of the account, in the place of one that `replaces` names. */
  const storedByOtherWork = (subscriptionId: string, replaces: string[]): Promise<boolean> =>
    world.mirror.syncStates.storeSubscription(world.accountId, {
      subscriptionId,
      expiresAt: minutesFromNow(60),
      clientStateHash: 'ab'.repeat(32),
      replaces,
      now: new Date().toISOString(),
    });

  it('takes the subscription it deleted out of the store again when the question about another stored one fails', async () => {
    const { graph } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);
    // Other work has created a subscription at Graph, and stores it only later.
    const late = graph.addSubscription();
    // A third piece of work stores one of its own right before this work stores.
    const third = randomUUID();
    const sync = syncThatStoresSecond(async () => {
      await storedByOtherWork(third, []);
    });
    graph.intercept(async (request) => {
      if (!isRenewal(request)) {
        return undefined;
      }
      // This work asks Graph about the third one. At this moment the late one is stored in the
      // third one's place, and Graph refuses the question.
      await storedByOtherWork(late, [third]);
      return refused;
    });
    const before = graph.requests.length;

    const failure = await failureOf(sync.repair());

    expect(failure).toMatchObject({ code: 'PROVIDER_FORBIDDEN' });
    expect(subscriptionRequests(world, before)).toEqual([
      `POST ${SUBSCRIPTIONS}`,
      `GET ${SUBSCRIPTIONS}`,
      `DELETE ${SUBSCRIPTIONS}/${late}`,
      `POST ${SUBSCRIPTIONS}`,
      `PATCH ${SUBSCRIPTIONS}/${third}`,
    ]);
    // This work deleted the late one at Graph, and ends without one of its own in the store.
    expect(look.state()).toMatchObject({
      subscription_id: null,
      subscription_expires_at: null,
      client_state_hash: null,
    });
  });

  it('takes the subscription it deleted out of the store again when the store fails as it reads what is stored', async () => {
    const { graph, mirror } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);
    // Other work has created a subscription at Graph, and stores it only later.
    const late = graph.addSubscription();
    // A third piece of work stores one of its own right before this work stores.
    const third = randomUUID();
    let readFails = false;
    const sync = syncWith(world, {
      storeSubscription: async (account, subscription) => {
        await storedByOtherWork(third, []);
        readFails = true;
        return mirror.syncStates.storeSubscription(account, subscription);
      },
      get: async (account) => {
        if (!readFails) {
          return mirror.syncStates.get(account);
        }
        readFails = false;
        // This work looks at what the store holds in the place of its own. At this moment the
        // late one is stored in the third one's place, and the store does not answer.
        await storedByOtherWork(late, [third]);
        throw new Error(NO_ANSWER);
      },
    });

    const failure = await failureOf(sync.repair());

    expect(failure).toMatchObject({ message: NO_ANSWER });
    // This work deleted the late one at Graph, and ends without one of its own in the store.
    expect(graph.subscriptions().map((subscription) => subscription.id)).not.toContain(late);
    expect(look.state()).toMatchObject({
      subscription_id: null,
      subscription_expires_at: null,
      client_state_hash: null,
    });
  });

  it('keeps its own subscription when the one stored in the meantime is gone at Graph', async () => {
    const { graph, mirror, accountId } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);
    // A third piece of work has deleted the subscription that the second one stores.
    const dead = randomUUID();
    const sync = syncThatStoresSecond(async () => {
      await mirror.syncStates.storeSubscription(accountId, {
        subscriptionId: dead,
        expiresAt: minutesFromNow(60),
        clientStateHash: 'ab'.repeat(32),
        replaces: [],
        now: new Date().toISOString(),
      });
    });
    const before = graph.requests.length;

    await sync.repair();

    // Its own is the only one that Graph holds: deleting it would leave the mailbox unwatched.
    const atGraph = graph.subscriptions();
    expect(atGraph).toHaveLength(1);
    expect(look.state()).toMatchObject({
      subscription_id: atGraph[0].id,
      client_state_hash: sha256(atGraph[0].clientState ?? ''),
    });
    expect(subscriptionRequests(world, before)).toEqual([
      `POST ${SUBSCRIPTIONS}`,
      `PATCH ${SUBSCRIPTIONS}/${dead}`,
    ]);
  });

  it('offers its own again when the one stored in the meantime has left the store by then', async () => {
    const { graph, mirror, accountId } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);
    // Other work stores a subscription, and takes it out again once Graph no longer has it.
    const dead = randomUUID();
    const sync = syncThatStoresSecond(
      async () => {
        await mirror.syncStates.storeSubscription(accountId, {
          subscriptionId: dead,
          expiresAt: minutesFromNow(60),
          clientStateHash: 'ab'.repeat(32),
          replaces: [],
          now: new Date().toISOString(),
        });
      },
      () => mirror.syncStates.clearSubscription(accountId, dead),
    );
    const before = graph.requests.length;

    await sync.repair();

    const atGraph = graph.subscriptions();
    expect(atGraph).toHaveLength(1);
    expect(look.state()).toMatchObject({
      subscription_id: atGraph[0].id,
      client_state_hash: sha256(atGraph[0].clientState ?? ''),
    });
    // The store names none by then, so there is nothing to ask Graph about.
    expect(subscriptionRequests(world, before)).toEqual([`POST ${SUBSCRIPTIONS}`]);
  });

  /**
   * A sync that, when it stores its own subscription, finds one that other work has created at
   * Graph and stored in the meantime. `other` gives the id of that one.
   */
  const syncThatMeetsALiveOne = (): { sync: ReturnType<typeof createSync>; other: () => string } => {
    const { graph, mirror, accountId } = world;
    let other = '';
    const sync = syncThatStoresSecond(async () => {
      other = graph.addSubscription({ clientState: 'ef'.repeat(32) });
      await mirror.syncStates.storeSubscription(accountId, {
        subscriptionId: other,
        expiresAt: minutesFromNow(60),
        clientStateHash: sha256('ef'.repeat(32)),
        replaces: [],
        now: new Date().toISOString(),
      });
    });
    return { sync, other: () => other };
  };

  it('gives way to a subscription stored in the meantime that Graph holds, and renews it', async () => {
    const { graph } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);
    const { sync, other } = syncThatMeetsALiveOne();
    const startedAt = Date.now();

    await sync.repair();

    const atGraph = graph.subscriptions();
    expect(atGraph.map((subscription) => subscription.id)).toEqual([other()]);
    const state = look.state();
    expect(state).toMatchObject({
      subscription_id: other(),
      client_state_hash: sha256('ef'.repeat(32)),
    });
    expect(Date.parse(state.subscription_expires_at ?? '')).toBe(
      Date.parse(atGraph[0].expirationDateTime),
    );
    expect(Date.parse(state.subscription_expires_at ?? '')).toBeGreaterThanOrEqual(
      startedAt + SIX_DAYS_MS,
    );
  });

  it('does not renew that subscription a second time in its catch-up', async () => {
    const { graph } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);
    const { sync, other } = syncThatMeetsALiveOne();
    const before = graph.requests.length;

    await sync.repair();
    // What the other work stored has requested a catch-up.
    expect(await sync.runCatchUp()).toEqual({ status: 'completed' });

    expect(
      subscriptionRequests(world, before).filter((request) => request.startsWith('PATCH')),
    ).toEqual([`PATCH ${SUBSCRIPTIONS}/${other()}`]);
  });

  it('keeps the subscription it gave way to when its own cannot be deleted at Graph', async () => {
    const { graph } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);
    const { sync, other } = syncThatMeetsALiveOne();
    graph.intercept((request) => (request.method === 'DELETE' ? refused : undefined));
    const before = graph.requests.length;

    await sync.repair();

    expect(look.state().subscription_id).toBe(other());
    // Its own stays at Graph for now. The webhook drops what it delivers, and the next creation
    // deletes it.
    expect(graph.subscriptions()).toHaveLength(2);
    expect(
      subscriptionRequests(world, before).filter((request) => request.startsWith('DELETE')),
    ).toHaveLength(1);
  });

  it('fails with the end of the grant when Microsoft ends it while its own is deleted', async () => {
    const { graph, accounts, accountId } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);
    const { sync, other } = syncThatMeetsALiveOne();
    graph.intercept((request) => {
      if (request.method === 'DELETE') {
        graph.refusesEveryToken = true;
      }
      return undefined;
    });

    const failure = await failureOf(sync.repair());

    // Any other failure of that deletion is passed over. This one ends the work of the account.
    expect(failure).toMatchObject({ code: 'REAUTH_REQUIRED' });
    expect((await accounts.getTokens(accountId))?.status).toBe('reauth_required');
    expect(look.state().subscription_id).toBe(other());
  });

  it('takes the subscription it deleted out of the store again when the expiry of the one it gives way to cannot be stored', async () => {
    const { graph, mirror } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);
    // Other work has created a subscription at Graph, and stores it only later.
    const late = graph.addSubscription();
    // A third piece of work creates one at Graph and stores it right before this work stores.
    let live = '';
    const sync = syncWith(world, {
      storeSubscription: async (account, subscription) => {
        live = graph.addSubscription();
        await storedByOtherWork(live, []);
        return mirror.syncStates.storeSubscription(account, subscription);
      },
      storeSubscriptionExpiry: async () => {
        // This work gives way to the live one, which Graph has renewed. At this moment the late
        // one is stored in the live one's place, and the store does not answer.
        await storedByOtherWork(late, [live]);
        throw new Error(NO_ANSWER);
      },
    });

    const failure = await failureOf(sync.repair());

    expect(failure).toMatchObject({ message: NO_ANSWER });
    // This work deleted the late one at Graph, and ends without one of its own in the store.
    expect(graph.subscriptions().map((subscription) => subscription.id)).not.toContain(late);
    expect(look.state()).toMatchObject({
      subscription_id: null,
      subscription_expires_at: null,
      client_state_hash: null,
    });
  });

  it('takes the subscription it deleted out of the store again when Microsoft ends the grant while its own is deleted to give way', async () => {
    const { graph } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);
    // Other work has created a subscription at Graph, and stores it only later.
    const late = graph.addSubscription();
    const { sync, other } = syncThatMeetsALiveOne();
    graph.intercept(async (request) => {
      const isOfItsOwn = request.method === 'DELETE' && request.path !== `${SUBSCRIPTIONS}/${late}`;
      if (isOfItsOwn && !graph.refusesEveryToken) {
        // This work gives way to the live one and deletes its own. At this moment the late one
        // is stored in the live one's place, and Microsoft ends the grant.
        await storedByOtherWork(late, [other()]);
        graph.refusesEveryToken = true;
      }
      return undefined;
    });

    const failure = await failureOf(sync.repair());

    // The caller ends the work of the account on this error, so it has to be this one.
    expect(failure).toBeInstanceOf(ProviderError);
    expect(failure).toMatchObject({ code: 'REAUTH_REQUIRED' });
    // This work deleted the late one at Graph, and ends without one of its own in the store.
    expect(graph.subscriptions().map((subscription) => subscription.id)).not.toContain(late);
    expect(look.state()).toMatchObject({
      subscription_id: null,
      subscription_expires_at: null,
      client_state_hash: null,
    });
  });

  it('gives up when the stored subscription changes again and again, and deletes none', async () => {
    const { graph, mirror, accountId } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);
    // Whenever this work wants to store, other work has just stored one that Graph does not have.
    const sync = createSync({
      accountId,
      mailbox: world.mailbox('background'),
      accounts: world.accounts,
      syncStates: {
        ...mirror.syncStates,
        storeSubscription: async (account, subscription) => {
          const held = look.state().subscription_id;
          await mirror.syncStates.storeSubscription(account, {
            subscriptionId: randomUUID(),
            expiresAt: minutesFromNow(60),
            clientStateHash: 'ab'.repeat(32),
            replaces: held === null ? [] : [held],
            now: new Date().toISOString(),
          });
          return mirror.syncStates.storeSubscription(account, subscription);
        },
      },
      folders: mirror.folders,
      messages: mirror.messages,
      deliveries: world.deliveries,
    });

    const before = graph.requests.length;

    const failure = await failureOf(sync.repair());

    expect(failure).toBeInstanceOf(Error);
    expect(failure).not.toBeInstanceOf(ProviderError);
    // Its own subscription is the one that Graph holds. It stays, for the next creation to find.
    expect(graph.subscriptions()).toHaveLength(1);
    expect(world.graph.requests.filter((request) => request.method === 'DELETE')).toEqual([]);
    // It offered its own to the store three times, and asked Graph each time about the one it
    // found there.
    expect(
      subscriptionRequests(world, before).map((request) => request.split(' ')[0]),
    ).toEqual(['POST', 'PATCH', 'PATCH', 'PATCH']);
  });

  it('takes the subscription it deleted out of the store again when it gives up after three attempts', async () => {
    const { graph, mirror } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);
    // Other work has created a subscription at Graph, and stores it only later.
    const late = graph.addSubscription();
    const heldNow = (): string[] => {
      const held = look.state().subscription_id;
      return held === null ? [] : [held];
    };
    // Whenever this work wants to store, other work has just stored one that Graph does not have.
    const sync = syncWith(world, {
      storeSubscription: async (account, subscription) => {
        await storedByOtherWork(randomUUID(), heldNow());
        return mirror.syncStates.storeSubscription(account, subscription);
      },
    });
    let questions = 0;
    graph.intercept(async (request) => {
      if (isRenewal(request)) {
        questions += 1;
        if (questions === 3) {
          // This work asks Graph about the stored one for the third and last time. At this
          // moment the late one is stored in that one's place.
          await storedByOtherWork(late, heldNow());
        }
      }
      return undefined;
    });

    const failure = await failureOf(sync.repair());

    expect(failure).toMatchObject({ message: GAVE_UP });
    expect(questions).toBe(3);
    // This work deleted the late one at Graph, and ends without one of its own in the store.
    expect(graph.subscriptions().map((subscription) => subscription.id)).not.toContain(late);
    expect(look.state()).toMatchObject({
      subscription_id: null,
      subscription_expires_at: null,
      client_state_hash: null,
    });
  });

  it('end the same way when the one that deleted the other stores first', async () => {
    const { graph } = world;
    await signInAndCatchUp(world);
    await loseSubscription(world);

    // The first creation is held at Graph. The second completes. The first then meets the
    // second's subscription, deletes it and creates its own.
    const heldAtGraph = graph.holdFirst(isCreation);
    const repairOfTheFirst = world.sync().repair();
    await heldAtGraph.arrived;
    await world.sync().repair();
    const ofTheSecond = storedSubscription(look);
    heldAtGraph.release();
    await repairOfTheFirst;

    const atGraph = graph.subscriptions();
    expect(atGraph).toHaveLength(1);
    expect(atGraph[0].id).not.toBe(ofTheSecond);
    expect(look.state()).toMatchObject({
      subscription_id: atGraph[0].id,
      client_state_hash: sha256(atGraph[0].clientState ?? ''),
    });
  });
});

describe('a subscriptionRemoved event for another subscription than the stored one (5.9)', () => {
  // Other work has stored a newer subscription since Graph sent the event for the old one.
  const OLD = '11111111-2222-4333-8444-555555555555';
  let stored: string;

  beforeEach(async () => {
    addMail(world.graph, 'inbox-id', 3);
    await signInAndCatchUp(world);
    stored = storedSubscription(look);
  });

  it('leaves the stored one alone, and sends nothing to Graph', async () => {
    const { graph } = world;
    const before = graph.requests.length;

    const failures = await world
      .sync()
      .handleNotifications({ ...changed(), removedSubscriptionId: OLD });

    expect(failures).toEqual([]);
    expect(graph.requests).toHaveLength(before);
    expect(look.state().subscription_id).toBe(stored);
    expect(graph.subscriptions().map((subscription) => subscription.id)).toEqual([stored]);
    expect(look.state().catch_up_requested_at).toBeNull();
  });

  it('leaves the stored one alone for an account that needs a new sign-in as well', async () => {
    const account = await world.accounts.getTokens(world.accountId);
    expect(
      await world.accounts.markReauthRequired(world.accountId, account?.updatedAt ?? ''),
    ).toBe(true);

    const failures = await world
      .sync()
      .handleNotifications({ ...changed(), removedSubscriptionId: OLD });

    expect(failures).toEqual([]);
    expect(look.state().subscription_id).toBe(stored);
    expect(look.state().client_state_hash).not.toBeNull();
    // What came is recorded: the catch-up waits for the next sign-in (5.8, step 1).
    expect(look.state().catch_up_requested_at).not.toBeNull();
  });
});
