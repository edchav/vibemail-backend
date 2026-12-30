import { randomUUID } from 'node:crypto';

import { createSync } from '../../src/sync';
import type { DailyResult, SyncFailure, SyncOptions } from '../../src/sync';
import { ProviderError } from '../../src/types/provider';
import { graphError } from '../helpers/fake-graph';
import type { GraphRequest } from '../helpers/fake-graph';
import {
  addMail,
  createSyncWorld,
  failureOf,
  firstLoads,
  folderListings,
  lookInto,
  needNewSignIn,
  signInAndCatchUp,
  storedSubscription,
} from '../helpers/sync-world';
import type { SyncLook, SyncWorld } from '../helpers/sync-world';

// What the daily run does for one account (CONTRACT.md 5.13): step 1, the subscription, and
// step 2, folders and gaps. The run over every account, with its four counts, is tested in
// `cron-daily-run.test.ts`. Microsoft is faked at the HTTP boundary (2.2) and the stores are in
// memory. No test here uses a network or a database.

const SUBSCRIPTIONS = '/v1.0/subscriptions';
const FOLDER_TREE = '/v1.0/me/mailFolders/delta';
/** The changes to the messages of a folder, asked for by the link that Graph handed out. */
const changesOf = (folderId: string): string =>
  `/v1.0/me/mailFolders('${folderId}')/messages/delta`;
const MINUTE = 60_000;
const SIX_DAYS_MS = 6 * 24 * 60 * MINUTE;

const refused = { status: 403, body: graphError('ErrorAccessDenied') };

const isAboutSubscriptions = (request: GraphRequest): boolean =>
  request.path.startsWith(SUBSCRIPTIONS);

const isRenewal = (request: GraphRequest): boolean =>
  request.method === 'PATCH' && isAboutSubscriptions(request);

/** The requests to Graph as method and path, from the request `from` on. */
const sentTo = (world: SyncWorld, from = 0): string[] =>
  world.graph.requests.slice(from).map((request) => `${request.method} ${request.path}`);

const minutesFromNow = (minutes: number): string =>
  new Date(Date.now() + minutes * MINUTE).toISOString();

const requestCatchUp = (world: SyncWorld): Promise<void> =>
  world.mirror.syncStates.requestCatchUp(world.accountId, new Date().toISOString());

/** A delivery of the webhook that was noted so long ago, and never finished (4.8). */
async function noteDelivery(world: SyncWorld, minutesAgo: number, more = 0): Promise<string> {
  const id = randomUUID();
  await world.deliveries.note([
    {
      id,
      accountId: world.accountId,
      receivedAt: new Date(Date.now() - minutesAgo * MINUTE - more).toISOString(),
    },
  ]);
  return id;
}

function failuresOf(result: DailyResult): SyncFailure[] {
  if (result.status !== 'failed') {
    throw new Error(`Expected daily steps that failed, and they are ${result.status}.`);
  }
  return result.failures;
}

/** Everything in the stores of the world, as text: for a test that says nothing was written. */
const stored = (world: SyncWorld): string =>
  JSON.stringify([
    world.mirror.syncStates.rows(),
    world.mirror.folders.rows(),
    world.mirror.messages.rows(),
    world.deliveries.rows(),
    world.accounts.rows(),
  ]);

/** A sync of the account in which `change` has put something else in the place of a store. */
function syncWith(world: SyncWorld, change: (options: SyncOptions) => SyncOptions) {
  const { mirror, accountId } = world;
  return createSync(
    change({
      accountId,
      mailbox: world.mailbox('background'),
      accounts: world.accounts,
      syncStates: mirror.syncStates,
      folders: mirror.folders,
      messages: mirror.messages,
      deliveries: world.deliveries,
    }),
  );
}

/**
 * A sync that reads the account through `read`, which is told how often the sync has asked so
 * far: the daily steps ask once at their start, and the catch-up of step 2 asks again.
 */
function syncThatReads(
  world: SyncWorld,
  read: (asked: number) => ReturnType<SyncOptions['accounts']['getTokens']>,
) {
  let asked = 0;
  return syncWith(world, (options) => ({
    ...options,
    accounts: {
      getTokens: () => {
        asked += 1;
        return read(asked);
      },
    },
  }));
}

let world: SyncWorld;
let look: SyncLook;
let inbox: string[];

beforeEach(async () => {
  world = await createSyncWorld();
  look = lookInto(world);
  inbox = addMail(world.graph, 'inbox-id', 3);
});

describe('the accounts that the daily run skips (5.13)', () => {
  /** What the run would have work with, were the account not skipped. */
  async function leaveWorkBehind(): Promise<void> {
    await world.mirror.syncStates.storeSubscriptionExpiry(
      world.accountId,
      storedSubscription(look),
      minutesFromNow(-1),
    );
    await requestCatchUp(world);
    await noteDelivery(world, 9);
    world.graph.changeFolder('archive-id', { displayName: 'Old mail' });
  }

  it('skips an account that needs a new sign-in: nothing is sent, and nothing is written', async () => {
    await signInAndCatchUp(world);
    await leaveWorkBehind();
    await needNewSignIn(world);
    const before = stored(world);
    const sentToGraph = world.graph.requests.length;
    const sentToMicrosoft = world.microsoft.requests.length;

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'skipped', reason: 'reauth-required' });
    expect(world.graph.requests).toHaveLength(sentToGraph);
    expect(world.microsoft.requests).toHaveLength(sentToMicrosoft);
    expect(stored(world)).toBe(before);
  });

  it('skips an account that has no sync state yet', async () => {
    const before = stored(world);

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'skipped', reason: 'not-set-up' });
    expect(world.graph.requests).toEqual([]);
    expect(stored(world)).toBe(before);
  });

  it('skips an account whose mailbox setup has not completed, and leaves its subscription to the next sign-in', async () => {
    // The setup was cut off at the Inbox, after its subscription was created (5.3).
    const stop = world.graph.intercept((request) =>
      request.path === '/v1.0/me/mailFolders/inbox-id/messages' ? refused : undefined,
    );
    await failureOf(world.sync().setUpMailbox());
    stop();
    expect(look.state()).toMatchObject({ initial_synced_at: null });
    expect(look.state().subscription_id).not.toBeNull();
    const before = stored(world);
    const sentToGraph = world.graph.requests.length;

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'skipped', reason: 'not-set-up' });
    expect(world.graph.requests).toHaveLength(sentToGraph);
    expect(stored(world)).toBe(before);
  });

  it('skips an id that is no account', async () => {
    await signInAndCatchUp(world);
    const sentToGraph = world.graph.requests.length;
    const stranger = syncWith(world, (options) => ({ ...options, accountId: randomUUID() }));

    const result = await stranger.runDailySteps();

    expect(result).toEqual({ status: 'skipped', reason: 'not-set-up' });
    expect(world.graph.requests).toHaveLength(sentToGraph);
  });

  it('skips an account that needed a new sign-in before its mailbox was ever set up', async () => {
    await needNewSignIn(world);

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'skipped', reason: 'reauth-required' });
    expect(world.graph.requests).toEqual([]);
  });

  it('skips an account that the account store does not know, although its sync state says that it is set up', async () => {
    await signInAndCatchUp(world);
    await leaveWorkBehind();
    const before = stored(world);
    const sentToGraph = world.graph.requests.length;
    const sentToMicrosoft = world.microsoft.requests.length;
    const sync = syncThatReads(world, async () => null);

    const result = await sync.runDailySteps();

    expect(result).toEqual({ status: 'skipped', reason: 'not-set-up' });
    expect(world.graph.requests).toHaveLength(sentToGraph);
    expect(world.microsoft.requests).toHaveLength(sentToMicrosoft);
    expect(stored(world)).toBe(before);
  });
});

describe('step 1 of the daily run: the subscription (5.13, T3.7)', () => {
  beforeEach(async () => {
    await signInAndCatchUp(world);
  });

  it('sends PATCH /subscriptions/{id} with an expiry 6 days from now, and nothing else in its body', async () => {
    const { graph } = world;
    const id = storedSubscription(look);
    const before = graph.requests.length;
    const startedAt = Date.now();

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'renewed' });
    const [first] = graph.requests.slice(before);
    expect(`${first?.method} ${first?.path}`).toBe(`PATCH ${SUBSCRIPTIONS}/${id}`);
    const asked = first?.body as { expirationDateTime: string };
    expect(Object.keys(asked)).toEqual(['expirationDateTime']);
    expect(Date.parse(asked.expirationDateTime)).toBeGreaterThanOrEqual(startedAt + SIX_DAYS_MS);
    expect(Date.parse(asked.expirationDateTime)).toBeLessThanOrEqual(Date.now() + SIX_DAYS_MS);
    expect(look.state().subscription_id).toBe(id);
  });

  it('extends a subscription that runs out soon: the stored expiry is later than before', async () => {
    const { mirror, accountId } = world;
    const id = storedSubscription(look);
    await mirror.syncStates.storeSubscriptionExpiry(accountId, id, minutesFromNow(60));
    const startedAt = Date.now();

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'renewed' });
    const expiry = Date.parse(look.state().subscription_expires_at ?? '');
    expect(expiry).toBeGreaterThanOrEqual(startedAt + SIX_DAYS_MS);
    expect(world.graph.subscriptions().map((held) => Date.parse(held.expirationDateTime))).toEqual([expiry]);
  });

  it('stores the expiry that Graph returns, whatever it asked for', async () => {
    const id = storedSubscription(look);
    const granted = new Date(Date.now() + 3 * 24 * 60 * MINUTE).toISOString().replace('Z', '0000Z');
    world.graph.intercept((request) =>
      isRenewal(request)
        ? { status: 200, body: { id, resource: 'me/messages', expirationDateTime: granted } }
        : undefined,
    );

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'renewed' });
    expect(Date.parse(look.state().subscription_expires_at ?? '')).toBe(Date.parse(granted));
  });

  it('requests no catch-up with a renewal', async () => {
    // The folder round of the day comes after the renewal. A catch-up that the renewal had
    // requested would be running by then, and would be over again when the steps end.
    const duringTheFolderRound: unknown[] = [];
    world.graph.intercept((request) => {
      if (request.path === FOLDER_TREE) {
        const { catch_up_requested_at, catch_up_started_at } = look.state();
        duringTheFolderRound.push({ catch_up_requested_at, catch_up_started_at });
      }
      return undefined;
    });

    await world.sync().runDailySteps();

    expect(duringTheFolderRound).toEqual([{ catch_up_requested_at: null, catch_up_started_at: null }]);
    expect(look.state()).toMatchObject({ catch_up_requested_at: null, catch_up_started_at: null });
  });

  it('creates a subscription for an account that has none, and runs the catch-up that this requests', async () => {
    const { graph, mirror, accountId } = world;
    const old = storedSubscription(look);
    await mirror.syncStates.clearSubscription(accountId, old);
    graph.removeSubscription(old);
    // What changed while the account had no subscription went unseen (5.4).
    graph.changeMessage(inbox[2], { isRead: true });
    const before = graph.requests.length;

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'recreated' });
    expect(sentTo(world, before).filter((sent) => sent.includes(SUBSCRIPTIONS))).toEqual([
      `POST ${SUBSCRIPTIONS}`,
    ]);
    const [held] = graph.subscriptions();
    expect(look.state()).toMatchObject({
      subscription_id: held?.id,
      catch_up_requested_at: null,
      catch_up_started_at: null,
    });
    expect(look.row(inbox[2])?.is_read).toBe(true);
  });

  it('creates a subscription when the stored one has run out, and sends no PATCH for it', async () => {
    const { graph, mirror, accountId } = world;
    const old = storedSubscription(look);
    await mirror.syncStates.storeSubscriptionExpiry(accountId, old, minutesFromNow(-1));
    graph.removeSubscription(old);
    const before = graph.requests.length;

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'recreated' });
    expect(sentTo(world, before).filter((sent) => sent.includes(SUBSCRIPTIONS))).toEqual([
      `POST ${SUBSCRIPTIONS}`,
    ]);
    expect(look.state().subscription_id).toBe(graph.subscriptions()[0]?.id);
    expect(look.state().subscription_id).not.toBe(old);
  });

  it('makes room for a new subscription when the stored one has run out and Graph still holds it (5.4)', async () => {
    const { graph, mirror, accountId } = world;
    const old = storedSubscription(look);
    await mirror.syncStates.storeSubscriptionExpiry(accountId, old, minutesFromNow(-1));
    const before = graph.requests.length;

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'recreated' });
    // Graph refuses a second subscription of the same kind: the old one is deleted first.
    expect(sentTo(world, before).filter((sent) => sent.includes(SUBSCRIPTIONS))).toEqual([
      `POST ${SUBSCRIPTIONS}`,
      `GET ${SUBSCRIPTIONS}`,
      `DELETE ${SUBSCRIPTIONS}/${old}`,
      `POST ${SUBSCRIPTIONS}`,
    ]);
    const held = graph.subscriptions().map((one) => one.id);
    expect(held).toEqual([look.state().subscription_id]);
    expect(held).not.toContain(old);
  });

  it('a 404 from Graph leads to a new subscription and a catch-up (T3.7)', async () => {
    const { graph } = world;
    const old = storedSubscription(look);
    graph.removeSubscription(old);
    graph.changeMessage(inbox[2], { isRead: true });
    const before = graph.requests.length;

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'recreated' });
    const sent = sentTo(world, before);
    expect(sent.slice(0, 2)).toEqual([`PATCH ${SUBSCRIPTIONS}/${old}`, `POST ${SUBSCRIPTIONS}`]);
    // The catch-up: the folder tree, and then the changes of each synced folder by its stored
    // link, the Inbox first (5.10).
    expect(sent.slice(2)).toEqual([
      `GET ${FOLDER_TREE}`,
      `GET ${changesOf('inbox-id')}`,
      `GET /v1.0/me/messages/${inbox[2]}`,
      `GET ${changesOf('archive-id')}`,
    ]);
    const [held] = graph.subscriptions();
    expect(look.state()).toMatchObject({
      subscription_id: held?.id,
      catch_up_requested_at: null,
      catch_up_started_at: null,
    });
    expect(look.state().subscription_id).not.toBe(old);
    expect(look.row(inbox[2])?.is_read).toBe(true);
  });

  it('counts as created anew when other work has stored a new subscription while Graph answered the 404', async () => {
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

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'recreated' });
    // Nothing was created by this work: a creation would have met the new one, and deleted it.
    // The catch-up that the other work requested renews the new one, because this work has
    // neither renewed nor created it (T3.18).
    expect(sentTo(world, before).filter((sent) => sent.includes(SUBSCRIPTIONS))).toEqual([
      `PATCH ${SUBSCRIPTIONS}/${old}`,
      `PATCH ${SUBSCRIPTIONS}/${other}`,
    ]);
    expect(look.state().subscription_id).toBe(other);
    expect(graph.subscriptions().map((held) => held.id)).toEqual([other]);
  });

  it('extends, the day after, the subscription that a run created anew', async () => {
    const { graph } = world;
    graph.removeSubscription(storedSubscription(look));
    expect(await world.sync().runDailySteps()).toEqual({ status: 'recreated' });
    const created = storedSubscription(look);
    const before = graph.requests.length;

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'renewed' });
    expect(sentTo(world, before)).toEqual([`PATCH ${SUBSCRIPTIONS}/${created}`, `GET ${FOLDER_TREE}`]);
  });

  it.each(['MailboxNotEnabledForRESTAPI', 'MailboxNotSupportedForRESTAPI'])(
    'takes a 404 with the code %s for a failed request, and creates nothing (3.4)',
    async (code) => {
      const { graph } = world;
      const id = storedSubscription(look);
      const expiry = look.state().subscription_expires_at;
      graph.intercept((request) =>
        isRenewal(request) ? { status: 404, body: graphError(code) } : undefined,
      );
      const before = graph.requests.length;

      const result = await world.sync().runDailySteps();

      // Such a 404 says that Graph cannot serve the mailbox, not that the subscription is gone.
      expect(failuresOf(result).map((failure) => failure.step)).toEqual(['subscription']);
      expect(sentTo(world, before)).toEqual([`PATCH ${SUBSCRIPTIONS}/${id}`, `GET ${FOLDER_TREE}`]);
      expect(look.state()).toMatchObject({ subscription_id: id, subscription_expires_at: expiry });
      expect(graph.subscriptions().map((held) => held.id)).toEqual([id]);
    },
  );

  it('fails when Graph has dropped the subscription and no new one can be created, and the next run creates it', async () => {
    const { graph } = world;
    const old = storedSubscription(look);
    graph.removeSubscription(old);
    const stop = graph.intercept((request) =>
      request.method === 'POST' && request.path === SUBSCRIPTIONS
        ? { status: 400, body: graphError('BadRequest') }
        : undefined,
    );
    const before = graph.requests.length;

    const result = await world.sync().runDailySteps();

    expect(failuresOf(result).map((failure) => failure.step)).toEqual(['subscription']);
    // The folders are refreshed all the same (5.5).
    expect(sentTo(world, before)).toEqual([
      `PATCH ${SUBSCRIPTIONS}/${old}`,
      `POST ${SUBSCRIPTIONS}`,
      `GET ${FOLDER_TREE}`,
    ]);
    // The store names no subscription that Graph does not have.
    expect(look.state()).toMatchObject({ subscription_id: null, subscription_expires_at: null });

    stop();
    expect(await world.sync().runDailySteps()).toEqual({ status: 'recreated' });
    expect(look.state().subscription_id).toBe(graph.subscriptions()[0]?.id);
  });

  it('fails when the subscription cannot be renewed, and still refreshes the folders', async () => {
    const { graph } = world;
    const id = storedSubscription(look);
    const expiry = look.state().subscription_expires_at;
    graph.intercept((request) => (isRenewal(request) ? refused : undefined));
    graph.changeFolder('archive-id', { displayName: 'Old mail' });
    const before = graph.requests.length;

    const result = await world.sync().runDailySteps();

    expect(failuresOf(result)).toEqual([
      { step: 'subscription', folderId: null, error: expect.any(ProviderError) },
    ]);
    expect(sentTo(world, before)).toEqual([`PATCH ${SUBSCRIPTIONS}/${id}`, `GET ${FOLDER_TREE}`]);
    expect(look.folder('archive-id').display_name).toBe('Old mail');
    // The subscription is as it was: the next run, or a reauthorizationRequired, extends it.
    expect(look.state()).toMatchObject({ subscription_id: id, subscription_expires_at: expiry });
    // A renewal that failed is no event that requests a catch-up (5.10).
    expect(look.state().catch_up_requested_at).toBeNull();
  });

  it('ends its remaining steps when Microsoft no longer honours the grant, and the account needs a new sign-in', async () => {
    const { graph, accounts, accountId } = world;
    const id = storedSubscription(look);
    graph.refusesEveryToken = true;
    const before = graph.requests.length;

    const result = await world.sync().runDailySteps();

    expect(failuresOf(result)).toEqual([
      {
        step: 'subscription',
        folderId: null,
        error: expect.objectContaining({ code: 'REAUTH_REQUIRED' }),
      },
    ]);
    // The renewal was tried, and once more with a new token. Nothing came after it.
    expect(sentTo(world, before)).toEqual([
      `PATCH ${SUBSCRIPTIONS}/${id}`,
      `PATCH ${SUBSCRIPTIONS}/${id}`,
    ]);
    expect((await accounts.getTokens(accountId))?.status).toBe('reauth_required');
    // From the next day on, the run skips the account (5.13).
    expect(await world.sync().runDailySteps()).toEqual({
      status: 'skipped',
      reason: 'reauth-required',
    });
  });

  it('does nothing more for the account once the grant has ended: step 2 does not look for deliveries that were cut off', async () => {
    world.graph.refusesEveryToken = true;
    // A delivery for which step 2 would request a catch-up (5.10).
    const id = await noteDelivery(world, 5, 1);

    const result = await world.sync().runDailySteps();

    expect(failuresOf(result)).toHaveLength(1);
    // The next sign-in has a catch-up, and that one looks for the delivery.
    expect(world.deliveries.rows().map((row) => row.id)).toEqual([id]);
    expect(look.state().catch_up_requested_at).toBeNull();
  });
});

describe('step 2 of the daily run: folders and gaps (5.13)', () => {
  beforeEach(async () => {
    await signInAndCatchUp(world);
  });

  it('sends only the subscription PATCH and the folder delta request for a quiet account (T3.10)', async () => {
    const { graph } = world;
    const id = storedSubscription(look);
    const link = look.state().folders_delta_link;
    const before = graph.requests.length;
    const sentToMicrosoft = world.microsoft.requests.length;

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'renewed' });
    expect(sentTo(world, before)).toEqual([`PATCH ${SUBSCRIPTIONS}/${id}`, `GET ${FOLDER_TREE}`]);
    // The folder tree was asked for by its stored link, and not from the start.
    expect(graph.requests[before + 1]?.url).toBe(link);
    expect(graph.requests.slice(before).filter((request) => request.path.includes('/messages'))).toEqual([]);
    // The access token of the sign-in was still good: no token was asked for.
    expect(world.microsoft.requests).toHaveLength(sentToMicrosoft);
    expect(look.state()).toMatchObject({ catch_up_requested_at: null, catch_up_started_at: null });
  });

  it('reads no message on any day that nothing asks for it (5.10)', async () => {
    const { graph } = world;
    // A change that no notification told of. Only a catch-up that something requested finds it.
    graph.changeMessage(inbox[2], { isRead: true });
    const before = graph.requests.length;

    for (let day = 0; day < 3; day += 1) {
      expect(await world.sync().runDailySteps()).toEqual({ status: 'renewed' });
    }

    expect(graph.requests.slice(before).filter((request) => request.path.includes('/messages'))).toEqual([]);
    expect(look.row(inbox[2])?.is_read).toBe(false);
  });

  it('counts as created anew when the catch-up of step 2 had to create the subscription that step 1 extended', async () => {
    const { graph, mirror, accountId } = world;
    const old = storedSubscription(look);
    await requestCatchUp(world);
    let taken = false;
    graph.intercept(async (request) => {
      if (isRenewal(request) && !taken) {
        taken = true;
        // Other work takes the subscription out of the store while Graph extends it, and
        // fails before it has a new one.
        await mirror.syncStates.clearSubscription(accountId, old);
      }
      return undefined;
    });

    const result = await world.sync().runDailySteps();

    // The account ends the day with a subscription that this work created (5.13).
    expect(result).toEqual({ status: 'recreated' });
    const held = storedSubscription(look);
    expect(held).not.toBe(old);
    expect(graph.subscriptions().map((subscription) => subscription.id)).toEqual([held]);
  });

  it('counts as created anew when the catch-up of step 2 gives way to a subscription that other work created in the meantime', async () => {
    const { graph, mirror, accountId } = world;
    const old = storedSubscription(look);
    await requestCatchUp(world);
    let taken = false;
    graph.intercept(async (request) => {
      if (isRenewal(request) && !taken) {
        taken = true;
        // Other work takes the subscription out of the store while Graph extends it.
        await mirror.syncStates.clearSubscription(accountId, old);
      }
      return undefined;
    });
    let other = '';
    const sync = syncWith(world, (options) => ({
      ...options,
      syncStates: {
        ...options.syncStates,
        storeSubscription: async (account, subscription) => {
          if (other === '') {
            // And before the catch-up of this work can store the one it made in its place,
            // that other work has created its own at Graph and stored it.
            other = graph.addSubscription({ clientState: 'ef'.repeat(32) });
            await mirror.syncStates.storeSubscription(account, {
              subscriptionId: other,
              expiresAt: minutesFromNow(60),
              clientStateHash: 'ab'.repeat(32),
              replaces: [],
              now: new Date().toISOString(),
            });
          }
          return mirror.syncStates.storeSubscription(account, subscription);
        },
      },
    }));

    const result = await sync.runDailySteps();

    // The account had no subscription in between, and the one it ends the day with was created
    // since the run began (5.13). This work extended it, and deleted its own.
    expect(result).toEqual({ status: 'recreated' });
    expect(storedSubscription(look)).toBe(other);
    expect(graph.subscriptions().map((subscription) => subscription.id)).toEqual([other]);
  });

  it('counts as failed, and not as created anew, when the subscription was created anew and step 2 failed', async () => {
    const { graph } = world;
    const old = storedSubscription(look);
    graph.removeSubscription(old);
    graph.intercept((request) => (request.path === FOLDER_TREE ? refused : undefined));

    const result = await world.sync().runDailySteps();

    // "recreated" says that everything else succeeded (5.13). Here the catch-up that the new
    // subscription requested could not read the folder tree.
    expect(failuresOf(result).map((failure) => failure.step)).toEqual(['folders']);
    // The new subscription is there all the same, and the catch-up waits for the next event.
    const held = storedSubscription(look);
    expect(held).not.toBe(old);
    expect(graph.subscriptions().map((subscription) => subscription.id)).toEqual([held]);
    expect(look.state().catch_up_requested_at).not.toBeNull();
  });

  it('brings a folder that was renamed in Outlook to the store (A21)', async () => {
    const { graph } = world;
    graph.changeFolder('archive-id', { displayName: 'Old mail' });

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'renewed' });
    expect(look.folder('archive-id').display_name).toBe('Old mail');
    expect(look.state().folders_delta_link).toBe(graph.lastLink('delta', 'folders'));
  });

  it('runs a catch-up that is requested, with one renewal and one folder round between the two', async () => {
    const { graph } = world;
    const id = storedSubscription(look);
    graph.changeMessage(inbox[2], { isRead: true });
    await requestCatchUp(world);
    const before = graph.requests.length;

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'renewed' });
    // The catch-up leaves its own renewal out (T3.18), and its folder round is the day's.
    expect(sentTo(world, before)).toEqual([
      `PATCH ${SUBSCRIPTIONS}/${id}`,
      `GET ${FOLDER_TREE}`,
      `GET ${changesOf('inbox-id')}`,
      `GET /v1.0/me/messages/${inbox[2]}`,
      `GET ${changesOf('archive-id')}`,
    ]);
    expect(look.row(inbox[2])?.is_read).toBe(true);
    expect(look.state()).toMatchObject({ catch_up_requested_at: null, catch_up_started_at: null });
  });

  it('runs the catch-up that its folder round requests: a new folder is loaded the same day', async () => {
    const { graph } = world;
    const projects = graph.addFolder({ displayName: 'Projects' });
    const mail = addMail(graph, projects, 2);
    const before = graph.requests.length;

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'renewed' });
    expect(look.folder(projects)).toMatchObject({ display_name: 'Projects', synced: true });
    expect(look.folder(projects).initial_synced_at).not.toBeNull();
    expect(firstLoads(graph, before)).toEqual([projects]);
    expect(look.mirroredIn(projects)).toEqual(mail);
    // The day's own round, and the one of the catch-up that it requested (5.10, step 3).
    expect(folderListings(graph, before)).toBe(2);
    expect(sentTo(world, before).filter((sent) => sent.includes(SUBSCRIPTIONS))).toHaveLength(1);
    expect(look.state()).toMatchObject({ catch_up_requested_at: null, catch_up_started_at: null });
  });

  it('finds a delivery of the webhook that was cut off more than 5 minutes ago, and the change reaches the mirror (T3.16)', async () => {
    const { graph } = world;
    // Its work was cut off before anything was fetched: the change never reached the mirror.
    graph.changeMessage(inbox[2], { isRead: true });
    await noteDelivery(world, 5, 1);
    expect(look.state().catch_up_requested_at).toBeNull();

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'renewed' });
    expect(look.row(inbox[2])?.is_read).toBe(true);
    expect(world.deliveries.rows()).toEqual([]);
    expect(look.state()).toMatchObject({ catch_up_requested_at: null, catch_up_started_at: null });
  });

  it('leaves a delivery that is less than 5 minutes old alone: its work is under way', async () => {
    const { graph } = world;
    graph.changeMessage(inbox[2], { isRead: true });
    const id = await noteDelivery(world, 4, 50_000);
    const before = graph.requests.length;

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'renewed' });
    expect(graph.requests.slice(before).filter((request) => request.path.includes('/messages'))).toEqual([]);
    expect(world.deliveries.rows().map((row) => row.id)).toEqual([id]);
    expect(look.state().catch_up_requested_at).toBeNull();
  });

  it('fails when its folder round fails, although the subscription was extended', async () => {
    const { graph } = world;
    const startedAt = Date.now();
    graph.intercept((request) => (request.path === FOLDER_TREE ? refused : undefined));

    const result = await world.sync().runDailySteps();

    expect(failuresOf(result)).toEqual([
      { step: 'folders', folderId: null, error: expect.any(ProviderError) },
    ]);
    expect(Date.parse(look.state().subscription_expires_at ?? '')).toBeGreaterThanOrEqual(
      startedAt + SIX_DAYS_MS,
    );
  });

  it('runs no catch-up after a folder round that failed, also when one was requested in the meantime', async () => {
    const { graph } = world;
    graph.intercept(async (request) => {
      if (request.path !== FOLDER_TREE) {
        return undefined;
      }
      // Other work requests a catch-up while the round waits for Graph.
      await requestCatchUp(world);
      return refused;
    });
    const before = graph.requests.length;

    const result = await world.sync().runDailySteps();

    expect(failuresOf(result)).toEqual([
      { step: 'folders', folderId: null, error: expect.any(ProviderError) },
    ]);
    // The folder tree was asked for once. A catch-up would have asked for it again (5.10).
    expect(sentTo(world, before).filter((sent) => sent === `GET ${FOLDER_TREE}`)).toHaveLength(1);
    // The request waits for the next delivery, sign-in or daily run.
    expect(look.state().catch_up_requested_at).not.toBeNull();
    expect(look.state().catch_up_started_at).toBeNull();
  });

  it('fails when its catch-up cannot do all of its work, and the catch-up stays requested', async () => {
    const { graph } = world;
    graph.intercept((request) => (request.path === changesOf('inbox-id') ? refused : undefined));
    await requestCatchUp(world);
    const requested = look.state().catch_up_requested_at;

    const result = await world.sync().runDailySteps();

    expect(failuresOf(result)).toEqual([
      { step: 'folder', folderId: 'inbox-id', error: expect.any(ProviderError) },
    ]);
    expect(look.state()).toMatchObject({
      catch_up_requested_at: requested,
      catch_up_started_at: null,
    });
  });

  it('reports the failure of each step when both fail', async () => {
    const { graph } = world;
    graph.intercept((request) =>
      isRenewal(request) || request.path === FOLDER_TREE ? refused : undefined,
    );

    const result = await world.sync().runDailySteps();

    expect(failuresOf(result).map((failure) => failure.step)).toEqual(['subscription', 'folders']);
  });

  it('lets a catch-up that is requested try the renewal once more after a step 1 that failed (T3.18)', async () => {
    const { graph } = world;
    const id = storedSubscription(look);
    graph.intercept((request) => (isRenewal(request) ? refused : undefined));
    await requestCatchUp(world);
    const before = graph.requests.length;

    const result = await world.sync().runDailySteps();

    // This work has neither renewed nor created the subscription, so the catch-up does not
    // leave its renewal out. Each of the two tries is reported.
    expect(failuresOf(result).map((failure) => failure.step)).toEqual(['subscription', 'subscription']);
    expect(sentTo(world, before).filter((sent) => sent === `PATCH ${SUBSCRIPTIONS}/${id}`)).toHaveLength(2);
    // The rest of the catch-up was done all the same (5.10), and it stays requested.
    expect(sentTo(world, before)).toContain(`GET ${FOLDER_TREE}`);
    expect(look.state().catch_up_requested_at).not.toBeNull();
  });

  it('counts as failed when the renewal of step 1 failed, although the catch-up then renews the subscription and completes', async () => {
    const { graph } = world;
    let refusals = 1;
    graph.intercept((request) => {
      if (isRenewal(request) && refusals > 0) {
        refusals -= 1;
        return refused;
      }
      return undefined;
    });
    await requestCatchUp(world);

    const result = await world.sync().runDailySteps();

    // Any step that failed counts (5.13), also when a later one has made it good.
    expect(failuresOf(result)).toEqual([
      { step: 'subscription', folderId: null, error: expect.any(ProviderError) },
    ]);
    expect(look.state().catch_up_requested_at).toBeNull();
  });

  it('leaves a catch-up that other work is running to that work, and does not fail over it', async () => {
    const { graph, mirror, accountId } = world;
    const id = storedSubscription(look);
    await requestCatchUp(world);
    const requested = look.state().catch_up_requested_at;
    // Another piece of work has claimed the catch-up a moment ago, and is at it (T3.12).
    const startedAt = new Date().toISOString();
    expect(await mirror.syncStates.claimCatchUp(accountId, startedAt)).toBe(true);
    const before = graph.requests.length;

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'renewed' });
    // That catch-up has its own folder round, so the day's run sends none.
    expect(sentTo(world, before)).toEqual([`PATCH ${SUBSCRIPTIONS}/${id}`]);
    expect(look.state()).toMatchObject({
      catch_up_requested_at: requested,
      catch_up_started_at: startedAt,
    });
  });

  it('counts an account as skipped when other work finds, between the two steps, that it needs a new sign-in', async () => {
    const { graph } = world;
    const id = storedSubscription(look);
    const before = graph.requests.length;
    const sync = syncThatReads(world, async (asked) => {
      if (asked === 2) {
        await needNewSignIn(world);
      }
      return world.accounts.getTokens(world.accountId);
    });

    const result = await sync.runDailySteps();

    expect(result).toEqual({ status: 'skipped', reason: 'reauth-required' });
    expect(sentTo(world, before)).toEqual([`PATCH ${SUBSCRIPTIONS}/${id}`]);
  });

  it('counts an account as failed, and not as skipped, when step 1 failed before other work found that it needs a new sign-in', async () => {
    const { graph } = world;
    const id = storedSubscription(look);
    graph.intercept((request) => (isRenewal(request) ? refused : undefined));
    const before = graph.requests.length;
    const sync = syncThatReads(world, async (asked) => {
      if (asked === 2) {
        await needNewSignIn(world);
      }
      return world.accounts.getTokens(world.accountId);
    });

    const result = await sync.runDailySteps();

    // "Any step failed" (5.13): the refused renewal is reported, whatever the account is by now.
    expect(failuresOf(result).map((failure) => failure.step)).toEqual(['subscription']);
    expect(sentTo(world, before)).toEqual([`PATCH ${SUBSCRIPTIONS}/${id}`]);
  });

  it('counts an account as skipped when it is no account any more by the second step', async () => {
    const { graph } = world;
    const id = storedSubscription(look);
    const before = graph.requests.length;
    const sync = syncThatReads(world, async (asked) =>
      asked === 1 ? world.accounts.getTokens(world.accountId) : null,
    );

    const result = await sync.runDailySteps();

    expect(result).toEqual({ status: 'skipped', reason: 'not-set-up' });
    expect(sentTo(world, before)).toEqual([`PATCH ${SUBSCRIPTIONS}/${id}`]);
  });

  it('is safe to repeat: a second run right after the first sends the same two requests', async () => {
    const { graph } = world;
    const id = storedSubscription(look);
    await world.sync().runDailySteps();
    const before = graph.requests.length;

    const result = await world.sync().runDailySteps();

    expect(result).toEqual({ status: 'renewed' });
    expect(sentTo(world, before)).toEqual([`PATCH ${SUBSCRIPTIONS}/${id}`, `GET ${FOLDER_TREE}`]);
    expect(graph.subscriptions().map((held) => held.id)).toEqual([id]);
  });

  it('two runs at the same moment leave the account with one subscription, the stored one', async () => {
    const { graph } = world;
    const id = storedSubscription(look);

    const results = await Promise.all([world.sync().runDailySteps(), world.sync().runDailySteps()]);

    expect(results).toEqual([{ status: 'renewed' }, { status: 'renewed' }]);
    expect(graph.subscriptions().map((held) => held.id)).toEqual([id]);
    expect(look.state()).toMatchObject({
      subscription_id: id,
      catch_up_requested_at: null,
      catch_up_started_at: null,
    });
  });

  it('two runs at the same moment that both meet a 404 leave one subscription at Graph, the stored one', async () => {
    const { graph } = world;
    const old = storedSubscription(look);
    graph.removeSubscription(old);

    const results = await Promise.all([world.sync().runDailySteps(), world.sync().runDailySteps()]);

    for (const result of results) {
      expect(result.status).toBe('recreated');
    }
    expect(graph.subscriptions().map((held) => held.id)).toEqual([storedSubscription(look)]);
    expect(storedSubscription(look)).not.toBe(old);
    expect(look.state().catch_up_started_at).toBeNull();
  });
});

describe('a store that fails during the daily steps (5.13)', () => {
  const NO_ANSWER = 'The store did not answer.';

  beforeEach(async () => {
    await signInAndCatchUp(world);
  });

  it('rejects when the state of the account cannot be read, and sends nothing to Graph', async () => {
    const before = world.graph.requests.length;
    const sync = syncWith(world, (options) => ({
      ...options,
      accounts: {
        getTokens: async () => {
          throw new Error(NO_ANSWER);
        },
      },
    }));

    const failure = await failureOf(sync.runDailySteps());

    expect(failure).toEqual(new Error(NO_ANSWER));
    expect(world.graph.requests).toHaveLength(before);
  });

  it.each<[string, (options: SyncOptions, treeIsStored: () => boolean) => Partial<SyncOptions>]>([
    [
      'the folders cannot be read again',
      ({ folders }, treeIsStored) => ({
        folders: {
          ...folders,
          list: async (accountId) => {
            if (treeIsStored()) {
              throw new Error(NO_ANSWER);
            }
            return folders.list(accountId);
          },
        },
      }),
    ],
    [
      'the catch-up for it cannot be requested',
      ({ syncStates }) => ({
        syncStates: {
          ...syncStates,
          requestCatchUp: async () => {
            throw new Error(NO_ANSWER);
          },
        },
      }),
    ],
  ])('does not count as done when a new folder waits and %s (5.5, step 5)', async (_what, change) => {
    world.graph.addFolder({ id: 'travel', displayName: 'Travel' });
    const sync = syncWith(world, (options) => ({
      ...options,
      ...change(options, () => look.folders().includes('travel')),
    }));

    const result = await sync.runDailySteps();

    expect(look.folder('travel')).toMatchObject({ synced: true, initial_synced_at: null });
    expect(failuresOf(result)).toContainEqual(
      expect.objectContaining({ error: new Error(NO_ANSWER) }),
    );
  });

  it('fails when the store does not take the expiry of a renewal: step 1 is not done without it', async () => {
    const sync = syncWith(world, (options) => ({
      ...options,
      syncStates: {
        ...options.syncStates,
        storeSubscriptionExpiry: async () => {
          throw new Error(NO_ANSWER);
        },
      },
    }));

    const result = await sync.runDailySteps();

    expect(failuresOf(result)).toContainEqual({
      step: 'subscription',
      folderId: null,
      error: new Error(NO_ANSWER),
    });
  });

  it('keeps the failure of step 1 when the store fails in step 2', async () => {
    const { graph } = world;
    graph.intercept((request) => (isRenewal(request) ? refused : undefined));
    const sync = syncWith(world, (options) => ({
      ...options,
      deliveries: {
        ...options.deliveries,
        hasOlderThan: async () => {
          throw new Error(NO_ANSWER);
        },
      },
    }));

    const result = await sync.runDailySteps();

    expect(failuresOf(result)).toEqual([
      { step: 'subscription', folderId: null, error: expect.any(ProviderError) },
      { step: 'catch-up', folderId: null, error: new Error(NO_ANSWER) },
    ]);
  });
});
