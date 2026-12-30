import { createHash, randomUUID } from 'node:crypto';

import type { SyncMailbox } from '../../src/sync';
import { MESSAGE_ID_MAX_LENGTH } from '../../src/webhook/graph';
import type { GraphWebhookOptions } from '../../src/webhook/graph';
import { createApiWorld } from '../helpers/api-world';
import { GRAPH_ERROR_TEXT, graphError } from '../helpers/fake-graph';
import type { FakeGraph, GraphRequest } from '../helpers/fake-graph';
import {
  addMail,
  folderListings,
  lookInto,
  messageFetches,
  pause,
  throughTheWaits,
} from '../helpers/sync-world';
import type { SyncLook, SyncWorld } from '../helpers/sync-world';
import { createWebhookWorld } from '../helpers/webhook-world';
import type { WebhookWorld } from '../helpers/webhook-world';

// What the webhook does after it has answered 202 (CONTRACT.md 4.8, step 5): change
// notifications (5.8), lifecycle events (5.9), the row that notes the delivery, and the
// catch-up that a delivery runs (5.10). Every test delivers items to the handler as Microsoft
// does, and waits for the work that the handler gave to `waitUntil`. The answer itself is in
// webhook-handler.test.ts. Microsoft is faked at the HTTP boundary (2.2), the stores are in
// memory.

const SUBSCRIPTIONS = '/v1.0/subscriptions';
const FOLDER_TREE = '/v1.0/me/mailFolders/delta';
const SYNCED = ['inbox-id', 'archive-id', 'receipts'];
const MINUTE = 60_000;
const SIX_DAYS_MS = 6 * 24 * 60 * MINUTE;

const refused = { status: 403, body: graphError('ErrorAccessDenied') };
const away = { status: 503, body: graphError('ServiceUnavailable') };

const sha256 = (text: string): string => createHash('sha256').update(text).digest('hex');

const methodAndPath = (request: GraphRequest | undefined): string =>
  request === undefined ? 'no request' : `${request.method} ${request.path}`;

const fetchOf = (id: string): string => `GET /v1.0/me/messages/${id}`;

const isAboutSubscriptions = (request: GraphRequest): boolean =>
  request.path.startsWith(SUBSCRIPTIONS);

/** The first request of a baseline (5.6, step 2). */
const isBaseline = (request: GraphRequest): boolean =>
  request.path.endsWith('/messages/delta') && request.query.$filter !== undefined;

/** The requests about subscriptions as method and path, from the request `from` on. */
const subscriptionRequests = (graph: FakeGraph, from = 0): string[] =>
  graph.requests.slice(from).filter(isAboutSubscriptions).map(methodAndPath);

/** The first sign-in, and the catch-up that follows it. */
async function signInAndCatchUp(account: SyncWorld): Promise<void> {
  await account.sync().setUpMailbox();
  expect(await account.sync().runCatchUp()).toEqual({ status: 'completed' });
}

/** The id of the subscription that the store holds for the account. */
function storedSubscription(of: SyncLook): string {
  const id = of.state().subscription_id;
  if (id === null) {
    throw new Error('The account has no subscription in the store.');
  }
  return id;
}

/** Microsoft no longer honours the account's grant, and the engine knows it. */
async function needNewSignIn(account: SyncWorld): Promise<void> {
  const stored = await account.accounts.getTokens(account.accountId);
  if (stored === null) {
    throw new Error('The account is not in the store.');
  }
  expect(await account.accounts.markReauthRequired(account.accountId, stored.updatedAt)).toBe(
    true,
  );
}

/** How long a test waits for something: well under the time that Jest gives a test. */
const WAIT_MS = 2_000;

/** Waits until something is the case. A test that waits in vain fails, and says so itself. */
async function until(isSo: () => boolean): Promise<void> {
  const giveUpAt = Date.now() + WAIT_MS;
  while (!isSo()) {
    if (Date.now() > giveUpAt) {
      throw new Error('What the test waited for did not come.');
    }
    await pause(1);
  }
}

/** What a request sent as its body, when that is an object. */
function bodyOf(request: GraphRequest | undefined): Record<string, unknown> {
  const body = request?.body;
  if (typeof body !== 'object' || body === null) {
    throw new Error('The request has no body.');
  }
  return { ...body };
}

let world: WebhookWorld;
let first: SyncWorld;
let graph: FakeGraph;
let look: SyncLook;
/** The ids of each folder's messages, the oldest first. */
let inbox: string[];
let archived: string[];
let receipts: string[];

/**
 * Two accounts behind one webhook. The first has signed in, and its mirror is up to date: the
 * Inbox, the Archive and a folder of the user's own. The second has not signed in yet.
 */
async function start(
  change?: (options: GraphWebhookOptions) => GraphWebhookOptions,
): Promise<void> {
  world = await createWebhookWorld(change);
  ({ first } = world);
  ({ graph } = first);
  look = lookInto(first);
  inbox = addMail(graph, 'inbox-id', 5);
  archived = addMail(graph, 'archive-id', 3);
  graph.addFolder({ id: 'receipts', displayName: 'Receipts' });
  receipts = addMail(graph, 'receipts', 2);
  await signInAndCatchUp(first);
  expect(look.state().catch_up_requested_at).toBeNull();
  expect(world.logged).toEqual([]);
}

/** A delivery of Microsoft's, and the end of the work that follows its answer. */
async function deliver(...items: unknown[]): Promise<void> {
  const response = await world.deliver(...items);
  expect(response.status).toBe(202);
  await world.settled();
}

/** The same under fake timers: the work waits between its tries (3.4). */
async function deliverThroughTheWaits(...items: unknown[]): Promise<void> {
  const response = await throughTheWaits(world.deliver(...items));
  expect(response.status).toBe(202);
  await throughTheWaits(world.settled());
}

beforeEach(async () => {
  await start();
});

describe('a change notification (5.8)', () => {
  test.each(['created', 'updated', 'deleted'])(
    'fetches the message and stores it, when the change type is %s (T3.4)',
    async (changeType) => {
      const [id] = addMail(graph, 'inbox-id', 1, 6);
      const before = graph.requests.length;

      await deliver(graph.notification(id, changeType));

      expect(look.row(id)).toMatchObject({ id, parent_folder_id: 'inbox-id' });
      // The one fetch is all there is: nothing failed, so no catch-up follows.
      expect(graph.requests.slice(before).map(methodAndPath)).toEqual([fetchOf(id)]);
      // The id in a notification is immutable only because the subscription asked for that,
      // and the fetch has to ask for the same kind of id (3.4).
      expect(graph.requests[before]?.headers.prefer).toContain('IdType="ImmutableId"');
      expect(world.deliveries.rows()).toEqual([]);
      expect(world.logged).toEqual([]);
    },
  );

  test.each(['created', 'updated', 'deleted'])(
    'removes the row when Graph no longer has the message, when the change type is %s (T3.4)',
    async (changeType) => {
      const id = inbox[4];
      const item = graph.notification(id, changeType);
      graph.removeMessage(id);
      const before = graph.requests.length;

      await deliver(item);

      expect(look.row(id)).toBeUndefined();
      expect(look.mirroredIn('inbox-id')).toEqual(inbox.slice(0, 4));
      expect(graph.requests.slice(before).map(methodAndPath)).toEqual([fetchOf(id)]);
      expect(world.logged).toEqual([]);
    },
  );

  describe('whatever else it holds (4.8 form 2)', () => {
    type Item = Record<string, unknown>;

    /** The id of the message that an item names. */
    const messageIn = (item: Item): unknown => (item.resourceData as Item).id;

    // The fake's notification() gives every item all that Graph sends. In these, what the engine
    // does not use is left out or says something else.
    test.each<[string, (item: Item) => Item]>([
      ['no changeType', ({ changeType: _left, ...rest }) => rest],
      [
        'a changeType that the engine has no name for',
        (item) => ({ ...item, changeType: 'somethingNew' }),
      ],
      [
        'no resource, no subscriptionExpirationDateTime and no tenantId',
        ({
          resource: _resource,
          subscriptionExpirationDateTime: _expiry,
          tenantId: _tenant,
          ...rest
        }) => rest,
      ],
      [
        'no other property at all',
        (item) => ({
          subscriptionId: item.subscriptionId,
          clientState: item.clientState,
          resourceData: { id: messageIn(item) },
        }),
      ],
      [
        'properties that nobody knows',
        (item) => ({
          ...item,
          somethingNew: { of: 'Microsoft' },
          resourceData: { ...(item.resourceData as Item), somethingElse: ['of', 'Microsoft'] },
        }),
      ],
      [
        'an expiry that has passed, another tenant and the resource of another message',
        (item) => ({
          ...item,
          subscriptionExpirationDateTime: '2020-01-01T00:00:00.0000000+00:00',
          tenantId: '00000000-0000-4000-8000-000000000000',
          resource: `Users/someone-else/Messages/${inbox[0]}`,
        }),
      ],
      [
        'values of another kind in what the engine does not use',
        (item) => ({
          ...item,
          changeType: 7,
          resource: null,
          subscriptionExpirationDateTime: ['never'],
          tenantId: { of: 'nobody' },
          resourceData: {
            '@odata.type': 7,
            '@odata.id': null,
            '@odata.etag': [],
            id: messageIn(item),
          },
        }),
      ],
    ])(
      'is applied by its subscriptionId, its clientState and resourceData.id alone: %s',
      async (_what, spoil) => {
        const [arrived] = addMail(graph, 'inbox-id', 1, 6);
        const gone = inbox[4];
        const items = [
          graph.notification(arrived, 'created'),
          graph.notification(gone, 'deleted'),
        ].map(spoil);
        graph.removeMessage(gone);
        expect(look.mirroredIn('inbox-id')).toEqual(inbox);
        const before = graph.requests.length;
        const expiry = look.state().subscription_expires_at;

        await deliver(...items);

        // Each id is applied like any other (5.7): the message that Graph has is stored, and
        // the row of the one that Graph no longer has is removed.
        expect(look.mirroredIn('inbox-id')).toEqual([...inbox.slice(0, 4), arrived]);
        // One fetch for each, and nothing else. An item that was dropped would not be fetched.
        // One that counted as naming no message would be logged as a step that failed and left
        // to a catch-up, which begins with a renewal.
        expect(graph.requests.slice(before).map(methodAndPath).sort()).toEqual(
          [fetchOf(arrived), fetchOf(gone)].sort(),
        );
        expect(look.state().catch_up_requested_at).toBeNull();
        // The expiry is the one that Graph gave to the engine's own request (5.4).
        expect(look.state().subscription_expires_at).toBe(expiry);
        expect(world.deliveries.rows()).toEqual([]);
        expect(world.logged).toEqual([]);
      },
    );
  });

  it('removes a message that is now in a folder that is not synced, and stores none that arrives there (T3.4)', async () => {
    const [deleted, drafted, other] = [inbox[4], inbox[3], inbox[2]];
    graph.moveMessage(deleted, 'deleteditems-id');
    graph.moveMessage(drafted, 'drafts-id');
    graph.addFolder({ id: 'hidden', displayName: 'Hidden', isHidden: true });
    graph.moveMessage(other, 'hidden');
    const [junk] = addMail(graph, 'junkemail-id', 1);

    await deliver(
      graph.notification(deleted, 'updated'),
      graph.notification(drafted, 'updated'),
      graph.notification(other, 'updated'),
      graph.notification(junk, 'created'),
    );

    expect(look.mirroredIn('inbox-id')).toEqual(inbox.slice(0, 2));
    for (const id of [deleted, drafted, other, junk]) {
      expect(look.row(id)).toBeUndefined();
    }
    expect(world.logged).toEqual([]);
  });

  it('sets isRead as Graph now reports it, in every synced folder (T5.3)', async () => {
    for (const id of [inbox[4], archived[0], receipts[1]]) {
      graph.changeMessage(id, { isRead: true });
      await deliver(graph.notification(id, 'updated'));
      expect(look.row(id)?.is_read).toBe(true);

      graph.changeMessage(id, { isRead: false });
      await deliver(graph.notification(id, 'updated'));
      expect(look.row(id)?.is_read).toBe(false);
    }
  });

  it('fetches a message once, however many items of the delivery name it', async () => {
    const [id, other] = [inbox[4], inbox[3]];
    graph.changeMessage(id, { isRead: true });
    const before = graph.requests.length;

    await deliver(
      graph.notification(id, 'created'),
      graph.notification(other, 'updated'),
      graph.notification(id, 'updated'),
      graph.notification(id, 'updated'),
    );

    expect(messageFetches(graph, before).sort()).toEqual([other, id]);
    expect(look.row(id)?.is_read).toBe(true);
  });

  it('applies the id of every item, however many the delivery holds', async () => {
    const arrived = addMail(graph, 'inbox-id', 600, 6);

    await deliver(...arrived.map((id) => graph.notification(id, 'created')));

    expect(look.mirroredIn('inbox-id')).toEqual([...inbox, ...arrived]);
    expect(look.state().catch_up_requested_at).toBeNull();
    expect(world.logged).toEqual([]);
  });

  it('is checked against what the store holds when it comes, and not against what an earlier delivery found (4.8)', async () => {
    const { syncStates } = world.mirror;
    const { accountId } = first;
    const state = look.state();
    const subscriptionId = storedSubscription(look);
    const [known, unknown, again] = addMail(graph, 'inbox-id', 3, 6);
    await deliver(graph.notification(known, 'created'));
    expect(look.row(known)).toBeDefined();

    // The store does not have the subscription any more, as after subscriptionRemoved.
    await syncStates.clearSubscription(accountId, subscriptionId);
    const before = graph.requests.length;
    await deliver(graph.notification(unknown, 'created'));
    expect(graph.requests).toHaveLength(before);

    // It has it, as when the first notification comes before a new subscription is stored.
    await syncStates.storeSubscription(accountId, {
      subscriptionId,
      expiresAt: state.subscription_expires_at ?? '',
      clientStateHash: state.client_state_hash ?? '',
      replaces: [],
      now: new Date().toISOString(),
    });
    await deliver(graph.notification(again, 'created'));
    expect(look.row(again)).toBeDefined();
  });

  // Applying an id twice changes nothing (5.10, step 3), so the engine keeps no record of the
  // deliveries that it has handled.
  it('that is delivered twice leaves the mirror as the first delivery left it', async () => {
    const [updated, deleted] = [inbox[4], inbox[3]];
    graph.changeMessage(updated, { isRead: true });
    graph.removeMessage(deleted);
    const [arrived] = addMail(graph, 'inbox-id', 1, 6);
    const items = [
      graph.notification(arrived, 'created'),
      graph.notification(updated, 'updated'),
      graph.notification(deleted, 'deleted'),
    ];
    // Everything but the moment of the fetch, which each delivery sets anew (5.12).
    const mirror = (): unknown[] =>
      look.mirrored().map((id) => ({ ...look.row(id), fetched_at: null }));
    await deliver(...items);
    const once = mirror();
    expect(look.mirroredIn('inbox-id')).toEqual([...inbox.slice(0, 3), updated, arrived]);
    expect(look.row(updated)?.is_read).toBe(true);

    await deliver(...items);

    expect(mirror()).toEqual(once);
    expect(look.state().catch_up_requested_at).toBeNull();
    expect(world.logged).toEqual([]);
  });

  it('has no more than four requests to Graph under way for an account (3.4)', async () => {
    const ids = addMail(graph, 'inbox-id', 9, 6);
    const release = graph.holdAll();

    const response = await world.deliver(...ids.map((id) => graph.notification(id, 'created')));
    expect(response.status).toBe(202);
    await until(() => graph.inFlight() === 4);
    await pause(10);

    expect(graph.inFlight()).toBe(4);
    release();
    await world.settled();
    expect(look.mirroredIn('inbox-id')).toEqual([...inbox, ...ids]);
  });

  describe('for a message in a folder the store does not know (T3.6)', () => {
    it('runs a folder round, and the new folder is then in the store and set up', async () => {
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      const mail = addMail(graph, 'travel', 2);
      const before = graph.requests.length;

      await deliver(graph.notification(mail[1], 'created'));

      expect(folderListings(graph, before)).toBeGreaterThanOrEqual(1);
      // The round found a folder to set up, and the catch-up it requested has done that.
      expect(look.folder('travel')).toMatchObject({ display_name: 'Travel', synced: true });
      expect(look.folder('travel').initial_synced_at).not.toBeNull();
      expect(look.mirroredIn('travel')).toEqual(mail);
      expect(look.state().catch_up_requested_at).toBeNull();
      expect(world.logged).toEqual([]);
    });

    it('finds both folders when one delivery leads to two, and the second was created after the first round', async () => {
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      const [inTravel] = addMail(graph, 'travel', 1);
      const moved = inbox[4];
      // The fetch of the second message gets its answer only after the first folder round.
      const held = graph.holdFirst((request) => methodAndPath(request) === fetchOf(moved));

      const response = await world.deliver(
        graph.notification(inTravel, 'created'),
        graph.notification(moved, 'updated'),
      );
      expect(response.status).toBe(202);
      await held.arrived;
      await until(() => look.folders().includes('travel'));
      graph.addFolder({ id: 'tax', displayName: 'Tax' });
      graph.moveMessage(moved, 'tax');
      held.release();
      await world.settled();

      for (const id of ['travel', 'tax']) {
        expect(look.folder(id).synced).toBe(true);
        expect(look.folder(id).initial_synced_at).not.toBeNull();
      }
      // A mirrored message that moves keeps its row (T3.5).
      expect(look.row(moved)).toMatchObject({ parent_folder_id: 'tax' });
      expect(look.row(inTravel)).toMatchObject({ parent_folder_id: 'travel' });
      expect(world.logged).toEqual([]);
    });
  });

  describe('that names no message', () => {
    type Item = Record<string, unknown>;
    /** What the log holds for the account then. */
    const oneFailure = (): unknown[] => [
      {
        level: 'warn',
        event: 'webhook-step-failed',
        fields: {
          accountId: first.accountId,
          step: 'message',
          failure: 'Error',
          message: 'A change notification named no message.',
        },
      },
    ];

    test.each<[string, (item: Item) => Item]>([
      ['no resourceData', ({ resourceData: _left, ...rest }) => rest],
      ['resourceData that is null', (item) => ({ ...item, resourceData: null })],
      ['resourceData that is a string', (item) => ({ ...item, resourceData: 'a message' })],
      ['resourceData without an id', (item) => ({ ...item, resourceData: { '@odata.type': 'x' } })],
      ['an id that is a number', (item) => ({ ...item, resourceData: { id: 7 } })],
      ['an id that is empty', (item) => ({ ...item, resourceData: { id: '' } })],
      // In a path, a dot is the folder itself and two dots are the one above: the request would
      // go to another address than the one of a message.
      ['an id that is a single dot', (item) => ({ ...item, resourceData: { id: '.' } })],
      ['an id that is two dots', (item) => ({ ...item, resourceData: { id: '..' } })],
      ['an id of 1,025 characters', (item) => ({ ...item, resourceData: { id: 'A'.repeat(1_025) } })],

      // Half of a surrogate pair cannot be percent-encoded, so no address can carry such an id.
      ['an id that is half a surrogate pair', (item) => ({ ...item, resourceData: { id: '\ud83d' } })],
      ['an id with the second half of a pair alone', (item) => ({ ...item, resourceData: { id: 'a\udce7b' } })],
      ['an id with the halves of a pair the wrong way round', (item) => ({ ...item, resourceData: { id: '\udce7\ud83d' } })],
    ])('counts as a message that could not be fetched: %s', async (_what, spoil) => {
      const id = inbox[4];
      graph.changeMessage(id, { isRead: true });
      const subscription = storedSubscription(look);
      const before = graph.requests.length;

      await deliver(spoil(graph.notification(id, 'updated')));

      // Nothing could be fetched for the item. A catch-up was requested, and this delivery ran
      // it: it begins with the subscription, and its delta round brings the change.
      expect(methodAndPath(graph.requests[before])).toBe(`PATCH ${SUBSCRIPTIONS}/${subscription}`);
      expect(look.row(id)?.is_read).toBe(true);
      expect(look.state().catch_up_requested_at).toBeNull();
      expect(world.deliveries.rows()).toEqual([]);
      expect(world.logged).toEqual(oneFailure());
    });

    it('is one failure for the account, however many such items a delivery holds', async () => {
      const id = inbox[4];
      graph.changeMessage(id, { isRead: true });
      const item = graph.notification(id, 'updated');

      await deliver(
        { ...item, resourceData: { id: '' } },
        { ...item, resourceData: { id: '..' } },
        { ...item, resourceData: { id: '\ud83d' } },
        // Its fetch says nothing about the message that the others left out.
        graph.notification(inbox[3], 'updated'),
      );

      // One catch-up finds out what changed, and one line says so: a delivery can hold
      // thousands of such items.
      expect(look.row(id)?.is_read).toBe(true);
      expect(world.logged).toEqual(oneFailure());
    });
  });
});

describe('the id of a message in a change notification (3.1)', () => {
  it('may be 1,024 characters long: Graph is asked for it like for any other', async () => {
    expect(MESSAGE_ID_MAX_LENGTH).toBe(1_024);
    const id = 'A'.repeat(MESSAGE_ID_MAX_LENGTH);
    const before = graph.requests.length;

    await deliver({ ...graph.notification(inbox[4], 'updated'), resourceData: { id } });

    // Graph does not know the message: there is no row to remove, and nothing has failed.
    expect(graph.requests.slice(before).map(methodAndPath)).toEqual([fetchOf(id)]);
    expect(world.logged).toEqual([]);
  });

  it('may hold a whole surrogate pair: that can be percent-encoded', async () => {
    const before = graph.requests.length;
    // U+1F4E7, which is two code units in the text and four bytes in the address.
    const id = 'a\ud83d\udce7b';

    await deliver({ ...graph.notification(inbox[4], 'updated'), resourceData: { id } });

    expect(graph.requests.slice(before).map((request) => request.path)).toEqual([
      '/v1.0/me/messages/a%F0%9F%93%A7b',
    ]);
    expect(world.logged).toEqual([]);
  });

  it('may hold dots and whatever else a path gives a meaning to: it is sent as one segment', async () => {
    const before = graph.requests.length;
    const ids = ['...', 'a.b', '.a', 'a/../b', 'a?b#c', 'a b', '%2e%2e'];

    await deliver(
      ...ids.map((id) => ({ ...graph.notification(inbox[4], 'updated'), resourceData: { id } })),
    );

    const asked = graph.requests.slice(before).map((request) => request.path);
    expect(asked.sort()).toEqual(ids.map((id) => `/v1.0/me/messages/${encodeURIComponent(id)}`).sort());
    expect(world.logged).toEqual([]);
  });
});

describe('a message that cannot be fetched (5.7 step 7, T3.11)', () => {
  it('leads to a catch-up, which the same delivery runs', async () => {
    const id = inbox[4];
    graph.changeMessage(id, { isRead: true });
    const links = SYNCED.map((folderId) => look.folder(folderId).delta_link);
    for (let tries = 0; tries < 3; tries += 1) {
      graph.answerNext(away.status, away.body);
    }
    const before = graph.requests.length;

    jest.useFakeTimers();
    try {
      await deliverThroughTheWaits(graph.notification(id, 'updated'));
    } finally {
      jest.useRealTimers();
    }

    const sent = graph.requests.slice(before);
    // The fetch got its three tries (3.4).
    expect(sent.slice(0, 3).map(methodAndPath)).toEqual([fetchOf(id), fetchOf(id), fetchOf(id)]);
    // Then the catch-up: each synced folder's stored link is asked for, and the entry applied.
    const later = sent.slice(3).map((request) => request.url);
    for (const link of links) {
      expect(later).toContain(link);
    }
    expect(look.row(id)?.is_read).toBe(true);
    expect(look.state().catch_up_requested_at).toBeNull();
    expect(world.deliveries.rows()).toEqual([]);
    expect(world.logged).toEqual([
      {
        level: 'warn',
        event: 'webhook-step-failed',
        fields: {
          accountId: first.accountId,
          step: 'message',
          failure: 'PROVIDER_UNAVAILABLE',
          providerCode: 'ServiceUnavailable',
          providerRequestId: expect.any(String),
        },
      },
    ]);
  });

  it('is brought by the catch-up of the next delivery when the first catch-up fails too', async () => {
    const id = inbox[4];
    graph.changeMessage(id, { isRead: true });
    const [other] = addMail(graph, 'inbox-id', 1, 6);
    // Graph is away for the whole of the first delivery.
    const back = graph.intercept(() => away);

    jest.useFakeTimers();
    try {
      await deliverThroughTheWaits(graph.notification(id, 'updated'));

      expect(look.row(id)?.is_read).toBe(false);
      expect(look.state()).toMatchObject({ catch_up_started_at: null });
      expect(look.state().catch_up_requested_at).not.toBeNull();
      // The delivery is handled all the same: its row is gone, and the request stands for it.
      expect(world.deliveries.rows()).toEqual([]);
      const steps = world.logged.map((line) => `${line.event} ${String(line.fields.step)}`);
      expect(steps).toEqual([
        'webhook-step-failed message',
        'catch-up-step-failed subscription',
        'catch-up-step-failed folders',
        'catch-up-step-failed folder',
        'catch-up-step-failed folder',
        'catch-up-step-failed folder',
      ]);
      // A step that failed for one folder names that folder.
      expect(
        world.logged
          .filter((line) => line.fields.step === 'folder')
          .map((line) => String(line.fields.folderId))
          .sort(),
      ).toEqual([...SYNCED].sort());

      back();
      await deliverThroughTheWaits(graph.notification(other, 'created'));
    } finally {
      jest.useRealTimers();
    }

    expect(look.row(other)).toBeDefined();
    expect(look.row(id)?.is_read).toBe(true);
    expect(look.state().catch_up_requested_at).toBeNull();
  });

  it('ends the work when Microsoft no longer honours the grant, and requests a catch-up', async () => {
    const ids = addMail(graph, 'inbox-id', 9, 6);
    graph.refusesEveryToken = true;
    const before = graph.requests.length;

    await deliver(...ids.map((id) => graph.notification(id, 'created')));

    // The four fetches that were under way were each tried once more with a new token (3.4).
    // No fifth message was asked for, and no catch-up runs for this account (5.10).
    const sent = graph.requests.slice(before).map(methodAndPath);
    expect(sent.every((request) => request.startsWith('GET /v1.0/me/messages/'))).toBe(true);
    expect(new Set(sent).size).toBeLessThanOrEqual(4);
    expect((await first.accounts.getTokens(first.accountId))?.status).toBe('reauth_required');
    expect(look.state().catch_up_requested_at).not.toBeNull();
    expect(look.mirroredIn('inbox-id')).toEqual(inbox);
    expect(world.deliveries.rows()).toEqual([]);
    expect(world.logged.length).toBeGreaterThanOrEqual(1);
    for (const line of world.logged) {
      expect(line).toMatchObject({
        level: 'warn',
        event: 'webhook-step-failed',
        fields: { accountId: first.accountId, step: 'message', failure: 'REAUTH_REQUIRED' },
      });
    }
  });
});

describe('an account that cannot be synced now (5.8)', () => {
  it('needs a new sign-in: a catch-up is requested, and nothing is sent to Graph', async () => {
    const id = inbox[4];
    graph.changeMessage(id, { isRead: true });
    await needNewSignIn(first);
    const before = graph.requests.length;
    const tokenRequests = first.microsoft.requests.length;

    await deliver(graph.notification(id, 'updated'));

    expect(graph.requests).toHaveLength(before);
    expect(first.microsoft.requests).toHaveLength(tokenRequests);
    expect(look.row(id)?.is_read).toBe(false);
    expect(look.state().catch_up_requested_at).not.toBeNull();
    expect(world.deliveries.rows()).toEqual([]);
    // Nothing failed: this is step 1 of 5.8, and not a fetch that was refused.
    expect(world.logged).toEqual([]);
  });

  it('is gone: nothing is sent to Graph, nothing is requested and nothing is logged', async () => {
    // The account went between the check of the clientState and the work.
    await start((options) => ({ ...options, accounts: { getTokens: async () => null } }));
    const id = inbox[4];
    graph.changeMessage(id, { isRead: true });
    const before = graph.requests.length;

    await deliver(graph.notification(id, 'updated'));

    expect(graph.requests).toHaveLength(before);
    expect(look.row(id)?.is_read).toBe(false);
    expect(look.state().catch_up_requested_at).toBeNull();
    expect(world.deliveries.rows()).toEqual([]);
    expect(world.logged).toEqual([]);
  });

  test.each(['subscriptionRemoved', 'reauthorizationRequired'])(
    'is still in mailbox setup when Graph sends %s: the event is handled as for any account (5.9)',
    async (event) => {
      const { second } = world;
      const inSecond = lookInto(second);
      addMail(second.graph, 'inbox-id', 3);
      // The first sign-in of the second account has its subscription, and waits for its baseline.
      const held = second.graph.holdFirst(isBaseline);
      const setup = second.sync().setUpMailbox();
      await held.arrived;
      const old = storedSubscription(inSecond);
      const item = second.graph.lifecycleEvent(event);
      const isRemoved = event === 'subscriptionRemoved';
      if (isRemoved) {
        second.graph.removeSubscription(old);
      }
      const before = second.graph.requests.length;

      await deliver(item);
      const sent = subscriptionRequests(second.graph, before);
      held.release();
      await setup;

      expect(sent).toEqual([isRemoved ? `POST ${SUBSCRIPTIONS}` : `PATCH ${SUBSCRIPTIONS}/${old}`]);
      // The store names the one subscription that Graph holds.
      expect(second.graph.subscriptions().map((subscription) => subscription.id)).toEqual([
        storedSubscription(inSecond),
      ]);
      expect(world.logged).toEqual([]);
    },
  );

  it('is still in mailbox setup: its items are applied the same way', async () => {
    const { second } = world;
    const inSecond = lookInto(second);
    addMail(second.graph, 'inbox-id', 3);
    // The first sign-in of the second account has its subscription, and waits for its baseline.
    const held = second.graph.holdFirst(isBaseline);
    const setup = second.sync().setUpMailbox();
    await held.arrived;
    expect(inSecond.state().initial_synced_at).toBeNull();
    const [id] = addMail(second.graph, 'inbox-id', 1, 4);
    const before = second.graph.requests.length;

    await deliver(second.graph.notification(id, 'created'));

    expect(inSecond.row(id)).toMatchObject({ id, parent_folder_id: 'inbox-id' });
    // No catch-up runs before mailbox setup is complete (5.10).
    expect(second.graph.requests.slice(before).map(methodAndPath)).toEqual([fetchOf(id)]);
    expect(world.deliveries.rows()).toEqual([]);

    held.release();
    await setup;
    expect(inSecond.state().initial_synced_at).not.toBeNull();
    expect(inSecond.mirrored()).toHaveLength(4);
  });
});

describe('a lifecycle event (5.9)', () => {
  it('reauthorizationRequired leads to the PATCH of a renewal, and to nothing else (T3.8)', async () => {
    const id = storedSubscription(look);
    const before = graph.requests.length;
    const sentAt = Date.now();

    await deliver(graph.lifecycleEvent('reauthorizationRequired'));

    const sent = graph.requests.slice(before);
    // Never POST /subscriptions/{id}/reauthorize: the one PATCH reauthorises and renews.
    expect(sent.map(methodAndPath)).toEqual([`PATCH ${SUBSCRIPTIONS}/${id}`]);
    const body = bodyOf(sent[0]);
    expect(Object.keys(body)).toEqual(['expirationDateTime']);
    const asked = Date.parse(String(body.expirationDateTime));
    expect(asked).toBeGreaterThanOrEqual(sentAt + SIX_DAYS_MS);
    expect(asked).toBeLessThanOrEqual(Date.now() + SIX_DAYS_MS);
    const [atGraph] = graph.subscriptions();
    expect(Date.parse(look.state().subscription_expires_at ?? '')).toBe(
      Date.parse(atGraph.expirationDateTime),
    );
    // After a PATCH that succeeded no catch-up is requested.
    expect(look.state().catch_up_requested_at).toBeNull();
    expect(world.deliveries.rows()).toEqual([]);
    expect(world.logged).toEqual([]);
  });

  it('reauthorizationRequired for a subscription that Graph no longer has leads to a new one', async () => {
    const old = storedSubscription(look);
    const item = graph.lifecycleEvent('reauthorizationRequired');
    graph.removeSubscription(old);
    // A change that nobody told the engine about.
    graph.changeMessage(inbox[4], { isRead: true });
    const before = graph.requests.length;

    await deliver(item);

    const fresh = storedSubscription(look);
    expect(fresh).not.toBe(old);
    expect(graph.subscriptions().map((subscription) => subscription.id)).toEqual([fresh]);
    expect(subscriptionRequests(graph, before)).toEqual([
      `PATCH ${SUBSCRIPTIONS}/${old}`,
      `POST ${SUBSCRIPTIONS}`,
    ]);
    // The creation requested a catch-up, and the same delivery ran it.
    expect(look.row(inbox[4])?.is_read).toBe(true);
    expect(look.state().catch_up_requested_at).toBeNull();
    expect(world.logged).toEqual([]);
  });

  it('subscriptionRemoved leads to a new subscription and a catch-up (T3.8)', async () => {
    const old = storedSubscription(look);
    const item = graph.lifecycleEvent('subscriptionRemoved');
    graph.removeSubscription(old);
    graph.changeMessage(inbox[4], { isRead: true });
    const links = SYNCED.map((folderId) => look.folder(folderId).delta_link);
    const before = graph.requests.length;

    await deliver(item);

    const fresh = storedSubscription(look);
    expect(fresh).not.toBe(old);
    const atGraph = graph.subscriptions();
    expect(atGraph.map((subscription) => subscription.id)).toEqual([fresh]);
    expect(look.state().client_state_hash).toBe(sha256(atGraph[0].clientState ?? ''));
    // The creation is this delivery's own, so its catch-up sends no renewal (T3.18).
    expect(subscriptionRequests(graph, before)).toEqual([`POST ${SUBSCRIPTIONS}`]);
    const sent = graph.requests.slice(before).map((request) => request.url);
    for (const link of links) {
      expect(sent).toContain(link);
    }
    expect(look.row(inbox[4])?.is_read).toBe(true);
    expect(look.state().catch_up_requested_at).toBeNull();
    expect(world.deliveries.rows()).toEqual([]);
    expect(world.logged).toEqual([]);
  });

  it('subscriptionRemoved is answered before the messages of the same delivery are fetched', async () => {
    const old = storedSubscription(look);
    const id = inbox[4];
    graph.changeMessage(id, { isRead: true });
    // Both items were sent while Graph still had the old subscription.
    const changed = graph.notification(id, 'updated');
    const removed = graph.lifecycleEvent('subscriptionRemoved');
    graph.removeSubscription(old);
    const before = graph.requests.length;

    await deliver(changed, removed);

    // While the mailbox has no subscription, no change is announced: the new one comes first.
    const sent = graph.requests.slice(before).map(methodAndPath);
    expect(sent.slice(0, 2)).toEqual([`POST ${SUBSCRIPTIONS}`, fetchOf(id)]);
    expect(look.row(id)?.is_read).toBe(true);
    expect(world.logged).toEqual([]);
  });

  it('subscriptionRemoved comes before reauthorizationRequired: no renewal is asked for a subscription that is gone', async () => {
    const old = storedSubscription(look);
    // Both events were sent for the old subscription, and Graph has removed it since.
    const items = [
      graph.lifecycleEvent('reauthorizationRequired'),
      graph.lifecycleEvent('subscriptionRemoved'),
    ];
    graph.removeSubscription(old);
    const before = graph.requests.length;

    await deliver(...items);

    // The new subscription is created at once, and it needs no renewal.
    expect(subscriptionRequests(graph, before)).toEqual([`POST ${SUBSCRIPTIONS}`]);
    expect(storedSubscription(look)).not.toBe(old);
    expect(world.logged).toEqual([]);
  });

  it('a renewal that meets the end of the grant ends the work: no message is asked for', async () => {
    const id = storedSubscription(look);
    const [mail] = addMail(graph, 'inbox-id', 1, 6);
    const items = [
      graph.lifecycleEvent('reauthorizationRequired'),
      graph.notification(mail, 'created'),
    ];
    graph.refusesEveryToken = true;
    const before = graph.requests.length;

    await deliver(...items);

    // The renewal was tried, and once more with a new token (3.4). Nothing came after it.
    expect(graph.requests.slice(before).map(methodAndPath)).toEqual([
      `PATCH ${SUBSCRIPTIONS}/${id}`,
      `PATCH ${SUBSCRIPTIONS}/${id}`,
    ]);
    expect((await first.accounts.getTokens(first.accountId))?.status).toBe('reauth_required');
    expect(look.row(mail)).toBeUndefined();
    expect(look.state().catch_up_requested_at).not.toBeNull();
    expect(world.deliveries.rows()).toEqual([]);
    // One failure, for the step that met it: every further request would fail the same way.
    expect(world.logged).toEqual([
      {
        level: 'warn',
        event: 'webhook-step-failed',
        fields: {
          accountId: first.accountId,
          step: 'subscription',
          failure: 'REAUTH_REQUIRED',
          providerCode: null,
          providerRequestId: null,
        },
      },
    ]);
  });

  it('a renewal that fails for another reason does not keep the messages of its delivery waiting', async () => {
    const id = storedSubscription(look);
    const [mail] = addMail(graph, 'inbox-id', 1, 6);
    const items = [
      graph.lifecycleEvent('reauthorizationRequired'),
      graph.notification(mail, 'created'),
    ];
    const stop = graph.intercept((request) => (isAboutSubscriptions(request) ? refused : undefined));
    const before = graph.requests.length;

    await deliver(...items);
    stop();

    // The message is fetched right after the renewal that failed, and not only by the catch-up.
    expect(graph.requests.slice(before, before + 2).map(methodAndPath)).toEqual([
      `PATCH ${SUBSCRIPTIONS}/${id}`,
      fetchOf(mail),
    ]);
    expect(look.row(mail)).toBeDefined();
    expect(look.state().catch_up_requested_at).not.toBeNull();
  });

  it('missed leads to a catch-up (T3.8)', async () => {
    const id = storedSubscription(look);
    graph.changeMessage(inbox[4], { isRead: true });
    const links = SYNCED.map((folderId) => look.folder(folderId).delta_link);
    const before = graph.requests.length;

    await deliver(graph.lifecycleEvent('missed'));

    const sent = graph.requests.slice(before);
    // A catch-up renews the subscription before it reads folders or messages (T3.18).
    expect(sent.slice(0, 2).map(methodAndPath)).toEqual([
      `PATCH ${SUBSCRIPTIONS}/${id}`,
      `GET ${FOLDER_TREE}`,
    ]);
    for (const link of links) {
      expect(sent.map((request) => request.url)).toContain(link);
    }
    expect(look.row(inbox[4])?.is_read).toBe(true);
    expect(look.state().catch_up_requested_at).toBeNull();
    expect(world.logged).toEqual([]);
  });

  it('missed runs a catch-up each time, however shortly after the last one', async () => {
    for (const id of [inbox[3], inbox[4]]) {
      graph.changeMessage(id, { isRead: true });

      await deliver(graph.lifecycleEvent('missed'));

      // No notification has told the engine of the change, and none will.
      expect(look.row(id)?.is_read).toBe(true);
      expect(look.state().catch_up_requested_at).toBeNull();
    }
    expect(world.logged).toEqual([]);
  });

  it('a delivery that has renewed the subscription leaves the renewal out of its catch-up (T3.18)', async () => {
    const id = storedSubscription(look);
    const before = graph.requests.length;

    await deliver(graph.lifecycleEvent('reauthorizationRequired'), graph.lifecycleEvent('missed'));

    expect(subscriptionRequests(graph, before)).toEqual([`PATCH ${SUBSCRIPTIONS}/${id}`]);
    // The catch-up ran: it read the folder tree.
    expect(folderListings(graph, before)).toBe(1);
    expect(look.state().catch_up_requested_at).toBeNull();
  });

  it('a renewal that fails leads to a catch-up, which makes it (5.9)', async () => {
    const id = storedSubscription(look);
    for (let tries = 0; tries < 3; tries += 1) {
      graph.answerNext(away.status, away.body);
    }
    const before = graph.requests.length;

    jest.useFakeTimers();
    try {
      await deliverThroughTheWaits(graph.lifecycleEvent('reauthorizationRequired'));
    } finally {
      jest.useRealTimers();
    }

    // Three tries, and then the renewal with which the catch-up begins.
    const renewal = `PATCH ${SUBSCRIPTIONS}/${id}`;
    expect(subscriptionRequests(graph, before)).toEqual([renewal, renewal, renewal, renewal]);
    expect(look.state().catch_up_requested_at).toBeNull();
    expect(world.logged).toEqual([
      {
        level: 'warn',
        event: 'webhook-step-failed',
        fields: expect.objectContaining({
          accountId: first.accountId,
          step: 'subscription',
          failure: 'PROVIDER_UNAVAILABLE',
        }),
      },
    ]);
  });

  it('subscriptionRemoved leads to a new subscription also when the store takes a moment to clear the old one (T3.8)', async () => {
    // A database is reached over a network. The store in memory has done its work before the
    // engine goes on, so it hides a write that the engine does not wait for.
    await start((options) => ({
      ...options,
      syncStates: {
        ...options.syncStates,
        clearSubscription: async (accountId, subscriptionId) => {
          await pause(5);
          await options.syncStates.clearSubscription(accountId, subscriptionId);
        },
      },
    }));
    const old = storedSubscription(look);
    const item = graph.lifecycleEvent('subscriptionRemoved');
    graph.removeSubscription(old);

    await deliver(item);

    const fresh = storedSubscription(look);
    expect(fresh).not.toBe(old);
    expect(graph.subscriptions().map((subscription) => subscription.id)).toEqual([fresh]);
    expect(world.logged).toEqual([]);
  });

  it('subscriptionRemoved is not lost when the store cannot clear the old subscription once (5.9)', async () => {
    let fails = false;
    await start((options) => ({
      ...options,
      syncStates: {
        ...options.syncStates,
        clearSubscription: async (accountId, subscriptionId) => {
          if (fails) {
            fails = false;
            throw new Error('The database is away.');
          }
          await options.syncStates.clearSubscription(accountId, subscriptionId);
        },
      },
    }));
    const item = graph.lifecycleEvent('subscriptionRemoved');
    graph.removeSubscription(storedSubscription(look));
    fails = true;

    await deliver(item);

    // Graph sends nothing for the old one any more, however late its expiry is. The account has
    // one that Graph holds, or something says that there is work left.
    const stored = look.state().subscription_id;
    expect([
      graph.subscriptions().some((subscription) => subscription.id === stored),
      world.deliveries.rows().length > 0,
      look.state().catch_up_requested_at !== null,
    ]).toContain(true);
  });

  it('a new subscription that cannot be created is left to a catch-up (5.9)', async () => {
    const old = storedSubscription(look);
    const item = graph.lifecycleEvent('subscriptionRemoved');
    graph.removeSubscription(old);
    const stop = graph.intercept((request) =>
      request.method === 'POST' && request.path === SUBSCRIPTIONS ? refused : undefined,
    );

    await deliver(item);

    // The store names no subscription that is gone, and the request stands.
    expect(look.state()).toMatchObject({ subscription_id: null, client_state_hash: null });
    expect(look.state().catch_up_requested_at).not.toBeNull();
    expect(world.deliveries.rows()).toEqual([]);
    expect(world.logged.map((line) => `${line.event} ${String(line.fields.step)}`)).toEqual([
      'webhook-step-failed subscription',
      'catch-up-step-failed subscription',
    ]);

    // The catch-up that is still requested creates it, whatever runs that one.
    stop();
    expect(await first.sync().runCatchUp()).toEqual({ status: 'completed' });
    expect(graph.subscriptions().map((subscription) => subscription.id)).toEqual([
      storedSubscription(look),
    ]);
  });

  it('an event with a name the engine does not know is ignored, and logged by its name', async () => {
    const before = graph.requests.length;

    await deliver(graph.lifecycleEvent('somethingNew'));

    expect(graph.requests).toHaveLength(before);
    expect(look.state().catch_up_requested_at).toBeNull();
    expect(world.deliveries.rows()).toEqual([]);
    expect(world.logged).toEqual([
      {
        level: 'warn',
        event: 'webhook-lifecycle-ignored',
        fields: { accountId: first.accountId, ignored: 1, lifecycleEvent: 'somethingNew' },
      },
    ]);
  });

  it('logs an event it does not know at every delivery that brings one', async () => {
    const item = { ...graph.lifecycleEvent('missed'), lifecycleEvent: 'somethingNew' };

    await deliver(item);
    await deliver(item);

    expect(world.logged.map((line) => line.event)).toEqual([
      'webhook-lifecycle-ignored',
      'webhook-lifecycle-ignored',
    ]);
  });

  it('logs the events it does not know in one line for their account, however many came', async () => {
    const before = graph.requests.length;

    await deliver(
      { ...graph.lifecycleEvent('missed'), lifecycleEvent: 7 },
      graph.lifecycleEvent('somethingNew'),
      graph.lifecycleEvent('somethingElse'),
    );

    // The count, and the first name that may be written: one delivery can hold thousands.
    expect(graph.requests).toHaveLength(before);
    expect(look.state().catch_up_requested_at).toBeNull();
    expect(world.logged).toEqual([
      {
        level: 'warn',
        event: 'webhook-lifecycle-ignored',
        fields: { accountId: first.accountId, ignored: 3, lifecycleEvent: 'somethingNew' },
      },
    ]);
  });

  it('a delivery of nothing but events it does not know has its row all the same, and the work that follows a delivery', async () => {
    const noted: string[] = [];
    await start((options) => ({
      ...options,
      deliveries: {
        ...options.deliveries,
        note: async (deliveries) => {
          noted.push(...deliveries.map((delivery) => delivery.accountId));
          await options.deliveries.note(deliveries);
        },
      },
    }));
    // A catch-up is requested, and a change waits in Outlook for it.
    const id = inbox[4];
    graph.changeMessage(id, { isRead: true });
    await world.mirror.syncStates.requestCatchUp(first.accountId, new Date().toISOString());

    await deliver(graph.lifecycleEvent('somethingNew'));

    // The event requests nothing. Its account has an item that passed all the same (4.8, step
    // 3): the delivery is noted, and the catch-up that was requested runs once the row is gone.
    expect(noted).toEqual([first.accountId]);
    expect(world.deliveries.rows()).toEqual([]);
    expect(look.row(id)?.is_read).toBe(true);
    expect(look.state().catch_up_requested_at).toBeNull();
    expect(world.logged).toEqual([
      {
        level: 'warn',
        event: 'webhook-lifecycle-ignored',
        fields: { accountId: first.accountId, ignored: 1, lifecycleEvent: 'somethingNew' },
      },
    ]);
  });

  test.each<[string, unknown]>([
    ['a number', 7],
    ['an object', { name: 'missed' }],
    ['a list', ['missed']],
    ['words', 'missed, or something like it'],
    ['a very long name', 'm'.repeat(200)],
  ])('an event whose name is %s is ignored, and nothing of it is logged', async (_what, name) => {
    const before = graph.requests.length;

    await deliver({ ...graph.lifecycleEvent('missed'), lifecycleEvent: name });

    expect(graph.requests).toHaveLength(before);
    expect(look.state().catch_up_requested_at).toBeNull();
    expect(world.logged).toEqual([
      {
        level: 'warn',
        event: 'webhook-lifecycle-ignored',
        fields: { accountId: first.accountId, ignored: 1, lifecycleEvent: null },
      },
    ]);
  });

  it('an item whose lifecycleEvent is null names no event: it is a change notification', async () => {
    const id = inbox[4];
    graph.changeMessage(id, { isRead: true });
    const before = graph.requests.length;

    await deliver({ ...graph.notification(id, 'updated'), lifecycleEvent: null });

    // In JSON, null says that there is no value. Were the item ignored, a change that Microsoft
    // vouched for would be lost, and nothing would ever ask for it again.
    expect(graph.requests.slice(before).map(methodAndPath)).toEqual([fetchOf(id)]);
    expect(look.row(id)?.is_read).toBe(true);
    expect(world.logged).toEqual([]);
  });

  it('an item whose lifecycleEvent is null and that names no message leads to a catch-up', async () => {
    graph.changeMessage(inbox[4], { isRead: true });

    await deliver({ ...graph.lifecycleEvent('missed'), lifecycleEvent: null });

    // It is a change notification without a message: only a catch-up can find out what changed.
    expect(look.row(inbox[4])?.is_read).toBe(true);
    expect(world.logged).toEqual([
      {
        level: 'warn',
        event: 'webhook-step-failed',
        fields: {
          accountId: first.accountId,
          step: 'message',
          failure: 'Error',
          message: 'A change notification named no message.',
        },
      },
    ]);
  });

  it('an item with the property lifecycleEvent is a lifecycle event, whatever else it holds (4.8)', async () => {
    const id = inbox[4];
    graph.changeMessage(id, { isRead: true });
    const before = graph.requests.length;

    await deliver({ ...graph.notification(id, 'updated'), lifecycleEvent: 'somethingNew' });

    // It is no change notification: the message it names is not fetched.
    expect(graph.requests).toHaveLength(before);
    expect(look.row(id)?.is_read).toBe(false);
  });

  describe('for an account that needs a new sign-in', () => {
    it('subscriptionRemoved clears the stored subscription and requests a catch-up', async () => {
      const item = graph.lifecycleEvent('subscriptionRemoved');
      await needNewSignIn(first);
      const before = graph.requests.length;

      await deliver(item);

      expect(graph.requests).toHaveLength(before);
      expect(look.state()).toMatchObject({
        subscription_id: null,
        subscription_expires_at: null,
        client_state_hash: null,
      });
      expect(look.state().catch_up_requested_at).not.toBeNull();
      expect(world.deliveries.rows()).toEqual([]);
      expect(world.logged).toEqual([]);
    });

    it('an event with a name the engine does not know requests nothing', async () => {
      const item = graph.lifecycleEvent('somethingNew');
      await needNewSignIn(first);
      const before = graph.requests.length;

      await deliver(item);

      expect(graph.requests).toHaveLength(before);
      expect(look.state().catch_up_requested_at).toBeNull();
      expect(world.deliveries.rows()).toEqual([]);
      expect(world.logged.map((line) => line.event)).toEqual(['webhook-lifecycle-ignored']);
    });

    test.each(['reauthorizationRequired', 'missed'])(
      '%s only requests a catch-up',
      async (event) => {
        const id = storedSubscription(look);
        const item = graph.lifecycleEvent(event);
        await needNewSignIn(first);
        const before = graph.requests.length;

        await deliver(item);

        expect(graph.requests).toHaveLength(before);
        expect(look.state().subscription_id).toBe(id);
        expect(look.state().catch_up_requested_at).not.toBeNull();
        expect(world.deliveries.rows()).toEqual([]);
        expect(world.logged).toEqual([]);
      },
    );
  });
});

describe('the row of a delivery, and its catch-up (4.8 step 5)', () => {
  const broken = new Error('The database is away.');

  it('deletes the row when the items are handled, and only then runs the catch-up', async () => {
    const removedAfter: number[] = [];
    await start((options) => ({
      ...options,
      deliveries: {
        ...options.deliveries,
        remove: async (id) => {
          removedAfter.push(graph.requests.length);
          await options.deliveries.remove(id);
        },
      },
    }));
    const subscription = storedSubscription(look);
    const [id] = addMail(graph, 'inbox-id', 1, 6);
    const before = graph.requests.length;

    await deliver(graph.notification(id, 'created'), graph.lifecycleEvent('missed'));

    // Before the row went: the fetch. After it: the catch-up, which begins with the renewal.
    expect(removedAfter).toEqual([before + 1]);
    expect(graph.requests.slice(before, before + 2).map(methodAndPath)).toEqual([
      fetchOf(id),
      `PATCH ${SUBSCRIPTIONS}/${subscription}`,
    ]);
    expect(world.deliveries.rows()).toEqual([]);
  });

  it('keeps the row, and runs no catch-up, when the request for the catch-up cannot be written', async () => {
    await start((options) => ({
      ...options,
      syncStates: {
        ...options.syncStates,
        requestCatchUp: async () => {
          throw broken;
        },
      },
    }));
    const before = graph.requests.length;

    await deliver(graph.lifecycleEvent('missed'));

    // The row is the only sign that there is work to finish (D27).
    expect(world.deliveries.rows()).toEqual([
      { id: expect.any(String), account_id: first.accountId, received_at: expect.any(String) },
    ]);
    expect(graph.requests).toHaveLength(before);
    expect(world.logged).toEqual([
      {
        level: 'error',
        event: 'webhook-work-failed',
        fields: { accountId: first.accountId, failure: 'Error', message: 'The database is away.' },
      },
    ]);
  });

  it('keeps the row when the message could not be fetched and no catch-up could be requested', async () => {
    await start((options) => ({
      ...options,
      syncStates: {
        ...options.syncStates,
        requestCatchUp: async () => {
          throw broken;
        },
      },
    }));
    const id = inbox[4];
    graph.changeMessage(id, { isRead: true });
    const stop = graph.intercept(() => refused);

    await deliver(graph.notification(id, 'updated'));
    stop();

    expect(world.deliveries.rows()).toHaveLength(1);
    expect(look.row(id)?.is_read).toBe(false);
    expect(world.logged[world.logged.length - 1]).toEqual({
      level: 'error',
      event: 'webhook-work-failed',
      fields: { accountId: first.accountId, failure: 'Error', message: 'The database is away.' },
    });
  });

  it('keeps the row of an account that needs a new sign-in when the request for the catch-up cannot be written', async () => {
    await start((options) => ({
      ...options,
      syncStates: {
        ...options.syncStates,
        requestCatchUp: async () => {
          throw broken;
        },
      },
    }));
    const item = graph.notification(inbox[4], 'updated');
    await needNewSignIn(first);

    await deliver(item);

    // Nothing else says that this account has a change to fetch after its next sign-in.
    expect(world.deliveries.rows()).toHaveLength(1);
    expect(world.logged).toEqual([
      {
        level: 'error',
        event: 'webhook-work-failed',
        fields: { accountId: first.accountId, failure: 'Error', message: 'The database is away.' },
      },
    ]);
  });

  it('runs no catch-up when the row cannot be deleted: the request and the row both stay', async () => {
    await start((options) => ({
      ...options,
      deliveries: {
        ...options.deliveries,
        remove: async () => {
          throw broken;
        },
      },
    }));
    const before = graph.requests.length;

    await deliver(graph.lifecycleEvent('missed'));

    // A later catch-up finds the request, and the look that comes before it finds the row (5.10).
    expect(look.state().catch_up_requested_at).not.toBeNull();
    expect(world.deliveries.rows()).toHaveLength(1);
    expect(graph.requests).toHaveLength(before);
    expect(world.logged).toEqual([
      {
        level: 'error',
        event: 'webhook-work-failed',
        fields: { accountId: first.accountId, failure: 'Error', message: 'The database is away.' },
      },
    ]);
  });

  it('counts a message that cannot be written as a step that failed: the row goes, and the catch-up runs', async () => {
    await start((options) => ({
      ...options,
      messages: {
        ...options.messages,
        upsert: async () => {
          throw broken;
        },
      },
    }));
    const id = inbox[4];
    graph.changeMessage(id, { isRead: true });
    const subscription = storedSubscription(look);
    const before = graph.requests.length;

    await deliver(graph.notification(id, 'updated'));

    // The item is handled (4.8): its work failed, and a catch-up is requested for it (5.7,
    // step 7). So the row goes, and the catch-up runs in the same piece of work. It meets the
    // same failure, and stays requested.
    expect(world.deliveries.rows()).toEqual([]);
    expect(graph.requests.slice(before, before + 2).map(methodAndPath)).toEqual([
      fetchOf(id),
      `PATCH ${SUBSCRIPTIONS}/${subscription}`,
    ]);
    expect(look.state().catch_up_requested_at).not.toBeNull();
    expect(look.row(id)?.is_read).toBe(false);
    expect(
      world.logged.map(({ level, event, fields }) => [level, event, fields.step, fields.message]),
    ).toEqual([
      ['warn', 'webhook-step-failed', 'message', 'The database is away.'],
      ['warn', 'catch-up-step-failed', 'folder', 'The database is away.'],
    ]);
  });

  it('keeps the row when the work cannot begin', async () => {
    await start((options) => ({
      ...options,
      mailbox: () => {
        throw broken;
      },
    }));
    const [id] = addMail(graph, 'inbox-id', 1, 6);

    await deliver(graph.notification(id, 'created'));

    expect(world.deliveries.rows()).toHaveLength(1);
    expect(look.row(id)).toBeUndefined();
    expect(world.logged).toEqual([
      {
        level: 'error',
        event: 'webhook-work-failed',
        fields: { accountId: first.accountId, failure: 'Error', message: 'The database is away.' },
      },
    ]);
  });

  test.each<[string, (options: GraphWebhookOptions) => Partial<GraphWebhookOptions>]>([
    [
      'the account cannot be read',
      () => ({
        accounts: {
          getTokens: async () => {
            throw broken;
          },
        },
      }),
    ],
    [
      'the row cannot be deleted',
      (options) => ({
        deliveries: {
          ...options.deliveries,
          remove: async () => {
            throw broken;
          },
        },
      }),
    ],
    [
      'the message cannot be written',
      (options) => ({
        messages: {
          ...options.messages,
          upsert: async () => {
            throw broken;
          },
        },
      }),
    ],
    [
      'the sync state cannot be read',
      (options) => ({
        syncStates: {
          ...options.syncStates,
          get: async () => {
            throw broken;
          },
        },
      }),
    ],
  ])('gives waitUntil a promise that does not reject when %s', async (_what, breakIt) => {
    await start((options) => ({ ...options, ...breakIt(options) }));
    const [id] = addMail(graph, 'inbox-id', 1, 6);

    const response = await world.deliver(graph.notification(id, 'created'));

    // The answer is given already. What fails afterwards is logged, and changes nothing of it.
    expect(response.status).toBe(202);
    expect(world.handedOver).toHaveLength(1);
    await expect(world.handedOver[0]).resolves.toBeUndefined();
    expect(world.logged.length).toBeGreaterThanOrEqual(1);
    expect(JSON.stringify(world.logged)).toContain('The database is away.');
    // Microsoft does not send the delivery again. Its message is in the mirror, or something
    // says that there is work left: the row of the delivery, or a catch-up that is requested.
    expect([
      look.row(id) !== undefined,
      world.deliveries.rows().length > 0,
      look.state().catch_up_requested_at !== null,
    ]).toContain(true);
  });

  it('of two deliveries at the same moment one runs the catch-up, and what the other requested stays requested (T3.12)', async () => {
    // The first catch-up has renewed the subscription, and waits for the folder tree.
    const held = graph.holdFirst((request) => request.path === FOLDER_TREE);
    const before = graph.requests.length;

    expect((await world.deliver(graph.lifecycleEvent('missed'))).status).toBe(202);
    await held.arrived;
    await pause(5);
    expect((await world.deliver(graph.lifecycleEvent('missed'))).status).toBe(202);
    // The second one stops at the claim.
    await world.handedOver[1];
    const requested = look.state().catch_up_requested_at;
    expect(requested).not.toBeNull();
    held.release();
    await world.settled();

    expect(subscriptionRequests(graph, before)).toHaveLength(1);
    expect(folderListings(graph, before)).toBe(1);
    expect(look.state()).toMatchObject({
      catch_up_requested_at: requested,
      catch_up_started_at: null,
    });
    expect(world.deliveries.rows()).toEqual([]);
    expect(world.logged).toEqual([]);
  });
});

describe('a delivery whose work was cut off (5.10, T3.16)', () => {
  /** A mailbox on a function that was cut off: nothing it is asked for ever comes back. */
  const unanswered = <T>(): Promise<T> => new Promise<T>(() => undefined);
  const cutOffMailbox: SyncMailbox = {
    findWellKnownFolder: unanswered,
    listFolderChanges: unanswered,
    listMessages: unanswered,
    listMessageChanges: unanswered,
    getMessage: unanswered,
    createWatch: unanswered,
    renewWatch: unanswered,
    listWatches: unanswered,
    stopWatch: unanswered,
  };

  /** Makes every noted delivery older by this many minutes. */
  async function ageTheDeliveries(minutes: number): Promise<void> {
    for (const row of world.deliveries.rows()) {
      await world.deliveries.remove(row.id);
      await world.deliveries.note([
        {
          id: row.id,
          accountId: row.account_id,
          receivedAt: new Date(Date.parse(row.received_at) - minutes * MINUTE).toISOString(),
        },
      ]);
    }
  }

  let cutOff: boolean;

  beforeEach(async () => {
    cutOff = true;
    await start((options) => ({
      ...options,
      mailbox: (accountId) => (cutOff ? cutOffMailbox : options.mailbox(accountId)),
    }));
  });

  /** A delivery that is answered, and whose work never gets its message. */
  async function deliverAndCutOff(id: string): Promise<void> {
    graph.changeMessage(id, { isRead: true });
    const response = await world.deliver(graph.notification(id, 'updated'));
    expect(response.status).toBe(202);
    await pause(5);
    expect(world.deliveries.rows()).toHaveLength(1);
    expect(look.row(id)?.is_read).toBe(false);
    cutOff = false;
  }

  it('is finished by the next delivery more than 5 minutes later: the change reaches the mirror', async () => {
    const id = inbox[4];
    const before = graph.requests.length;
    await deliverAndCutOff(id);
    expect(graph.requests).toHaveLength(before);
    await ageTheDeliveries(6);
    const [other] = addMail(graph, 'inbox-id', 1, 6);

    expect((await world.deliver(graph.notification(other, 'created'))).status).toBe(202);
    await world.handedOver[1];

    expect(look.row(other)).toBeDefined();
    // The old row asked for a catch-up, and the catch-up brought what the first delivery named.
    expect(look.row(id)?.is_read).toBe(true);
    expect(world.deliveries.rows()).toEqual([]);
    expect(look.state().catch_up_requested_at).toBeNull();
    expect(world.logged).toEqual([]);
  });

  it('is left alone by a delivery that comes sooner: its work may still be under way', async () => {
    const id = inbox[4];
    await deliverAndCutOff(id);
    await ageTheDeliveries(4);
    const [other] = addMail(graph, 'inbox-id', 1, 6);
    const before = graph.requests.length;

    expect((await world.deliver(graph.notification(other, 'created'))).status).toBe(202);
    await world.handedOver[1];

    expect(look.row(other)).toBeDefined();
    expect(graph.requests.slice(before).map(methodAndPath)).toEqual([fetchOf(other)]);
    expect(look.row(id)?.is_read).toBe(false);
    expect(world.deliveries.rows()).toHaveLength(1);
  });
});

describe('two accounts in one delivery (C-4)', () => {
  let second: SyncWorld;
  let inSecond: SyncLook;

  beforeEach(async () => {
    ({ second } = world);
    inSecond = lookInto(second);
    // Both mailboxes use the same ids for their messages.
    expect(addMail(second.graph, 'inbox-id', 5)).toEqual(inbox);
    await signInAndCatchUp(second);
  });

  it("applies each account's items to its own mirror, through its own mailbox", async () => {
    graph.changeMessage(inbox[0], { isRead: true });
    second.graph.changeMessage(inbox[1], { isRead: true });
    const before = [graph.requests.length, second.graph.requests.length];

    await deliver(graph.notification(inbox[0]), second.graph.notification(inbox[1]));

    expect(messageFetches(graph, before[0])).toEqual([inbox[0]]);
    expect(messageFetches(second.graph, before[1])).toEqual([inbox[1]]);
    expect(look.row(inbox[0])?.is_read).toBe(true);
    expect(look.row(inbox[1])?.is_read).toBe(false);
    expect(inSecond.row(inbox[0])?.is_read).toBe(false);
    expect(inSecond.row(inbox[1])?.is_read).toBe(true);
    expect(world.deliveries.rows()).toEqual([]);
  });

  it("goes on with one account's items when the other's mailbox cannot be reached", async () => {
    graph.changeMessage(inbox[0], { isRead: true });
    second.graph.changeMessage(inbox[1], { isRead: true });
    const stop = graph.intercept(() => refused);

    await deliver(graph.notification(inbox[0]), second.graph.notification(inbox[1]));
    stop();

    expect(inSecond.row(inbox[1])?.is_read).toBe(true);
    expect(inSecond.state().catch_up_requested_at).toBeNull();
    expect(look.row(inbox[0])?.is_read).toBe(false);
    expect(look.state().catch_up_requested_at).not.toBeNull();
    expect(world.deliveries.rows()).toEqual([]);
    for (const line of world.logged) {
      expect(line.fields.accountId).toBe(first.accountId);
    }
  });

  it('does not make one account wait for the other', async () => {
    graph.changeMessage(inbox[0], { isRead: true });
    second.graph.changeMessage(inbox[1], { isRead: true });
    // The first account's mailbox does not answer for now.
    const held = graph.holdFirst((request) => methodAndPath(request) === fetchOf(inbox[0]));

    const response = await world.deliver(
      graph.notification(inbox[0]),
      second.graph.notification(inbox[1]),
    );
    expect(response.status).toBe(202);
    try {
      await held.arrived;
      // The second account's work is done while the first one's request is still under way:
      // its row is gone.
      await until(() => world.deliveries.rows().length === 1);
      expect(inSecond.row(inbox[1])?.is_read).toBe(true);
      expect(look.row(inbox[0])?.is_read).toBe(false);
      expect(world.deliveries.rows().map((row) => row.account_id)).toEqual([first.accountId]);
    } finally {
      held.release();
    }

    await world.settled();
    expect(look.row(inbox[0])?.is_read).toBe(true);
    expect(world.deliveries.rows()).toEqual([]);
  });

  it('keeps what it gave to waitUntil until the work of every account has ended', async () => {
    graph.changeMessage(inbox[0], { isRead: true });
    second.graph.changeMessage(inbox[1], { isRead: true });
    // The first account's mailbox does not answer for now.
    const held = graph.holdFirst((request) => methodAndPath(request) === fetchOf(inbox[0]));
    let ended = false;

    const response = await world.deliver(
      graph.notification(inbox[0]),
      second.graph.notification(inbox[1]),
    );
    expect(response.status).toBe(202);
    void world.handedOver[0].then(() => {
      ended = true;
    });
    try {
      await held.arrived;
      // The second account's work has ended: its row is gone.
      await until(() => world.deliveries.rows().length === 1);
      await pause(20);

      // The function has to stay alive for the first account's work.
      expect(ended).toBe(false);
    } finally {
      held.release();
    }

    await world.settled();
    expect(ended).toBe(true);
    expect(look.row(inbox[0])?.is_read).toBe(true);
  });

  it('logs the events it does not know under the account each came for', async () => {
    await deliver(
      graph.lifecycleEvent('somethingNew'),
      second.graph.lifecycleEvent('somethingElse'),
      second.graph.lifecycleEvent('somethingElse'),
    );

    expect(world.logged).toEqual([
      {
        level: 'warn',
        event: 'webhook-lifecycle-ignored',
        fields: { accountId: first.accountId, ignored: 1, lifecycleEvent: 'somethingNew' },
      },
      {
        level: 'warn',
        event: 'webhook-lifecycle-ignored',
        fields: { accountId: second.accountId, ignored: 2, lifecycleEvent: 'somethingElse' },
      },
    ]);
  });

  // The tests above give each account a provider of its own. The engine has one provider for all of
  // them, and handles the accounts of a delivery side by side.
  it('through the handlers of the engine, each account of a delivery is asked for with its own access token (3.3, C-4)', async () => {
    const engine = createApiWorld();
    const [ofFirst, ofSecond] = addMail(engine.graph, 'inbox-id', 2);
    await engine.signIn();
    await engine.settled();
    const forTheFirst = engine.graph.notification(ofFirst, 'updated');
    engine.microsoft.user = {
      oid: randomUUID(),
      email: 'kim@example.com',
      preferredUsername: 'kim@example.com',
      name: 'Kim',
    };
    await engine.signIn();
    await engine.settled();
    const [newest] = engine.graph.subscriptions().slice(-1);
    const forTheSecond = engine.graph.notification(ofSecond, 'updated', newest.id);
    expect(forTheSecond.subscriptionId).not.toBe(forTheFirst.subscriptionId);
    const before = engine.graph.requests.length;

    const answer = await engine.call(engine.handlers.webhook, 'POST', '/webhook/graph', {
      body: { value: [forTheFirst, forTheSecond] },
    });
    await engine.settled();

    expect(answer.status).toBe(202);
    const askedWith = (id: string): Array<string | undefined> => {
      const requests = engine.graph.requests.slice(before).filter((request) => methodAndPath(request) === fetchOf(id));
      return [...new Set(requests.map((request) => request.headers.authorization))];
    };
    const tokens = engine.microsoft.issued.map((issued) => `Bearer ${issued.accessToken}`);
    expect(tokens).toHaveLength(2);
    expect([askedWith(ofFirst), askedWith(ofSecond)]).toEqual([[tokens[0]], [tokens[1]]]);
  });

  it('runs the catch-up of each account that missed something (5.9, 5.10)', async () => {
    const [missed] = addMail(graph, 'inbox-id', 1, 6);
    expect(addMail(second.graph, 'inbox-id', 1, 6)).toEqual([missed]);

    await deliver(graph.lifecycleEvent('missed'), second.graph.lifecycleEvent('missed'));

    for (const account of [look, inSecond]) {
      expect(account.row(missed)).toMatchObject({ id: missed, parent_folder_id: 'inbox-id' });
      expect(account.state().catch_up_requested_at).toBeNull();
    }
  });

  it("removes one account's subscription without touching the other's", async () => {
    const item = graph.lifecycleEvent('subscriptionRemoved');
    const old = storedSubscription(look);
    const theirs = storedSubscription(inSecond);
    graph.removeSubscription(old);
    const before = second.graph.requests.length;

    await deliver(item);

    expect(storedSubscription(look)).not.toBe(old);
    expect(storedSubscription(inSecond)).toBe(theirs);
    expect(second.graph.requests).toHaveLength(before);
  });
});

describe('what the work leaves behind (3.7)', () => {
  it('logs nothing of an item but what failed, and nothing that Microsoft said in words', async () => {
    const id = inbox[4];
    graph.changeMessage(id, { subject: 'The subject of a private message' });
    const item = graph.notification(id, 'updated');
    const clientState = String(item.clientState);
    const stop = graph.intercept(() => refused);

    await deliver(item, { ...graph.lifecycleEvent('somethingNew'), secret: 'the-secret-of-an-item' });
    stop();

    expect(world.logged.length).toBeGreaterThan(1);
    const text = JSON.stringify(world.logged);
    expect(clientState).toMatch(/^[0-9a-f]{64}$/);
    for (const secret of [
      clientState,
      sha256(clientState),
      GRAPH_ERROR_TEXT,
      'private message',
      'the-secret-of-an-item',
    ]) {
      expect(text).not.toContain(secret);
    }
  });

  it('leaves no timer behind when its work has ended', async () => {
    const [id] = addMail(graph, 'inbox-id', 1, 6);

    jest.useFakeTimers();
    try {
      await deliverThroughTheWaits(graph.notification(id, 'created'), graph.lifecycleEvent('missed'));
      expect(jest.getTimerCount()).toBe(0);
    } finally {
      jest.useRealTimers();
    }
    expect(look.row(id)).toBeDefined();
  });
});
