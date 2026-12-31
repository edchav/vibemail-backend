import { randomUUID } from 'node:crypto';
import { inspect } from 'node:util';

import { createSupabaseStores } from '../../src/db';
import type { Stores } from '../../src/db';
import { createInMemoryAccountStore } from '../../src/db/accounts.memory';
import type { MessagePage, MessagePosition } from '../../src/db/messages';
import { createInMemoryMirror } from '../../src/db/mirror.memory';
import type { NewSubscription } from '../../src/db/sync-states';
import { createInMemoryWebhookDeliveries } from '../../src/db/webhook-deliveries.memory';
import type { HandlersOptions } from '../../src/handlers';
import { failureFields } from '../../src/middleware/log';
import { createFakeSupabase } from '../helpers/fake-supabase';
import type { FakeSupabase, Interception } from '../helpers/fake-supabase';
import { storeTestFolder, storeTestMessage, storeTestTime as at } from '../helpers/mirror-store-suite';
import { describeSupabaseStores, newAccountIn, signInOf } from '../helpers/supabase-stores-suite';
import { throughTheWaits } from '../helpers/sync-world';

// The stores on Supabase (CONTRACT.md 6.7, 7.2), with the Data API faked at the HTTP boundary.
// They have to pass the same tests as the stores in memory. What follows those are the things that
// the interfaces cannot show: which requests are sent, what becomes of a database that refuses,
// fails or says nothing, and what two pieces of work do to each other between two requests.
//
// The fake is no Postgres. That the real tables, functions and rights do what the stores need is
// shown by `npm run test:db`.

interface World {
  database: FakeSupabase;
  stores: Stores;
}

/** The databases of the test that is running. */
let databases: FakeSupabase[] = [];

function createWorld(): World {
  const database = createFakeSupabase();
  databases.push(database);
  return { database, stores: createSupabaseStores(database.settings, { fetch: database.fetch }) };
}

// Whatever a test is about, no store sends anything that the fake counts as a mistake.
afterEach(() => {
  const mistakes = databases.flatMap((database) => database.mistakes);
  databases = [];
  expect(mistakes).toEqual([]);
});

describeSupabaseStores('on Supabase, with a faked database', () => createWorld().stores);

const LINK = 'https://graph.microsoft.com/v1.0/me/mailFolders/delta?$deltatoken=first';
const SUBSCRIPTION = 'subscription-1';
const DELIVERY = randomUUID();
const WINDOW = '2026-12-01T00:00:00Z';

/** An account that has something in every table. Its mailbox setup is complete. */
async function filledWorld(): Promise<World & { accountId: string }> {
  const { database, stores } = createWorld();
  const accountId = await newAccountIn(stores);
  await stores.syncStates.create(accountId);
  await stores.syncStates.completeMailboxSetup(accountId, at(0));
  await stores.syncStates.storeSubscription(accountId, {
    subscriptionId: SUBSCRIPTION,
    expiresAt: at(60_000),
    clientStateHash: 'ab'.repeat(32),
    replaces: [],
    now: at(0),
  });
  await stores.folders.storeTree(accountId, {
    oldLink: null,
    newLink: LINK,
    rootFolderId: 'root',
    folders: [storeTestFolder('inbox', { wellKnownName: 'inbox' }), storeTestFolder('travel')],
  });
  await stores.folders.beginSetup(accountId, 'inbox', { syncedFrom: WINDOW });
  await stores.folders.completeSetup(accountId, 'inbox', {
    syncedFrom: WINDOW,
    deltaLink: 'delta-link-1',
    now: at(1_000),
  });
  await stores.messages.upsert(accountId, [storeTestMessage('message-1', { fetchedAt: at(60_000) })]);
  await stores.deliveries.note([{ id: DELIVERY, accountId, receivedAt: at(0) }]);
  database.requests.length = 0;
  return { database, stores, accountId };
}

/** One call of a method, and how many requests it sends when each of them succeeds. */
type Call = [requests: number, call: (stores: Stores, accountId: string) => Promise<unknown>];

// The type names every method of every store, so a method that is added there has to get its call
// here. That is held by the type check of the tests (D30).
const CALLS: { [Name in keyof Stores]: { [Method in keyof Stores[Name]]: Call } } = {
  accounts: {
    saveSignIn: [2, ({ accounts }, id) => accounts.saveSignIn(signInOf(id))],
    getTokens: [1, ({ accounts }, id) => accounts.getTokens(id)],
    updateAccountTokens: [
      1,
      ({ accounts }, id) =>
        accounts.updateAccountTokens(id, { tokenCacheCiphertext: 'v1.sealed', grantedScopes: 'Mail.Read' }),
    ],
    markReauthRequired: [1, ({ accounts }, id) => accounts.markReauthRequired(id, at(0))],
    // The page with the accounts, and the empty one after it.
    listIds: [2, ({ accounts }) => accounts.listIds()],
  },
  syncStates: {
    create: [1, ({ syncStates }, id) => syncStates.create(id)],
    get: [1, ({ syncStates }, id) => syncStates.get(id)],
    completeMailboxSetup: [1, ({ syncStates }, id) => syncStates.completeMailboxSetup(id, at(0))],
    requestCatchUp: [1, ({ syncStates }, id) => syncStates.requestCatchUp(id, at(0))],
    claimCatchUp: [1, ({ syncStates }, id) => syncStates.claimCatchUp(id, at(0))],
    releaseCatchUp: [1, ({ syncStates }, id) => syncStates.releaseCatchUp(id, at(0))],
    clearCatchUpRequest: [1, ({ syncStates }, id) => syncStates.clearCatchUpRequest(id, at(0))],
    findSubscriptions: [1, ({ syncStates }) => syncStates.findSubscriptions([SUBSCRIPTION])],
    // The write for an account in mailbox setup, and the one for an account that has completed it.
    storeSubscription: [
      2,
      ({ syncStates }, id) =>
        syncStates.storeSubscription(id, {
          subscriptionId: 'subscription-2',
          expiresAt: at(60_000),
          clientStateHash: 'cd'.repeat(32),
          replaces: [SUBSCRIPTION],
          now: at(0),
        }),
    ],
    storeSubscriptionExpiry: [
      1,
      ({ syncStates }, id) => syncStates.storeSubscriptionExpiry(id, SUBSCRIPTION, at(90_000)),
    ],
    clearSubscription: [1, ({ syncStates }, id) => syncStates.clearSubscription(id, SUBSCRIPTION)],
  },
  folders: {
    list: [2, ({ folders }, id) => folders.list(id)],
    get: [1, ({ folders }, id) => folders.get(id, 'inbox')],
    pageSynced: [1, ({ folders }, id) => folders.pageSynced(id, { afterId: 'a', limit: 100 })],
    storeTree: [
      1,
      ({ folders }, id) =>
        folders.storeTree(id, {
          oldLink: LINK,
          newLink: 'link-2',
          rootFolderId: null,
          folders: [storeTestFolder('inbox')],
        }),
    ],
    beginSetup: [1, ({ folders }, id) => folders.beginSetup(id, 'travel', { syncedFrom: WINDOW })],
    completeSetup: [
      1,
      ({ folders }, id) =>
        folders.completeSetup(id, 'inbox', { syncedFrom: WINDOW, deltaLink: 'link', now: at(0) }),
    ],
    storeDeltaLink: [
      1,
      ({ folders }, id) =>
        folders.storeDeltaLink(id, 'inbox', {
          previousLink: 'delta-link-1',
          deltaLink: 'delta-link-2',
          now: at(0),
        }),
    ],
    remove: [1, ({ folders }, id) => folders.remove(id, 'travel')],
  },
  messages: {
    // One more message than a call of the SQL function takes (6.8).
    upsert: [
      2,
      ({ messages }, id) =>
        messages.upsert(
          id,
          Array.from({ length: 51 }, (_, index) => storeTestMessage(`many-${index}`)),
        ),
    ],
    replaceFolder: [
      1,
      ({ messages }, id) =>
        messages.replaceFolder(id, 'inbox', { syncedFrom: WINDOW, messages: [storeTestMessage('new')] }),
    ],
    remove: [1, ({ messages }, id) => messages.remove(id, 'message-1', at(0))],
    holds: [1, ({ messages }, id) => messages.holds(id, 'message-1')],
    listFolder: [2, ({ messages }, id) => messages.listFolder(id, 'inbox')],
    page: [
      1,
      ({ messages }, id) =>
        messages.page(id, { folderId: 'inbox', after: { receivedDateTime: at(0), id: 'z' }, limit: 50 }),
    ],
    get: [1, ({ messages }, id) => messages.get(id, 'message-1')],
    // The stored copy was requested later than this, so the row is read after the write.
    setRead: [2, ({ messages }, id) => messages.setRead(id, 'message-1', { isRead: true, requestedAt: at(0) })],
  },
  deliveries: {
    note: [1, ({ deliveries }, accountId) => deliveries.note([{ id: randomUUID(), accountId, receivedAt: at(0) }])],
    remove: [1, ({ deliveries }) => deliveries.remove(DELIVERY)],
    hasOlderThan: [1, ({ deliveries }, id) => deliveries.hasOlderThan(id, at(1))],
    removeOlderThan: [1, ({ deliveries }, id) => deliveries.removeOlderThan(id, at(1))],
  },
};

const EVERY_METHOD: [string, ...Call][] = [
  ...Object.entries(CALLS).flatMap(([store, methods]) =>
    Object.entries<Call>(methods).map(([method, call]): [string, ...Call] => [`${store}.${method}`, ...call]),
  ),
  // The two that take another way at times.
  ['accounts.saveSignIn, for a first sign-in', 2, ({ accounts }) => accounts.saveSignIn(signInOf(randomUUID()))],
  [
    'accounts.updateAccountTokens, when the stored time is ahead of the clock',
    3,
    ({ accounts }, id) => {
      jest.setSystemTime(Date.now() - 60_000);
      return accounts.updateAccountTokens(id, { tokenCacheCiphertext: 'v1.sealed', grantedScopes: 'Mail.Read' });
    },
  ],
];

describe('the requests of the stores on Supabase (6.7)', () => {
  beforeEach(() => {
    jest.useFakeTimers();
  });

  afterEach(() => {
    jest.useRealTimers();
  });

  test('making the stores sends nothing and leaves no timer behind', async () => {
    const database = createFakeSupabase();
    // What a function file gives to `createHandlers` (7.2).
    const asInAFunctionFile: HandlersOptions['stores'] = createSupabaseStores;

    asInAFunctionFile(database.settings);
    createSupabaseStores(database.settings, { fetch: database.fetch });
    await jest.advanceTimersByTimeAsync(60_000);

    expect(database.requests).toEqual([]);
    expect(jest.getTimerCount()).toBe(0);
  });

  test.each(EVERY_METHOD)('%s: %i, and no more', async (_name, requests, call) => {
    const { database, stores, accountId } = await throughTheWaits(filledWorld());
    jest.advanceTimersByTime(1_000);

    await throughTheWaits(call(stores, accountId));

    expect(database.requests).toHaveLength(requests);
    const { serviceRoleKey } = database.settings;
    for (const { target, query, headers, body } of database.requests) {
      // Signed in with the secret key, which passes over Row Level Security.
      expect(headers).toMatchObject({ apikey: serviceRoleKey, authorization: `Bearer ${serviceRoleKey}` });
      // So nothing but the request itself keeps the mail of two accounts apart (C-4).
      if (target === 'messages' || target === 'folders') {
        expect(query.getAll('account_id')).toEqual([`eq.${accountId}`]);
      } else if (target.startsWith('rpc/')) {
        expect(body).toMatchObject({ p_account_id: accountId });
      }
    }
    expect(jest.getTimerCount()).toBe(0);
  });

  test('a message is written through an SQL function alone, and so is the folder tree (6.8)', async () => {
    const written = new Set<string>();
    for (const [, , call] of EVERY_METHOD) {
      const { database, stores, accountId } = await throughTheWaits(filledWorld());
      await throughTheWaits(call(stores, accountId));
      for (const { method, target } of database.requests) {
        if (method !== 'GET') {
          written.add(`${method} ${target}`);
        }
      }
    }

    expect([...written].sort()).toEqual([
      'DELETE folders',
      'DELETE messages',
      'DELETE webhook_deliveries',
      'PATCH accounts',
      'PATCH folders',
      'PATCH messages',
      'PATCH sync_states',
      'POST accounts',
      'POST rpc/replace_folder_messages',
      'POST rpc/store_folder_tree',
      'POST rpc/upsert_messages',
      'POST sync_states',
      'POST webhook_deliveries',
    ]);
  });

  test('messages are sent in calls of at most 50, in the order in which they were given', async () => {
    const { database, stores, accountId } = await throughTheWaits(filledWorld());
    const ids = Array.from({ length: 120 }, (_, index) => `message-${index}`);

    await throughTheWaits(stores.messages.upsert(accountId, ids.map((id) => storeTestMessage(id))));

    const sent = database.requests.map(({ body }) => (body as { p_messages: { id: string }[] }).p_messages);
    expect(sent.map((messages) => messages.length)).toEqual([50, 50, 20]);
    expect(sent.flat().map((message) => message.id)).toEqual(ids);
  });

  test('a read asks for no more rows than it needs: a page for one more than it holds', async () => {
    const { database, stores, accountId } = await throughTheWaits(filledWorld());

    await throughTheWaits(stores.messages.page(accountId, { folderId: null, after: null, limit: 7 }));
    await throughTheWaits(stores.folders.pageSynced(accountId, { afterId: null, limit: 20 }));

    await throughTheWaits(stores.deliveries.hasOlderThan(accountId, at(0)));

    expect(database.requests.map(({ query }) => query.get('limit'))).toEqual(['8', '21', '1']);
  });

  test('with nothing to write or to look for, nothing is sent', async () => {
    const { database, stores, accountId } = await throughTheWaits(filledWorld());

    await stores.messages.upsert(accountId, []);
    await stores.deliveries.note([]);
    expect(await stores.syncStates.findSubscriptions([])).toEqual([]);

    expect(database.requests).toEqual([]);
  });

  test('a list of messages reads no body, and a list of accounts no sealed token', async () => {
    const { database, stores, accountId } = await throughTheWaits(filledWorld());

    await throughTheWaits(stores.messages.page(accountId, { folderId: null, after: null, limit: 50 }));
    await throughTheWaits(stores.messages.listFolder(accountId, 'inbox'));
    await throughTheWaits(stores.messages.setRead(accountId, 'message-1', { isRead: true, requestedAt: at(0) }));
    await throughTheWaits(stores.accounts.listIds());

    const columns = database.requests.flatMap(({ query }) => (query.get('select') ?? '*').split(','));
    expect(columns).toContain('body_preview');
    for (const unwanted of ['*', 'body_content', 'body_content_type', 'token_cache_ciphertext']) {
      expect(columns).not.toContain(unwanted);
    }
  });

  test('a list is read to its end when the project returns fewer rows than were asked for', async () => {
    const { database, stores, accountId } = await throughTheWaits(filledWorld());
    const ids = Array.from({ length: 7 }, (_, index) => `id-${index}`);
    const accounts = [accountId];
    for (let count = 0; count < 6; count += 1) {
      accounts.push(await throughTheWaits(newAccountIn(stores)));
    }
    await throughTheWaits(
      stores.folders.storeTree(accountId, {
        oldLink: LINK,
        newLink: 'link-2',
        rootFolderId: 'root',
        folders: ['inbox', ...ids].map((id) => storeTestFolder(id)),
      }),
    );
    await throughTheWaits(stores.messages.upsert(accountId, ids.map((id) => storeTestMessage(id))));
    database.maxRows = 3;

    expect(await throughTheWaits(stores.accounts.listIds())).toEqual([...accounts].sort());
    const folders = await throughTheWaits(stores.folders.list(accountId));
    expect(folders.map((folder) => folder.id)).toEqual([...ids, 'inbox']);
    const messages = await throughTheWaits(stores.messages.listFolder(accountId, 'inbox'));
    expect(messages.map((message) => message.id)).toEqual([...ids, 'message-1']);
  });
});

describe('what the stores on Supabase write', () => {
  const [FIRST, SECOND, THIRD] = [randomUUID(), randomUUID(), randomUUID()];
  const RENAMED = signInOf(FIRST, {
    email: 'renamed@example.com',
    displayName: 'New\u0000 Name',
    tokenCacheCiphertext: 'v1.of-the-second-sign-in',
    grantedScopes: 'Mail.Read',
  });
  const subscription = (subscriptionId: string, replaces: string[] = []): NewSubscription => ({
    subscriptionId,
    expiresAt: at(60_000),
    clientStateHash: 'ab'.repeat(32),
    replaces,
    now: at(2_000),
  });
  const tokens = { tokenCacheCiphertext: 'v1.refreshed', grantedScopes: 'Mail.Send' };
  const inbox = storeTestFolder('inbox', { wellKnownName: 'inbox', displayName: 'Inbox' });

  /** Every write there is, on every way that it can take. Each builds on the ones before. */
  const WRITES: [what: string, write: (stores: Stores) => Promise<unknown>][] = [
    ['a first sign-in', ({ accounts }) => accounts.saveSignIn(signInOf(FIRST))],
    ['another account', ({ accounts }) => accounts.saveSignIn(signInOf(SECOND, { displayName: null }))],
    ['a sign-in of a known user', ({ accounts }) => accounts.saveSignIn(RENAMED)],
    [
      'a sign-in of a known user under a new id',
      ({ accounts }) => accounts.saveSignIn({ ...RENAMED, accountId: THIRD }),
    ],
    ['a refresh', ({ accounts }) => accounts.updateAccountTokens(FIRST, tokens)],
    ['a refresh of no account', ({ accounts }) => accounts.updateAccountTokens(THIRD, tokens)],
    [
      'an ended grant',
      async ({ accounts }) => {
        const held = await accounts.getTokens(SECOND);
        return accounts.markReauthRequired(SECOND, String(held?.updatedAt));
      },
    ],
    ['an ended grant of an account written since', ({ accounts }) => accounts.markReauthRequired(FIRST, at(0))],
    ['a sync state', ({ syncStates }) => syncStates.create(FIRST)],
    ['another sync state', ({ syncStates }) => syncStates.create(SECOND)],
    [
      'a tree',
      ({ folders }) =>
        folders.storeTree(FIRST, {
          oldLink: null,
          newLink: LINK,
          rootFolderId: 'root',
          folders: [
            inbox,
            storeTestFolder('hidden', { parentFolderId: 'inbox', isHidden: true, synced: false }),
            storeTestFolder('orphan', { parentFolderId: null, displayName: 'An\u0000 orphan' }),
            storeTestFolder('leaving'),
          ],
        }),
    ],
    ['a subscription in setup', ({ syncStates }) => syncStates.storeSubscription(FIRST, subscription('one'))],
    ['a completed setup', ({ syncStates }) => syncStates.completeMailboxSetup(FIRST, at(3_000))],
    ['a renewal', ({ syncStates }) => syncStates.storeSubscriptionExpiry(FIRST, 'one', at(90_000))],
    ['a cleared request', ({ syncStates }) => syncStates.clearCatchUpRequest(FIRST, at(3_000))],
    [
      'a subscription after setup',
      ({ syncStates }) => syncStates.storeSubscription(FIRST, subscription('two', ['one'])),
    ],
    [
      'a subscription over another',
      ({ syncStates }) => syncStates.storeSubscription(FIRST, subscription('three')),
    ],
    ['a request', ({ syncStates }) => syncStates.requestCatchUp(FIRST, at(4_000))],
    ['a claim', ({ syncStates }) => syncStates.claimCatchUp(FIRST, at(5_000))],
    ['a claim of what is claimed', ({ syncStates }) => syncStates.claimCatchUp(FIRST, at(6_000))],
    ['a window', ({ folders }) => folders.beginSetup(FIRST, 'inbox', { syncedFrom: WINDOW })],
    [
      'messages',
      ({ messages }) =>
        messages.upsert(FIRST, [
          storeTestMessage('full', {
            subject: 'With \u0000 in it',
            from: { name: 'Sam Rivera', address: 'sam@example.com' },
            sender: { name: null, address: 'assistant@example.com' },
            ccRecipients: [{ name: 'Copy', address: 'copy@example.com' }],
            bccRecipients: [{ name: 'Hidden', address: 'hidden@example.com' }],
            replyTo: [{ name: 'Replies', address: 'replies@example.com' }],
            hasAttachments: true,
            importance: 'high',
            inferenceClassification: 'other',
            flagStatus: 'flagged',
            categories: ['Red category', 'With "quotes", {braces} and \\'],
          }),
          storeTestMessage('bare', {
            conversationId: null,
            internetMessageId: null,
            subject: null,
            from: null,
            sender: null,
            toRecipients: [],
            sentDateTime: null,
            inferenceClassification: null,
            webLink: null,
          }),
          storeTestMessage('in-leaving', { parentFolderId: 'leaving' }),
        ]),
    ],
    [
      'a loaded folder',
      ({ folders }) =>
        folders.completeSetup(FIRST, 'inbox', { syncedFrom: WINDOW, deltaLink: 'link-1', now: at(6_000) }),
    ],
    [
      'a delta round',
      ({ folders }) =>
        folders.storeDeltaLink(FIRST, 'inbox', { previousLink: 'link-1', deltaLink: 'link-2', now: at(7_000) }),
    ],
    [
      'a replaced folder',
      ({ messages }) =>
        messages.replaceFolder(FIRST, 'orphan', {
          syncedFrom: at(-1_000),
          messages: [storeTestMessage('in-orphan', { parentFolderId: 'orphan', isRead: true })],
        }),
    ],
    [
      'a message marked read',
      ({ messages }) => messages.setRead(FIRST, 'full', { isRead: true, requestedAt: at(8_000) }),
    ],
    [
      'a message marked unread before that',
      ({ messages }) => messages.setRead(FIRST, 'full', { isRead: false, requestedAt: at(7_000) }),
    ],
    ['a removed message', ({ messages }) => messages.remove(FIRST, 'bare', at(9_000))],
    ['a removed folder', ({ folders }) => folders.remove(FIRST, 'leaving')],
    [
      'the next tree',
      ({ folders }) =>
        folders.storeTree(FIRST, {
          oldLink: LINK,
          newLink: 'link-of-the-next-round',
          rootFolderId: null,
          folders: [inbox, storeTestFolder('orphan', { synced: false })],
        }),
    ],
    [
      'a tree of a round that was overtaken',
      ({ folders }) =>
        folders.storeTree(FIRST, { oldLink: LINK, newLink: 'late', rootFolderId: 'root', folders: [] }),
    ],
    ['a released claim', ({ syncStates }) => syncStates.releaseCatchUp(FIRST, at(5_000))],
    ['no subscription any more', ({ syncStates }) => syncStates.clearSubscription(FIRST, 'two')],
    [
      'two deliveries',
      ({ deliveries }) =>
        deliveries.note([
          { id: FIRST, accountId: FIRST, receivedAt: at(9_000) },
          { id: SECOND, accountId: SECOND, receivedAt: at(9_500) },
        ]),
    ],
    ['a delivery that is done', ({ deliveries }) => deliveries.remove(FIRST)],
    ['deliveries that were cut off', ({ deliveries }) => deliveries.removeOlderThan(SECOND, at(10_000))],
  ];

  /** The same value with every time in it as the moment that it is, however it is spelled. */
  const inMoments = (value: unknown): unknown => {
    if (typeof value === 'string' && /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}/.test(value)) {
      return Date.parse(value);
    }
    if (Array.isArray(value)) {
      return value.map(inMoments);
    }
    if (typeof value === 'object' && value !== null) {
      return Object.fromEntries(Object.entries(value).map(([key, held]) => [key, inMoments(held)]));
    }
    return value;
  };

  /** The rows of a table in an order of their own, since neither version promises one. */
  const inOrder = (rows: Record<string, unknown>[]): unknown[] =>
    rows.map(inMoments).sort((one, other) => (inspect(one) < inspect(other) ? -1 : 1));

  test('is after every write what the stores in memory hold, column for column, and so is the answer', async () => {
    let clock = Date.parse('2026-12-30T10:00:00.250Z');
    jest.useFakeTimers({ now: clock, doNotFake: ['nextTick', 'setImmediate'] });
    const { database, stores } = createWorld();
    const accounts = createInMemoryAccountStore();
    const mirror = createInMemoryMirror();
    const deliveries = createInMemoryWebhookDeliveries();
    const filled = new Set<string>();

    for (const [what, write] of WRITES) {
      // A write that does not set `updated_at` leaves the time of an earlier one.
      clock += 1_000;
      jest.setSystemTime(clock);
      const expected = await write({ accounts, deliveries, ...mirror });
      const answer = await write(stores);

      expect([what, inMoments(answer)]).toEqual([what, inMoments(expected)]);
      for (const [table, rows] of Object.entries({
        accounts: accounts.rows(),
        sync_states: mirror.syncStates.rows(),
        folders: mirror.folders.rows(),
        messages: mirror.messages.rows(),
        webhook_deliveries: deliveries.rows(),
      })) {
        expect([what, table, inOrder(database.rows(table))]).toEqual([what, table, inOrder(rows)]);
        if (rows.length > 0) {
          filled.add(table);
        }
      }
    }

    jest.useRealTimers();
    // Every table held something at some time, so the comparisons were not of nothing.
    expect(filled.size).toBe(5);
  });
});

describe('the times that the stores on Supabase return (3.1, 6.7)', () => {
  const ENDS_IN_Z = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d+)?Z$/;

  test('every one of them ends in Z', async () => {
    const { stores, accountId } = await filledWorld();
    await stores.syncStates.claimCatchUp(accountId, at(1));
    await stores.folders.storeDeltaLink(accountId, 'inbox', {
      previousLink: 'delta-link-1',
      deltaLink: 'delta-link-2',
      now: at(2_000),
    });
    const { messages: listed } = await stores.messages.page(accountId, { folderId: null, after: null, limit: 1 });
    const { folders: paged } = await stores.folders.pageSynced(accountId, { afterId: null, limit: 1 });

    const returned = {
      signIn: await stores.accounts.saveSignIn(signInOf(accountId)),
      refresh: { updatedAt: await stores.accounts.updateAccountTokens(accountId, { tokenCacheCiphertext: 'v1', grantedScopes: '' }) },
      tokens: await stores.accounts.getTokens(accountId),
      state: await stores.syncStates.get(accountId),
      folder: await stores.folders.get(accountId, 'inbox'),
      folders: (await stores.folders.list(accountId))[0],
      paged: paged[0],
      message: await stores.messages.get(accountId, 'message-1'),
      listed: listed[0],
      mirrored: (await stores.messages.listFolder(accountId, 'inbox'))[0],
      marked: await stores.messages.setRead(accountId, 'message-1', { isRead: true, requestedAt: at(90_000) }),
      left: await stores.messages.setRead(accountId, 'message-1', { isRead: false, requestedAt: at(0) }),
    };

    const times = Object.entries(returned).flatMap(([what, value]) =>
      Object.entries(value ?? {})
        .filter(([field]) => /(At|From|Time)$/.test(field))
        .map(([field, time]) => `${what}.${field} ${String(time)}`),
    );
    expect(times.filter((time) => !ENDS_IN_Z.test(time.split(' ')[1]))).toEqual([]);
    // 1 + 1 + 1 of the account, 4 of its state, 3 for each folder, 4 for each message, 1 of a mirrored one.
    expect(times).toHaveLength(3 + 4 + 3 * 3 + 4 * 4 + 1);
  });

  test('a time keeps the digits that the database has', async () => {
    const { stores, accountId } = await filledWorld();
    await stores.messages.upsert(accountId, [
      storeTestMessage('precise', {
        receivedDateTime: '2026-12-22T08:00:00.123456Z',
        sentDateTime: '2026-12-22T08:00:00Z',
        lastModifiedDateTime: '2026-12-22T08:00:00.100Z',
      }),
    ]);

    expect(await stores.messages.get(accountId, 'precise')).toMatchObject({
      receivedDateTime: '2026-12-22T08:00:00.123456Z',
      sentDateTime: '2026-12-22T08:00:00Z',
      lastModifiedDateTime: '2026-12-22T08:00:00.1Z',
    });
  });

  test('a page follows a message that came a microsecond before the next one', async () => {
    const { stores, accountId } = await filledWorld();
    const received = [3, 1, 2].map((digit) => `2026-12-22T08:00:00.00000${digit}Z`);
    await stores.messages.upsert(
      accountId,
      received.map((receivedDateTime, index) => storeTestMessage(`of-${index}`, { receivedDateTime })),
    );

    // Four messages, so four pages. A page that led back to itself would have no end.
    const ids: string[] = [];
    let after: MessagePosition | null = null;
    for (let number = 1; number <= 4; number += 1) {
      const page: MessagePage = await stores.messages.page(accountId, { folderId: null, after, limit: 1 });
      ids.push(...page.messages.map((message) => message.id));
      after = page.messages[0];
    }

    expect(ids).toEqual(['of-0', 'of-2', 'of-1', 'message-1']);
  });

  test('a time in another zone is returned as the same moment in UTC', async () => {
    const { database, stores, accountId } = await filledWorld();
    database.intercept(() => ({
      status: 200,
      body: [
        {
          status: 'active',
          token_cache_ciphertext: 'v1.sealed',
          granted_scopes: 'Mail.Read',
          updated_at: '2026-12-30T12:30:00.25+02:00',
        },
      ],
    }));

    expect(await stores.accounts.getTokens(accountId)).toMatchObject({ updatedAt: '2026-12-30T10:30:00.250Z' });
  });
});

/** What the database quotes in an error: a piece of a row, which the engine never repeats (3.7). */
const QUOTED = 'v1.a-sealed-token-cache of someone@example.com';

const networkFailure = (code?: string): Error => {
  const cause = Object.assign(new Error(`getaddrinfo ${code ?? 'failed'} ${QUOTED}`), code === undefined ? {} : { code });
  return Object.assign(new TypeError('fetch failed'), { cause });
};

const FAILURES: [what: string, failure: Exclude<Interception, undefined>, words: string][] = [
  [
    'a refusal that quotes a row',
    { status: 400, body: { code: '23514', message: QUOTED, details: `Failing row contains (${QUOTED}).`, hint: QUOTED } },
    'The database answered with an error (400, 23514).',
  ],
  [
    'an error of PostgREST',
    { status: 404, body: { code: 'PGRST205', message: QUOTED, details: null, hint: QUOTED } },
    'The database answered with an error (404, PGRST205).',
  ],
  ['a wrong key', { status: 401, body: { message: QUOTED, hint: QUOTED } }, 'The database answered with an error (401).'],
  [
    'an error whose code is no code',
    { status: 500, body: { code: QUOTED, message: QUOTED } },
    'The database answered with an error (500).',
  ],
  ['an outage', { status: 503, body: QUOTED }, 'The database answered with an error (503).'],
  // The client takes each of the next two for a success: the first for one without rows, the
  // second for one with these rows.
  ['a 404 without a body', { status: 404, body: '' }, 'The database answered with an error (404).'],
  ['a 404 with a list', { status: 404, body: [{ id: QUOTED }] }, 'The database answered with an error (404).'],
  ['a page that is no JSON', { status: 200, body: `<p>${QUOTED}</p>` }, 'The database gave an answer that cannot be read (200).'],
  ['JSON of another kind', { status: 200, body: { id: QUOTED } }, 'The database gave an answer that cannot be read (200).'],
  ['a host that is not found', networkFailure('ENOTFOUND'), 'The database could not be reached (ENOTFOUND).'],
  ['a network that fails without a code', networkFailure(), 'The database could not be reached.'],
];

describe('a database that fails (3.7, D33)', () => {
  beforeEach(() => {
    jest.useFakeTimers();
  });

  afterEach(() => {
    jest.useRealTimers();
  });

  /** Lets the work go on until this is so. If that never comes, the test fails and does not hang. */
  async function until(isSo: () => boolean): Promise<void> {
    for (let turn = 0; !isSo(); turn += 1) {
      if (turn === 1_000) {
        throw new Error('What the test waits for has not come.');
      }
      await jest.advanceTimersByTimeAsync(0);
    }
  }

  /** A world in which the database answers in another way from the request with this number on. */
  async function worldThatFails(
    number: number,
    failure: Interception,
  ): Promise<Awaited<ReturnType<typeof filledWorld>> & { failing: () => boolean }> {
    const world = await throughTheWaits(filledWorld());
    jest.advanceTimersByTime(1_000);
    let arrived = 0;
    world.database.intercept(() => {
      arrived += 1;
      return arrived >= number ? failure : undefined;
    });
    return { ...world, failing: () => arrived >= number };
  }

  // The engine learns of a failure in no other way than by the rejection. Its words go into the log
  // as they are, so they are the engine's own.
  test.each(EVERY_METHOD)(
    '%s rejects when any of its requests fails: %i of them, each in every way',
    async (_name, requests, call) => {
      for (let number = 1; number <= requests; number += 1) {
        for (const [what, failure, words] of FAILURES) {
          const { stores, accountId } = await worldThatFails(number, failure);

          const outcome: unknown = await throughTheWaits(
            call(stores, accountId).then(
              () => 'no failure',
              (error: unknown) => error,
            ),
          );

          expect([what, failureFields(outcome)]).toEqual([what, { failure: 'Error', message: words }]);
          expect(inspect(outcome, { depth: null })).not.toContain(QUOTED);
        }
      }
      expect(jest.getTimerCount()).toBe(0);
    },
    20_000,
  );

  // The webhook asks for these two before it answers Microsoft, which waits 3 seconds (4.8).
  const BEFORE_THE_ANSWER = ['syncStates.findSubscriptions', 'deliveries.note'];

  test.each(EVERY_METHOD)(
    '%s gives up on a database that says nothing: %i requests, each with a time limit',
    async (name, requests, call) => {
      const limit = BEFORE_THE_ANSWER.includes(name) ? 1_000 : 10_000;
      for (let number = 1; number <= requests; number += 1) {
        for (const silence of ['no answer', 'half an answer'] as const) {
          const { stores, accountId, failing } = await worldThatFails(number, silence);
          let outcome: unknown = 'still waiting';
          call(stores, accountId).then(
            () => {
              outcome = 'no failure';
            },
            (error: unknown) => {
              outcome = error;
            },
          );
          await until(failing);

          await jest.advanceTimersByTimeAsync(limit - 1);
          expect(outcome).toBe('still waiting');
          await jest.advanceTimersByTimeAsync(1);

          expect(failureFields(outcome)).toEqual({
            failure: 'Error',
            message: `The database did not answer within ${limit} ms.`,
          });
          expect(jest.getTimerCount()).toBe(0);
        }
      }
    },
  );

  test('a read gets over a short outage, and a write is sent once', async () => {
    const { database, stores, accountId } = await throughTheWaits(filledWorld());
    jest.advanceTimersByTime(1_000);
    let away = 2;
    database.intercept(() => {
      away -= 1;
      return away >= 0 ? { status: 503, body: 'away' } : undefined;
    });

    expect(await throughTheWaits(stores.accounts.getTokens(accountId))).toMatchObject({ status: 'active' });
    expect(database.requests).toHaveLength(3);

    away = 1;
    database.requests.length = 0;
    const write = throughTheWaits(stores.syncStates.requestCatchUp(accountId, at(0)));
    await expect(write).rejects.toThrow('The database answered with an error (503).');
    expect(database.requests).toHaveLength(1);
  });

  // It has a second. The client would wait as long before it asks again.
  test("the webhook's look for subscriptions is sent once", async () => {
    const { database, stores } = await throughTheWaits(filledWorld());
    database.intercept(() => ({ status: 503, body: 'away' }));

    const outcome = stores.syncStates.findSubscriptions([SUBSCRIPTION]).catch((error: unknown) => error);
    await until(() => database.requests.length > 0);
    await jest.advanceTimersByTimeAsync(0);

    expect(failureFields(await outcome)).toMatchObject({ message: 'The database answered with an error (503).' });
    expect(database.requests).toHaveLength(1);
  });
});

describe('two pieces of work at the same moment', () => {
  /** Lets other work happen right before the n-th request of this kind reaches the database. */
  function rightBefore(database: FakeSupabase, kind: string, work: () => Promise<unknown>, number = 1): void {
    let arrived = 0;
    const stop = database.intercept(async ({ method, target }) => {
      if (`${method} ${target}` === kind) {
        arrived += 1;
        if (arrived === number) {
          stop();
          await work();
        }
      }
      return undefined;
    });
  }

  test('of two first sign-ins of one Microsoft user, the second learns the id that the first has stored', async () => {
    const { database, stores } = createWorld();
    const first = signInOf(randomUUID());
    const second = signInOf(randomUUID(), { microsoftUserId: first.microsoftUserId });
    rightBefore(database, 'POST accounts', () => stores.accounts.saveSignIn(first));

    const result = await stores.accounts.saveSignIn(second);

    expect(result).toEqual({ status: 'other-account-id', accountId: first.accountId });
    expect(database.rows('accounts').map((row) => row.id)).toEqual([first.accountId]);
  });

  test('of two first sign-ins under one id, the second is stored over the first', async () => {
    const { database, stores } = createWorld();
    const signIn = signInOf(randomUUID());
    rightBefore(database, 'POST accounts', () => stores.accounts.saveSignIn(signIn));

    const result = await stores.accounts.saveSignIn({ ...signIn, tokenCacheCiphertext: 'v1.of-the-second' });

    expect(result.status).toBe('saved');
    expect(database.rows('accounts')).toMatchObject([{ token_cache_ciphertext: 'v1.of-the-second' }]);
  });

  test('an id that another Microsoft user takes in between is refused', async () => {
    const { database, stores } = createWorld();
    const accountId = randomUUID();
    rightBefore(database, 'POST accounts', () => stores.accounts.saveSignIn(signInOf(accountId)));

    const attempt = stores.accounts.saveSignIn(signInOf(accountId, { microsoftUserId: 'someone-else' }));

    await expect(attempt).rejects.toThrow('The account id belongs to another Microsoft user.');
    expect(database.rows('accounts')).toMatchObject([{ microsoft_user_id: `user-of-${accountId}` }]);
  });

  test.each<[string, (stores: Stores, accountId: string) => Promise<unknown>]>([
    ['a sign-in', ({ accounts }, id) => accounts.saveSignIn(signInOf(id, { tokenCacheCiphertext: 'v1.last' }))],
    [
      'a refresh',
      ({ accounts }, id) =>
        accounts.updateAccountTokens(id, { tokenCacheCiphertext: 'v1.last', grantedScopes: 'Mail.Read' }),
    ],
  ])('the tokens of %s are stored after those of another refresh, with a later time (3.3)', async (_what, write) => {
    // A clock that stands still: every write falls into one millisecond.
    jest.useFakeTimers({ now: Date.parse('2026-12-30T10:00:00Z'), doNotFake: ['nextTick', 'setImmediate'] });
    const { database, stores } = createWorld();
    const accountId = await newAccountIn(stores);
    let other: string | null = null;
    rightBefore(database, 'PATCH accounts', async () => {
      other = await stores.accounts.updateAccountTokens(accountId, {
        tokenCacheCiphertext: 'v1.of-the-other',
        grantedScopes: 'Mail.Read',
      });
    });

    await write(stores, accountId);
    jest.useRealTimers();

    const tokens = await stores.accounts.getTokens(accountId);
    expect(tokens).toMatchObject({ tokenCacheCiphertext: 'v1.last' });
    expect(other).not.toBeNull();
    expect(Date.parse(String(tokens?.updatedAt))).toBeGreaterThan(Date.parse(String(other)));
  });

  test.each<[string, (stores: Stores, accountId: string) => Promise<unknown>]>([
    ['a sign-in', ({ accounts }, id) => accounts.saveSignIn(signInOf(id))],
    [
      'a refresh',
      ({ accounts }, id) => accounts.updateAccountTokens(id, { tokenCacheCiphertext: 'v1', grantedScopes: '' }),
    ],
  ])('%s that finds the account changed again each time gives up', async (_what, write) => {
    const { database, stores } = createWorld();
    const accountId = await newAccountIn(stores);
    database.intercept(({ method }) => (method === 'PATCH' ? { status: 200, body: [] } : undefined));

    await expect(write(stores, accountId)).rejects.toThrow('The account was changed by others each time.');
    expect(database.requests.length).toBeLessThan(20);
  });

  // One statement cannot request a catch-up for the one account and not for the other, so there are
  // two of them. The account may complete its setup before either.
  test.each([1, 2])('a subscription is stored when mailbox setup completes right before write %i', async (number) => {
    const { database, stores } = createWorld();
    const accountId = await newAccountIn(stores);
    await stores.syncStates.create(accountId);
    const complete = jest.fn(() => stores.syncStates.completeMailboxSetup(accountId, at(1_000)));
    rightBefore(database, 'PATCH sync_states', complete, number);

    const stored = await stores.syncStates.storeSubscription(accountId, {
      subscriptionId: SUBSCRIPTION,
      expiresAt: at(60_000),
      clientStateHash: 'ab'.repeat(32),
      replaces: [],
      now: at(2_000),
    });

    expect(stored).toBe(true);
    // With the first write the account was still in setup, and nothing is left for a second.
    expect(complete).toHaveBeenCalledTimes(number === 1 ? 1 : 0);
    const state = await stores.syncStates.get(accountId);
    expect(state?.subscriptionId).toBe(SUBSCRIPTION);
    expect(state?.catchUpRequestedAt).toBe(number === 1 ? '2026-12-21T10:00:02Z' : null);
  });

  test('the write for a completed setup passes over an account that is still in setup', async () => {
    const { database, stores } = createWorld();
    const accountId = await newAccountIn(stores);
    await stores.syncStates.create(accountId);
    const subscription = (subscriptionId: string): NewSubscription => ({
      subscriptionId,
      expiresAt: at(60_000),
      clientStateHash: 'ab'.repeat(32),
      replaces: [],
      now: at(2_000),
    });
    await stores.syncStates.storeSubscription(accountId, subscription('held'));
    // The one that kept the first write from storing goes before the second.
    rightBefore(database, 'PATCH sync_states', async () => {
      rightBefore(database, 'PATCH sync_states', () => stores.syncStates.clearSubscription(accountId, 'held'));
    });

    expect(await stores.syncStates.storeSubscription(accountId, subscription('new'))).toBe(false);

    expect(await stores.syncStates.get(accountId)).toMatchObject({
      subscriptionId: null,
      catchUpRequestedAt: null,
    });
  });
});
