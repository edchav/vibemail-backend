import crypto, { createHash, randomUUID } from 'node:crypto';

import { SUBSCRIPTION_ID_MAX_LENGTH } from '../../src/db/sync-states';
import { BODY_LIMIT_BYTES } from '../../src/middleware/body';
import type { GraphWebhookOptions } from '../../src/webhook/graph';
import { WEBHOOK_URL } from '../helpers/graph-world';
import { addMail, lookInto, pause } from '../helpers/sync-world';
import { createWebhookWorld, untouchable } from '../helpers/webhook-world';
import type { WebhookWorld } from '../helpers/webhook-world';

// The webhook as Microsoft meets it (CONTRACT.md 4.8): the validation handshake, the answer to
// any other method, the two rows of its error table, the check of each item's clientState, and
// what is done before the 202. What the work after the 202 does is in webhook-logic.test.ts.
// The handler is called with a web-standard Request, as its function file will call it (8.5).
// Microsoft is faked at the HTTP boundary (2.2) and the stores are in memory.

const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/;

type Item = Record<string, unknown>;

/** A webhook that must not touch a store or a mailbox. `touched` says what it asked for. */
const untouchableWorld = (touched: string[]): Promise<WebhookWorld> =>
  createWebhookWorld((options) => ({
    ...options,
    accounts: untouchable(options.accounts, touched),
    syncStates: untouchable(options.syncStates, touched),
    folders: untouchable(options.folders, touched),
    messages: untouchable(options.messages, touched),
    deliveries: untouchable(options.deliveries, touched),
    mailbox: () => {
      touched.push('mailbox');
      throw new Error('This request must not open a mailbox.');
    },
  }));

const requestsToGraph = (world: WebhookWorld): number =>
  world.first.graph.requests.length + world.second.graph.requests.length;

const envelope = async (response: Response): Promise<unknown> => {
  expect(response.headers.get('content-type')).toBe('application/json; charset=utf-8');
  return response.json();
};

describe('the validation handshake (4.8, form 1)', () => {
  const TOKEN =
    'Validation: Testing client application reachability for subscription Request-Id: 4d3f1c57-2a0e-4b9a-9f0c-6f2b6f1c2a11';

  it('answers 200 with the URL-decoded token as the whole body, as plain text (T3.1)', async () => {
    const world = await createWebhookWorld();

    const response = await world.post(null, `?validationToken=${encodeURIComponent(TOKEN)}`);

    expect(response.status).toBe(200);
    expect(response.headers.get('content-type')).toBe('text/plain; charset=utf-8');
    expect(await response.text()).toBe(TOKEN);
  });

  it('reads a plus sign as the space it stands for in a query', async () => {
    const world = await createWebhookWorld();

    const response = await world.post(null, '?validationToken=Validation%3A+Testing+client');

    expect(await response.text()).toBe('Validation: Testing client');
  });

  test.each([
    ['marks of a query and of a page', 'a+b&c=d%e/f?g#h"i<script>alert(1)</script> ü✓\\'],
    ['a line break and a NUL', 'one\r\nX-Injected: 1\u0000two'],
  ])('gives every character of the token back as it was sent: %s', async (_what, token) => {
    const world = await createWebhookWorld();

    const response = await world.post(null, `?validationToken=${encodeURIComponent(token)}`);

    expect(response.status).toBe(200);
    expect(await response.text()).toBe(token);
    // The body is someone else's text. A browser must not take it for anything but text, and
    // nothing of it becomes a header.
    expect([...response.headers.keys()].sort()).toEqual(['content-type', 'x-content-type-options']);
    expect(response.headers.get('content-type')).toBe('text/plain; charset=utf-8');
    expect(response.headers.get('x-content-type-options')).toBe('nosniff');
  });

  it('touches neither the store nor Graph, hands nothing to waitUntil and logs nothing', async () => {
    const touched: string[] = [];
    const world = await untouchableWorld(touched);
    const before = requestsToGraph(world);

    const response = await world.post(null, '?validationToken=abc');

    expect(response.status).toBe(200);
    expect(touched).toEqual([]);
    expect(world.handedOver).toEqual([]);
    expect(world.logged).toEqual([]);
    expect(requestsToGraph(world)).toBe(before);
  });

  it('does not read the body', async () => {
    const world = await createWebhookWorld();
    const request = new Request(`${WEBHOOK_URL}?validationToken=abc`, {
      method: 'POST',
      body: 'x'.repeat(BODY_LIMIT_BYTES + 1),
    });

    const response = await world.webhook(request);

    expect(response.status).toBe(200);
    expect(await response.text()).toBe('abc');
    expect(request.bodyUsed).toBe(false);
  });

  it('is a handshake whatever the body says: no delivery is noted and no work is begun', async () => {
    const world = await createWebhookWorld();
    const { graph } = world.first;
    const [id] = addMail(graph, 'inbox-id', 1);
    await world.first.sync().setUpMailbox();
    graph.changeMessage(id, { isRead: true });
    const before = world.stored();

    const response = await world.post(
      JSON.stringify({ value: [graph.notification(id)] }),
      '?validationToken=abc',
    );

    expect(response.status).toBe(200);
    expect(await response.text()).toBe('abc');
    expect(world.handedOver).toEqual([]);
    expect(world.stored()).toBe(before);
  });

  it('is a handshake also beside other query parameters, and with an empty token', async () => {
    const world = await createWebhookWorld();

    const beside = await world.post(null, '?first=1&validationToken=abc&last=2');
    const empty = await world.post(null, '?validationToken=');

    expect(await beside.text()).toBe('abc');
    expect(empty.status).toBe(200);
    expect(empty.headers.get('content-type')).toBe('text/plain; charset=utf-8');
    expect(await empty.text()).toBe('');
  });

  it('lets Graph create a subscription: the handshakes for both of its addresses pass', async () => {
    const world = await createWebhookWorld();
    const { graph } = world.first;

    await world.first.sync().setUpMailbox();

    expect(graph.handshakes).toEqual([WEBHOOK_URL, WEBHOOK_URL]);
    expect(graph.subscriptions()).toHaveLength(1);
    expect(world.handedOver).toEqual([]);
  });
});

describe('any other method (8.5, C-1)', () => {
  test.each(['GET', 'HEAD', 'PUT', 'PATCH', 'DELETE', 'OPTIONS'])(
    '%s is answered 404 NOT_FOUND, and nothing is touched',
    async (method) => {
      const touched: string[] = [];
      const world = await untouchableWorld(touched);

      const response = await world.webhook(
        new Request(`${WEBHOOK_URL}?validationToken=abc`, { method }),
      );

      expect(response.status).toBe(404);
      expect(await envelope(response)).toEqual({
        error: { code: 'NOT_FOUND', message: expect.any(String), details: [] },
      });
      expect(touched).toEqual([]);
      expect(world.handedOver).toEqual([]);
    },
  );
});

describe('a delivery that cannot be read (4.8, C-2)', () => {
  test.each<[string, string | Uint8Array]>([
    ['text that is not JSON', 'subscriptionId=abc'],
    ['an empty body', ''],
    ['JSON that is cut off', '{"value":[{"subscriptionId":"abc"'],
    ['bytes that are not UTF-8', new Uint8Array([0x7b, 0xff, 0xfe, 0x7d])],
  ])('is answered 400 VALIDATION_ERROR: %s', async (_what, body) => {
    const touched: string[] = [];
    const world = await untouchableWorld(touched);

    const response = await world.post(body);

    expect(response.status).toBe(400);
    expect(await envelope(response)).toEqual({
      error: {
        code: 'VALIDATION_ERROR',
        message: expect.any(String),
        details: [{ path: '', message: expect.any(String) }],
      },
    });
    expect(touched).toEqual([]);
    expect(world.handedOver).toEqual([]);
  });

  test.each([
    ['an object without it', '{"subscriptionId":"abc"}'],
    ['a value that is a string', '{"value":"created"}'],
    ['a value that is an object', '{"value":{"0":{"subscriptionId":"abc"}}}'],
    ['a value that is an object with a length', '{"value":{"length":1,"0":{"subscriptionId":"abc"}}}'],
    ['a value that is null', '{"value":null}'],
    ['an array', '[{"subscriptionId":"abc"}]'],
    ['null', 'null'],
    ['a string', '"value"'],
    ['a number', '42'],
  ])('is answered 400 VALIDATION_ERROR when it has no value array: %s', async (_what, body) => {
    const touched: string[] = [];
    const world = await untouchableWorld(touched);

    const response = await world.post(body);

    expect(response.status).toBe(400);
    expect(await envelope(response)).toEqual({
      error: {
        code: 'VALIDATION_ERROR',
        message: expect.any(String),
        details: [{ path: 'value', message: expect.any(String) }],
      },
    });
    expect(touched).toEqual([]);
    expect(world.handedOver).toEqual([]);
  });

  it('is answered 400 as well when the body breaks off before its end, and nothing is logged', async () => {
    const touched: string[] = [];
    const world = await untouchableWorld(touched);
    let pulled = 0;
    const body = new ReadableStream<Uint8Array>({
      pull(controller) {
        if (pulled === 0) {
          pulled += 1;
          controller.enqueue(new TextEncoder().encode('{"value":['));
          return;
        }
        controller.error(new TypeError('terminated'));
      },
    });

    const response = await world.webhook(
      new Request(WEBHOOK_URL, { method: 'POST', body, duplex: 'half' } as RequestInit),
    );

    // Any caller can break a request off. That is no failure of the engine's, and writes no
    // line at the level of one.
    expect(response.status).toBe(400);
    expect(await envelope(response)).toMatchObject({ error: { code: 'VALIDATION_ERROR' } });
    expect(world.logged).toEqual([]);
    expect(touched).toEqual([]);
  });

  it('says nothing of what the body held, in the answer or in the log', async () => {
    const world = await createWebhookWorld();

    const notJson = await world.post('the-secret-of-the-body');
    const noValue = await world.post('{"clientState":"the-secret-of-the-body"}');

    expect(await notJson.text()).not.toContain('the-secret');
    expect(await noValue.text()).not.toContain('the-secret');
    expect(world.logged).toEqual([]);
  });
});

describe('the size of a delivery (3.5, 8.5)', () => {
  const bodyOf = (bytes: number): string => {
    const empty = JSON.stringify({ value: [], padding: '' });
    return JSON.stringify({ value: [], padding: 'x'.repeat(bytes - empty.length) });
  };

  it('a body over 1 MB is answered 413 PAYLOAD_TOO_LARGE, and nothing is touched', async () => {
    const touched: string[] = [];
    const world = await untouchableWorld(touched);

    const response = await world.post(bodyOf(BODY_LIMIT_BYTES + 1));

    expect(response.status).toBe(413);
    expect(await envelope(response)).toEqual({
      error: { code: 'PAYLOAD_TOO_LARGE', message: expect.any(String), details: [] },
    });
    expect(touched).toEqual([]);
    expect(world.handedOver).toEqual([]);
  });

  it('a body of exactly 1 MB is a delivery like any other', async () => {
    const world = await createWebhookWorld();

    const response = await world.post(bodyOf(BODY_LIMIT_BYTES));

    expect(response.status).toBe(202);
  });
});

describe('a store that fails before the answer (4.8, C-2)', () => {
  const broken = new Error('The database is away.');

  /** A webhook whose store fails in one operation, with one account that has a subscription. */
  const worldWith = async (
    change: (options: GraphWebhookOptions) => Partial<GraphWebhookOptions>,
  ): Promise<{ world: WebhookWorld; item: unknown }> => {
    const world = await createWebhookWorld((options) => ({ ...options, ...change(options) }));
    const { graph } = world.first;
    const [id] = addMail(graph, 'inbox-id', 1);
    await world.first.sync().setUpMailbox();
    graph.changeMessage(id, { isRead: true });
    return { world, item: graph.notification(id) };
  };

  it('is answered 500 INTERNAL_ERROR when the clientState cannot be checked', async () => {
    const { world, item } = await worldWith((options) => ({
      syncStates: {
        ...options.syncStates,
        findSubscriptions: async () => {
          throw broken;
        },
      },
    }));
    const before = requestsToGraph(world);

    const response = await world.deliver(item);

    expect(response.status).toBe(500);
    expect(await envelope(response)).toEqual({
      error: {
        code: 'INTERNAL_ERROR',
        message: 'The engine could not handle the request.',
        details: [],
      },
    });
    // Nothing was accepted: Microsoft sends the delivery again.
    expect(world.deliveries.rows()).toEqual([]);
    expect(world.handedOver).toEqual([]);
    await pause(5);
    expect(requestsToGraph(world)).toBe(before);
    expect(world.logged).toEqual([
      {
        level: 'error',
        event: 'request-failed',
        fields: { failure: 'Error', message: 'The database is away.' },
      },
    ]);
  });

  it('is answered 500 INTERNAL_ERROR when the delivery cannot be noted', async () => {
    const { world, item } = await worldWith((options) => ({
      deliveries: {
        ...options.deliveries,
        note: async () => {
          throw broken;
        },
      },
    }));
    const before = requestsToGraph(world);

    const response = await world.deliver(item);

    expect(response.status).toBe(500);
    expect(await envelope(response)).toEqual({
      error: {
        code: 'INTERNAL_ERROR',
        message: 'The engine could not handle the request.',
        details: [],
      },
    });
    expect(world.deliveries.rows()).toEqual([]);
    // Without the row nothing would finish the work if it were cut off, so it is not begun.
    expect(world.handedOver).toEqual([]);
    await pause(5);
    expect(requestsToGraph(world)).toBe(before);
  });
});

describe("an item that is not Microsoft's (4.8 step 2)", () => {
  let world: WebhookWorld;
  let ofFirst: Item;
  let ofSecond: Item;

  beforeEach(async () => {
    world = await createWebhookWorld();
    const { first, second } = world;
    const [one] = addMail(first.graph, 'inbox-id', 1);
    const [other] = addMail(second.graph, 'inbox-id', 1);
    await first.sync().setUpMailbox();
    await second.sync().setUpMailbox();
    first.graph.changeMessage(one, { isRead: true });
    second.graph.changeMessage(other, { isRead: true });
    ofFirst = first.graph.notification(one);
    ofSecond = second.graph.notification(other);
  });

  /** Delivers the items, and expects that nothing came of them but the 202. */
  const expectDropped = async (...items: unknown[]): Promise<void> => {
    const before = world.stored();
    const requests = requestsToGraph(world);

    const response = await world.deliver(...items);
    await world.settled();
    await pause(5);

    expect(response.status).toBe(202);
    expect(await response.text()).toBe('');
    expect(world.stored()).toBe(before);
    expect(requestsToGraph(world)).toBe(requests);
    expect(world.handedOver).toEqual([]);
  };

  it('of a subscription that no account has: no Graph request, no store change, and 202 (T3.2)', async () => {
    await expectDropped({ ...ofFirst, subscriptionId: randomUUID() });
  });

  it('with a clientState that is not the one of its subscription (T3.2)', async () => {
    const real = String(ofFirst.clientState);
    const lastChanged = `${real.slice(0, -1)}${real.endsWith('0') ? '1' : '0'}`;

    await expectDropped({ ...ofFirst, clientState: lastChanged });
    await expectDropped({ ...ofFirst, clientState: real.toUpperCase() });
    await expectDropped({ ...ofFirst, clientState: `${real} ` });
    await expectDropped({ ...ofFirst, clientState: '' });
  });

  it("with one account's subscription and the other's clientState (C-4)", async () => {
    await expectDropped({ ...ofFirst, clientState: ofSecond.clientState });
    await expectDropped({ ...ofSecond, clientState: ofFirst.clientState });
  });

  it("with one account's subscription and the other's clientState, beside an item of the other's own (C-4)", async () => {
    const { first, second } = world;
    const one = String((ofFirst.resourceData as Item).id);
    const other = String((ofSecond.resourceData as Item).id);
    const before = first.graph.requests.length;

    const response = await world.deliver(ofSecond, { ...ofFirst, clientState: ofSecond.clientState });
    await world.settled();

    expect(response.status).toBe(202);
    // The second account's own item is handled. Its clientState opens nothing of the first's,
    // although the same delivery has just shown it to be genuine.
    expect(lookInto(second).row(other)?.is_read).toBe(true);
    expect(first.graph.requests).toHaveLength(before);
    expect(lookInto(first).row(one)?.is_read).toBe(false);
    expect(world.logged).toEqual([
      { level: 'warn', event: 'webhook-items-dropped', fields: { dropped: 1 } },
    ]);
  });

  // A lifecycle event is an item like any other, and 5.9 acts only on one that passed this
  // check. Acted on, each of the three would show here: a renewal or a new subscription is a
  // request to Graph, a cleared subscription or a requested catch-up is a change in the store,
  // and all of it is work for waitUntil.
  test.each(['reauthorizationRequired', 'subscriptionRemoved', 'missed'])(
    'that is a lifecycle event with a clientState that is not the one of its subscription leads to nothing: %s (5.9)',
    async (event) => {
      const { first } = world;
      const genuine = first.graph.lifecycleEvent(event);
      const real = String(genuine.clientState);
      const lastChanged = `${real.slice(0, -1)}${real.endsWith('0') ? '1' : '0'}`;
      // The event names a subscription that the store holds: only its clientState is wrong.
      expect(genuine.subscriptionId).toBe(lookInto(first).state().subscription_id);

      await expectDropped({ ...genuine, clientState: lastChanged });
      // The clientState of another account is a genuine one, and opens nothing here (C-4).
      await expectDropped({ ...genuine, clientState: ofSecond.clientState });
      await expectDropped({ ...genuine, clientState: '' });

      const dropped = { level: 'warn', event: 'webhook-items-dropped', fields: { dropped: 1 } };
      expect(world.logged).toEqual([dropped, dropped, dropped]);

      // With its own clientState the same event passes: nothing else kept the others out.
      const response = await world.deliver(genuine);
      expect(response.status).toBe(202);
      expect(world.deliveries.rows().map((row) => row.account_id)).toEqual([first.accountId]);
      await world.settled();
    },
  );

  it('with the stored hash in the place of the clientState: what the database holds opens nothing', async () => {
    const hash = lookInto(world.first).state().client_state_hash;

    expect(hash).toMatch(/^[0-9a-f]{64}$/);
    await expectDropped({ ...ofFirst, clientState: hash });
  });

  it('whose clientState has a hash that is like the stored one only at its start', async () => {
    const { mirror, accountId } = world.first;
    const subscriptionId = String(ofFirst.subscriptionId);
    const hash = lookInto(world.first).state().client_state_hash ?? '';
    // The row holds the hash with its last character changed.
    await mirror.syncStates.storeSubscription(accountId, {
      subscriptionId,
      expiresAt: new Date(Date.now() + 60_000).toISOString(),
      clientStateHash: `${hash.slice(0, -1)}${hash.endsWith('0') ? '1' : '0'}`,
      replaces: [subscriptionId],
      now: new Date().toISOString(),
    });

    await expectDropped(ofFirst);
  });

  test.each<[string, (item: Item) => unknown]>([
    ['no subscriptionId', ({ subscriptionId: _left, ...rest }) => rest],
    ['a subscriptionId that is a number', (item) => ({ ...item, subscriptionId: 7 })],
    ['a subscriptionId in an array', (item) => ({ ...item, subscriptionId: [item.subscriptionId] })],
    ['an empty subscriptionId', (item) => ({ ...item, subscriptionId: '' })],
    ['no clientState', ({ clientState: _left, ...rest }) => rest],
    ['a clientState that is null', (item) => ({ ...item, clientState: null })],
    ['a clientState in an array', (item) => ({ ...item, clientState: [item.clientState] })],
    ['a clientState in an object', (item) => ({ ...item, clientState: { is: item.clientState } })],
    ['nothing but null', () => null],
    ['nothing but a string', (item) => String(item.subscriptionId)],
    ['nothing but a number', () => 42],
    ['an array around it', (item) => [item]],
  ])('that has %s is dropped, and the delivery is still answered 202', async (_what, spoil) => {
    await expectDropped(spoil(ofFirst));
  });

  it('whose subscription has no hash that a clientState could have is dropped, not a failure', async () => {
    const { mirror, accountId } = world.first;
    for (const noHash of ['', 'not-a-hash', 'zz'.repeat(32), 'ab'.repeat(31), 'ab'.repeat(33)]) {
      const held = lookInto(world.first).state().subscription_id ?? '';
      const subscriptionId = randomUUID();
      await mirror.syncStates.storeSubscription(accountId, {
        subscriptionId,
        expiresAt: new Date(Date.now() + 60_000).toISOString(),
        clientStateHash: noHash,
        replaces: [held],
        now: new Date().toISOString(),
      });

      await expectDropped({ ...ofFirst, subscriptionId, clientState: noHash });
      await expectDropped({ ...ofFirst, subscriptionId, clientState: '' });
    }
  });

  it('with an id named like something that every object has is an unknown subscription', async () => {
    await expectDropped(
      ...['constructor', 'toString', 'hasOwnProperty', 'valueOf'].map((subscriptionId) => ({
        ...ofFirst,
        subscriptionId,
      })),
    );
  });

  it('whose subscription is stored without a hash is dropped, not a failure', async () => {
    world = await createWebhookWorld((options) => ({
      ...options,
      syncStates: {
        ...options.syncStates,
        findSubscriptions: async (ids) =>
          (await options.syncStates.findSubscriptions(ids)).map((found) => ({
            ...found,
            clientStateHash: null,
          })),
      },
    }));
    const { graph } = world.first;
    const [id] = addMail(graph, 'inbox-id', 1);
    await world.first.sync().setUpMailbox();

    await expectDropped(graph.notification(id));
  });

  it('with an id that no subscription can have is not looked up at all', async () => {
    const lookedUp: string[][] = [];
    world = await createWebhookWorld((options) => ({
      ...options,
      syncStates: {
        ...options.syncStates,
        findSubscriptions: (ids) => {
          lookedUp.push(ids);
          return options.syncStates.findSubscriptions(ids);
        },
      },
    }));
    const longest = 'x'.repeat(SUBSCRIPTION_ID_MAX_LENGTH);

    await expectDropped(
      // Too long.
      { subscriptionId: `${longest}x`, clientState: 'abc' },
      { subscriptionId: 'y'.repeat(300_000), clientState: 'abc' },
      // Characters that mean something to a database client, or that no address holds as they
      // are: the id travels in the address of the store's query (6.7).
      { subscriptionId: 'a"b', clientState: 'abc' },
      { subscriptionId: 'a,b', clientState: 'abc' },
      { subscriptionId: 'x","7f105c7d-2dc5-4530-97cd-4e7ae6534c07', clientState: 'abc' },
      { subscriptionId: '(a)', clientState: 'abc' },
      { subscriptionId: 'a\\b', clientState: 'abc' },
      { subscriptionId: 'a b', clientState: 'abc' },
      { subscriptionId: 'ä✓', clientState: 'abc' },
      { subscriptionId: 'a\u0000b', clientState: 'abc' },
      { subscriptionId: '__proto__', clientState: 'abc' },
      { subscriptionId: longest, clientState: 'abc' },
    );

    expect(lookedUp).toEqual([[longest]]);
  });

  it('gets the answer that a genuine one gets, to the last header', async () => {
    const answerTo = async (item: Item): Promise<unknown> => {
      const response = await world.deliver(item);
      return [response.status, [...response.headers], await response.text()];
    };

    const toForged = await answerTo({ ...ofFirst, clientState: 'forged' });
    const toGenuine = await answerTo(ofFirst);
    await world.settled();

    // Whoever sends a forged request learns nothing from what comes back.
    expect(toForged).toEqual(toGenuine);
  });

  it('is counted in the log, without anything it held', async () => {
    const forged = { ...ofFirst, clientState: 'the-forged-client-state' };

    await world.deliver(forged, { ...ofSecond, subscriptionId: 'the-forged-subscription' }, null);

    expect(world.logged).toEqual([
      { level: 'warn', event: 'webhook-items-dropped', fields: { dropped: 3 } },
    ]);
  });

  it('an empty delivery is answered 202, and nothing is logged', async () => {
    await expectDropped();

    expect(world.logged).toEqual([]);
  });

  it('is dropped also beside a genuine item of the same subscription, whichever comes first', async () => {
    const { first } = world;
    // Mailbox setup has requested a catch-up, and its requests are not looked at here.
    expect(await first.sync().runCatchUp()).toEqual({ status: 'completed' });
    const id = String((ofFirst.resourceData as Item).id);
    const forged = {
      ...ofFirst,
      clientState: 'forged',
      resourceData: { ...(ofFirst.resourceData as Item), id: 'named-by-the-forged-item' },
    };
    const before = first.graph.requests.length;

    await world.deliver(ofFirst, forged);
    await world.settled();
    await world.deliver(forged, ofFirst);
    await world.settled();

    // Each delivery had the one fetch of its genuine item, and nothing was asked for the other.
    expect(first.graph.requests.slice(before).map((request) => request.path)).toEqual([
      `/v1.0/me/messages/${id}`,
      `/v1.0/me/messages/${id}`,
    ]);
    expect(world.logged).toEqual([
      { level: 'warn', event: 'webhook-items-dropped', fields: { dropped: 1 } },
      { level: 'warn', event: 'webhook-items-dropped', fields: { dropped: 1 } },
    ]);
  });

  it('does not keep the items beside it from being handled', async () => {
    const { first } = world;
    const id = String((ofFirst.resourceData as Item).id);

    const response = await world.deliver({ ...ofSecond, clientState: 'forged' }, ofFirst);
    await world.settled();

    expect(response.status).toBe(202);
    expect(lookInto(first).row(id)?.is_read).toBe(true);
    // The other account's item was forged: nothing was asked of its mailbox.
    expect(world.logged).toEqual([
      { level: 'warn', event: 'webhook-items-dropped', fields: { dropped: 1 } },
    ]);
  });
});

describe('the check of a clientState against the stored hash (4.8 step 2)', () => {
  // That a comparison takes the same time wherever two values differ cannot be measured in a
  // test. What a test can hold is how the comparison is made: the clientState is hashed with
  // SHA-256, and that hash and the stored one go to `timingSafeEqual`, whether they are the
  // same or not.
  const sha256 = (text: string): string => createHash('sha256').update(text).digest('hex');

  /** What was given to a comparison, in hexadecimal. */
  const hex = (bytes: ArrayBufferLike | NodeJS.ArrayBufferView): string =>
    (ArrayBuffer.isView(bytes)
      ? Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength)
      : Buffer.from(bytes)
    ).toString('hex');

  test.each<[string, (real: string) => string, boolean]>([
    ['the clientState of its subscription', (real) => real, true],
    [
      'a clientState that differs in its last character',
      (real) => `${real.slice(0, -1)}${real.endsWith('0') ? '1' : '0'}`,
      false,
    ],
    ['a clientState that is one character longer', (real) => `${real}0`, false],
    ['an empty clientState', () => '', false],
    ['a clientState of 10,000 characters', () => 'c'.repeat(10_000), false],
  ])(
    'compares the SHA-256 hash of %s with the stored hash in constant time',
    async (_what, sent, passes) => {
      const world = await createWebhookWorld();
      const { first } = world;
      const [id] = addMail(first.graph, 'inbox-id', 1);
      await first.sync().setUpMailbox();
      const genuine = first.graph.notification(id);
      const storedHash = lookInto(first).state().client_state_hash ?? '';
      const clientState = sent(String(genuine.clientState));
      const compared = jest.spyOn(crypto, 'timingSafeEqual');

      const response = await world.deliver({ ...genuine, clientState });
      // The look comes before the work that follows the answer has begun: what that work
      // compares is not the webhook's check.
      const calls = [...compared.mock.calls];
      await world.settled();

      expect(response.status).toBe(202);
      // One call of the comparison, with two values of 32 bytes: the SHA-256 hash of what was
      // sent and the hash that the store holds, in whichever order. A clientState of another
      // length is compared like any other, so nothing that looks at it first ends the check early.
      expect(calls.map(([one, other]) => [one.byteLength, other.byteLength])).toEqual([[32, 32]]);
      expect(calls.map(([one, other]) => [hex(one), hex(other)].sort())).toEqual([
        [sha256(clientState), storedHash].sort(),
      ]);
      // The genuine clientState passes, and no other. The comparison gives the right answer in
      // each of these cases, so they do not tell whether the engine went by it or by a look of
      // its own.
      expect(world.handedOver).toHaveLength(passes ? 1 : 0);
    },
  );
});

describe('looking the subscriptions up (4.8 step 2, 6.7)', () => {
  it('asks for each id once, in calls of at most 100', async () => {
    const lookedUp: string[][] = [];
    const world = await createWebhookWorld((options) => ({
      ...options,
      syncStates: {
        ...options.syncStates,
        findSubscriptions: (ids) => {
          lookedUp.push(ids);
          return options.syncStates.findSubscriptions(ids);
        },
      },
    }));
    // 250 items that name 230 subscriptions.
    const items = Array.from({ length: 250 }, (_, at) => ({
      subscriptionId: `unknown-${at % 230}`,
      clientState: 'abc',
    }));

    const response = await world.deliver(...items);

    expect(response.status).toBe(202);
    expect(lookedUp.map((ids) => ids.length)).toEqual([100, 100, 30]);
    expect(new Set(lookedUp.flat()).size).toBe(230);
    expect(world.logged).toEqual([
      { level: 'warn', event: 'webhook-items-dropped', fields: { dropped: 250 } },
    ]);
  });

  it('handles an item whichever lookup finds its subscription', async () => {
    const world = await createWebhookWorld();
    const { first, second } = world;
    const [mine] = addMail(first.graph, 'inbox-id', 1);
    const [theirs] = addMail(second.graph, 'inbox-id', 1);
    await first.sync().setUpMailbox();
    await second.sync().setUpMailbox();
    first.graph.changeMessage(mine, { isRead: true });
    second.graph.changeMessage(theirs, { isRead: true });
    const unknown = Array.from({ length: 230 }, (_, at) => ({
      subscriptionId: `unknown-${at}`,
      clientState: 'abc',
    }));

    // The ids need three lookups. One account's subscription is found by the first of them, and
    // the other's by the last.
    const response = await world.deliver(
      first.graph.notification(mine),
      ...unknown,
      second.graph.notification(theirs),
    );
    await world.settled();

    expect(response.status).toBe(202);
    expect(lookInto(first).row(mine)?.is_read).toBe(true);
    expect(lookInto(second).row(theirs)?.is_read).toBe(true);
  });

  it('never has two lookups under way', async () => {
    let underWay = 0;
    let most = 0;
    let calls = 0;
    const world = await createWebhookWorld((options) => ({
      ...options,
      syncStates: {
        ...options.syncStates,
        findSubscriptions: async (ids) => {
          calls += 1;
          underWay += 1;
          most = Math.max(most, underWay);
          await pause(2);
          underWay -= 1;
          return options.syncStates.findSubscriptions(ids);
        },
      },
    }));
    const items = Array.from({ length: 350 }, (_, at) => ({
      subscriptionId: `unknown-${at}`,
      clientState: 'abc',
    }));

    const response = await world.deliver(...items);

    expect(response.status).toBe(202);
    expect(calls).toBe(4);
    expect(most).toBe(1);
  });

  it('makes no further lookup after one that failed', async () => {
    let calls = 0;
    const world = await createWebhookWorld((options) => ({
      ...options,
      syncStates: {
        ...options.syncStates,
        findSubscriptions: async (ids) => {
          calls += 1;
          if (calls === 2) {
            throw new Error('The database is away.');
          }
          return options.syncStates.findSubscriptions(ids);
        },
      },
    }));
    const items = Array.from({ length: 350 }, (_, at) => ({
      subscriptionId: `unknown-${at}`,
      clientState: 'abc',
    }));

    const response = await world.deliver(...items);

    expect(response.status).toBe(500);
    expect(calls).toBe(2);
    expect(world.handedOver).toEqual([]);
  });

  it('asks the store nothing for a delivery without a single id to look up', async () => {
    const touched: string[] = [];
    const world = await untouchableWorld(touched);

    const response = await world.deliver({ clientState: 'abc' }, null, { subscriptionId: 7 });

    expect(response.status).toBe(202);
    expect(touched).toEqual([]);
    // What is dropped is logged all the same, without its contents.
    expect(world.logged).toEqual([
      { level: 'warn', event: 'webhook-items-dropped', fields: { dropped: 3 } },
    ]);
  });
});

describe("a delivery of Microsoft's (4.8 steps 3 and 4)", () => {
  let world: WebhookWorld;

  beforeEach(async () => {
    world = await createWebhookWorld();
    addMail(world.first.graph, 'inbox-id', 3);
    addMail(world.second.graph, 'inbox-id', 3);
    await world.first.sync().setUpMailbox();
    await world.second.sync().setUpMailbox();
  });

  it('is noted, and answered 202 with an empty body, before any Graph request is sent (T3.3)', async () => {
    const { first } = world;
    const { graph } = first;
    const look = lookInto(first);
    const [id] = addMail(graph, 'inbox-id', 1, 4);
    const before = graph.requests.length;
    const sentAt = Date.now();

    const response = await world.deliver(graph.notification(id, 'created'));

    expect(response.status).toBe(202);
    expect(response.headers.get('content-type')).toBeNull();
    expect(await response.text()).toBe('');
    expect(graph.requests).toHaveLength(before);
    expect(look.row(id)).toBeUndefined();
    const rows = world.deliveries.rows();
    expect(rows).toEqual([
      {
        id: expect.stringMatching(UUID),
        account_id: first.accountId,
        received_at: expect.any(String),
      },
    ]);
    expect(Date.parse(rows[0].received_at)).toBeGreaterThanOrEqual(sentAt);
    expect(Date.parse(rows[0].received_at)).toBeLessThanOrEqual(Date.now());
    expect(world.handedOver).toHaveLength(1);

    await world.settled();

    // The message Graph returned is in the mirror under its folder, and the row is gone.
    expect(look.row(id)).toMatchObject({ id, parent_folder_id: 'inbox-id' });
    expect(world.deliveries.rows()).toEqual([]);
  });

  it('takes an item whose subscription is stored with its hash in capital letters', async () => {
    const { first } = world;
    const { graph, mirror, accountId } = first;
    const look = lookInto(first);
    const subscriptionId = look.state().subscription_id ?? '';
    // The same hash in another spelling, as a hand that edits the row might leave it.
    await mirror.syncStates.storeSubscription(accountId, {
      subscriptionId,
      expiresAt: new Date(Date.now() + 60_000).toISOString(),
      clientStateHash: (look.state().client_state_hash ?? '').toUpperCase(),
      replaces: [subscriptionId],
      now: new Date().toISOString(),
    });
    const [id] = addMail(graph, 'inbox-id', 1, 4);

    const response = await world.deliver(graph.notification(id, 'created'));

    expect(response.status).toBe(202);
    expect(world.deliveries.rows().map((row) => row.account_id)).toEqual([accountId]);
    await world.settled();
    expect(look.row(id)).toMatchObject({ id, parent_folder_id: 'inbox-id' });
  });

  it('begins no part of the work before it has answered', async () => {
    const opened: string[] = [];
    world = await createWebhookWorld((options) => ({
      ...options,
      mailbox: (accountId) => {
        opened.push(accountId);
        return options.mailbox(accountId);
      },
    }));
    const { first } = world;
    const [id] = addMail(first.graph, 'inbox-id', 1);
    await first.sync().setUpMailbox();

    const response = await world.deliver(first.graph.notification(id));

    // Not even the account's mailbox is asked for: the work waits for a later turn of the loop.
    expect(response.status).toBe(202);
    expect(opened).toEqual([]);
    await world.settled();
    expect(opened).toEqual([first.accountId]);
  });

  it('answers 202 and does the work although waitUntil fails', async () => {
    world = await createWebhookWorld((options) => ({
      ...options,
      waitUntil: () => {
        throw new Error('There is no request to wait for.');
      },
    }));
    const { first } = world;
    const look = lookInto(first);
    const [id] = addMail(first.graph, 'inbox-id', 1);
    await first.sync().setUpMailbox();
    first.graph.changeMessage(id, { isRead: true });

    const response = await world.deliver(first.graph.notification(id));

    // The delivery is noted, so it is accepted. A 500 would make Microsoft send it again, and
    // the work that has been set going would be done twice.
    expect(response.status).toBe(202);
    expect(world.deliveries.rows()).toHaveLength(1);
    for (let waited = 0; look.row(id)?.is_read !== true && waited < 1_000; waited += 1) {
      await pause(2);
    }
    expect(look.row(id)?.is_read).toBe(true);
    expect(world.logged).toEqual([
      {
        level: 'error',
        event: 'webhook-wait-failed',
        fields: { failure: 'Error', message: 'There is no request to wait for.' },
      },
    ]);
  });

  it('notes one row for each account with an item that passed, however many items it has', async () => {
    const { first, second } = world;
    const mine = addMail(first.graph, 'inbox-id', 2, 4);
    const [theirs] = addMail(second.graph, 'inbox-id', 1, 4);

    const response = await world.deliver(
      first.graph.notification(mine[0], 'created'),
      second.graph.notification(theirs, 'created'),
      first.graph.notification(mine[1], 'created'),
      { subscriptionId: randomUUID(), clientState: 'forged' },
    );

    expect(response.status).toBe(202);
    const rows = world.deliveries.rows();
    expect(rows.map((row) => row.account_id).sort()).toEqual(
      [first.accountId, second.accountId].sort(),
    );
    expect(new Set(rows.map((row) => row.id)).size).toBe(2);
    expect(world.handedOver).toHaveLength(1);

    await world.settled();

    expect(lookInto(first).mirrored()).toEqual(expect.arrayContaining(mine));
    expect(lookInto(second).mirrored()).toContain(theirs);
    expect(world.deliveries.rows()).toEqual([]);
  });

  it('notes the rows of one delivery in one statement', async () => {
    const noted: number[] = [];
    world = await createWebhookWorld((options) => ({
      ...options,
      deliveries: {
        ...options.deliveries,
        note: (rows) => {
          noted.push(rows.length);
          return options.deliveries.note(rows);
        },
      },
    }));
    const { first, second } = world;
    await first.sync().setUpMailbox();
    await second.sync().setUpMailbox();
    const [mine] = addMail(first.graph, 'inbox-id', 1);
    const [theirs] = addMail(second.graph, 'inbox-id', 1);

    await world.deliver(first.graph.notification(mine), second.graph.notification(theirs));
    await world.settled();

    expect(noted).toEqual([2]);
  });

  it('takes a delivery whatever its content type says, and ignores what it does not know', async () => {
    const { first } = world;
    const { graph } = first;
    const [id] = addMail(graph, 'inbox-id', 1, 4);
    const body = JSON.stringify({
      '@odata.context': 'something new',
      value: [{ ...graph.notification(id, 'created'), somethingNew: { of: 'Microsoft' } }],
      validationTokens: ['something else'],
    });

    const response = await world.webhook(
      new Request(`${WEBHOOK_URL}?something=new`, {
        method: 'POST',
        headers: { 'content-type': 'text/plain' },
        body,
      }),
    );
    await world.settled();

    expect(response.status).toBe(202);
    expect(lookInto(first).row(id)).toBeDefined();
  });
});

describe('a webhook that is given no log of its own (3.7)', () => {
  it('writes its lines to the console, one line of JSON each', async () => {
    const warn = jest.spyOn(console, 'warn').mockImplementation(() => undefined);
    const world = await createWebhookWorld(({ log: _none, ...options }) => options);

    const response = await world.deliver({ subscriptionId: randomUUID(), clientState: 'forged' });

    expect(response.status).toBe(202);
    expect(warn.mock.calls).toEqual([['{"event":"webhook-items-dropped","dropped":1}']]);
  });
});
