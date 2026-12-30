import type { GraphMailbox } from '../../src/providers/graph/mailbox';
import { ProviderError } from '../../src/types/provider';
import type { ProviderErrorCode } from '../../src/types/provider';
import { GRAPH_ERROR_TEXT, graphError } from '../helpers/fake-graph';
import type { GraphRequest } from '../helpers/fake-graph';
import { WEBHOOK_URL, createGraphWorld } from '../helpers/graph-world';
import type { GraphWorld } from '../helpers/graph-world';
import { failureOf, throughTheWaits } from '../helpers/sync-world';

// The four methods of the mailbox that keep the subscription (CONTRACT.md 5.4, 7.6). Microsoft is
// faked at the HTTP boundary (2.2): the real Graph client runs, and only `fetch` is replaced.

// A clientState as the engine makes one: 64 hexadecimal characters (5.4).
const SECRET = 'c0ffee00'.repeat(8);
const SIX_DAYS_MS = 6 * 24 * 60 * 60 * 1000;
const ISO_UTC = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/;
const SUBSCRIPTIONS = 'https://graph.microsoft.com/v1.0/subscriptions';

const last = <T>(items: T[]): T => {
  const item = items[items.length - 1];
  if (item === undefined) {
    throw new Error('Nothing has arrived.');
  }
  return item;
};

const bodyOf = (request: GraphRequest): Record<string, unknown> =>
  request.body as Record<string, unknown>;

/** A failure at Graph, in the engine's own words: never Graph's text, a token or the secret. */
function expectProviderError(error: unknown, code: ProviderErrorCode): ProviderError {
  expect(error).toBeInstanceOf(ProviderError);
  const failure = error as ProviderError;
  expect(failure.code).toBe(code);
  expect(failure.message).not.toContain(GRAPH_ERROR_TEXT);
  expect(failure.message).not.toMatch(/access-token|refresh-token/);
  expect(failure.message).not.toContain(SECRET);
  return failure;
}

const accessTokenOf = (world: GraphWorld): string => world.microsoft.issued[0].accessToken;

describe('createWatch (5.4)', () => {
  test('sends the subscription of CONTRACT.md 5.4 with the account’s token', async () => {
    const world = await createGraphWorld();

    await world.mailbox('background').createWatch({ secret: SECRET });

    expect(world.graph.requests).toHaveLength(1);
    const request = last(world.graph.requests);
    expect(request.method).toBe('POST');
    expect(request.url).toBe(SUBSCRIPTIONS);
    expect(request.headers.authorization).toBe(`Bearer ${accessTokenOf(world)}`);
    expect(request.headers['content-type']).toBe('application/json');
    expect(request.body).toEqual({
      changeType: 'created,updated,deleted',
      notificationUrl: WEBHOOK_URL,
      lifecycleNotificationUrl: WEBHOOK_URL,
      resource: 'me/messages',
      expirationDateTime: expect.stringMatching(ISO_UTC),
      clientState: SECRET,
    });
  });

  test('asks for immutable ids, so that a notification names a message by the id the mirror has (3.4)', async () => {
    const world = await createGraphWorld();

    await world.mailbox('background').createWatch({ secret: SECRET });

    expect(last(world.graph.requests).headers.prefer).toBe('IdType="ImmutableId"');
    expect(world.graph.subscriptions()[0].immutableIds).toBe(true);
  });

  test('asks for six days from now', async () => {
    const world = await createGraphWorld();
    const before = Date.now();

    await world.mailbox('background').createWatch({ secret: SECRET });

    const asked = Date.parse(String(bodyOf(last(world.graph.requests)).expirationDateTime));
    expect(asked).toBeGreaterThanOrEqual(before + SIX_DAYS_MS);
    expect(asked).toBeLessThanOrEqual(Date.now() + SIX_DAYS_MS);
  });

  test('returns the id and the expiry of the subscription that Graph created', async () => {
    const world = await createGraphWorld();

    const result = await world.mailbox('background').createWatch({ secret: SECRET });

    const [held] = world.graph.subscriptions();
    expect(world.graph.subscriptions()).toHaveLength(1);
    expect(held.clientState).toBe(SECRET);
    expect(result).toEqual({
      status: 'created',
      watch: { id: held.id, expiresAt: held.expirationDateTime },
    });
  });

  test('returns the expiry that Graph answers with, which need not be the one it was asked for', async () => {
    const world = await createGraphWorld();
    world.graph.answerNext(201, {
      id: '7f105c7d-2dc5-4530-97cd-4e7ae6534c07',
      expirationDateTime: '2026-12-27T10:00:00.9356913Z',
      clientState: SECRET,
    });

    const result = await world.mailbox('background').createWatch({ secret: SECRET });

    expect(result).toEqual({
      status: 'created',
      watch: {
        id: '7f105c7d-2dc5-4530-97cd-4e7ae6534c07',
        expiresAt: '2026-12-27T10:00:00.9356913Z',
      },
    });
  });

  test('gives the expiry in UTC when Graph writes it with an offset', async () => {
    const world = await createGraphWorld();
    world.graph.answerNext(201, {
      id: 'subscription-1',
      expirationDateTime: '2026-12-27T12:00:00+02:00',
    });

    const result = await world.mailbox('background').createWatch({ secret: SECRET });

    expect(result).toEqual({
      status: 'created',
      watch: { id: 'subscription-1', expiresAt: '2026-12-27T10:00:00.000Z' },
    });
  });

  test('gives nothing of the secret back', async () => {
    const world = await createGraphWorld();

    const result = await world.mailbox('background').createWatch({ secret: SECRET });

    expect(JSON.stringify(result)).not.toContain(SECRET);
  });

  test('reports a subscription that Graph holds already, and leaves it as it is (409)', async () => {
    const world = await createGraphWorld();
    const earlier = world.graph.addSubscription();

    const result = await world.mailbox('background').createWatch({ secret: SECRET });

    expect(result).toEqual({ status: 'already-exists' });
    expect(world.graph.requests).toHaveLength(1);
    expect(world.graph.subscriptions().map((held) => held.id)).toEqual([earlier]);
  });

  test('fails when Graph cannot check the address of the webhook', async () => {
    const world = await createGraphWorld();
    world.graph.webhook = async () =>
      new Response('not the token', { status: 200, headers: { 'content-type': 'text/plain' } });

    const error = await failureOf(world.mailbox('background').createWatch({ secret: SECRET }));

    expect(expectProviderError(error, 'PROVIDER_REJECTED').providerCode).toBe('ValidationError');
    expect(world.graph.subscriptions()).toEqual([]);
  });

  test.each<[string, unknown]>([
    ['has no id', { expirationDateTime: '2026-12-27T10:00:00Z' }],
    ['has an empty id', { id: '', expirationDateTime: '2026-12-27T10:00:00Z' }],
    ['has no expiry', { id: 'subscription-1' }],
    ['has an expiry that is no time', { id: 'subscription-1', expirationDateTime: 'in six days' }],
    ['is not an object', ['subscription-1']],
    ['is not JSON', '<html>Created</html>'],
  ])('fails when the answer of Graph %s', async (_what, body) => {
    const world = await createGraphWorld();
    world.graph.answerNext(201, body);

    const error = await failureOf(world.mailbox('interactive').createWatch({ secret: SECRET }));

    expectProviderError(error, 'PROVIDER_UNAVAILABLE');
  });

  test('in background work, a creation that failed is tried again', async () => {
    const world = await createGraphWorld();
    world.graph.answerNext(503, graphError('ServiceUnavailable'));
    jest.useFakeTimers();
    try {
      const result = await throughTheWaits(
        world.mailbox('background').createWatch({ secret: SECRET }),
      );

      expect(result).toMatchObject({ status: 'created' });
      expect(world.graph.requests).toHaveLength(2);
      expect(world.graph.subscriptions()).toHaveLength(1);
    } finally {
      jest.useRealTimers();
    }
  });

  test('in background work, a creation that was cut off and happened all the same shows as already-exists', async () => {
    const world = await createGraphWorld();
    let cutOff = false;
    world.graph.intercept((request) => {
      if (cutOff || request.method !== 'POST') {
        return undefined;
      }
      cutOff = true;
      // Graph creates the subscription, and its answer never arrives.
      world.graph.addSubscription();
      return new TypeError('fetch failed');
    });
    jest.useFakeTimers();
    try {
      const result = await throughTheWaits(
        world.mailbox('background').createWatch({ secret: SECRET }),
      );

      expect(result).toEqual({ status: 'already-exists' });
      expect(world.graph.requests).toHaveLength(2);
    } finally {
      jest.useRealTimers();
    }
  });

  test('renews a token that Graph refuses, and creates the subscription once', async () => {
    const world = await createGraphWorld();
    world.graph.refuseTokensIssuedSoFar();

    const result = await world.mailbox('background').createWatch({ secret: SECRET });

    expect(result).toMatchObject({ status: 'created' });
    expect(world.graph.requests.map((request) => request.method)).toEqual(['POST', 'POST']);
    expect(last(world.graph.requests).headers.authorization).not.toBe(
      `Bearer ${accessTokenOf(world)}`,
    );
    expect(world.graph.subscriptions()).toHaveLength(1);
  });
});

describe('renewWatch (5.9, 5.13)', () => {
  test('asks Graph to extend the subscription to six days from now', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addSubscription();
    const before = Date.now();

    await world.mailbox('background').renewWatch(id);

    expect(world.graph.requests).toHaveLength(1);
    const request = last(world.graph.requests);
    expect(request.method).toBe('PATCH');
    expect(request.url).toBe(`${SUBSCRIPTIONS}/${id}`);
    expect(request.headers.authorization).toBe(`Bearer ${accessTokenOf(world)}`);
    expect(request.headers['content-type']).toBe('application/json');
    expect(request.body).toEqual({ expirationDateTime: expect.stringMatching(ISO_UTC) });
    const asked = Date.parse(String(bodyOf(request).expirationDateTime));
    expect(asked).toBeGreaterThanOrEqual(before + SIX_DAYS_MS);
    expect(asked).toBeLessThanOrEqual(Date.now() + SIX_DAYS_MS);
  });

  test('returns the expiry that Graph answers with', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addSubscription();
    const [{ expirationDateTime: earlier }] = world.graph.subscriptions();

    const result = await world.mailbox('background').renewWatch(id);

    const [{ expirationDateTime: now }] = world.graph.subscriptions();
    expect(Date.parse(now)).toBeGreaterThan(Date.parse(earlier));
    expect(result).toEqual({ status: 'renewed', watch: { id, expiresAt: now } });
  });

  test('reports a subscription that Graph no longer has (404), and does not ask again', async () => {
    const world = await createGraphWorld();

    const result = await world.mailbox('background').renewWatch('a-subscription-that-is-gone');

    expect(result).toEqual({ status: 'gone' });
    expect(world.graph.requests).toHaveLength(1);
  });

  test('writes the id into the address in its encoded form', async () => {
    const world = await createGraphWorld();

    await world.mailbox('background').renewWatch('an id/with?marks');

    expect(last(world.graph.requests).url).toBe(`${SUBSCRIPTIONS}/an%20id%2Fwith%3Fmarks`);
  });

  test.each<[string, unknown]>([
    ['has no expiry', { id: 'subscription-1' }],
    ['has no id', { expirationDateTime: '2026-12-27T10:00:00Z' }],
    ['is not JSON', '<html>OK</html>'],
  ])('fails when the answer of Graph %s', async (_what, body) => {
    const world = await createGraphWorld();
    world.graph.answerNext(200, body);

    const error = await failureOf(world.mailbox('interactive').renewWatch('subscription-1'));

    expectProviderError(error, 'PROVIDER_UNAVAILABLE');
  });
});

describe('listWatches (5.4)', () => {
  test('lists every subscription that Graph holds for the app', async () => {
    const world = await createGraphWorld();
    const one = world.graph.addSubscription();
    const two = world.graph.addSubscription({ changeType: 'created' });
    const held = world.graph.subscriptions();

    const watches = await world.mailbox('background').listWatches();

    expect(world.graph.requests).toHaveLength(1);
    const request = last(world.graph.requests);
    expect(request.method).toBe('GET');
    expect(request.url).toBe(SUBSCRIPTIONS);
    expect(request.headers.authorization).toBe(`Bearer ${accessTokenOf(world)}`);
    expect(watches).toEqual([
      { id: one, expiresAt: held[0].expirationDateTime },
      { id: two, expiresAt: held[1].expirationDateTime },
    ]);
  });

  test('returns none when Graph holds none', async () => {
    const world = await createGraphWorld();

    expect(await world.mailbox('background').listWatches()).toEqual([]);
  });

  test('reads on while Graph says that there is more', async () => {
    const world = await createGraphWorld();
    const link = `${SUBSCRIPTIONS}?$skiptoken=Lz~1_tZ-wj.5%3d`;
    const entry = (id: string): Record<string, unknown> => ({
      id,
      expirationDateTime: '2026-12-27T10:00:00Z',
    });
    world.graph.intercept((request) => {
      if (request.url === link) {
        return { status: 200, body: { value: [entry('second')] } };
      }
      return { status: 200, body: { value: [entry('first')], '@odata.nextLink': link } };
    });

    const watches = await world.mailbox('background').listWatches();

    expect(watches.map((watch) => watch.id)).toEqual(['first', 'second']);
    // The link is sent as it came, character for character.
    expect(world.graph.requests.map((request) => request.url)).toEqual([SUBSCRIPTIONS, link]);
  });

  test('does not follow a link that is not one of Graph', async () => {
    const world = await createGraphWorld();
    const sentToMicrosoft = world.microsoft.requests.length;
    world.graph.answerNext(200, {
      value: [],
      '@odata.nextLink': 'https://graph.microsoft.com.example.org/v1.0/subscriptions?page=2',
    });

    const error = await failureOf(world.mailbox('background').listWatches());

    expectProviderError(error, 'PROVIDER_UNAVAILABLE');
    expect(world.graph.requests).toHaveLength(1);
    expect(world.microsoft.requests).toHaveLength(sentToMicrosoft);
  });

  test.each<[string, unknown]>([
    ['has no list', { id: 'subscription-1' }],
    ['lists something that is no subscription', { value: [{ expirationDateTime: '2026-12-27T10:00:00Z' }] }],
    ['is not JSON', '<html>OK</html>'],
  ])('fails when the answer of Graph %s', async (_what, body) => {
    const world = await createGraphWorld();
    world.graph.answerNext(200, body);

    const error = await failureOf(world.mailbox('interactive').listWatches());

    expectProviderError(error, 'PROVIDER_UNAVAILABLE');
  });
});

describe('stopWatch (5.4)', () => {
  test('asks Graph to delete the subscription', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addSubscription();

    const result = await world.mailbox('background').stopWatch(id);

    expect(result).toBeUndefined();
    expect(world.graph.requests).toHaveLength(1);
    const request = last(world.graph.requests);
    expect(request.method).toBe('DELETE');
    expect(request.url).toBe(`${SUBSCRIPTIONS}/${id}`);
    expect(request.headers.authorization).toBe(`Bearer ${accessTokenOf(world)}`);
    expect(request.body).toBeUndefined();
    expect(world.graph.subscriptions()).toEqual([]);
  });

  test('resolves as well when the subscription was gone before (404)', async () => {
    const world = await createGraphWorld();

    await expect(
      world.mailbox('background').stopWatch('a-subscription-that-is-gone'),
    ).resolves.toBeUndefined();
    expect(world.graph.requests).toHaveLength(1);
  });

  test('writes the id into the address in its encoded form', async () => {
    const world = await createGraphWorld();

    await world.mailbox('background').stopWatch('an id/with?marks');

    expect(last(world.graph.requests).url).toBe(`${SUBSCRIPTIONS}/an%20id%2Fwith%3Fmarks`);
  });
});

type Call = (mailbox: GraphMailbox) => Promise<unknown>;

// One call of each of the four methods.
const CALLS: Array<[string, Call]> = [
  ['createWatch', (mailbox) => mailbox.createWatch({ secret: SECRET })],
  ['renewWatch', (mailbox) => mailbox.renewWatch('subscription-1')],
  ['listWatches', (mailbox) => mailbox.listWatches()],
  ['stopWatch', (mailbox) => mailbox.stopWatch('subscription-1')],
];

describe('a request about the subscription that Graph does not carry out (3.4)', () => {
  describe.each(CALLS)('%s', (name, call) => {
    test.each<[number, string, ProviderErrorCode]>([
      [400, 'ErrorInvalidRequest', 'PROVIDER_REJECTED'],
      [403, 'ErrorAccessDenied', 'PROVIDER_FORBIDDEN'],
      [429, 'ApplicationThrottled', 'RATE_LIMITED'],
      [500, 'InternalServerError', 'PROVIDER_UNAVAILABLE'],
      [402, 'PaymentRequired', 'PROVIDER_UNAVAILABLE'],
    ])('%i %s fails with %s', async (status, graphCode, code) => {
      const world = await createGraphWorld();
      world.graph.answerNext(status, graphError(graphCode));

      const error = await failureOf(call(world.mailbox('interactive')));

      const failure = expectProviderError(error, code);
      expect(failure.providerCode).toBe(graphCode);
      expect(failure.providerRequestId).toMatch(/^00000000-0000-4000-8000-\d{12}$/);
      expect(world.graph.requests).toHaveLength(1);
    });

    test.each(['MailboxNotEnabledForRESTAPI', 'MailboxNotSupportedForRESTAPI'])(
      '404 %s means the mailbox cannot be reached, and never that a subscription is gone',
      async (graphCode) => {
        const world = await createGraphWorld();
        world.graph.answerNext(404, graphError(graphCode));

        const error = await failureOf(call(world.mailbox('interactive')));

        expect(expectProviderError(error, 'MAILBOX_NOT_AVAILABLE').providerCode).toBe(graphCode);
      },
    );

    test('a request that cannot be sent fails with PROVIDER_UNAVAILABLE', async () => {
      const world = await createGraphWorld();
      world.graph.failNext(new TypeError('fetch failed'));

      const error = await failureOf(call(world.mailbox('interactive')));

      expectProviderError(error, 'PROVIDER_UNAVAILABLE');
      expect(world.graph.requests).toHaveLength(1);
    });

    test('a request that gets no answer is given up after 10 seconds', async () => {
      const world = await createGraphWorld();
      world.graph.hangNext();
      jest.useFakeTimers();
      try {
        const error = await throughTheWaits(failureOf(call(world.mailbox('interactive'))));

        expectProviderError(error, 'PROVIDER_TIMEOUT');
        expect(world.graph.requests).toHaveLength(1);
        expect(jest.getTimerCount()).toBe(0);
      } finally {
        jest.useRealTimers();
      }
    });

    test('background work tries it three times', async () => {
      const world = await createGraphWorld();
      world.graph.answerNext(503, graphError('ServiceUnavailable'));
      world.graph.answerNext(503, graphError('ServiceUnavailable'));
      world.graph.answerNext(503, graphError('ServiceUnavailable'));
      jest.useFakeTimers();
      try {
        const error = await throughTheWaits(failureOf(call(world.mailbox('background'))));

        expectProviderError(error, 'PROVIDER_UNAVAILABLE');
        expect(world.graph.requests).toHaveLength(3);
      } finally {
        jest.useRealTimers();
      }
    });

    test('a call from the UI sends it once', async () => {
      const world = await createGraphWorld();
      world.graph.answerNext(503, graphError('ServiceUnavailable'));

      const error = await failureOf(call(world.mailbox('interactive')));

      expectProviderError(error, 'PROVIDER_UNAVAILABLE');
      expect(world.graph.requests).toHaveLength(1);
    });

    if (name !== 'createWatch') {
      test('a 409 is a failure: only a creation can meet a subscription that exists', async () => {
        const world = await createGraphWorld();
        world.graph.answerNext(409, graphError('ExtensionError'));

        const error = await failureOf(call(world.mailbox('interactive')));

        expectProviderError(error, 'PROVIDER_UNAVAILABLE');
      });
    }

    if (name !== 'createWatch') {
      test('asks for nothing about the form of ids', async () => {
        const world = await createGraphWorld();
        world.graph.addSubscription();

        await call(world.mailbox('interactive')).catch(() => undefined);

        expect(last(world.graph.requests).headers.prefer).toBeUndefined();
      });
    }
  });

  test('a mailbox that Graph cannot reach fails every call the same way', async () => {
    const world = await createGraphWorld();
    world.graph.mailboxEnabled = false;
    const mailbox = world.mailbox('background');

    for (const [, call] of CALLS) {
      expectProviderError(await failureOf(call(mailbox)), 'MAILBOX_NOT_AVAILABLE');
    }
    // Not tried again: the answer would be the same.
    expect(world.graph.requests).toHaveLength(CALLS.length);
  });
});

describe('an answer with another status than the one Graph documents for the request (5.4)', () => {
  const SUBSCRIPTION = { id: 'subscription-1', expirationDateTime: '2026-12-27T10:00:00Z' };

  test.each<[string, number, unknown, Call]>([
    [
      'createWatch takes 201 for a creation, and not 200',
      200,
      SUBSCRIPTION,
      (mailbox) => mailbox.createWatch({ secret: SECRET }),
    ],
    [
      'renewWatch takes 200 for a renewal, and not 201',
      201,
      SUBSCRIPTION,
      (mailbox) => mailbox.renewWatch('subscription-1'),
    ],
    [
      'stopWatch takes 204 for a deletion, and not 200',
      200,
      {},
      (mailbox) => mailbox.stopWatch('subscription-1'),
    ],
    [
      'listWatches takes 200 for the list, and not 201',
      201,
      { value: [] },
      (mailbox) => mailbox.listWatches(),
    ],
    [
      // A part of the list is not the list: every subscription it leaves out would stay.
      'listWatches takes 200 for the list, and not 206',
      206,
      { value: [] },
      (mailbox) => mailbox.listWatches(),
    ],
  ])('%s', async (_what, status, body, call) => {
    const world = await createGraphWorld();
    world.graph.answerNext(status, body);

    const error = await failureOf(call(world.mailbox('interactive')));

    expectProviderError(error, 'PROVIDER_UNAVAILABLE');
    expect(world.graph.requests).toHaveLength(1);
  });
});
