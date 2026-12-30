import { ProviderError } from '../../src/types/provider';
import type { MailboxOptions, ProviderErrorCode } from '../../src/types/provider';
import { GRAPH_ERROR_TEXT, graphError } from '../helpers/fake-graph';
import { createGraphWorld } from '../helpers/graph-world';
import type { GraphWorld } from '../helpers/graph-world';
import { failureOf, throughTheWaits } from '../helpers/sync-world';

// The method of the mailbox that sets a message's read state (CONTRACT.md 4.4, 7.6). Microsoft
// is faked at the HTTP boundary (2.2): the real Graph client runs, and only `fetch` is replaced.

const MESSAGES = 'https://graph.microsoft.com/v1.0/me/messages';
// Graph answers the request with the whole message, its body included. So the request carries
// both preferences, as every request does that returns a body (3.4).
const IDS_AND_HTML = 'IdType="ImmutableId", outlook.body-content-type="html"';
const ISO_UTC = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/;

const MODES: Array<MailboxOptions['mode']> = ['interactive', 'background'];

const last = <T>(items: T[]): T => {
  const item = items[items.length - 1];
  if (item === undefined) {
    throw new Error('Nothing has arrived.');
  }
  return item;
};

/** A failure at Graph, in the engine's own words: never Graph's text, never a token. */
function expectProviderError(error: unknown, code: ProviderErrorCode): ProviderError {
  expect(error).toBeInstanceOf(ProviderError);
  const failure = error as ProviderError;
  expect(failure.code).toBe(code);
  expect(failure.message).not.toContain(GRAPH_ERROR_TEXT);
  expect(failure.message).not.toMatch(/access-token|refresh-token/);
  return failure;
}

const tokensOf = (world: GraphWorld): string[] =>
  world.graph.requests.map((request) => request.headers.authorization);

describe('markRead (4.4)', () => {
  test('sends the one request of CONTRACT.md 4.4, with the account’s token and for immutable ids (T5.1)', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');

    const result = await world.mailbox('interactive').markRead(id, true);

    expect(world.graph.requests).toHaveLength(1);
    const request = last(world.graph.requests);
    expect(request.method).toBe('PATCH');
    expect(request.url).toBe(`${MESSAGES}/${id}`);
    expect(request.query).toEqual({});
    expect(request.headers.authorization).toBe(`Bearer ${world.microsoft.issued[0].accessToken}`);
    expect(request.headers['content-type']).toBe('application/json');
    expect(request.headers.prefer).toBe(IDS_AND_HTML);
    expect(request.body).toEqual({ isRead: true });
    expect(result).toEqual({
      status: 'updated',
      isRead: true,
      requestedAt: expect.stringMatching(ISO_UTC),
    });
    expect(world.graph.message(id).isRead).toBe(true);
  });

  test('marks a message unread in the same way (T5.1)', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id', { isRead: true });

    const result = await world.mailbox('interactive').markRead(id, false);

    expect(last(world.graph.requests).body).toEqual({ isRead: false });
    expect(result).toMatchObject({ status: 'updated', isRead: false });
    expect(world.graph.message(id).isRead).toBe(false);
  });

  test("a message's id is percent-encoded in the path (3.1)", async () => {
    const world = await createGraphWorld();
    world.graph.addMessage('inbox-id', { id: 'AQMk/Message+One=' });

    const result = await world.mailbox('interactive').markRead('AQMk/Message+One=', true);

    expect(last(world.graph.requests).path).toBe('/v1.0/me/messages/AQMk%2FMessage%2BOne%3D');
    expect(result).toMatchObject({ status: 'updated', isRead: true });
  });

  test('reports the state that Graph reports, and not the one that was asked for', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    world.graph.answerNext(200, { id, isRead: false });

    const result = await world.mailbox('interactive').markRead(id, true);

    expect(result).toMatchObject({ status: 'updated', isRead: false });
  });

  test('requestedAt is the moment the request was sent, and not the moment the answer came', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    const mailbox = world.mailbox('interactive');
    // The token is fetched now, so that the next call goes to Graph at once.
    await mailbox.findWellKnownFolder('inbox');
    const letGraphAnswer = world.graph.holdNext();
    const arrived = world.graph.nextRequest();
    const before = Date.now();

    const marking = mailbox.markRead(id, true);
    await arrived;
    const sent = Date.now();
    await new Promise((resolve) => {
      setTimeout(resolve, 25);
    });
    letGraphAnswer();
    const result = await marking;

    const requestedAt = Date.parse(result.requestedAt);
    expect(requestedAt).toBeGreaterThanOrEqual(before);
    expect(requestedAt).toBeLessThanOrEqual(sent);
  });

  test('for a message that is gone too, requestedAt is the moment the request was sent', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('interactive');
    // The token is fetched now, so that the next call goes to Graph at once.
    await mailbox.findWellKnownFolder('inbox');
    const letGraphAnswer = world.graph.holdNext();
    const arrived = world.graph.nextRequest();
    const before = Date.now();

    const marking = mailbox.markRead('no-such-message', true);
    await arrived;
    const sent = Date.now();
    await new Promise((resolve) => {
      setTimeout(resolve, 25);
    });
    letGraphAnswer();
    const result = await marking;

    expect(result.status).toBe('gone');
    const requestedAt = Date.parse(result.requestedAt);
    expect(requestedAt).toBeGreaterThanOrEqual(before);
    expect(requestedAt).toBeLessThanOrEqual(sent);
  });

  test('a message that Graph no longer has is gone, and the answer says when it was asked', async () => {
    const world = await createGraphWorld();
    const before = Date.now();

    const result = await world.mailbox('interactive').markRead('no-such-message', true);

    const after = Date.now();
    expect(result).toEqual({ status: 'gone', requestedAt: expect.stringMatching(ISO_UTC) });
    expect(Date.parse(result.requestedAt)).toBeGreaterThanOrEqual(before);
    expect(Date.parse(result.requestedAt)).toBeLessThanOrEqual(after);
    expect(world.graph.requests).toHaveLength(1);
  });
});

describe('an answer to a mark-as-read that is not a success (3.4)', () => {
  test.each<[number, string, ProviderErrorCode]>([
    [400, 'ErrorInvalidRequest', 'PROVIDER_REJECTED'],
    [403, 'ErrorAccessDenied', 'PROVIDER_FORBIDDEN'],
    [413, 'RequestEntityTooLarge', 'PAYLOAD_TOO_LARGE'],
    [429, 'ApplicationThrottled', 'RATE_LIMITED'],
    [500, 'InternalServerError', 'PROVIDER_UNAVAILABLE'],
    [503, 'ServiceUnavailable', 'PROVIDER_UNAVAILABLE'],
    [504, 'GatewayTimeout', 'PROVIDER_UNAVAILABLE'],
    [409, 'ErrorIrresolvableConflict', 'PROVIDER_UNAVAILABLE'],
    // Graph documents 200 with the message. An answer that brings none says nothing of its state.
    [204, 'NoContent', 'PROVIDER_UNAVAILABLE'],
  ])('%i %s fails with %s', async (status, graphCode, code) => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    world.graph.answerNext(status, status === 204 ? undefined : graphError(graphCode));

    const error = await failureOf(world.mailbox('interactive').markRead(id, true));

    const failure = expectProviderError(error, code);
    if (status !== 204) {
      // Graph's code and its id for the request are kept for the log (3.7).
      expect(failure.providerCode).toBe(graphCode);
      expect(failure.providerRequestId).toMatch(/^00000000-0000-4000-8000-\d{12}$/);
    }
    // A call from the UI is not repeated (3.4).
    expect(world.graph.requests).toHaveLength(1);
    expect(world.graph.message(id).isRead).toBe(false);
  });

  test.each(['MailboxNotEnabledForRESTAPI', 'MailboxNotSupportedForRESTAPI'])(
    '404 %s means that the mailbox cannot be reached, and not that the message is gone',
    async (graphCode) => {
      const world = await createGraphWorld();
      const id = world.graph.addMessage('inbox-id');
      world.graph.answerNext(404, graphError(graphCode));

      const error = await failureOf(world.mailbox('interactive').markRead(id, true));

      expect(expectProviderError(error, 'MAILBOX_NOT_AVAILABLE').providerCode).toBe(graphCode);
    },
  );

  test('a 429 brings the Retry-After of Graph, copied as it came', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    world.graph.answerNext(429, graphError('ApplicationThrottled'), { 'retry-after': '30' });

    const error = await failureOf(world.mailbox('interactive').markRead(id, true));

    expect(expectProviderError(error, 'RATE_LIMITED').retryAfter).toBe('30');
  });

  test.each<[string, unknown]>([
    ['is not JSON', '<html>Fine</html>'],
    ['is no object', ['isRead', true]],
    ['holds no read state', { id: 'message-1' }],
    ['holds a read state that is no boolean', { id: 'message-1', isRead: 'true' }],
  ])('a 200 whose body %s cannot be used: nothing says what Graph holds now', async (_what, body) => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    world.graph.answerNext(200, body);

    const error = await failureOf(world.mailbox('interactive').markRead(id, true));

    expectProviderError(error, 'PROVIDER_UNAVAILABLE');
    expect(world.graph.requests).toHaveLength(1);
  });

  test('exactly one request is sent from the UI when Graph does not answer within 10 seconds', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    world.graph.hangNext();
    jest.useFakeTimers();
    try {
      const error = await throughTheWaits(failureOf(world.mailbox('interactive').markRead(id, true)));

      expectProviderError(error, 'PROVIDER_TIMEOUT');
      expect(world.graph.requests).toHaveLength(1);
      expect(jest.getTimerCount()).toBe(0);
    } finally {
      jest.useRealTimers();
    }
  });

  test('background work tries a mark-as-read again: setting a state twice sets it once', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    world.graph.answerNext(503, graphError('ServiceUnavailable'));
    jest.useFakeTimers();
    try {
      const result = await throughTheWaits(world.mailbox('background').markRead(id, true));

      expect(result).toMatchObject({ status: 'updated', isRead: true });
      expect(world.graph.requests).toHaveLength(2);
    } finally {
      jest.useRealTimers();
    }
  });
});

describe.each(MODES)('a token that Graph refuses at a mark-as-read (3.3): %s', (mode) => {
  test('is renewed once, and the request is repeated once', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    world.graph.refuseTokensIssuedSoFar();

    const result = await world.mailbox(mode).markRead(id, true);

    const [atSignIn, renewed] = world.microsoft.issued;
    expect(tokensOf(world)).toEqual([
      `Bearer ${atSignIn.accessToken}`,
      `Bearer ${renewed.accessToken}`,
    ]);
    expect(result).toMatchObject({ status: 'updated', isRead: true });
  });

  test('a second refusal ends the sign-in, and nothing was changed', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    world.graph.refusesEveryToken = true;

    const error = await failureOf(world.mailbox(mode).markRead(id, true));

    expectProviderError(error, 'REAUTH_REQUIRED');
    expect(world.graph.requests).toHaveLength(2);
    expect(world.graph.message(id).isRead).toBe(false);
    expect(world.accounts.rows()[0].status).toBe('reauth_required');
  });

  test('an account that needs a new sign-in sends nothing, and asks Microsoft for nothing', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    const stored = await world.accounts.getTokens(world.accountId);
    expect(await world.accounts.markReauthRequired(world.accountId, stored?.updatedAt ?? '')).toBe(true);
    const sentToMicrosoft = world.microsoft.requests.length;

    const error = await failureOf(world.mailbox(mode).markRead(id, true));

    expectProviderError(error, 'REAUTH_REQUIRED');
    expect(world.graph.requests).toHaveLength(0);
    expect(world.microsoft.requests).toHaveLength(sentToMicrosoft);
  });
});

describe('the fake mailbox at a mark-as-read', () => {
  // What the tests above and the tests of the endpoint rest on: the fake behaves as Graph does.
  test('answers with the whole message as it is now, under the id that was asked for', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    const before = world.graph.message(id);
    const token = world.microsoft.issued[0].accessToken;

    const response = await world.graph.fetch(`${MESSAGES}/${id}`, {
      method: 'PATCH',
      headers: {
        Authorization: `Bearer ${token}`,
        'Content-Type': 'application/json',
        Prefer: IDS_AND_HTML,
      },
      body: JSON.stringify({ isRead: true }),
    });

    expect(response.status).toBe(200);
    const body = (await response.json()) as Record<string, unknown>;
    expect(body).toMatchObject({ id, isRead: true, subject: before.subject });
    // The whole message: its body comes along, in the form that was asked for.
    expect(body.body).toMatchObject({ contentType: 'html' });
    // A change of the read state is a change of the message: Graph gives it a new time.
    expect(body.lastModifiedDateTime).not.toBe(before.lastModifiedDateTime);
    expect(world.graph.message(id).lastModifiedDateTime).toBe(body.lastModifiedDateTime);
  });

  test.each<[string, unknown]>([
    ['a read state that is no boolean', { isRead: 'yes' }],
    ['a property the fake does not know', { isRead: true, subject: 'Another' }],
    ['no read state', {}],
  ])('refuses %s', async (_what, sent) => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    const token = world.microsoft.issued[0].accessToken;

    const response = await world.graph.fetch(`${MESSAGES}/${id}`, {
      method: 'PATCH',
      headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
      body: JSON.stringify(sent),
    });

    expect(response.status).toBe(400);
    expect(world.graph.message(id).isRead).toBe(false);
  });

  test('reports the change in the delta of the folder, as Graph does', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    const mailbox = world.mailbox('background');
    const first = await mailbox.listMessageChanges({
      folderId: 'inbox-id',
      since: '2026-12-01T00:00:00Z',
    });
    if (first.status !== 'complete') {
      throw new Error('The first round of changes did not come to its end.');
    }

    await mailbox.markRead(id, true);
    const second = await mailbox.listMessageChanges({
      folderId: 'inbox-id',
      cursor: first.syncCursor,
    });

    expect(second).toMatchObject({
      status: 'complete',
      changes: [{ id, removed: false, isRead: true }],
    });
  });
});
