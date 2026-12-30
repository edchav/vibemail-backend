import { ProviderError } from '../../src/types/provider';
import type { MailboxOptions, OutgoingMessage, ProviderErrorCode } from '../../src/types/provider';
import { GRAPH_ERROR_TEXT, graphError } from '../helpers/fake-graph';
import { createGraphWorld } from '../helpers/graph-world';
import type { GraphWorld } from '../helpers/graph-world';
import { failureOf, throughTheWaits } from '../helpers/sync-world';

// The method of the mailbox that sends (CONTRACT.md 4.3, 7.6). Microsoft is faked at the HTTP
// boundary (2.2): the real Graph client runs, and only `fetch` is replaced.

const SEND_MAIL = 'https://graph.microsoft.com/v1.0/me/sendMail';

// The message of the example in 4.3.
const LUNCH: OutgoingMessage = {
  subject: 'Lunch on Friday?',
  body: { contentType: 'text', content: 'Are you free at 12:30?' },
  toRecipients: [{ address: 'sam@example.com', name: 'Sam Rivera' }],
  ccRecipients: [],
  bccRecipients: [],
};

const MODES: Array<MailboxOptions['mode']> = ['interactive', 'background'];

const last = <T>(items: T[]): T => {
  const item = items[items.length - 1];
  if (item === undefined) {
    throw new Error('Nothing has arrived.');
  }
  return item;
};

/** A failure at Graph, in the engine's own words: never Graph's text, a token or the message. */
function expectProviderError(error: unknown, code: ProviderErrorCode): ProviderError {
  expect(error).toBeInstanceOf(ProviderError);
  const failure = error as ProviderError;
  expect(failure.code).toBe(code);
  expect(failure.message).not.toContain(GRAPH_ERROR_TEXT);
  expect(failure.message).not.toMatch(/access-token|refresh-token/);
  expect(failure.message).not.toMatch(/Lunch|12:30|sam@example\.com|Sam Rivera/);
  return failure;
}

const tokensOf = (world: GraphWorld): string[] =>
  world.graph.requests.map((request) => request.headers.authorization);

describe('sendMessage (4.3)', () => {
  test('sends the one request of CONTRACT.md 4.3, with the account’s token', async () => {
    const world = await createGraphWorld();

    await world.mailbox('interactive').sendMessage(LUNCH);

    expect(world.graph.requests).toHaveLength(1);
    const request = last(world.graph.requests);
    expect(request.method).toBe('POST');
    expect(request.url).toBe(SEND_MAIL);
    expect(request.headers.authorization).toBe(`Bearer ${world.microsoft.issued[0].accessToken}`);
    expect(request.headers['content-type']).toBe('application/json');
    expect(request.body).toEqual({
      message: {
        subject: 'Lunch on Friday?',
        body: { contentType: 'text', content: 'Are you free at 12:30?' },
        toRecipients: [{ emailAddress: { address: 'sam@example.com', name: 'Sam Rivera' } }],
        ccRecipients: [],
        bccRecipients: [],
      },
      saveToSentItems: true,
    });
  });

  test('maps each of the three lists, and gives a recipient without a name none', async () => {
    const world = await createGraphWorld();

    await world.mailbox('interactive').sendMessage({
      ...LUNCH,
      toRecipients: [{ address: 'sam@example.com', name: 'Sam Rivera' }, { address: 'kim@example.com' }],
      ccRecipients: [{ address: 'lee@example.org', name: '' }],
      bccRecipients: [{ address: 'archive@example.net' }],
    });

    expect(last(world.graph.requests).body).toMatchObject({
      message: {
        toRecipients: [
          { emailAddress: { address: 'sam@example.com', name: 'Sam Rivera' } },
          { emailAddress: { address: 'kim@example.com' } },
        ],
        ccRecipients: [{ emailAddress: { address: 'lee@example.org', name: '' } }],
        bccRecipients: [{ emailAddress: { address: 'archive@example.net' } }],
      },
    });
    const sent = JSON.stringify(last(world.graph.requests).body);
    // "name" stands where a name was given, and nowhere else.
    expect(sent.match(/"name"/g)).toHaveLength(2);
  });

  test('hands HTML over as it came', async () => {
    const world = await createGraphWorld();
    const content = '<p>Grüße &amp; <b>bis Freitag</b> ✉</p>\r\n<script>alert("x")</script>';

    await world.mailbox('interactive').sendMessage({
      ...LUNCH,
      body: { contentType: 'html', content },
    });

    expect(last(world.graph.requests).body).toMatchObject({
      message: { body: { contentType: 'html', content } },
    });
  });

  test('resolves with nothing: Graph gives no id back', async () => {
    const world = await createGraphWorld();

    expect(await world.mailbox('interactive').sendMessage(LUNCH)).toBeUndefined();
  });

  test('leaves the message with Graph, which keeps a copy in Sent Items', async () => {
    const world = await createGraphWorld();

    await world.mailbox('interactive').sendMessage(LUNCH);

    expect(world.graph.sent).toHaveLength(1);
    expect(world.graph.sent[0].savedToSentItems).toBe(true);
    expect(world.graph.sent[0].message.subject).toBe('Lunch on Friday?');
  });

  test('asks for no form of ids: nothing comes back that an id could be in', async () => {
    const world = await createGraphWorld();

    await world.mailbox('interactive').sendMessage(LUNCH);

    expect(last(world.graph.requests).headers.prefer).toBeUndefined();
  });

  test.each<[number, unknown]>([
    [200, {}],
    [204, undefined],
    [299, {}],
  ])('takes a %i for accepted as well: calling it a failure would invite a second send', async (status, body) => {
    const world = await createGraphWorld();
    world.graph.answerNext(status, body);

    await world.mailbox('interactive').sendMessage(LUNCH);

    expect(world.graph.requests).toHaveLength(1);
  });
});

describe('an answer to a send that is not a success (3.4)', () => {
  test.each<[number, string, ProviderErrorCode]>([
    [400, 'ErrorInvalidRecipients', 'PROVIDER_REJECTED'],
    [403, 'ErrorAccessDenied', 'PROVIDER_FORBIDDEN'],
    [413, 'RequestEntityTooLarge', 'PAYLOAD_TOO_LARGE'],
    [429, 'ApplicationThrottled', 'RATE_LIMITED'],
    [500, 'InternalServerError', 'PROVIDER_UNAVAILABLE'],
    [503, 'ServiceUnavailable', 'PROVIDER_UNAVAILABLE'],
    [504, 'GatewayTimeout', 'PROVIDER_UNAVAILABLE'],
    // Nothing of a send could be gone, so a 404 is an answer that the contract does not cover.
    [404, 'ErrorItemNotFound', 'PROVIDER_UNAVAILABLE'],
    [409, 'ErrorIrresolvableConflict', 'PROVIDER_UNAVAILABLE'],
    // Past the last status that says "taken": Graph did not take the message.
    [300, 'MultipleChoices', 'PROVIDER_UNAVAILABLE'],
  ])('%i %s fails with %s', async (status, graphCode, code) => {
    const world = await createGraphWorld();
    world.graph.answerNext(status, graphError(graphCode));

    const error = await failureOf(world.mailbox('interactive').sendMessage(LUNCH));

    const failure = expectProviderError(error, code);
    // Graph's code and its id for the request are kept for the log (3.7).
    expect(failure.providerCode).toBe(graphCode);
    expect(failure.providerRequestId).toMatch(/^00000000-0000-4000-8000-\d{12}$/);
    expect(world.graph.requests).toHaveLength(1);
  });

  test.each(['MailboxNotEnabledForRESTAPI', 'MailboxNotSupportedForRESTAPI'])(
    '404 %s means that the mailbox cannot be reached',
    async (graphCode) => {
      const world = await createGraphWorld();
      world.graph.answerNext(404, graphError(graphCode));

      const error = await failureOf(world.mailbox('interactive').sendMessage(LUNCH));

      expect(expectProviderError(error, 'MAILBOX_NOT_AVAILABLE').providerCode).toBe(graphCode);
    },
  );

  test('a 429 brings the Retry-After of Graph, copied as it came', async () => {
    const world = await createGraphWorld();
    world.graph.answerNext(429, graphError('ApplicationThrottled'), { 'retry-after': '30' });

    const error = await failureOf(world.mailbox('interactive').sendMessage(LUNCH));

    expect(expectProviderError(error, 'RATE_LIMITED').retryAfter).toBe('30');
  });

  test('a message that Graph will not take fails with PROVIDER_REJECTED', async () => {
    const world = await createGraphWorld();

    // The mailbox checks nothing itself: what a message may hold is the send endpoint's (4.3).
    const error = await failureOf(
      world.mailbox('interactive').sendMessage({ ...LUNCH, toRecipients: [] }),
    );

    expect(expectProviderError(error, 'PROVIDER_REJECTED').providerCode).toBe('ErrorInvalidRecipients');
    expect(world.graph.sent).toEqual([]);
  });

  test('an answer that is not JSON fails without a code of Graph', async () => {
    const world = await createGraphWorld();
    world.graph.answerNext(502, '<html>Bad gateway</html>');

    const error = await failureOf(world.mailbox('interactive').sendMessage(LUNCH));

    const failure = expectProviderError(error, 'PROVIDER_UNAVAILABLE');
    expect(failure.providerCode).toBeNull();
    expect(failure.providerRequestId).toBeNull();
  });

  test('a mailbox that Graph cannot reach fails with MAILBOX_NOT_AVAILABLE', async () => {
    const world = await createGraphWorld();
    world.graph.mailboxEnabled = false;

    const error = await failureOf(world.mailbox('background').sendMessage(LUNCH));

    expectProviderError(error, 'MAILBOX_NOT_AVAILABLE');
    expect(world.graph.requests).toHaveLength(1);
  });
});

// Graph has taken the message once it has answered with a 2xx. The rest of the answer holds
// nothing, so nothing that happens to it turns the send into a failure: a failure is answered
// "retry later" (3.5), and the retry would be a second send.
describe.each(MODES)('a send that Graph has taken (4.3): %s', (mode) => {
  test('is sent, although the answer breaks off before its end', async () => {
    const world = await createGraphWorld();
    world.graph.breakNext();

    expect(await world.mailbox(mode).sendMessage(LUNCH)).toBeUndefined();

    expect(world.graph.sent).toHaveLength(1);
    expect(world.graph.requests).toHaveLength(1);
  });

  test('is sent, although the end of the answer never comes: it is not waited for', async () => {
    const world = await createGraphWorld();
    world.graph.stallNext();
    jest.useFakeTimers();
    try {
      const before = jest.now();

      expect(await throughTheWaits(world.mailbox(mode).sendMessage(LUNCH))).toBeUndefined();

      // Not after the 10 seconds that an answer may take (3.4).
      expect(jest.now() - before).toBeLessThan(10_000);
      expect(world.graph.requests).toHaveLength(1);
      expect(jest.getTimerCount()).toBe(0);
    } finally {
      jest.useRealTimers();
    }
  });
});

// "The engine never repeats a send on its own, because a repeat could deliver the message twice"
// (4.3). That holds for background work as well, which tries every other call up to 3 times.
describe.each(MODES)('a send is not repeated (4.3, T4.3): %s', (mode) => {
  test.each<[string, (world: GraphWorld) => void, ProviderErrorCode]>([
    ['429', (world) => world.graph.answerNext(429, graphError('ApplicationThrottled')), 'RATE_LIMITED'],
    [
      'a 429 that names a wait',
      (world) => world.graph.answerNext(429, graphError('ApplicationThrottled'), { 'retry-after': '1' }),
      'RATE_LIMITED',
    ],
    ['503', (world) => world.graph.answerNext(503, graphError('ServiceUnavailable')), 'PROVIDER_UNAVAILABLE'],
    ['504', (world) => world.graph.answerNext(504, graphError('GatewayTimeout')), 'PROVIDER_UNAVAILABLE'],
    ['a network error', (world) => world.graph.failNext(new TypeError('fetch failed')), 'PROVIDER_UNAVAILABLE'],
  ])('exactly one request is sent when it ends in %s', async (_label, arrange, code) => {
    const world = await createGraphWorld();
    arrange(world);
    jest.useFakeTimers();
    try {
      const error = await throughTheWaits(failureOf(world.mailbox(mode).sendMessage(LUNCH)));

      expectProviderError(error, code);
      expect(world.graph.requests).toHaveLength(1);
      expect(world.graph.sent).toEqual([]);
      expect(jest.getTimerCount()).toBe(0);
    } finally {
      jest.useRealTimers();
    }
  });

  test('exactly one request is sent when Graph does not answer within 10 seconds', async () => {
    const world = await createGraphWorld();
    world.graph.hangNext();
    jest.useFakeTimers();
    try {
      const error = await throughTheWaits(failureOf(world.mailbox(mode).sendMessage(LUNCH)));

      // Whether Graph took the message is not known (3.5).
      expectProviderError(error, 'PROVIDER_TIMEOUT');
      expect(world.graph.requests).toHaveLength(1);
      expect(jest.getTimerCount()).toBe(0);
    } finally {
      jest.useRealTimers();
    }
  });

  test('a token that Graph refuses is renewed once, and the send goes out once', async () => {
    const world = await createGraphWorld();
    world.graph.refuseTokensIssuedSoFar();

    await world.mailbox(mode).sendMessage(LUNCH);

    // The refused request was not accepted, so this is no second send (4.3).
    const [atSignIn, renewed] = world.microsoft.issued;
    expect(tokensOf(world)).toEqual([
      `Bearer ${atSignIn.accessToken}`,
      `Bearer ${renewed.accessToken}`,
    ]);
    expect(world.graph.sent).toHaveLength(1);
  });

  test('a second refusal ends the sign-in, and nothing was sent', async () => {
    const world = await createGraphWorld();
    world.graph.refusesEveryToken = true;

    const error = await failureOf(world.mailbox(mode).sendMessage(LUNCH));

    expectProviderError(error, 'REAUTH_REQUIRED');
    expect(world.graph.requests).toHaveLength(2);
    expect(world.graph.sent).toEqual([]);
    expect(world.accounts.rows()[0].status).toBe('reauth_required');
  });

  test('the repeat after a refusal is the only one: a 503 that follows ends the send', async () => {
    const world = await createGraphWorld();
    world.graph.answerNext(401, graphError('InvalidAuthenticationToken'));
    world.graph.answerNext(503, graphError('ServiceUnavailable'));
    jest.useFakeTimers();
    try {
      const error = await throughTheWaits(failureOf(world.mailbox(mode).sendMessage(LUNCH)));

      expectProviderError(error, 'PROVIDER_UNAVAILABLE');
      expect(world.graph.requests).toHaveLength(2);
      expect(world.graph.sent).toEqual([]);
    } finally {
      jest.useRealTimers();
    }
  });

  test('a renewal that fails ends the send: the token request is not tried again', async () => {
    const world = await createGraphWorld();
    world.graph.refuseTokensIssuedSoFar();
    world.microsoft.failNext(new TypeError('fetch failed'));
    jest.useFakeTimers();
    try {
      const error = await throughTheWaits(failureOf(world.mailbox(mode).sendMessage(LUNCH)));

      expectProviderError(error, 'PROVIDER_UNAVAILABLE');
      expect(world.graph.requests).toHaveLength(1);
      expect(world.graph.sent).toEqual([]);
      expect(world.accounts.rows()[0].status).toBe('active');
    } finally {
      jest.useRealTimers();
    }
  });

  test('an account that needs a new sign-in sends nothing, and asks Microsoft for nothing', async () => {
    const world = await createGraphWorld();
    const stored = await world.accounts.getTokens(world.accountId);
    expect(await world.accounts.markReauthRequired(world.accountId, stored?.updatedAt ?? '')).toBe(true);
    const sentToMicrosoft = world.microsoft.requests.length;

    const error = await failureOf(world.mailbox(mode).sendMessage(LUNCH));

    expectProviderError(error, 'REAUTH_REQUIRED');
    expect(world.graph.requests).toHaveLength(0);
    expect(world.microsoft.requests).toHaveLength(sentToMicrosoft);
  });
});
