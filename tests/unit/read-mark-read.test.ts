import { randomBytes } from 'node:crypto';

import type { MessageRow } from '../../src/db/messages';
import type { MessageSummary } from '../../src/types/message';
import {
  accountOf,
  addAccount,
  changeStoredCache,
  ENGINE_ORIGIN,
  fillMirror,
  signedIn,
  watched,
  watchedTokenCache,
} from '../helpers/api-world';
import type { ApiWorld } from '../helpers/api-world';
import { GRAPH_ERROR_TEXT, graphError } from '../helpers/fake-graph';
import type { GraphRequest, Interception } from '../helpers/fake-graph';
import { refusal } from '../helpers/fake-microsoft';
import { storeTestFolder, storeTestMessage } from '../helpers/mirror-store-suite';
import { openSealedTokenCache, sealTokenCache } from '../helpers/sealed-token-cache';
import { throughTheWaits } from '../helpers/sync-world';

// Mark as read (CONTRACT.md 4.4): `PATCH /api/v1/messages/{id}`. It sets the read state of one
// message in Outlook first and then in the mirror, so that the mirror never shows a state that
// Outlook does not have. The tests call the handler as its function file exports it (8.5).
// Microsoft is faked at the HTTP boundary (2.2).

const MESSAGES = '/api/v1/messages';
const ID = 'the-lunch';

const SUMMARY_KEYS = [
  'bccRecipients',
  'bodyPreview',
  'categories',
  'ccRecipients',
  'conversationId',
  'fetchedAt',
  'flagStatus',
  'from',
  'hasAttachments',
  'id',
  'importance',
  'inferenceClassification',
  'internetMessageId',
  'isRead',
  'lastModifiedDateTime',
  'parentFolderId',
  'receivedDateTime',
  'replyTo',
  'sender',
  'sentDateTime',
  'subject',
  'toRecipients',
  'webLink',
];

interface Failure {
  error: { code: string; message: string; details: Array<{ path: string; message: string }> };
}

interface Marked {
  data: MessageSummary;
  meta: Record<string, unknown>;
}

const pathOf = (id: string): string => `${MESSAGES}/${encodeURIComponent(id)}`;

const mark = (world: ApiWorld, jwt: string, id: string, body: unknown): Promise<Response> =>
  world.call(world.handlers.message, 'PATCH', pathOf(id), { jwt, body });

const failureOf = async (response: Response): Promise<Failure> => (await response.json()) as Failure;

/** The requests that changed something at Graph. */
const patches = (world: ApiWorld): GraphRequest[] =>
  world.graph.requests.filter((request) => request.method === 'PATCH');

const rowOf = (world: ApiWorld, id: string = ID): MessageRow | undefined =>
  world.mirror.messages.rows().find((row) => row.id === id);

/** A signed-in account whose Inbox holds one unread message. */
const withTheLunch = (options: Parameters<typeof signedIn>[0] = {}) =>
  signedIn(options, ({ graph }) => {
    graph.addMessage('inbox-id', { id: ID, subject: 'Lunch on Friday?', isRead: false });
  });

describe('PATCH /api/v1/messages/{id} (4.4)', () => {
  test('marks the message read in Outlook, then in the mirror, and returns it without its body (T5.1)', async () => {
    const { world, jwt } = await withTheLunch();
    expect(rowOf(world)?.is_read).toBe(false);

    const response = await mark(world, jwt, ID, { isRead: true });

    expect(response.status).toBe(200);
    expect(response.headers.get('content-type')).toBe('application/json; charset=utf-8');
    const body = (await response.json()) as Marked;
    expect(Object.keys(body).sort()).toEqual(['data', 'meta']);
    expect(body.meta).toEqual({});
    expect(Object.keys(body.data).sort()).toEqual(SUMMARY_KEYS);
    expect(body.data).toMatchObject({ id: ID, subject: 'Lunch on Friday?', isRead: true });
    // One request to Graph, and it is the one of 4.4.
    expect(patches(world)).toHaveLength(1);
    expect(patches(world)[0]).toMatchObject({
      method: 'PATCH',
      path: `/v1.0/me/messages/${ID}`,
      body: { isRead: true },
    });
    expect(world.graph.message(ID).isRead).toBe(true);
    expect(rowOf(world)?.is_read).toBe(true);
  });

  test('marks a message unread through the same path (A13)', async () => {
    const { world, jwt } = await signedIn({}, ({ graph }) => {
      graph.addMessage('archive-id', { id: ID, isRead: true });
    });
    expect(rowOf(world)?.is_read).toBe(true);

    const response = await mark(world, jwt, ID, { isRead: false });

    expect(response.status).toBe(200);
    expect(((await response.json()) as Marked).data.isRead).toBe(false);
    expect(patches(world)[0].body).toEqual({ isRead: false });
    expect(world.graph.message(ID).isRead).toBe(false);
    expect(rowOf(world)?.is_read).toBe(false);
  });

  // The two tests above mark a message in the Inbox and one in Archive. Every other synced
  // folder is one that the user created, at any depth (5.1).
  test.each([
    ['a top-level folder that the user created', 'projects'],
    ['a folder that the user created two levels below the Inbox', 'acme'],
  ])('marks a message in %s, as in any synced folder (5.1)', async (_where, folderId) => {
    const { world, jwt } = await signedIn({}, ({ graph }) => {
      graph.addFolder({ id: 'projects', displayName: 'Projects' });
      graph.addFolder({ id: 'clients', displayName: 'Clients', parentFolderId: 'inbox-id' });
      graph.addFolder({ id: 'acme', displayName: 'Acme', parentFolderId: 'clients' });
      graph.addMessage(folderId, { id: ID, isRead: false });
    });
    expect(rowOf(world)).toMatchObject({ parent_folder_id: folderId, is_read: false });

    const response = await mark(world, jwt, ID, { isRead: true });

    expect(response.status).toBe(200);
    expect(((await response.json()) as Marked).data).toMatchObject({
      id: ID,
      parentFolderId: folderId,
      isRead: true,
    });
    expect(patches(world)).toHaveLength(1);
    expect(world.graph.message(ID).isRead).toBe(true);
    expect(rowOf(world)).toMatchObject({ parent_folder_id: folderId, is_read: true });
  });

  test('is idempotent: a read message is marked read again', async () => {
    const { world, jwt } = await withTheLunch();

    const first = await mark(world, jwt, ID, { isRead: true });
    const second = await mark(world, jwt, ID, { isRead: true });

    expect([first.status, second.status]).toEqual([200, 200]);
    expect(((await second.json()) as Marked).data.isRead).toBe(true);
    expect(patches(world)).toHaveLength(2);
    expect(rowOf(world)?.is_read).toBe(true);
  });

  test('changes the read state of the row and nothing else of the message (T5.2)', async () => {
    const { world, jwt } = await withTheLunch();
    const before = { ...rowOf(world) };

    const response = await mark(world, jwt, ID, { isRead: true });

    const after = { ...rowOf(world) };
    // Graph has a later `lastModifiedDateTime` now. The row keeps its own until the
    // notification of this change brings the whole message.
    expect(world.graph.message(ID).lastModifiedDateTime).not.toBe(before.last_modified_date_time);
    expect(after).toEqual({ ...before, is_read: true, fetched_at: after.fetched_at });
    expect(((await response.json()) as Marked).data.lastModifiedDateTime).toBe(before.last_modified_date_time);
  });

  test('the row says when the request to Graph was sent (5.12)', async () => {
    const { world, jwt } = await withTheLunch();
    const earlier = rowOf(world)?.fetched_at ?? '';
    const start = Date.now();

    const response = await mark(world, jwt, ID, { isRead: true });

    const fetchedAt = Date.parse(rowOf(world)?.fetched_at ?? '');
    expect(fetchedAt).toBeGreaterThanOrEqual(start);
    expect(fetchedAt).toBeLessThanOrEqual(Date.now());
    expect(fetchedAt).toBeGreaterThanOrEqual(Date.parse(earlier));
    expect(((await response.json()) as Marked).data.fetchedAt).toBe(rowOf(world)?.fetched_at);
  });

  test('the id is percent-encoded in the path, here and at Graph (3.1)', async () => {
    const id = 'AQMk/AD+Aw=AT M0&?#é';
    const { world, jwt } = await signedIn({}, ({ graph }) => {
      graph.addMessage('inbox-id', { id });
    });

    const response = await mark(world, jwt, id, { isRead: true });

    expect(response.status).toBe(200);
    expect(((await response.json()) as Marked).data).toMatchObject({ id, isRead: true });
    expect(patches(world)[0].url).toContain(`/me/messages/${encodeURIComponent(id)}`);
    expect(world.graph.message(id).isRead).toBe(true);
  });

  test('the answer shows the state that the mirror holds, which is the one Graph confirmed', async () => {
    const { world, jwt } = await withTheLunch();
    // Graph answers with another state than the one it was asked for.
    world.graph.intercept((request) =>
      request.method === 'PATCH' ? { status: 200, body: { id: ID, isRead: false } } : undefined,
    );

    const response = await mark(world, jwt, ID, { isRead: true });

    expect(response.status).toBe(200);
    expect(((await response.json()) as Marked).data.isRead).toBe(false);
    expect(rowOf(world)?.is_read).toBe(false);
  });

  describe('400 VALIDATION_ERROR: the body is not exactly { "isRead": boolean }', () => {
    const cases: Array<[string, unknown, Array<{ path: string; message: string }>]> = [
      ['isRead is missing', {}, [{ path: 'isRead', message: 'is required' }]],
      ['isRead is text', { isRead: 'true' }, [{ path: 'isRead', message: 'must be a boolean' }]],
      ['isRead is a number', { isRead: 1 }, [{ path: 'isRead', message: 'must be a boolean' }]],
      ['isRead is null', { isRead: null }, [{ path: 'isRead', message: 'must be a boolean' }]],
      [
        'there is another property',
        { isRead: true, isFlagged: true },
        [{ path: 'isFlagged', message: 'is not a known property' }],
      ],
      [
        'isRead is wrong and there is another property',
        { isRead: 'yes', subject: 'Changed' },
        [
          { path: 'isRead', message: 'must be a boolean' },
          { path: 'subject', message: 'is not a known property' },
        ],
      ],
      ['the body is a list', [{ isRead: true }], [{ path: '', message: 'must be an object' }]],
      ['the body is a boolean', true, [{ path: '', message: 'must be an object' }]],
      ['the body is null', null, [{ path: '', message: 'must be an object' }]],
    ];

    test.each(cases)('when %s', async (_when, body, details) => {
      const asked: string[] = [];
      const { world, jwt } = await withTheLunch({ stores: watched(asked) });
      asked.length = 0;

      const response = await mark(world, jwt, ID, body);

      expect(response.status).toBe(400);
      expect(await failureOf(response)).toEqual({
        error: { code: 'VALIDATION_ERROR', message: 'The request is not valid.', details },
      });
      // Checked before any other work (3.1): the mirror is not read, and Graph is not asked.
      expect(asked).toEqual(['accounts.getTokens']);
      expect(patches(world)).toEqual([]);
      expect(rowOf(world)?.is_read).toBe(false);
    });

    test.each([
      ['is sent as text', { 'Content-Type': 'text/plain' }, '{"isRead":true}'],
      ['is sent as a form', { 'Content-Type': 'application/x-www-form-urlencoded' }, 'isRead=true'],
      ['is no JSON', { 'Content-Type': 'application/json' }, '{"isRead":tru'],
      ['is empty', { 'Content-Type': 'application/json' }, ''],
    ])('when the body %s', async (_what, headers, text) => {
      const { world, jwt } = await withTheLunch();

      const response = await world.handlers.message(
        new Request(`${ENGINE_ORIGIN}${pathOf(ID)}`, {
          method: 'PATCH',
          headers: { Authorization: `Bearer ${jwt}`, ...headers },
          body: text,
        }),
      );

      expect(response.status).toBe(400);
      expect((await failureOf(response)).error.code).toBe('VALIDATION_ERROR');
      expect(patches(world)).toEqual([]);
      expect(rowOf(world)?.is_read).toBe(false);
    });

    test('a body that is wrong is refused before the message is looked for', async () => {
      const { world, jwt } = await withTheLunch();

      const response = await mark(world, jwt, 'no-such-message', { isRead: 'true' });

      expect(response.status).toBe(400);
    });
  });

  describe('404 MESSAGE_NOT_FOUND', () => {
    const NOT_FOUND = {
      error: { code: 'MESSAGE_NOT_FOUND', message: 'The account has no message with this id.', details: [] },
    };

    test('for an id that the mirror does not hold: Graph is not asked for it', async () => {
      const { world, jwt } = await withTheLunch();

      const response = await mark(world, jwt, 'no-such-message', { isRead: true });

      expect(response.status).toBe(404);
      expect(await failureOf(response)).toEqual(NOT_FOUND);
      expect(patches(world)).toEqual([]);
    });

    test('for a message that Outlook holds in a folder that is not synced', async () => {
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        graph.addMessage('sentitems-id', { id: 'a-sent-mail' });
      });

      const response = await mark(world, jwt, 'a-sent-mail', { isRead: true });

      expect(response.status).toBe(404);
      expect(await failureOf(response)).toEqual(NOT_FOUND);
      expect(patches(world)).toEqual([]);
      expect(world.graph.message('a-sent-mail').isRead).toBe(false);
    });

    test('for a message of another account, which stays as it is (C-4)', async () => {
      const { world, jwt } = await withTheLunch();
      const other = await addAccount(world);
      await fillMirror(world, other, [storeTestFolder('their-folder')], [
        storeTestMessage('their-mail', { parentFolderId: 'their-folder', isRead: false }),
      ]);

      const asMe = await mark(world, jwt, 'their-mail', { isRead: true });
      const asThem = await mark(world, world.jwtFor(other), ID, { isRead: true });

      expect(asMe.status).toBe(404);
      expect(await failureOf(asMe)).toEqual(NOT_FOUND);
      expect(asThem.status).toBe(404);
      expect(patches(world)).toEqual([]);
      expect(rowOf(world, 'their-mail')?.is_read).toBe(false);
      expect(rowOf(world)?.is_read).toBe(false);
    });

    test.each([
      ['an id that cannot be decoded', `${MESSAGES}/%E0%A4%A`],
      ['the path of the function itself (8.5)', `${MESSAGES}/item`],
      ['an id longer than any id', `${MESSAGES}/${'A'.repeat(1_025)}`],
      ['an id that holds a NUL', `${MESSAGES}/the%00lunch`],
    ])('for %s', async (_what, path) => {
      const { world, jwt } = await withTheLunch();

      const response = await world.call(world.handlers.message, 'PATCH', path, { jwt, body: { isRead: true } });

      expect(response.status).toBe(404);
      expect(await failureOf(response)).toEqual(NOT_FOUND);
      expect(patches(world)).toEqual([]);
    });

    test('when Graph no longer has the message: the row is removed', async () => {
      const { world, jwt } = await withTheLunch();
      // Deleted in Outlook, and no notification has said so yet.
      world.graph.removeMessage(ID);
      expect(rowOf(world)).toBeDefined();

      const response = await mark(world, jwt, ID, { isRead: true });

      expect(response.status).toBe(404);
      expect(await failureOf(response)).toEqual(NOT_FOUND);
      expect(patches(world)).toHaveLength(1);
      expect(rowOf(world)).toBeUndefined();
    });

    test('when the message left the mirror while Graph was asked', async () => {
      const { world, jwt, accountId } = await withTheLunch();
      world.graph.intercept((request) => {
        if (request.method === 'PATCH') {
          // The row is deleted for a reason that is later than this request.
          void world.mirror.messages.remove(accountId, ID, new Date(Date.now() + 60_000).toISOString());
        }
        return undefined;
      });

      const response = await mark(world, jwt, ID, { isRead: true });

      expect(response.status).toBe(404);
      expect(await failureOf(response)).toEqual(NOT_FOUND);
      // The request never creates a row.
      expect(rowOf(world)).toBeUndefined();
    });
  });

  test('a path with a segment more is 404 NOT_FOUND, and changes nothing', async () => {
    const { world, jwt } = await withTheLunch();

    const response = await world.call(world.handlers.message, 'PATCH', `${MESSAGES}/${ID}/read`, {
      jwt,
      body: { isRead: true },
    });

    expect(response.status).toBe(404);
    expect(await failureOf(response)).toEqual({
      error: { code: 'NOT_FOUND', message: 'No such route.', details: [] },
    });
    expect(patches(world)).toEqual([]);
  });

  describe('a failure at Graph leaves the row as it was (3.4)', () => {
    const cases: Array<[string, number, string, number, string]> = [
      ['400', 400, 'ErrorInvalidRequest', 400, 'PROVIDER_REJECTED'],
      ['403 (T6.4)', 403, 'ErrorAccessDenied', 403, 'PROVIDER_FORBIDDEN'],
      ['404 with MailboxNotEnabledForRESTAPI', 404, 'MailboxNotEnabledForRESTAPI', 403, 'MAILBOX_NOT_AVAILABLE'],
      ['404 with MailboxNotSupportedForRESTAPI', 404, 'MailboxNotSupportedForRESTAPI', 403, 'MAILBOX_NOT_AVAILABLE'],
      // The table of 4.4 leaves this status out. The table of 3.4 has it, and decides.
      ['413', 413, 'RequestEntityTooLarge', 413, 'PAYLOAD_TOO_LARGE'],
      ['429', 429, 'ApplicationThrottled', 429, 'RATE_LIMITED'],
      ['500', 500, 'InternalServerError', 502, 'PROVIDER_UNAVAILABLE'],
      ['503', 503, 'ServiceUnavailable', 502, 'PROVIDER_UNAVAILABLE'],
      ['409, a status that the table of 3.4 does not list', 409, 'ErrorIrresolvableConflict', 502, 'PROVIDER_UNAVAILABLE'],
    ];

    test.each(cases)('Graph answers %s', async (_what, graphStatus, graphCode, status, code) => {
      const { world, jwt } = await withTheLunch();
      const before = { ...rowOf(world) };
      world.graph.answerNext(graphStatus, graphError(graphCode));

      const response = await mark(world, jwt, ID, { isRead: true });

      expect(response.status).toBe(status);
      const text = await response.text();
      expect((JSON.parse(text) as Failure).error).toMatchObject({ code, details: [] });
      // Nothing of Graph's own words reaches the UI (3.1).
      expect(text).not.toContain(GRAPH_ERROR_TEXT);
      expect(text).not.toContain(graphCode);
      // A call from the UI is not repeated (3.4), and the mirror shows what Outlook has.
      expect(patches(world)).toHaveLength(1);
      expect({ ...rowOf(world) }).toEqual(before);
    });

    // Graph documents `200` with the message (4.4). An answer that brings no message, or one
    // whose read state cannot be read, does not say which state Outlook holds now: it is an
    // answer that the contract does not cover (3.5), and the row is not written from it.
    test.each<[string, number, unknown]>([
      ['204, and so no message', 204, undefined],
      ['200 with a page that is no JSON', 200, '<html>Fine</html>'],
      ['200 with a message that has no read state', 200, { id: ID }],
    ])('Graph answers %s: 502 PROVIDER_UNAVAILABLE', async (_what, graphStatus, body) => {
      const { world, jwt } = await withTheLunch();
      const before = { ...rowOf(world) };
      world.graph.answerNext(graphStatus, body);

      const response = await mark(world, jwt, ID, { isRead: true });

      expect(response.status).toBe(502);
      expect((await failureOf(response)).error).toMatchObject({ code: 'PROVIDER_UNAVAILABLE', details: [] });
      expect(patches(world)).toHaveLength(1);
      expect({ ...rowOf(world) }).toEqual(before);
    });

    test('a 429 brings the Retry-After of Graph', async () => {
      const { world, jwt } = await withTheLunch();
      world.graph.answerNext(429, graphError('ApplicationThrottled'), { 'retry-after': '30' });

      const response = await mark(world, jwt, ID, { isRead: true });

      expect(response.status).toBe(429);
      expect(response.headers.get('retry-after')).toBe('30');
    });

    test('Graph cannot be reached: 502 PROVIDER_UNAVAILABLE', async () => {
      const { world, jwt } = await withTheLunch();
      world.graph.failNext(new TypeError('fetch failed'));

      const response = await mark(world, jwt, ID, { isRead: true });

      expect(response.status).toBe(502);
      expect((await failureOf(response)).error.code).toBe('PROVIDER_UNAVAILABLE');
      expect(rowOf(world)?.is_read).toBe(false);
    });

    test('Graph does not answer in 10 seconds: 504 PROVIDER_TIMEOUT, after one request', async () => {
      const { world, jwt } = await withTheLunch();
      world.graph.hangNext();
      jest.useFakeTimers();
      try {
        const response = await throughTheWaits(mark(world, jwt, ID, { isRead: true }));

        expect(response.status).toBe(504);
        expect((await failureOf(response)).error.code).toBe('PROVIDER_TIMEOUT');
        expect(patches(world)).toHaveLength(1);
        expect(rowOf(world)?.is_read).toBe(false);
      } finally {
        jest.useRealTimers();
      }
    });

    test('the failure is logged with Graph\'s code, and without its words (3.7)', async () => {
      const { world, jwt } = await withTheLunch();
      world.graph.answerNext(403, graphError('ErrorAccessDenied'));

      await mark(world, jwt, ID, { isRead: true });

      expect(world.logged).toHaveLength(1);
      expect(world.logged[0]).toMatchObject({
        level: 'warn',
        event: 'provider-failed',
        fields: { failure: 'PROVIDER_FORBIDDEN', providerCode: 'ErrorAccessDenied' },
      });
      expect(JSON.stringify(world.logged)).not.toContain(GRAPH_ERROR_TEXT);
    });
  });

  describe('a token that Graph refuses (3.3)', () => {
    test('is renewed once, and the message is marked', async () => {
      const { world, jwt } = await withTheLunch();
      world.graph.refuseTokensIssuedSoFar();

      const response = await mark(world, jwt, ID, { isRead: true });

      expect(response.status).toBe(200);
      expect(patches(world)).toHaveLength(2);
      expect(rowOf(world)?.is_read).toBe(true);
    });

    test('a second refusal is 401 REAUTH_REQUIRED, and the account needs a new sign-in from then on', async () => {
      const { world, jwt, accountId } = await withTheLunch();
      world.graph.refusesEveryToken = true;

      const response = await mark(world, jwt, ID, { isRead: true });

      expect(response.status).toBe(401);
      expect((await failureOf(response)).error).toMatchObject({ code: 'REAUTH_REQUIRED', details: [] });
      expect(rowOf(world)?.is_read).toBe(false);
      expect(world.accounts.rows().find((row) => row.id === accountId)?.status).toBe('reauth_required');

      // The JWT check answers the next request, in the same words, and Graph is not asked.
      const sent = world.graph.requests.length;
      const next = await mark(world, jwt, ID, { isRead: true });
      expect(next.status).toBe(401);
      expect((await failureOf(next)).error.code).toBe('REAUTH_REQUIRED');
      expect(world.graph.requests).toHaveLength(sent);
    });
  });

  // What a refresh of the tokens can end in (3.3), seen from the endpoint. In each test Graph
  // refuses the tokens it has issued so far, so the message cannot be marked without new ones
  // from Microsoft.
  describe('an account whose grant has ended (3.3)', () => {
    type Arrange = (world: ApiWorld, accountId: string) => void | Promise<void>;

    test.each<[string, Arrange]>([
      ['Microsoft refuses the refresh token with invalid_grant', (world) => world.microsoft.revokeGrant()],
      [
        'Microsoft answers interaction_required',
        (world) =>
          world.microsoft.answerNext(
            400,
            refusal('interaction_required', 50076, 'You must use multi-factor authentication.'),
          ),
      ],
      [
        'the stored cache holds no account',
        (world, accountId) =>
          changeStoredCache(world, accountId, (cache) => {
            cache.Account = {};
          }),
      ],
      [
        'the stored cache holds no refresh token',
        (world, accountId) =>
          changeStoredCache(world, accountId, (cache) => {
            cache.RefreshToken = {};
          }),
      ],
    ])('%s: 401 REAUTH_REQUIRED, and the account is marked and loses its tokens (T6.3)', async (_what, arrange) => {
      const { world, jwt, accountId } = await withTheLunch();
      const row = { ...rowOf(world) };
      await arrange(world, accountId);
      world.graph.refuseTokensIssuedSoFar();

      const response = await mark(world, jwt, ID, { isRead: true });

      expect(response.status).toBe(401);
      expect((await failureOf(response)).error).toMatchObject({ code: 'REAUTH_REQUIRED', details: [] });
      expect(accountOf(world, accountId)).toMatchObject({
        status: 'reauth_required',
        token_cache_ciphertext: null,
      });
      // The message was marked nowhere: not in Outlook, and not in the mirror.
      expect(world.graph.message(ID).isRead).toBe(false);
      expect({ ...rowOf(world) }).toEqual(row);
    });
  });

  describe('a token request that fails for another reason (3.3, 3.5)', () => {
    test.each<[string, (world: ApiWorld) => void]>([
      [
        'Microsoft refuses the client with invalid_client',
        (world) =>
          world.microsoft.answerNext(401, refusal('invalid_client', 7000215, 'Invalid client secret provided.')),
      ],
      [
        'Microsoft answers 503',
        (world) =>
          world.microsoft.answerNext(
            503,
            refusal('temporarily_unavailable', 90033, 'A transient error has occurred.'),
          ),
      ],
      ['Microsoft cannot be reached', (world) => world.microsoft.failNext(new TypeError('fetch failed'))],
      [
        'Microsoft answers with a page, which is no token response',
        (world) => world.microsoft.answerNext(200, '<html>Sign in to your account</html>'),
      ],
      [
        'Microsoft answers with JSON that holds no token',
        (world) => world.microsoft.answerNext(200, {}),
      ],
    ])('%s: 502 PROVIDER_UNAVAILABLE, and the account and the row stay as they were (T6.5)', async (_what, arrange) => {
      const { world, jwt, accountId } = await withTheLunch();
      const account = accountOf(world, accountId);
      const row = { ...rowOf(world) };
      const askedOfMicrosoft = world.microsoft.requests.length;
      world.graph.refuseTokensIssuedSoFar();
      arrange(world);

      const response = await mark(world, jwt, ID, { isRead: true });

      expect(response.status).toBe(502);
      expect((await failureOf(response)).error).toMatchObject({ code: 'PROVIDER_UNAVAILABLE', details: [] });
      expect(accountOf(world, accountId)).toEqual(account);
      expect({ ...rowOf(world) }).toEqual(row);
      // A call from the UI is not repeated (3.4): Microsoft was asked once, and Graph was asked
      // once, with the token that it refused.
      expect(world.microsoft.requests).toHaveLength(askedOfMicrosoft + 1);
      expect(patches(world)).toHaveLength(1);
      expect(world.graph.message(ID).isRead).toBe(false);
    });

    // The silence of Graph is a 504 (the test of the 10 seconds above). The silence of Microsoft
    // is not: 3.5 has PROVIDER_TIMEOUT for Graph alone.
    test('Microsoft does not answer within 10 seconds: 502 PROVIDER_UNAVAILABLE, and not 504', async () => {
      const { world, jwt, accountId } = await withTheLunch();
      const account = accountOf(world, accountId);
      const row = { ...rowOf(world) };
      const askedOfMicrosoft = world.microsoft.requests.length;
      world.graph.refuseTokensIssuedSoFar();
      world.microsoft.hangNext();
      jest.useFakeTimers();
      try {
        const response = await throughTheWaits(mark(world, jwt, ID, { isRead: true }));

        expect(response.status).toBe(502);
        expect((await failureOf(response)).error).toMatchObject({ code: 'PROVIDER_UNAVAILABLE', details: [] });
        expect(accountOf(world, accountId)).toEqual(account);
        expect({ ...rowOf(world) }).toEqual(row);
        expect(world.microsoft.requests).toHaveLength(askedOfMicrosoft + 1);
        expect(patches(world)).toHaveLength(1);
        expect(jest.getTimerCount()).toBe(0);
      } finally {
        jest.useRealTimers();
      }
    });
  });

  describe('a token cache that the engine cannot use is 500 INTERNAL_ERROR (3.3)', () => {
    const INTERNAL_ERROR = {
      code: 'INTERNAL_ERROR',
      message: 'The engine could not handle the request.',
      details: [],
    };

    test.each<[string, (plaintext: string, accountId: string) => string]>([
      [
        // As every stored cache is, once ENCRYPTION_KEY has been changed.
        'was sealed with another key',
        (plaintext, accountId) => sealTokenCache(plaintext, accountId, randomBytes(32).toString('base64')),
      ],
      // The cache as MSAL writes it, which the store never holds as it is (3.3).
      ['is not sealed', (plaintext) => plaintext],
    ])('a stored cache that %s: the account is left as it was, and nobody is asked', async (_what, spoil) => {
      const { world, jwt, accountId } = await withTheLunch();
      const { token_cache_ciphertext: sealed, granted_scopes: grantedScopes } = accountOf(world, accountId);
      const plaintext = openSealedTokenCache(sealed ?? '', accountId, world.env.ENCRYPTION_KEY ?? '');
      await world.accounts.updateAccountTokens(accountId, {
        tokenCacheCiphertext: spoil(plaintext, accountId),
        grantedScopes,
      });
      const account = accountOf(world, accountId);
      const row = { ...rowOf(world) };
      const askedOfMicrosoft = world.microsoft.requests.length;

      const response = await mark(world, jwt, ID, { isRead: true });

      expect(response.status).toBe(500);
      expect((await failureOf(response)).error).toEqual(INTERNAL_ERROR);
      expect(accountOf(world, accountId)).toEqual(account);
      expect(patches(world)).toEqual([]);
      expect(world.microsoft.requests).toHaveLength(askedOfMicrosoft);
      expect({ ...rowOf(world) }).toEqual(row);
    });

    test('a stored cache that cannot be read once the JWT check has passed: the account is left as it was', async () => {
      let readsThatWork = Number.POSITIVE_INFINITY;
      const { world, jwt, accountId } = await withTheLunch({
        stores: (stores) => ({
          ...stores,
          accounts: {
            ...stores.accounts,
            getTokens: async (id) => {
              if (readsThatWork === 0) {
                throw new Error('The store could not be read.');
              }
              readsThatWork -= 1;
              return stores.accounts.getTokens(id);
            },
          },
        }),
      });
      const account = accountOf(world, accountId);
      const row = { ...rowOf(world) };
      // The JWT check reads the account (3.2), and that read works. The next one is the token
      // layer's, for the stored cache.
      readsThatWork = 1;

      const response = await mark(world, jwt, ID, { isRead: true });

      expect(response.status).toBe(500);
      expect((await failureOf(response)).error).toEqual(INTERNAL_ERROR);
      // The failure that was answered is the one of the read after the JWT check.
      expect(world.logged).toEqual([
        {
          level: 'error',
          event: 'request-failed',
          fields: { failure: 'Error', message: 'The store could not be read.' },
        },
      ]);
      expect(accountOf(world, accountId)).toEqual(account);
      expect(patches(world)).toEqual([]);
      expect({ ...rowOf(world) }).toEqual(row);
    });

    test('new tokens that cannot be saved: the account is left as it was, and Graph is not asked with them (T1.4)', async () => {
      let savesFail = false;
      const { world, jwt, accountId } = await withTheLunch({
        stores: (stores) => ({
          ...stores,
          accounts: {
            ...stores.accounts,
            updateAccountTokens: async (id, tokens) => {
              if (savesFail) {
                throw new Error('The store could not be written.');
              }
              return stores.accounts.updateAccountTokens(id, tokens);
            },
          },
        }),
      });
      const account = accountOf(world, accountId);
      const row = { ...rowOf(world) };
      const issuedBefore = world.microsoft.issued.length;
      world.graph.refuseTokensIssuedSoFar();
      savesFail = true;

      const response = await mark(world, jwt, ID, { isRead: true });

      expect(response.status).toBe(500);
      expect((await failureOf(response)).error).toEqual(INTERNAL_ERROR);
      // Microsoft issued new tokens, and the store does not hold them.
      expect(world.microsoft.issued).toHaveLength(issuedBefore + 1);
      expect(accountOf(world, accountId)).toEqual(account);
      // Graph was asked once, with the token that it refused. The request that would have
      // carried the new token was not sent.
      expect(patches(world)).toHaveLength(1);
      expect(world.graph.requests.map((request) => request.headers.authorization)).not.toContain(
        `Bearer ${world.microsoft.issued[issuedBefore].accessToken}`,
      );
      expect(world.graph.message(ID).isRead).toBe(false);
      expect({ ...rowOf(world) }).toEqual(row);
    });
  });

  describe('the write rule (5.12)', () => {
    test('a copy of the message that was requested later is not written over', async () => {
      const { world, jwt, accountId } = await withTheLunch();
      const later = new Date(Date.now() + 60_000).toISOString();
      world.graph.intercept((request) => {
        if (request.method === 'PATCH') {
          // While Graph is asked, a notification brings a newer copy, which says "unread".
          void world.mirror.messages.upsert(accountId, [
            storeTestMessage(ID, { parentFolderId: 'inbox-id', subject: 'The newer copy', isRead: false, fetchedAt: later }),
          ]);
        }
        return undefined;
      });

      const response = await mark(world, jwt, ID, { isRead: true });

      // The answer is the stored message, which is the newer copy.
      expect(response.status).toBe(200);
      expect(((await response.json()) as Marked).data).toMatchObject({
        subject: 'The newer copy',
        isRead: false,
        fetchedAt: later,
      });
      expect(rowOf(world)).toMatchObject({ subject: 'The newer copy', is_read: false, fetched_at: later });
    });

    // The moment that counts is the one at which the engine sent its request to Graph, and not
    // the one at which the answer came. A copy that a notification brought in between was
    // requested later than the request of this endpoint, so it is the newer one of the two.
    describe('a copy that arrives between the request to Graph and its answer', () => {
      const untilAfter = async (moment: number): Promise<void> => {
        while (Date.now() <= moment) {
          await new Promise((resolve) => {
            setTimeout(resolve, 2);
          });
        }
      };

      /**
       * Stores a newer copy of the message while Graph is asked to mark it, and then answers
       * as told (`undefined` lets Graph answer for itself). The clock gets on before the copy is
       * stored and again after it, so that three moments differ: the request was sent, then the
       * copy was fetched, then the answer came.
       */
      const aCopyArrivesWhileGraphIsAsked = (
        world: ApiWorld,
        accountId: string,
        answer: Interception,
      ): { fetchedAt: () => string } => {
        let fetchedAt = '';
        world.graph.intercept(async (request) => {
          if (request.method !== 'PATCH') {
            return undefined;
          }
          // The request was sent no later than now.
          await untilAfter(Date.now());
          fetchedAt = new Date().toISOString();
          await world.mirror.messages.upsert(accountId, [
            storeTestMessage(ID, { parentFolderId: 'inbox-id', subject: 'The newer copy', isRead: false, fetchedAt }),
          ]);
          await untilAfter(Date.parse(fetchedAt));
          return answer;
        });
        return { fetchedAt: () => fetchedAt };
      };

      test('is not written over, although Graph answered after it was fetched', async () => {
        const { world, jwt, accountId } = await withTheLunch();
        const copy = aCopyArrivesWhileGraphIsAsked(world, accountId, undefined);

        const response = await mark(world, jwt, ID, { isRead: true });

        // Graph did what it was asked.
        expect(patches(world)).toHaveLength(1);
        expect(world.graph.message(ID).isRead).toBe(true);
        // The row is the copy that was requested later, to the letter.
        expect(copy.fetchedAt()).not.toBe('');
        expect(rowOf(world)).toMatchObject({
          subject: 'The newer copy',
          is_read: false,
          fetched_at: copy.fetchedAt(),
        });
        expect(response.status).toBe(200);
        expect(((await response.json()) as Marked).data).toMatchObject({
          subject: 'The newer copy',
          isRead: false,
          fetchedAt: copy.fetchedAt(),
        });
      });

      test('is not removed, although Graph answered after it was fetched that the message is gone', async () => {
        const { world, jwt, accountId } = await withTheLunch();
        const copy = aCopyArrivesWhileGraphIsAsked(world, accountId, {
          status: 404,
          body: graphError('ErrorItemNotFound'),
        });

        const response = await mark(world, jwt, ID, { isRead: true });

        // The answer is the one of Graph to this request (4.4).
        expect(response.status).toBe(404);
        expect((await failureOf(response)).error.code).toBe('MESSAGE_NOT_FOUND');
        // A removal that rests on an older answer deletes no newer copy.
        expect(copy.fetchedAt()).not.toBe('');
        expect(rowOf(world)).toMatchObject({
          subject: 'The newer copy',
          is_read: false,
          fetched_at: copy.fetchedAt(),
        });
      });
    });
  });

  test('asks the mirror for the message, then Graph, then writes the row', async () => {
    const asked: string[] = [];
    const { world, jwt } = await withTheLunch({ stores: watched(asked) });
    asked.length = 0;
    world.graph.intercept((request) => {
      if (request.method === 'PATCH') {
        asked.push('graph.PATCH');
      }
      return undefined;
    });

    await mark(world, jwt, ID, { isRead: true });

    // The token layer reads the account for its tokens before the request goes out.
    expect(asked.filter((name) => !name.startsWith('accounts.'))).toEqual([
      'messages.holds',
      'graph.PATCH',
      'messages.setRead',
    ]);
  });

  // A request from the UI is one unit of work (3.3): its MSAL object opens the stored cache
  // once, and no MSAL object is kept for the request that follows.
  test('opens the stored token cache once for a request, and once more for the next: each is a unit of work of its own (3.3)', async () => {
    const opened: string[] = [];
    const { world, jwt, accountId } = await withTheLunch({ stores: watchedTokenCache(opened) });
    opened.length = 0;

    const first = await mark(world, jwt, ID, { isRead: true });

    expect(first.status).toBe(200);
    expect(opened).toEqual([accountId]);

    const second = await mark(world, jwt, ID, { isRead: false });

    // The second request reached Graph with tokens that it had opened itself.
    expect(second.status).toBe(200);
    expect(patches(world)).toHaveLength(2);
    expect(opened).toEqual([accountId, accountId]);
  });

  // The engine makes a mailbox for a send and for the work after a delivery as well. None is kept
  // for the next one (3.3): when the grant has ended and the user has signed in again, it would go
  // on with the tokens that Microsoft refuses.
  test('after a new sign-in a send and a delivery work with the tokens of that sign-in', async () => {
    const { world, jwt } = await withTheLunch();
    const send = (): Promise<Response> =>
      world.call(world.handlers.messages, 'POST', MESSAGES, {
        jwt,
        body: {
          subject: 'Dinner?',
          body: { contentType: 'text', content: 'At eight.' },
          toRecipients: [{ address: 'kim@example.com' }],
        },
      });
    const deliver = async (id: string): Promise<MessageRow | undefined> => {
      world.graph.addMessage('inbox-id', { id });
      await world.call(world.handlers.webhook, 'POST', '/webhook/graph', {
        body: { value: [world.graph.notification(id, 'created')] },
      });
      await world.settled();
      return rowOf(world, id);
    };
    expect((await send()).status).toBe(202);
    expect(await deliver('before')).toBeDefined();
    world.microsoft.revokeGrant();
    world.graph.refuseTokensIssuedSoFar();
    expect((await send()).status).toBe(401);

    await world.signIn();
    await world.settled();

    expect((await send()).status).toBe(202);
    expect(await deliver('after')).toBeDefined();
  });

  test('a store that fails is answered 500 INTERNAL_ERROR, and Graph is not asked', async () => {
    const { world, jwt } = await withTheLunch({
      stores: (stores) => ({
        ...stores,
        messages: {
          ...stores.messages,
          holds: async () => {
            throw new Error('The store could not be read.');
          },
        },
      }),
    });

    const response = await mark(world, jwt, ID, { isRead: true });

    expect(response.status).toBe(500);
    expect((await failureOf(response)).error).toEqual({
      code: 'INTERNAL_ERROR',
      message: 'The engine could not handle the request.',
      details: [],
    });
    expect(patches(world)).toEqual([]);
  });

  // The UI need not wait for one answer before it asks for the next change, and one instance of a
  // function can serve both.
  test('two messages that are marked at the same moment each get the state that was asked for them', async () => {
    const { world, jwt } = await signedIn({}, ({ graph }) => {
      graph.addMessage('inbox-id', { id: 'to-read', isRead: false });
      graph.addMessage('inbox-id', { id: 'to-unread', isRead: true });
    });

    const responses = await Promise.all([
      mark(world, jwt, 'to-read', { isRead: true }),
      mark(world, jwt, 'to-unread', { isRead: false }),
    ]);

    expect(responses.map((response) => response.status)).toEqual([200, 200]);
    const [read, unread] = await Promise.all(
      responses.map(async (response) => ((await response.json()) as Marked).data),
    );
    expect(read).toMatchObject({ id: 'to-read', isRead: true });
    expect(unread).toMatchObject({ id: 'to-unread', isRead: false });
    expect(world.graph.message('to-read').isRead).toBe(true);
    expect(world.graph.message('to-unread').isRead).toBe(false);
    expect(rowOf(world, 'to-read')?.is_read).toBe(true);
    expect(rowOf(world, 'to-unread')?.is_read).toBe(false);
  });

  // The two writes that follow Graph's answer (4.4). Outlook has done by then what it was asked,
  // or has said that the message is gone. "A store failure" is INTERNAL_ERROR (3.5), here too.
  test('a store that fails at the new read state is answered 500 INTERNAL_ERROR, and the log says why', async () => {
    const { world, jwt } = await withTheLunch({
      stores: (stores) => ({
        ...stores,
        messages: {
          ...stores.messages,
          setRead: async () => {
            throw new Error('The store could not be written.');
          },
        },
      }),
    });

    const response = await mark(world, jwt, ID, { isRead: true });

    expect(response.status).toBe(500);
    expect((await failureOf(response)).error).toEqual({
      code: 'INTERNAL_ERROR',
      message: expect.any(String),
      details: [],
    });
    expect(patches(world)).toHaveLength(1);
    expect(world.logged).toEqual([
      {
        level: 'error',
        event: 'request-failed',
        fields: { failure: 'Error', message: 'The store could not be written.' },
      },
    ]);
  });

  // The contract does not say whether the row goes before the answer or in work that `waitUntil`
  // keeps alive after it. In both cases somebody has to learn that it could not be removed.
  test('a store that fails at the removal of a message that Outlook no longer has is in the log', async () => {
    const { world, jwt } = await withTheLunch({
      stores: (stores) => ({
        ...stores,
        messages: {
          ...stores.messages,
          remove: async () => {
            throw new Error('The row could not be removed.');
          },
        },
      }),
    });
    world.graph.removeMessage(ID);

    await mark(world, jwt, ID, { isRead: true });
    await world.settled();

    expect(world.logged).toEqual([
      {
        level: 'error',
        event: expect.any(String),
        fields: expect.objectContaining({ message: 'The row could not be removed.' }),
      },
    ]);
  });

  // The store in memory has done its work before anybody waits for it. A database takes a moment,
  // and what a function has not waited for by its answer, and has not given to `waitUntil`, may
  // never be done (8.5).
  test('a message that is gone from Outlook has left the mirror when the work of the request is over', async () => {
    const { world, jwt } = await withTheLunch({
      stores: (stores) => ({
        ...stores,
        messages: {
          ...stores.messages,
          remove: async (accountId, messageId, requestedAt) => {
            // Turns of the event loop and no time: far more than an answer needs to be made and read.
            for (let turn = 0; turn < 50; turn += 1) {
              await new Promise<void>((resolve) => {
                setImmediate(resolve);
              });
            }
            await stores.messages.remove(accountId, messageId, requestedAt);
          },
        },
      }),
    });
    world.graph.removeMessage(ID);

    const response = await mark(world, jwt, ID, { isRead: true });
    await world.settled();

    expect(rowOf(world)).toBeUndefined();
    expect(response.status).toBe(404);
    expect((await failureOf(response)).error.code).toBe('MESSAGE_NOT_FOUND');
  });

  test('without a JWT the answer is 401 UNAUTHENTICATED, and nothing is changed', async () => {
    const { world } = await withTheLunch();

    const response = await world.call(world.handlers.message, 'PATCH', pathOf(ID), { body: { isRead: true } });

    expect(response.status).toBe(401);
    expect((await failureOf(response)).error.code).toBe('UNAUTHENTICATED');
    expect(patches(world)).toEqual([]);
    expect(rowOf(world)?.is_read).toBe(false);
  });
});
