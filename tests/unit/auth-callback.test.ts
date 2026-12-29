import crypto, { createHash, createHmac, randomBytes } from 'node:crypto';

import { createCallbackHandler } from '../../src/auth/callback';
import type { Stores } from '../../src/handlers';
import {
  CALLBACK_PATH,
  claimsOf,
  cookieOf,
  createApiWorld,
  fragmentOf,
  TEST_FRONTEND_URL,
} from '../helpers/api-world';
import type { ApiWorld, ApiWorldOptions } from '../helpers/api-world';
import { GRAPH_ERROR_TEXT, graphError } from '../helpers/fake-graph';
import type { GraphRequest } from '../helpers/fake-graph';
import {
  refusal,
  SCOPES_AS_SHORT_NAMES,
  SCOPES_AS_URLS,
  TOKEN_ENDPOINT,
} from '../helpers/fake-microsoft';
import { openSealedTokenCache } from '../helpers/sealed-token-cache';
import { addMail } from '../helpers/sync-world';
import { TEST_REDIRECT_URI, TEST_WEBHOOK_URL } from '../helpers/test-env';

// The callback (CONTRACT.md 4.1): `GET /api/v1/auth/microsoft/callback`. Microsoft sends the
// browser here after the user has signed in. The callback checks that the browser is the one
// that started the attempt, redeems the code, stores the account, prepares the mailbox, and
// sends the browser on to the UI with a JWT, or with the code of what went wrong.

const INBOX_MESSAGES = '/v1.0/me/mailFolders/inbox-id/messages';
const ARCHIVE_MESSAGES = '/v1.0/me/mailFolders/archive-id/messages';
const FOLDER_CHANGES = '/v1.0/me/mailFolders/delta';
const SUBSCRIPTIONS = '/v1.0/subscriptions';

const refused = { status: 403, body: graphError('ErrorAccessDenied') };

/** One sign-in attempt, up to the moment Microsoft sends the browser back. */
interface Attempt {
  /** The cookie as the browser holds it. */
  cookie: string;
  /** What Microsoft sends back in the query. */
  code: string;
  state: string;
  /** The query of the address the login route sent the browser to. */
  sent: URLSearchParams;
}

async function begin(world: ApiWorld): Promise<Attempt> {
  const started = await world.login();
  const location = started.headers.get('location') ?? '';
  const { code, state } = world.microsoft.authorize(location);
  return { cookie: cookieOf(started), code, state: state ?? '', sent: new URL(location).searchParams };
}

/** The callback, called as the browser calls it for this attempt. */
const finish = (world: ApiWorld, attempt: Attempt): Promise<Response> =>
  world.callback({ code: attempt.code, state: attempt.state }, attempt.cookie);

/** What every redirect of the callback has to be, whatever it carries. */
function expectRedirect(response: Response): void {
  expect(response.status).toBe(302);
  expect(response.headers.get('cache-control')).toBe('no-store');
  expect(response.headers.get('location')?.startsWith(`${TEST_FRONTEND_URL}#`)).toBe(true);
  // The sign-in cookie is cleared, under the path it was set for.
  const cookies = response.headers.getSetCookie();
  expect(cookies).toHaveLength(1);
  expect(cookies[0].split('; ').map((part) => part.toLowerCase()).sort()).toEqual([
    'httponly',
    'max-age=0',
    'path=/api/v1/auth/microsoft',
    'samesite=lax',
    'vm_oauth=',
  ]);
}

/** A redirect that reports an error: the code in the fragment, and no JWT (T6.1). */
function expectError(response: Response, code: string): void {
  expectRedirect(response);
  expect(response.headers.get('location')).toBe(`${TEST_FRONTEND_URL}#error=${code}`);
  expect(fragmentOf(response).has('token')).toBe(false);
}

const isCreation = (request: GraphRequest): boolean =>
  request.method === 'POST' && request.path === SUBSCRIPTIONS;

const accountRow = (world: ApiWorld) => {
  const [row] = world.accounts.rows();
  if (row === undefined) {
    throw new Error('No account is stored.');
  }
  return row;
};

const stateRow = (world: ApiWorld) => {
  const [row] = world.mirror.syncStates.rows();
  if (row === undefined) {
    throw new Error('No sync state is stored.');
  }
  return row;
};

const folderRow = (world: ApiWorld, id: string) => {
  const row = world.mirror.folders.rows().find((folder) => folder.id === id);
  if (row === undefined) {
    throw new Error(`The store holds no folder ${id}.`);
  }
  return row;
};

const mirrored = (world: ApiWorld): string[] => world.mirror.messages.rows().map((row) => row.id).sort();

describe('GET /api/v1/auth/microsoft/callback (4.1)', () => {
  describe('a first sign-in', () => {
    test('sends the browser to the UI, with a JWT in the fragment', async () => {
      const world = createApiWorld();

      const { response, jwt } = await world.signIn();

      expectRedirect(response);
      expect(jwt).not.toBeNull();
      expect(response.headers.get('location')).toBe(`${TEST_FRONTEND_URL}#token=${jwt}`);
      expect(await response.text()).toBe('');
      expect(fragmentOf(response).has('error')).toBe(false);
    });

    test('the JWT names the stored account and nothing else, for 24 hours (3.2)', async () => {
      const world = createApiWorld();

      const { jwt } = await world.signIn();

      const [header, payload, signature] = (jwt ?? '').split('.');
      expect(JSON.parse(Buffer.from(header, 'base64url').toString('utf8'))).toEqual({
        alg: 'HS256',
        typ: 'JWT',
      });
      const claims = claimsOf(jwt ?? '');
      expect(Object.keys(claims).sort()).toEqual(['aud', 'exp', 'iat', 'sub']);
      expect(claims.sub).toBe(accountRow(world).id);
      expect(claims.aud).toBe('vibemail-api');
      expect(Number(claims.exp) - Number(claims.iat)).toBe(24 * 60 * 60);
      const key = Buffer.from(world.env.JWT_SECRET ?? '', 'base64');
      expect(signature).toBe(createHmac('sha256', key).update(`${header}.${payload}`).digest('base64url'));
    });

    test('redeems the code with the verifier of this attempt and the same redirect address (T1.2)', async () => {
      const world = createApiWorld();
      const attempt = await begin(world);

      await finish(world, attempt);

      const redemptions = world.microsoft.requests.filter(
        (request) => request.url === TOKEN_ENDPOINT && request.form.grant_type === 'authorization_code',
      );
      expect(redemptions).toHaveLength(1);
      const { form } = redemptions[0];
      expect(form.code).toBe(attempt.code);
      expect(form.redirect_uri).toBe(TEST_REDIRECT_URI);
      expect(form.redirect_uri).toBe(attempt.sent.get('redirect_uri'));
      expect(createHash('sha256').update(form.code_verifier).digest('base64url')).toBe(
        attempt.sent.get('code_challenge'),
      );
    });

    test('stores the account: who it is, what was granted, and the tokens, encrypted (step 7)', async () => {
      const world = createApiWorld();

      await world.signIn();

      expect(world.accounts.rows()).toHaveLength(1);
      const row = accountRow(world);
      expect(row).toMatchObject({
        microsoft_user_id: world.microsoft.user.oid,
        email: 'someone@example.com',
        display_name: 'Some One',
        status: 'active',
      });
      expect(row.granted_scopes.toLowerCase()).toContain('mail.readwrite');
      expect(row.granted_scopes.toLowerCase()).toContain('mail.send');
      // No token can be read in the row, and the cache opens with the key, for this account.
      const issued = world.microsoft.issued[0];
      expect(JSON.stringify(row)).not.toContain(issued.accessToken);
      expect(JSON.stringify(row)).not.toContain(issued.refreshToken ?? 'no-refresh-token');
      const cache = openSealedTokenCache(
        row.token_cache_ciphertext ?? '',
        row.id,
        world.env.ENCRYPTION_KEY ?? '',
      );
      expect(cache).toContain(issued.refreshToken ?? 'no-refresh-token');
    });

    // How Microsoft spells the scopes of a personal account is not confirmed (10.3), and MSAL
    // finds a cached token only when it is asked with the spelling of the token response. So
    // the account keeps that text itself: whole, in its order and in its case (3.3).
    test.each([
      ['their short names', SCOPES_AS_SHORT_NAMES],
      ['their addresses', SCOPES_AS_URLS],
    ])('stores the scopes as Microsoft returned them, under %s (3.3)', async (_spelling, scope) => {
      const world = createApiWorld();
      world.microsoft.scope = scope;

      const { jwt } = await world.signIn();

      expect(jwt).not.toBeNull();
      expect(accountRow(world).granted_scopes).toBe(scope);
      // The mailbox work of the sign-in found its token under that spelling: Microsoft was
      // asked for the tokens of the code, and for no others.
      const grants = world.microsoft.requests
        .filter((request) => request.url === TOKEN_ENDPOINT)
        .map((request) => request.form.grant_type);
      expect(grants).toEqual(['authorization_code']);
    });

    test('before it redirects, the Inbox is loaded: its newest 50, and its delta link (T2.2)', async () => {
      const world = createApiWorld();
      const inbox = addMail(world.graph, 'inbox-id', 3);
      addMail(world.graph, 'archive-id', 2);

      const { jwt } = await world.signIn();

      // Looked at when the callback has answered: the work that follows has not begun.
      expect(jwt).not.toBeNull();
      const load = world.graph.requests.find((request) => request.path === INBOX_MESSAGES);
      expect(load?.query).toMatchObject({ $top: '50', $orderby: 'receivedDateTime desc' });
      expect(mirrored(world)).toEqual([...inbox].sort());
      expect(folderRow(world, 'inbox-id').delta_link).toBe(world.graph.lastLink('delta', 'inbox-id'));
      expect(stateRow(world).initial_synced_at).not.toBeNull();
    });

    test('before it redirects, the account has its subscription, to the engine\'s webhook (5.3)', async () => {
      const world = createApiWorld();

      await world.signIn();

      const subscriptions = world.graph.subscriptions();
      expect(subscriptions).toHaveLength(1);
      expect(subscriptions[0].notificationUrl).toBe(TEST_WEBHOOK_URL);
      expect(stateRow(world).subscription_id).toBe(subscriptions[0].id);
      // Graph checked the address with the engine's own webhook, which answered the handshake.
      expect(world.graph.handshakes).toContain(TEST_WEBHOOK_URL);
    });

    test('after the answer, a catch-up loads the other folders (step 10)', async () => {
      const world = createApiWorld();
      const inbox = addMail(world.graph, 'inbox-id', 3);
      const archive = addMail(world.graph, 'archive-id', 2);

      await world.signIn();

      // The catch-up is requested, handed to `waitUntil`, and has not begun.
      expect(world.handedOver).toHaveLength(1);
      expect(stateRow(world).catch_up_requested_at).not.toBeNull();
      expect(world.graph.requests.some((request) => request.path === ARCHIVE_MESSAGES)).toBe(false);

      await world.settled();

      expect(mirrored(world)).toEqual([...inbox, ...archive].sort());
      expect(folderRow(world, 'archive-id').initial_synced_at).not.toBeNull();
      expect(stateRow(world)).toMatchObject({ catch_up_requested_at: null, catch_up_started_at: null });
      expect(world.logged).toEqual([]);
    });

    test('the mailbox work of a sign-in is background work: a failure of Graph is tried again (3.4)', async () => {
      const world = createApiWorld();
      const unavailable = { status: 503, body: graphError('ServiceUnavailable'), headers: { 'retry-after': '0' } };
      let failed = false;
      world.graph.intercept((request) => {
        if (request.path === FOLDER_CHANGES && !failed) {
          failed = true;
          return unavailable;
        }
        return undefined;
      });

      const { jwt } = await world.signIn();

      expect(jwt).not.toBeNull();
      expect(world.graph.requests.filter((request) => request.path === FOLDER_CHANGES).length).toBeGreaterThan(1);
    });
  });

  describe('a later sign-in (5.11)', () => {
    test('is the same account, and gets a new JWT', async () => {
      const world = createApiWorld();
      const first = await world.signIn();
      await world.settled();

      const second = await world.signIn();

      expect(second.jwt).not.toBeNull();
      expect(second.accountId).toBe(first.accountId);
      expect(world.accounts.rows()).toHaveLength(1);
    });

    test('stores the tokens of the new sign-in, sealed for the same account', async () => {
      const world = createApiWorld();
      await world.signIn();
      await world.settled();
      const before = accountRow(world);

      await world.signIn();

      const after = accountRow(world);
      expect(after.token_cache_ciphertext).not.toBe(before.token_cache_ciphertext);
      const latest = world.microsoft.issued[world.microsoft.issued.length - 1];
      expect(
        openSealedTokenCache(after.token_cache_ciphertext ?? '', after.id, world.env.ENCRYPTION_KEY ?? ''),
      ).toContain(latest.refreshToken ?? 'no-refresh-token');
    });

    test('with a live subscription and nothing requested, it sends no Graph request (T2.4)', async () => {
      const world = createApiWorld();
      addMail(world.graph, 'inbox-id', 3);
      await world.signIn();
      await world.settled();
      const before = world.graph.requests.length;
      const state = stateRow(world);

      const { jwt } = await world.signIn();
      await world.settled();

      expect(jwt).not.toBeNull();
      expect(world.graph.requests).toHaveLength(before);
      expect(stateRow(world)).toEqual(state);
    });

    test('does not set up the mailbox a second time', async () => {
      const world = createApiWorld();
      await world.signIn();
      await world.settled();
      const setUpAt = stateRow(world).initial_synced_at;
      // Whatever a setup would ask of Graph is refused from here on.
      world.graph.intercept((request) =>
        request.path === FOLDER_CHANGES || request.path === INBOX_MESSAGES ? refused : undefined,
      );

      const { jwt } = await world.signIn();

      expect(jwt).not.toBeNull();
      expect(stateRow(world).initial_synced_at).toBe(setUpAt);
    });

    test('repairs: an account whose subscription has run out gets a new one before the redirect', async () => {
      const world = createApiWorld();
      await world.signIn();
      await world.settled();
      const old = world.graph.subscriptions()[0].id;
      world.graph.removeSubscription(old);
      // The store says that the subscription has run out.
      await world.mirror.syncStates.storeSubscriptionExpiry(
        accountRow(world).id,
        old,
        new Date(Date.now() - 60_000).toISOString(),
      );

      const { jwt } = await world.signIn();

      expect(jwt).not.toBeNull();
      const now = world.graph.subscriptions();
      expect(now).toHaveLength(1);
      expect(now[0].id).not.toBe(old);
      expect(stateRow(world).subscription_id).toBe(now[0].id);
    });

    test('for an account that needs a new sign-in, a catch-up is requested before the account is active again (T6.3)', async () => {
      // What the store held at each write of a sign-in.
      const seen: Array<{ status: string | null; requested: boolean }> = [];
      const watching = (stores: Stores): Stores => ({
        ...stores,
        accounts: {
          ...stores.accounts,
          saveSignIn: async (signIn) => {
            const account = await stores.accounts.getTokens(signIn.accountId);
            const state = await stores.syncStates.get(signIn.accountId);
            seen.push({
              status: account?.status ?? null,
              requested: (state?.catchUpRequestedAt ?? null) !== null,
            });
            return stores.accounts.saveSignIn(signIn);
          },
        },
      });
      const world = createApiWorld({ stores: watching });
      const first = await world.signIn();
      await world.settled();
      const row = accountRow(world);
      expect(await world.accounts.markReauthRequired(row.id, row.updated_at)).toBe(true);
      expect(stateRow(world).catch_up_requested_at).toBeNull();
      seen.length = 0;

      const second = await world.signIn();

      expect(second.accountId).toBe(first.accountId);
      expect(accountRow(world).status).toBe('active');
      // The write that made the account active again found the request already there.
      expect(seen.filter((write) => write.status === 'reauth_required')).toEqual([
        { status: 'reauth_required', requested: true },
      ]);
      // And the catch-up runs after the answer.
      await world.settled();
      expect(stateRow(world).catch_up_requested_at).toBeNull();
    });

    test('for an active account no catch-up is requested', async () => {
      const world = createApiWorld();
      await world.signIn();
      await world.settled();

      await world.signIn();

      expect(stateRow(world).catch_up_requested_at).toBeNull();
    });
  });

  describe('OAUTH_STATE_INVALID (step 1)', () => {
    const cases: Array<[string, (world: ApiWorld, attempt: Attempt) => Promise<Response>]> = [
      ['the browser has no cookie', (world, attempt) => world.callback({ code: attempt.code, state: attempt.state }, null)],
      [
        'the query has no state',
        (world, attempt) => world.callback({ code: attempt.code }, attempt.cookie),
      ],
      [
        'the state is that of another attempt',
        async (world, attempt) => {
          const other = await begin(world);
          return world.callback({ code: attempt.code, state: other.state }, attempt.cookie);
        },
      ],
      [
        'the cookie is that of another attempt',
        async (world, attempt) => {
          const other = await begin(world);
          return world.callback({ code: attempt.code, state: attempt.state }, other.cookie);
        },
      ],
      [
        'the state is the right one with a character more',
        (world, attempt) => world.callback({ code: attempt.code, state: `${attempt.state}x` }, attempt.cookie),
      ],
      [
        'the cookie was changed after signing',
        (world, attempt) => {
          const [header, payload, signature] = attempt.cookie.slice('vm_oauth='.length).split('.');
          const flipped = signature.startsWith('A') ? `B${signature.slice(1)}` : `A${signature.slice(1)}`;
          return world.callback(
            { code: attempt.code, state: attempt.state },
            `vm_oauth=${header}.${payload}.${flipped}`,
          );
        },
      ],
      [
        'the cookie was signed with another key',
        (world, attempt) => {
          const claims = claimsOf(attempt.cookie.slice('vm_oauth='.length));
          const header = Buffer.from(JSON.stringify({ alg: 'HS256', typ: 'JWT' })).toString('base64url');
          const payload = Buffer.from(JSON.stringify(claims)).toString('base64url');
          const signature = createHmac('sha256', randomBytes(32)).update(`${header}.${payload}`).digest('base64url');
          return world.callback(
            { code: attempt.code, state: attempt.state },
            `vm_oauth=${header}.${payload}.${signature}`,
          );
        },
      ],
      [
        'the cookie has expired',
        (world, attempt) => {
          const claims = claimsOf(attempt.cookie.slice('vm_oauth='.length));
          const now = Math.floor(Date.now() / 1000);
          const key = Buffer.from(world.env.JWT_SECRET ?? '', 'base64');
          const header = Buffer.from(JSON.stringify({ alg: 'HS256', typ: 'JWT' })).toString('base64url');
          const payload = Buffer.from(JSON.stringify({ ...claims, iat: now - 700, exp: now - 100 })).toString(
            'base64url',
          );
          const signature = createHmac('sha256', key).update(`${header}.${payload}`).digest('base64url');
          return world.callback(
            { code: attempt.code, state: attempt.state },
            `vm_oauth=${header}.${payload}.${signature}`,
          );
        },
      ],
      [
        'the cookie is a JWT of the API that carries the three values',
        (world, attempt) => {
          const claims = claimsOf(attempt.cookie.slice('vm_oauth='.length));
          const forged = world.jwtFor('00000000-0000-4000-8000-000000000001', {
            payload: { state: claims.state, codeVerifier: claims.codeVerifier, nonce: claims.nonce },
          });
          return world.callback({ code: attempt.code, state: attempt.state }, `vm_oauth=${forged}`);
        },
      ],
    ];

    test.each(cases)('when %s', async (_when, callIt) => {
      const world = createApiWorld();
      const attempt = await begin(world);

      const response = await callIt(world, attempt);

      expectError(response, 'OAUTH_STATE_INVALID');
      // Nothing was asked of Microsoft, and nothing was stored.
      expect(world.microsoft.requests).toEqual([]);
      expect(world.graph.requests).toEqual([]);
      expect(world.accounts.rows()).toEqual([]);
      expect(world.handedOver).toEqual([]);
    });

    test('the state is compared in constant time', async () => {
      const world = createApiWorld();
      const attempt = await begin(world);
      const sent = `${attempt.state}x`;
      const compared = jest.spyOn(crypto, 'timingSafeEqual');

      const response = await world.callback({ code: attempt.code, state: sent }, attempt.cookie);

      expectError(response, 'OAUTH_STATE_INVALID');
      // Both texts are hashed, and the two digests are what is compared: no difference ends the
      // comparison early, not even the one in length that these two have.
      const digest = (text: string): string => createHash('sha256').update(text, 'utf8').digest('hex');
      const hex = (bytes: ArrayBufferLike | NodeJS.ArrayBufferView): string =>
        (ArrayBuffer.isView(bytes)
          ? Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength)
          : Buffer.from(bytes)
        ).toString('hex');
      expect(compared.mock.calls.map(([one, other]) => [hex(one), hex(other)])).toContainEqual([
        digest(attempt.state),
        digest(sent),
      ]);
    });

    test('a wrong state is refused before an error of Microsoft is looked at', async () => {
      const world = createApiWorld();
      const attempt = await begin(world);

      const response = await world.callback({ error: 'access_denied', state: 'another-state' }, attempt.cookie);

      expectError(response, 'OAUTH_STATE_INVALID');
    });
  });

  describe('an error that Microsoft reports (step 2)', () => {
    test('OAUTH_ACCESS_DENIED when the user declined', async () => {
      const world = createApiWorld();
      const attempt = await begin(world);

      const response = await world.callback(
        { error: 'access_denied', error_description: 'The user has denied access.', state: attempt.state },
        attempt.cookie,
      );

      expectError(response, 'OAUTH_ACCESS_DENIED');
      expect(world.microsoft.requests).toEqual([]);
      expect(world.accounts.rows()).toEqual([]);
    });

    test.each<[string, Record<string, string>]>([
      ['any other error', { error: 'server_error', error_description: 'AADSTS90000: Something failed.' }],
      ['an error with a code next to it', { error: 'temporarily_unavailable', code: 'a-code' }],
      ['an error without a name', { error: '' }],
      ['neither a code nor an error', {}],
      ['an empty code', { code: '' }],
    ])('OAUTH_PROVIDER_ERROR for %s', async (_what, query) => {
      const world = createApiWorld();
      const attempt = await begin(world);

      const response = await world.callback({ ...query, state: attempt.state }, attempt.cookie);

      expectError(response, 'OAUTH_PROVIDER_ERROR');
      expect(world.microsoft.requests).toEqual([]);
      expect(world.accounts.rows()).toEqual([]);
    });

    test('what Microsoft says of the error is logged, and never sent on to the UI', async () => {
      const world = createApiWorld();
      const attempt = await begin(world);
      const description = 'AADSTS50020: The account does not exist in this tenant.';

      const response = await world.callback(
        { error: 'invalid_request', error_description: description, state: attempt.state },
        attempt.cookie,
      );

      expect(response.headers.get('location')).toBe(`${TEST_FRONTEND_URL}#error=OAUTH_PROVIDER_ERROR`);
      expect(world.logged).toEqual([
        {
          level: 'warn',
          event: 'sign-in-failed',
          fields: { code: 'OAUTH_PROVIDER_ERROR', error: 'invalid_request', description },
        },
      ]);
    });

    test('of a long description the log keeps the first 300 characters, and of an odd error name nothing', async () => {
      const world = createApiWorld();
      const attempt = await begin(world);

      await world.callback(
        { error: 'an error\nwith "odd" characters', error_description: 'x'.repeat(5_000), state: attempt.state },
        attempt.cookie,
      );

      expect(world.logged).toEqual([
        {
          level: 'warn',
          event: 'sign-in-failed',
          fields: { code: 'OAUTH_PROVIDER_ERROR', error: null, description: 'x'.repeat(300) },
        },
      ]);
    });
  });

  describe('OAUTH_CODE_EXCHANGE_FAILED (steps 3 and 4)', () => {
    test('when Microsoft refuses the code', async () => {
      const world = createApiWorld();
      const attempt = await begin(world);
      world.microsoft.answerNext(400, refusal('invalid_grant', 70008, 'The code has expired.'));

      const response = await finish(world, attempt);

      expectError(response, 'OAUTH_CODE_EXCHANGE_FAILED');
      expect(world.accounts.rows()).toEqual([]);
      expect(world.graph.requests).toEqual([]);
    });

    test('when the code has been redeemed before', async () => {
      const world = createApiWorld();
      const attempt = await begin(world);
      await finish(world, attempt);
      await world.settled();

      const again = await finish(world, attempt);

      expectError(again, 'OAUTH_CODE_EXCHANGE_FAILED');
    });

    test('when the ID token is for another attempt', async () => {
      const world = createApiWorld();
      const attempt = await begin(world);
      world.microsoft.idTokenClaims = { nonce: 'the-nonce-of-another-attempt' };

      const response = await finish(world, attempt);

      expectError(response, 'OAUTH_CODE_EXCHANGE_FAILED');
      expect(world.accounts.rows()).toEqual([]);
    });

    test('when Microsoft cannot be reached', async () => {
      const world = createApiWorld();
      const attempt = await begin(world);
      world.microsoft.failNext(new TypeError('fetch failed'));

      const response = await finish(world, attempt);

      expectError(response, 'OAUTH_CODE_EXCHANGE_FAILED');
    });

    test('the failure is logged under its code, without the code that was redeemed', async () => {
      const world = createApiWorld();
      const attempt = await begin(world);
      world.microsoft.answerNext(400, refusal('invalid_grant', 70008, 'The code has expired.'));

      await finish(world, attempt);

      expect(world.logged).toHaveLength(1);
      expect(world.logged[0]).toMatchObject({
        level: 'warn',
        event: 'sign-in-failed',
        fields: { code: 'OAUTH_CODE_EXCHANGE_FAILED', failure: 'OAUTH_CODE_EXCHANGE_FAILED' },
      });
      expect(JSON.stringify(world.logged)).not.toContain(attempt.code);
    });
  });

  describe('OAUTH_INSUFFICIENT_SCOPE (step 5)', () => {
    test.each([
      ['Mail.Send was not granted', 'openid profile email Mail.Read Mail.ReadWrite'],
      ['Mail.ReadWrite was not granted', 'openid profile email Mail.Read Mail.Send'],
    ])('when %s', async (_what, scope) => {
      const world = createApiWorld();
      const attempt = await begin(world);
      world.microsoft.scope = scope;

      const response = await finish(world, attempt);

      expectError(response, 'OAUTH_INSUFFICIENT_SCOPE');
      expect(world.accounts.rows()).toEqual([]);
      expect(world.graph.requests).toEqual([]);
    });
  });

  describe('ACCOUNT_NOT_ALLOWED (step 6, A1)', () => {
    test('when ALLOWED_EMAILS is set and does not name the account, and nothing is stored for it', async () => {
      const world = createApiWorld({ env: { ALLOWED_EMAILS: 'kim@example.com, lee@example.org' } });
      const empty = world.stored();

      const { response } = await world.signIn();

      expectError(response, 'ACCOUNT_NOT_ALLOWED');
      expect(world.stored()).toBe(empty);
      expect(world.graph.requests).toEqual([]);
      expect(world.handedOver).toEqual([]);
    });

    test('an account that the list names may sign in, however the list spells it', async () => {
      const world = createApiWorld({ env: { ALLOWED_EMAILS: 'kim@example.com, SomeOne@EXAMPLE.com' } });

      const { jwt, error } = await world.signIn();

      expect(error).toBeNull();
      expect(jwt).not.toBeNull();
    });

    test('an address that only holds an allowed one is not allowed', async () => {
      const world = createApiWorld({ env: { ALLOWED_EMAILS: 'someone@example.com.attacker.example' } });

      const { response } = await world.signIn();

      expectError(response, 'ACCOUNT_NOT_ALLOWED');
    });
  });

  describe('MAILBOX_NOT_AVAILABLE (step 8)', () => {
    test('when the mailbox cannot be used through Graph', async () => {
      const world = createApiWorld();
      world.graph.mailboxEnabled = false;

      const { response } = await world.signIn();

      expectError(response, 'MAILBOX_NOT_AVAILABLE');
      expect(world.handedOver).toEqual([]);
    });
  });

  describe('SYNC_SETUP_FAILED (steps 7 and 8, T2.5)', () => {
    const steps: Array<[string, (request: GraphRequest) => boolean]> = [
      ['the folder round', (request) => request.path === FOLDER_CHANGES],
      ['the subscription', isCreation],
      ['the Inbox setup', (request) => request.path === INBOX_MESSAGES],
    ];

    test.each(steps)('when %s fails: no JWT is handed out, and the next sign-in completes setup', async (_step, isTheStep) => {
      const world = createApiWorld();
      const inbox = addMail(world.graph, 'inbox-id', 3);
      const stop = world.graph.intercept((request) => (isTheStep(request) ? refused : undefined));

      const failed = await world.signIn();

      expectError(failed.response, 'SYNC_SETUP_FAILED');
      expect(failed.jwt).toBeNull();
      expect(stateRow(world).initial_synced_at).toBeNull();
      // Nothing follows an answer that hands out no JWT.
      expect(world.handedOver).toEqual([]);

      stop();
      const second = await world.signIn();

      expect(second.jwt).not.toBeNull();
      expect(world.accounts.rows()).toHaveLength(1);
      expect(second.accountId).toBe(accountRow(world).id);
      expect(stateRow(world).initial_synced_at).not.toBeNull();
      expect(mirrored(world)).toEqual([...inbox].sort());
      expect(world.graph.subscriptions()).toHaveLength(1);
    });

    test('when the account cannot be stored', async () => {
      const world = createApiWorld({
        stores: (stores) => ({
          ...stores,
          accounts: {
            ...stores.accounts,
            saveSignIn: async () => {
              throw new Error('The store could not be written.');
            },
          },
        }),
      });

      const { response } = await world.signIn();

      expectError(response, 'SYNC_SETUP_FAILED');
      expect(world.graph.requests).toEqual([]);
    });

    test('the failure is logged with the account and with Graph\'s code, and without Graph\'s words', async () => {
      const world = createApiWorld();
      world.graph.intercept((request) => (request.path === INBOX_MESSAGES ? refused : undefined));

      const { response } = await world.signIn();

      expect(response.headers.get('location')).not.toContain(GRAPH_ERROR_TEXT);
      expect(world.logged).toHaveLength(1);
      expect(world.logged[0]).toMatchObject({
        level: 'warn',
        event: 'sign-in-failed',
        fields: {
          code: 'SYNC_SETUP_FAILED',
          accountId: accountRow(world).id,
          failure: 'PROVIDER_FORBIDDEN',
          providerCode: 'ErrorAccessDenied',
        },
      });
      expect(JSON.stringify(world.logged)).not.toContain(GRAPH_ERROR_TEXT);
    });
  });

  describe('the work that follows the answer (step 10)', () => {
    test('a waitUntil that fails does not change the answer', async () => {
      const world = createApiWorld({
        waitUntil: () => {
          throw new Error('waitUntil is not available here.');
        },
      });

      const { response, jwt } = await world.signIn();

      expectRedirect(response);
      expect(jwt).not.toBeNull();
      expect(world.logged).toEqual([
        {
          level: 'error',
          event: 'sign-in-wait-failed',
          fields: { accountId: accountRow(world).id, failure: 'Error', message: 'waitUntil is not available here.' },
        },
      ]);
    });

    test('a step of the catch-up that fails is logged, and the work still ends', async () => {
      const world = createApiWorld();
      addMail(world.graph, 'archive-id', 2);
      world.graph.intercept((request) => (request.path === ARCHIVE_MESSAGES ? refused : undefined));

      const { jwt } = await world.signIn();
      await world.settled();

      expect(jwt).not.toBeNull();
      expect(world.logged).toEqual([
        {
          level: 'warn',
          event: 'catch-up-step-failed',
          fields: {
            accountId: accountRow(world).id,
            step: 'folder',
            folderId: 'archive-id',
            failure: 'PROVIDER_FORBIDDEN',
            providerCode: 'ErrorAccessDenied',
            providerRequestId: expect.any(String) as unknown as string,
          },
        },
      ]);
      // The request stays, so that a later catch-up finishes the folder (5.10).
      expect(stateRow(world).catch_up_requested_at).not.toBeNull();
    });

    test('a store that fails after the answer is logged, and nothing is thrown', async () => {
      let answered = false;
      const world = createApiWorld({
        stores: (stores) => ({
          ...stores,
          syncStates: {
            ...stores.syncStates,
            claimCatchUp: async (accountId, now) => {
              if (answered) {
                throw new Error('The store could not be written.');
              }
              return stores.syncStates.claimCatchUp(accountId, now);
            },
          },
        }),
      });

      const { jwt } = await world.signIn();
      answered = true;
      await world.settled();

      expect(jwt).not.toBeNull();
      expect(world.logged).toEqual([
        {
          level: 'error',
          event: 'sign-in-work-failed',
          fields: { accountId: accountRow(world).id, failure: 'Error', message: 'The store could not be written.' },
        },
      ]);
    });
  });

  describe('what never reaches the log or the address (3.7)', () => {
    test('no code, state, cookie, verifier, token or JWT is logged, whatever happens', async () => {
      const world = createApiWorld();
      // A sign-in that works, one whose code Microsoft refuses, one that Microsoft reports an
      // error for, and a callback without a cookie. The tests below this one cover a sign-in
      // that fails after its code was redeemed.
      const first = await begin(world);
      const good = await finish(world, first);
      await world.settled();
      const second = await begin(world);
      world.microsoft.answerNext(400, refusal('invalid_grant', 70008, 'The code has expired.'));
      await finish(world, second);
      const third = await begin(world);
      await world.callback(
        { error: 'server_error', error_description: 'Something failed.', state: third.state },
        third.cookie,
      );
      await world.callback({ code: 'a-code', state: 'a-state' }, null);

      const log = JSON.stringify(world.logged);
      const secrets = [
        ...[first, second, third].flatMap((attempt) => [
          attempt.code,
          attempt.state,
          attempt.cookie.slice('vm_oauth='.length),
          String(claimsOf(attempt.cookie.slice('vm_oauth='.length)).codeVerifier),
          String(claimsOf(attempt.cookie.slice('vm_oauth='.length)).nonce),
        ]),
        fragmentOf(good).get('token') ?? 'no-jwt',
        ...world.microsoft.issued.flatMap((tokens) => [tokens.accessToken, tokens.refreshToken ?? 'none']),
      ];
      expect(world.logged.length).toBeGreaterThan(0);
      for (const secret of secrets) {
        expect(log).not.toContain(secret);
      }
    });

    // A sign-in that fails after its code was redeemed (steps 6 to 8). The log gets one line:
    // the code of the failure, the account once it is stored, and of the failure itself what
    // the log holds of any failure. Every field of the line is named here, so that a line with
    // one field more fails.
    describe('a sign-in that fails after its code was redeemed is logged without a word of the request', () => {
      interface Failing {
        options?: ApiWorldOptions;
        prepare?: (world: ApiWorld) => void;
        /** Whether the account was stored before the sign-in failed. */
        stored: boolean;
        /** Every field of the line but the account. */
        fields: Record<string, unknown>;
      }
      // The id that the faked Graph gives each of its answers, in the header `request-id`.
      const graphRequestId = expect.stringMatching(/^00000000-0000-4000-8000-\d{12}$/) as unknown as string;
      /** An error as a library throws one: a class of its own, whose words quote the data. */
      class LibraryFault extends Error {
        constructor(name: string, message: string) {
          super(message);
          this.name = name;
        }
      }
      const FAILING: Array<[string, Failing]> = [
        [
          'the list does not name the account (step 6)',
          {
            options: { env: { ALLOWED_EMAILS: 'kim@example.com' } },
            stored: false,
            fields: { code: 'ACCOUNT_NOT_ALLOWED' },
          },
        ],
        [
          'the account cannot be stored (step 7)',
          {
            options: {
              stores: (stores) => ({
                ...stores,
                accounts: {
                  ...stores.accounts,
                  saveSignIn: async () => {
                    throw new Error('The store could not be written.');
                  },
                },
              }),
            },
            stored: false,
            fields: { code: 'SYNC_SETUP_FAILED', failure: 'Error', message: 'The store could not be written.' },
          },
        ],
        // Of an error of another class the log holds the name alone (3.7): its words can quote
        // what was to be stored, or what was read.
        [
          'the store fails with an error of a class of its own (step 7)',
          {
            options: {
              stores: (stores) => ({
                ...stores,
                accounts: {
                  ...stores.accounts,
                  saveSignIn: async () => {
                    throw new LibraryFault(
                      'PostgrestError',
                      'Key (microsoft_user_id)=(the-id-of-the-user) already exists.',
                    );
                  },
                },
              }),
            },
            stored: false,
            fields: { code: 'SYNC_SETUP_FAILED', failure: 'PostgrestError' },
          },
        ],
        [
          'the folders cannot be stored, and the failure is one of the runtime (step 8)',
          {
            options: {
              stores: (stores) => ({
                ...stores,
                folders: {
                  ...stores.folders,
                  storeTree: async () => {
                    throw new TypeError("Cannot read properties of undefined (reading 'the-subject-of-a-message')");
                  },
                },
              }),
            },
            stored: true,
            fields: { code: 'SYNC_SETUP_FAILED', failure: 'TypeError' },
          },
        ],
        [
          'the mailbox cannot be used through Graph (step 8)',
          {
            prepare: (world) => {
              world.graph.mailboxEnabled = false;
            },
            stored: true,
            fields: {
              code: 'MAILBOX_NOT_AVAILABLE',
              failure: 'MAILBOX_NOT_AVAILABLE',
              providerCode: 'MailboxNotEnabledForRESTAPI',
              providerRequestId: graphRequestId,
            },
          },
        ],
        [
          'Graph refuses the Inbox (step 8)',
          {
            prepare: (world) => {
              world.graph.intercept((request) => (request.path === INBOX_MESSAGES ? refused : undefined));
            },
            stored: true,
            fields: {
              code: 'SYNC_SETUP_FAILED',
              failure: 'PROVIDER_FORBIDDEN',
              providerCode: 'ErrorAccessDenied',
              providerRequestId: graphRequestId,
            },
          },
        ],
      ];

      test.each(FAILING)('when %s', async (_when, failing) => {
        const world = createApiWorld(failing.options);
        failing.prepare?.(world);
        const attempt = await begin(world);

        const response = await finish(world, attempt);

        expectError(response, String(failing.fields.code));
        expect(world.logged).toStrictEqual([
          {
            level: 'warn',
            event: 'sign-in-failed',
            fields: { ...failing.fields, ...(failing.stored ? { accountId: accountRow(world).id } : {}) },
          },
        ]);
        expect(world.accounts.rows()).toHaveLength(failing.stored ? 1 : 0);
        // The code was redeemed: tokens exist, and the line holds none of them.
        expect(world.microsoft.issued).toHaveLength(1);
        const log = JSON.stringify(world.logged);
        const cookie = attempt.cookie.slice('vm_oauth='.length);
        const secrets = [
          attempt.code,
          attempt.state,
          cookie,
          String(claimsOf(cookie).codeVerifier),
          String(claimsOf(cookie).nonce),
          ...world.microsoft.issued.flatMap((tokens) => [tokens.accessToken, tokens.refreshToken ?? 'none']),
        ];
        for (const secret of secrets) {
          expect(log).not.toContain(secret);
        }
      });
    });

    test('the address of a failure carries the code and nothing else', async () => {
      const world = createApiWorld();
      const attempt = await begin(world);

      const response = await world.callback(
        { error: 'server_error', error_description: 'A description.', state: attempt.state },
        attempt.cookie,
      );

      expect([...fragmentOf(response).keys()]).toEqual(['error']);
    });
  });

  describe('the route itself', () => {
    test('is public, and allows no cross-origin call', async () => {
      const world = createApiWorld();

      const { response } = await world.signIn();

      expect(response.headers.has('access-control-allow-origin')).toBe(false);
    });

    test('clears a Secure cookie wherever the callback is not served by http://localhost', async () => {
      const world = createApiWorld({
        env: { MICROSOFT_REDIRECT_URI: 'https://engine.example.com/api/v1/auth/microsoft/callback' },
      });

      const response = await world.callback({ code: 'a-code', state: 'a-state' }, null);

      expect(response.headers.getSetCookie()[0].split('; ').map((part) => part.toLowerCase()).sort()).toEqual([
        'httponly',
        'max-age=0',
        'path=/api/v1/auth/microsoft',
        'samesite=lax',
        'secure',
        'vm_oauth=',
      ]);
    });

    test('keeps a query of FRONTEND_URL in front of the fragment', async () => {
      const world = createApiWorld({ env: { FRONTEND_URL: 'https://mail.example.com/app?from=engine' } });

      const { response, jwt } = await world.signIn();

      expect(response.headers.get('location')).toBe(`https://mail.example.com/app?from=engine#token=${jwt}`);
    });

    test.each(['POST', 'PUT', 'PATCH', 'DELETE', 'OPTIONS'])('%s is answered 404 NOT_FOUND', async (method) => {
      const world = createApiWorld();
      const attempt = await begin(world);

      const response = await world.call(
        world.handlers.callback,
        method,
        `${CALLBACK_PATH}?code=${attempt.code}&state=${attempt.state}`,
        { headers: { Cookie: attempt.cookie } },
      );

      expect(response.status).toBe(404);
      expect(await response.json()).toEqual({
        error: { code: 'NOT_FOUND', message: 'No such route.', details: [] },
      });
      expect(world.microsoft.requests).toEqual([]);
    });

    test.each(['POST', 'PUT', 'PATCH', 'DELETE', 'OPTIONS'])(
      'the handler checks the method itself: %s (8.5)',
      async (method) => {
        const world = createApiWorld();
        const attempt = await begin(world);
        const asked: string[] = [];
        const handler = createCallbackHandler({
          provider: {
            exchangeCode: async () => {
              asked.push('exchangeCode');
              throw new Error('The provider must not be asked.');
            },
            mailbox: () => {
              asked.push('mailbox');
              throw new Error('The provider must not be asked.');
            },
          },
          accounts: world.accounts,
          syncStates: world.mirror.syncStates,
          folders: world.mirror.folders,
          messages: world.mirror.messages,
          deliveries: world.deliveries,
          jwtKey: Buffer.from(world.env.JWT_SECRET ?? '', 'base64'),
          frontendUrl: TEST_FRONTEND_URL,
          allowedEmails: null,
          secureCookie: false,
          waitUntil: () => {
            asked.push('waitUntil');
          },
          log: () => {
            asked.push('log');
          },
        });

        const answer = handler(
          new Request(`http://localhost:3000${CALLBACK_PATH}?code=${attempt.code}&state=${attempt.state}`, {
            method,
            headers: { Cookie: attempt.cookie },
          }),
        );

        await expect(answer).rejects.toMatchObject({ code: 'NOT_FOUND', message: 'No such route.' });
        expect(asked).toEqual([]);
      },
    );

    test('with a variable that is missing, the answer is 500 INTERNAL_ERROR and no redirect (8.1)', async () => {
      const world = createApiWorld({ env: { ENCRYPTION_KEY: undefined } });

      const response = await world.callback({ code: 'a-code', state: 'a-state' }, null);

      expect(response.status).toBe(500);
      expect(await response.json()).toEqual({
        error: { code: 'INTERNAL_ERROR', message: 'The engine could not handle the request.', details: [] },
      });
      expect(response.headers.has('location')).toBe(false);
      expect(world.logged).toEqual([
        { level: 'error', event: 'request-failed', fields: { failure: 'Error', message: 'ENCRYPTION_KEY is not set.' } },
      ]);
    });
  });
});
