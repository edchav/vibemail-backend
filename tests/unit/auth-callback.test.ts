import crypto, { createHash, createHmac, randomBytes, randomUUID } from 'node:crypto';
import { format } from 'node:util';

import { createCallbackHandler } from '../../src/auth/callback';
import type { Stores } from '../../src/handlers';
import {
  CALLBACK_PATH,
  claimsOf,
  cookieOf,
  createApiWorld,
  fragmentOf,
  TEST_FRONTEND_URL,
  watched,
  watchedTokenCache,
} from '../helpers/api-world';
import type { ApiWorld, ApiWorldOptions } from '../helpers/api-world';
import { GRAPH_ERROR_TEXT, graphError } from '../helpers/fake-graph';
import type { GraphRequest } from '../helpers/fake-graph';
import {
  PERSONAL_TENANT_ID,
  refusal,
  SCOPES_AS_SHORT_NAMES,
  SCOPES_AS_URLS,
  TOKEN_ENDPOINT,
} from '../helpers/fake-microsoft';
import { openSealedTokenCache, tokensIn } from '../helpers/sealed-token-cache';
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
const FOLDER_LIST = '/api/v1/folders';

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

const messageRow = (world: ApiWorld, id: string) => {
  const row = world.mirror.messages.rows().find((message) => message.id === id);
  if (row === undefined) {
    throw new Error(`The store holds no message ${id}.`);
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

    // The stores in memory write a row at the moment they are called, so code that does not wait
    // for them goes unnoticed. A store that is reached over a network writes it later.
    test('the mailbox is set up before the browser gets its JWT, also in a store whose writes take a moment (4.1, 5.3)', async () => {
      const aMoment = (): Promise<void> => new Promise((resolve) => setTimeout(resolve, 5));
      const world = createApiWorld({
        stores: (stores) => ({
          ...stores,
          syncStates: {
            ...stores.syncStates,
            create: async (accountId) => {
              await aMoment();
              await stores.syncStates.create(accountId);
            },
            completeMailboxSetup: async (accountId, now) => {
              await aMoment();
              await stores.syncStates.completeMailboxSetup(accountId, now);
            },
          },
        }),
      });

      const { jwt } = await world.signIn();

      expect(jwt).not.toBeNull();
      expect(stateRow(world)).toMatchObject({
        initial_synced_at: expect.any(String) as unknown as string,
        catch_up_requested_at: expect.any(String) as unknown as string,
      });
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

    test('the code reaches Microsoft as it came back, whatever its length and its characters (step 3)', async () => {
      const world = createApiWorld();
      const attempt = await begin(world);
      const code = `M.C105_BAY.2.U.-${'Ab1!*$'.repeat(200)}+/=~%2B&'()`;

      await world.callback({ code, state: attempt.state }, attempt.cookie);

      expect(world.microsoft.requests.map((request) => request.form.code)).toEqual([code]);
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

    test('takes a name and an address in whatever letters they come, and the sealed tokens open again (6.5, 3.3)', async () => {
      const world = createApiWorld();
      const name = 'Тарас Łukā 𠮷田';
      world.microsoft.user = { oid: randomUUID(), email: 'Taras+Work@Example.com', name };

      // The mailbox work of the sign-in opens the tokens that step 7 has sealed.
      const { error } = await world.signIn();
      await world.settled();

      expect(error).toBeNull();
      expect(accountRow(world)).toMatchObject({ email: 'taras+work@example.com', display_name: name });
      expect(folderRow(world, 'archive-id').initial_synced_at).not.toBeNull();
    });

    // Step 4 asks for a name to sign in with, and not for an address.
    test('takes a phone number for the name that somebody signs in with, when there is no email (step 4)', async () => {
      const world = createApiWorld();
      world.microsoft.user = { oid: randomUUID(), preferredUsername: '+15555550123', name: 'Kim' };

      const { error } = await world.signIn();

      expect(error).toBeNull();
      expect(accountRow(world).email).toBe('+15555550123');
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

    // The mailbox work of a sign-in is one unit of work (3.3): step 8 before the answer, and
    // the catch-up of step 10 after it. The two tests below hold that from its two sides.
    test('the mailbox work of a sign-in opens the stored token cache once, for steps 8 and 10 together (3.3)', async () => {
      const opened: string[] = [];
      const world = createApiWorld({ stores: watchedTokenCache(opened) });
      addMail(world.graph, 'archive-id', 2);

      const { accountId } = await world.signIn();

      // Step 8 has called Graph: its unit of work opened the cache at its start.
      expect(opened).toEqual([accountId]);

      await world.settled();

      // Step 10 has called Graph as well, to load Archive, and with the tokens that step 8 had
      // opened: a unit of work of its own would have opened the stored cache once more.
      expect(world.graph.requests.some((request) => request.path === ARCHIVE_MESSAGES)).toBe(true);
      expect(opened).toEqual([accountId]);
    });

    test('the catch-up of step 10 does not renew the subscription that step 8 has created: it is the same work (5.10, T3.18)', async () => {
      const world = createApiWorld();
      addMail(world.graph, 'archive-id', 2);

      await world.signIn();
      await world.settled();

      // The catch-up ran: it loaded Archive.
      expect(folderRow(world, 'archive-id').initial_synced_at).not.toBeNull();
      const aboutTheSubscription = world.graph.requests.filter((request) => request.path.startsWith(SUBSCRIPTIONS));
      expect(aboutTheSubscription.map((request) => request.method)).toEqual(['POST']);
    });
  });

  describe('what the stores hold after a sign-in (3.3)', () => {
    /**
     * A sign-in and the catch-up that follows it, for a mailbox with mail in two folders. What
     * the five stores then hold is `world.stored()`, the text that the tests below search.
     */
    async function signInWithMail(): Promise<ApiWorld> {
      const world = createApiWorld();
      addMail(world.graph, 'inbox-id', 2);
      addMail(world.graph, 'archive-id', 1);
      await world.signIn();
      await world.settled();
      return world;
    }

    /** The search had rows to go through, in each of the four stores that a sign-in fills. */
    function expectRowsInTheStores(world: ApiWorld): void {
      expect(world.accounts.rows()).toHaveLength(1);
      expect(world.mirror.syncStates.rows()).toHaveLength(1);
      expect(world.mirror.folders.rows().length).toBeGreaterThan(0);
      expect(mirrored(world)).toHaveLength(3);
    }

    test('no token that Microsoft returned is in any of them in plaintext, and the sealed cache opens to exactly those tokens (T1.3)', async () => {
      const world = await signInWithMail();

      const stored = world.stored();
      const [issued] = world.microsoft.issued;
      expect(stored).not.toContain(issued.accessToken);
      expect(stored).not.toContain(issued.refreshToken ?? 'no-refresh-token');
      expect(stored).not.toContain(issued.idToken ?? 'no-id-token');
      // Those three are every token that Microsoft returned, and the engine holds them: the
      // sealed cache of the account opens to them, and to no others.
      expect(world.microsoft.issued).toHaveLength(1);
      const row = accountRow(world);
      const cache = openSealedTokenCache(
        row.token_cache_ciphertext ?? '',
        row.id,
        world.env.ENCRYPTION_KEY ?? '',
      );
      expect(tokensIn(cache)).toEqual({
        accessTokens: [issued.accessToken],
        refreshTokens: [issued.refreshToken],
        idTokens: [issued.idToken],
      });
      expectRowsInTheStores(world);
    });

    test('the key that seals the tokens is in none of them: not in base64, base64url or hexadecimal, and not as the numbers of a Buffer in JSON', async () => {
      const world = await signInWithMail();

      const stored = world.stored();
      const key = world.env.ENCRYPTION_KEY ?? '';
      const bytes = Buffer.from(key, 'base64');
      // In base64: as the variable has it, with the padding at its end or without, and in
      // base64url, which is how the parts of the sealed text are spelled.
      expect(stored).not.toContain(key.replace(/=+$/, ''));
      expect(stored).not.toContain(bytes.toString('base64url'));
      // In hexadecimal, in either case of its letters.
      expect(stored.toLowerCase()).not.toContain(bytes.toString('hex'));
      // As numbers, which is how a Buffer reads in JSON.
      expect(stored).not.toContain(bytes.join(','));
      // And this is the key in use: the sealed cache of the account opens with it.
      const row = accountRow(world);
      expect(() => openSealedTokenCache(row.token_cache_ciphertext ?? '', row.id, key)).not.toThrow();
      expectRowsInTheStores(world);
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

    test('stores the email and the name that Microsoft gives now, in the one row of the account (step 7)', async () => {
      const world = createApiWorld();
      const first = await world.signIn();
      await world.settled();
      world.microsoft.user = { ...world.microsoft.user, email: 'New.Address@Example.com', name: 'New Name' };

      const second = await world.signIn();

      expect(second.accountId).toBe(first.accountId);
      expect(world.accounts.rows().map((row) => [row.email, row.display_name])).toEqual([
        ['new.address@example.com', 'New Name'],
      ]);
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

    // A sign-in is one of the three that look for deliveries of the webhook whose work was cut
    // off (5.10). Nothing else asks for the catch-up here: the look itself has to.
    test('with nothing requested, it still finds a delivery of the webhook that was cut off more than 5 minutes before: a catch-up runs, and the change reaches the mirror (5.10, T3.16)', async () => {
      const world = createApiWorld();
      const inbox = addMail(world.graph, 'inbox-id', 3);
      await world.signIn();
      await world.settled();
      // Outlook changed a message, and the webhook noted the delivery that said so. Its work was
      // cut off before it fetched anything: the row is still there, and no catch-up is requested.
      world.graph.changeMessage(inbox[2], { isRead: true });
      await world.deliveries.note([
        {
          id: randomUUID(),
          accountId: accountRow(world).id,
          receivedAt: new Date(Date.now() - 5 * 60_000 - 1).toISOString(),
        },
      ]);
      expect(messageRow(world, inbox[2]).is_read).toBe(false);
      expect(stateRow(world).catch_up_requested_at).toBeNull();

      const { jwt } = await world.signIn();
      await world.settled();

      expect(jwt).not.toBeNull();
      expect(messageRow(world, inbox[2]).is_read).toBe(true);
      expect(world.deliveries.rows()).toEqual([]);
      // The catch-up that the look asked for has run to its end.
      expect(stateRow(world)).toMatchObject({ catch_up_requested_at: null, catch_up_started_at: null });
      expect(world.logged).toEqual([]);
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

    // One instance of a function serves several requests at a time.
    test('two people who sign in at the same moment each get a JWT for their own account, and the mailbox of each is loaded (3.2, 5.10)', async () => {
      const world = createApiWorld();
      const first = await begin(world);
      // The mailbox work of the first person waits for Graph ...
      const held = world.graph.holdFirst(() => true);
      const firstAnswer = finish(world, first);
      await held.arrived;

      // ... while a second person signs in, from the login route to the redirect.
      world.microsoft.user = {
        oid: randomUUID(),
        email: 'kim@example.com',
        preferredUsername: 'kim@example.com',
        name: 'Kim',
      };
      const secondAnswer = await finish(world, await begin(world));
      held.release();
      const answers = [await firstAnswer, secondAnswer];
      await world.settled();

      const idOf = (email: string): string | undefined =>
        world.accounts.rows().find((row) => row.email === email)?.id;
      const accounts = [idOf('someone@example.com'), idOf('kim@example.com')];
      expect(new Set(accounts).size).toBe(2);
      expect(answers.map((answer) => claimsOf(fragmentOf(answer).get('token') ?? '').sub)).toEqual(accounts);
      // The mailbox of each is set up, and the catch-up of step 10 has run for both: no account
      // has a request left.
      const states = world.mirror.syncStates
        .rows()
        .map((row) => [row.initial_synced_at !== null, row.catch_up_requested_at]);
      expect(states).toEqual([
        [true, null],
        [true, null],
      ]);
    });

    test('somebody else who signs in meanwhile takes nothing from it: each row holds the tokens of its own person', async () => {
      // The next look at a stored account waits until the test lets it go on.
      let next: { arrived: () => void; released: Promise<void> } | null = null;
      const world = createApiWorld({
        stores: (stores) => ({
          ...stores,
          accounts: {
            ...stores.accounts,
            getTokens: async (accountId) => {
              const held = next;
              next = null;
              held?.arrived();
              await held?.released;
              return stores.accounts.getTokens(accountId);
            },
          },
        }),
      });
      const someone = world.microsoft.user;
      await world.signIn();
      await world.settled();
      let release = (): void => undefined;
      const released = new Promise<void>((resolve) => {
        release = resolve;
      });
      const arrived = new Promise<void>((resolve) => {
        next = { arrived: resolve, released };
      });

      const returning = world.signIn();
      await arrived;
      const [, renewed] = world.microsoft.issued;
      world.microsoft.user = { oid: randomUUID(), email: 'kim@example.com', name: 'Kim' };
      const { error } = await world.signIn();
      const [, , ofKim] = world.microsoft.issued;
      release();

      expect([(await returning).error, error]).toEqual([null, null]);
      await world.settled();
      const held = world.accounts.rows().map((row) => {
        const cache = openSealedTokenCache(row.token_cache_ciphertext ?? '', row.id, world.env.ENCRYPTION_KEY ?? '');
        return [row.microsoft_user_id, row.email, tokensIn(cache).refreshTokens];
      });
      expect(held).toEqual([
        [someone.oid, 'someone@example.com', [renewed.refreshToken]],
        [world.microsoft.user.oid, 'kim@example.com', [ofKim.refreshToken]],
      ]);
    });

    // One instance of a function can serve for hours or days, so what the engine made when it was
    // started has to be right later as well.
    test('a week after the engine was started a sign-in completes as on the first: its JWT lasts 24 hours, the old one has run out, and the subscription is live (3.2, 5.11)', async () => {
      const world = createApiWorld();
      const first = await world.signIn();
      await world.settled();
      const later = Date.now() + 7 * 24 * 60 * 60 * 1000;
      // Only the clock is moved. Timers stay real.
      jest.useFakeTimers({
        now: later,
        doNotFake: [
          'clearImmediate',
          'clearInterval',
          'clearTimeout',
          'hrtime',
          'nextTick',
          'performance',
          'queueMicrotask',
          'setImmediate',
          'setInterval',
          'setTimeout',
        ],
      });
      try {
        const { jwt, error } = await world.signIn();
        await world.settled();
        const [now, before] = await Promise.all(
          [jwt, first.jwt].map((token) => world.call(world.handlers.folders, 'GET', FOLDER_LIST, { jwt: token ?? '' })),
        );

        expect(error).toBeNull();
        expect(claimsOf(jwt ?? '').exp).toBe(Math.floor(later / 1000) + 24 * 60 * 60);
        expect([now.status, before.status]).toEqual([200, 401]);
        expect(Date.parse(stateRow(world).subscription_expires_at ?? '')).toBeGreaterThan(later);
      } finally {
        jest.useRealTimers();
      }
    });

    test.each([
      ['the catch-up cannot be requested', (world: ApiWorld) => jest.spyOn(world.mirror.syncStates, 'requestCatchUp')],
      ['the store does not say what state the account was in', (world: ApiWorld) => jest.spyOn(world.accounts, 'getTokens')],
    ])('an account that needed a new sign-in is not made active without a request for its catch-up when %s (5.11)', async (_when, spyOn) => {
      const world = createApiWorld();
      await world.signIn();
      await world.settled();
      const row = accountRow(world);
      expect(await world.accounts.markReauthRequired(row.id, row.updated_at)).toBe(true);
      // The store fails a moment after it is asked, as one that is reached over a network does.
      spyOn(world).mockImplementation(async () => {
        await new Promise((resolve) => setImmediate(resolve));
        throw new Error('The store could not be reached.');
      });

      await world.signIn();

      // Active and not requested is the gap that nothing knows about.
      const now = [accountRow(world).status, stateRow(world).catch_up_requested_at];
      expect(now).not.toEqual(['active', null]);
    });

    // Its subscription could not be renewed meanwhile, so it has none.
    test('an account that needed a new sign-in gets no JWT before it has a live subscription again (step 8, 5.11)', async () => {
      const world = createApiWorld();
      await world.signIn();
      await world.settled();
      const row = accountRow(world);
      const old = world.graph.subscriptions()[0].id;
      world.graph.removeSubscription(old);
      await world.mirror.syncStates.storeSubscriptionExpiry(row.id, old, new Date(Date.now() - 60_000).toISOString());
      expect(await world.accounts.markReauthRequired(row.id, row.updated_at)).toBe(true);
      const stop = world.graph.intercept((request) => (isCreation(request) ? refused : undefined));

      const failed = await world.signIn();

      expectError(failed.response, 'SYNC_SETUP_FAILED');
      stop();
      const { jwt } = await world.signIn();
      expect(jwt).not.toBeNull();
      expect(world.graph.subscriptions().map((one) => one.id)).toEqual([stateRow(world).subscription_id]);
    });

    test('for an active account no catch-up is requested', async () => {
      const world = createApiWorld();
      await world.signIn();
      await world.settled();

      await world.signIn();

      expect(stateRow(world).catch_up_requested_at).toBeNull();
    });
  });

  describe('a sign-in that fails leaves a JWT that the UI already holds as it was (4.1)', () => {
    test.each<[string, string, (world: ApiWorld) => Promise<Response>]>([
      [
        'the user declines at Microsoft',
        'OAUTH_ACCESS_DENIED',
        async (world) => {
          const attempt = await begin(world);
          return world.callback({ error: 'access_denied', state: attempt.state }, attempt.cookie);
        },
      ],
      [
        'Microsoft refuses the code',
        'OAUTH_CODE_EXCHANGE_FAILED',
        async (world) => {
          const attempt = await begin(world);
          world.microsoft.answerNext(400, refusal('invalid_grant', 70008, 'The code has expired.'));
          return finish(world, attempt);
        },
      ],
      [
        'the mailbox work of the sign-in fails, after its tokens were stored',
        'SYNC_SETUP_FAILED',
        async (world) => {
          // The subscription has run out, and Graph creates no new one.
          const old = world.graph.subscriptions()[0].id;
          world.graph.removeSubscription(old);
          await world.mirror.syncStates.storeSubscriptionExpiry(
            accountRow(world).id,
            old,
            new Date(Date.now() - 60_000).toISOString(),
          );
          world.graph.intercept((request) => (isCreation(request) ? refused : undefined));
          return (await world.signIn()).response;
        },
      ],
    ])('when %s', async (_when, code, signInThatFails) => {
      const world = createApiWorld();
      const first = await world.signIn();
      await world.settled();

      const failed = await signInThatFails(world);

      expectError(failed, code);
      expect(accountRow(world).status).toBe('active');
      const answer = await world.call(world.handlers.folders, 'GET', FOLDER_LIST, { jwt: first.jwt ?? '' });
      expect(answer.status).toBe(200);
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
      // Only access_denied means that the user declined. These three are near it in meaning.
      ['consent that Microsoft still wants', { error: 'consent_required' }],
      ['a sign-in that Microsoft still wants', { error: 'login_required' }],
      ['a step that Microsoft wants from the user', { error: 'interaction_required' }],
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

    test('when the code is the one of another attempt, so that the verifier does not fit it (PKCE)', async () => {
      const world = createApiWorld();
      const first = await begin(world);
      const second = await begin(world);

      // The state and the cookie are those of the second attempt, so step 1 passes.
      const response = await world.callback({ code: first.code, state: second.state }, second.cookie);

      expectError(response, 'OAUTH_CODE_EXCHANGE_FAILED');
      // What Microsoft refused: the verifier it was sent fits the second attempt and not the code.
      expect(world.microsoft.requests).toHaveLength(1);
      const challenge = createHash('sha256')
        .update(world.microsoft.requests[0].form.code_verifier)
        .digest('base64url');
      expect(challenge).toBe(second.sent.get('code_challenge'));
      expect(challenge).not.toBe(first.sent.get('code_challenge'));
      expect(world.microsoft.issued).toEqual([]);
      expect(world.accounts.rows()).toEqual([]);
    });

    test('when the client secret is not the one that Microsoft knows', async () => {
      const world = createApiWorld({ env: { MICROSOFT_CLIENT_SECRET: 'not-the-secret-of-the-app' } });

      const { response } = await world.signIn();

      expectError(response, 'OAUTH_CODE_EXCHANGE_FAILED');
      expect(world.microsoft.requests).toHaveLength(1);
      expect(world.microsoft.issued).toEqual([]);
      expect(world.accounts.rows()).toEqual([]);
    });

    const directoryTenant = '72f988bf-86f1-41af-91ab-2d7cd011db47';

    // An answer or an ID token that fails the checks of steps 3 and 4.
    test.each<[string, (world: ApiWorld) => void]>([
      [
        'Microsoft answers with an error page',
        (world) => world.microsoft.answerNext(503, '<html>Service unavailable</html>'),
      ],
      ['the answer is empty', (world) => world.microsoft.answerNext(200, {})],
      [
        'the answer brings no access token',
        (world) => {
          world.microsoft.issuesAccessTokens = false;
        },
      ],
      [
        'the answer brings no refresh token',
        (world) => {
          world.microsoft.issuesRefreshTokens = false;
        },
      ],
      [
        'the answer brings no ID token',
        (world) => {
          world.microsoft.issuesIdTokens = false;
        },
      ],
      [
        'the ID token is for another app',
        (world) => {
          world.microsoft.idTokenClaims = { aud: 'another-app' };
        },
      ],
      [
        'the ID token is from the tenant of a directory',
        (world) => {
          world.microsoft.idTokenClaims = {
            tid: directoryTenant,
            iss: `https://login.microsoftonline.com/${directoryTenant}/v2.0`,
          };
        },
      ],
      // Each of the two claims is checked: here the issuer is the right one.
      [
        'the ID token names the issuer of personal accounts but the tenant of a directory',
        (world) => {
          world.microsoft.idTokenClaims = { tid: directoryTenant };
        },
      ],
      [
        'the ID token names another issuer',
        (world) => {
          world.microsoft.idTokenClaims = { iss: `https://login.example.com/${PERSONAL_TENANT_ID}/v2.0` };
        },
      ],
      [
        'the ID token has expired',
        (world) => {
          world.microsoft.idTokenClaims = { exp: Math.floor(Date.now() / 1000) - 1 };
        },
      ],
      [
        'the ID token has no expiry',
        (world) => {
          world.microsoft.idTokenClaims = { exp: undefined };
        },
      ],
      [
        'the ID token has no oid',
        (world) => {
          world.microsoft.idTokenClaims = { oid: undefined };
        },
      ],
      [
        'the ID token has neither email nor preferred_username',
        (world) => {
          world.microsoft.user.email = undefined;
          world.microsoft.user.preferredUsername = undefined;
        },
      ],
    ])('when %s', async (_when, arrange) => {
      const world = createApiWorld();
      const attempt = await begin(world);
      arrange(world);

      const response = await finish(world, attempt);

      expectError(response, 'OAUTH_CODE_EXCHANGE_FAILED');
      // Nothing is stored for a sign-in that did not pass its checks, and Graph is not asked.
      expect(world.accounts.rows()).toEqual([]);
      expect(world.graph.requests).toEqual([]);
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

  // Only Mail.ReadWrite and Mail.Send are required, and only the last segment of an entry counts.
  test.each([
    ['Mail.Read is left out, which Mail.ReadWrite includes', 'openid profile email Mail.ReadWrite Mail.Send'],
    [
      'the scopes are addresses of another host',
      'openid profile https://outlook.office.com/Mail.ReadWrite https://outlook.office.com/Mail.Send',
    ],
  ])('a sign-in completes when %s (step 5)', async (_what, scope) => {
    const world = createApiWorld();
    world.microsoft.scope = scope;

    const { jwt, error } = await world.signIn();

    expect(error).toBeNull();
    expect(jwt).not.toBeNull();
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

    test.each([
      ['xkim@example.com', 'ends in an allowed address'],
      ['kim@example.com.attacker.example', 'starts with an allowed address'],
      ['kim@example.net', 'has the name of an allowed address at another domain'],
      ['sam@example.com', 'has the domain of an allowed address'],
    ])('%s may not sign in: it only %s', async (email) => {
      const world = createApiWorld({ env: { ALLOWED_EMAILS: 'kim@example.com, lee@example.org' } });
      world.microsoft.user = { ...world.microsoft.user, email, preferredUsername: email };
      const empty = world.stored();

      const { response } = await world.signIn();

      expectError(response, 'ACCOUNT_NOT_ALLOWED');
      expect(world.stored()).toBe(empty);
    });

    test.each(['kim@example.com', 'lee@example.org', 'max@example.net'])(
      '%s may sign in, wherever it stands in the list',
      async (email) => {
        const world = createApiWorld({
          env: { ALLOWED_EMAILS: 'kim@example.com, lee@example.org, max@example.net' },
        });
        world.microsoft.user = { ...world.microsoft.user, email, preferredUsername: email };

        const { jwt, error } = await world.signIn();

        expect(error).toBeNull();
        expect(jwt).not.toBeNull();
      },
    );

    test('an account that signed in before is refused as well once the list does not name it, and its row stays as it was', async () => {
      const before = createApiWorld({ env: { ALLOWED_EMAILS: 'someone@example.com, kim@example.com' } });
      expect((await before.signIn()).error).toBeNull();
      await before.settled();
      // The owner takes the address off the list. The next deployment reads the new value, and
      // finds the same database.
      const world = createApiWorld({
        env: { ...before.env, ALLOWED_EMAILS: 'kim@example.com' },
        stores: () => ({
          accounts: before.accounts,
          syncStates: before.mirror.syncStates,
          folders: before.mirror.folders,
          messages: before.mirror.messages,
          deliveries: before.deliveries,
        }),
      });
      world.microsoft.user = before.microsoft.user;
      const stored = before.stored();

      const { response } = await world.signIn();

      expectError(response, 'ACCOUNT_NOT_ALLOWED');
      expect(before.stored()).toBe(stored);
    });

    test('an address that only holds an allowed one is not allowed', async () => {
      const world = createApiWorld({ env: { ALLOWED_EMAILS: 'someone@example.com.attacker.example' } });

      const { response } = await world.signIn();

      expectError(response, 'ACCOUNT_NOT_ALLOWED');
    });
  });

  describe('when two steps fail at once, the earlier one gives the code (4.1)', () => {
    const tooFewScopes = 'openid profile email Mail.Read';

    test('an ID token that fails step 4 comes before scopes that fail step 5', async () => {
      const world = createApiWorld();
      world.microsoft.idTokenClaims = { aud: 'another-app' };
      world.microsoft.scope = tooFewScopes;

      const { response } = await world.signIn();

      expectError(response, 'OAUTH_CODE_EXCHANGE_FAILED');
    });

    test('scopes that fail step 5 come before an account that step 6 does not allow', async () => {
      const world = createApiWorld({ env: { ALLOWED_EMAILS: 'kim@example.com' } });
      world.microsoft.scope = tooFewScopes;

      const { response } = await world.signIn();

      expectError(response, 'OAUTH_INSUFFICIENT_SCOPE');
    });

    test('an account that step 6 does not allow comes before a mailbox that step 8 cannot use', async () => {
      const world = createApiWorld({ env: { ALLOWED_EMAILS: 'kim@example.com' } });
      world.graph.mailboxEnabled = false;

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

    test('at a later sign-in as well, when repair needs Graph (step 8, 5.11)', async () => {
      const world = createApiWorld();
      await world.signIn();
      await world.settled();
      const old = world.graph.subscriptions()[0].id;
      world.graph.removeSubscription(old);
      await world.mirror.syncStates.storeSubscriptionExpiry(
        accountRow(world).id,
        old,
        new Date(Date.now() - 60_000).toISOString(),
      );
      world.graph.mailboxEnabled = false;

      const { response } = await world.signIn();

      expectError(response, 'MAILBOX_NOT_AVAILABLE');
    });

    test('when Graph does not support the mailbox for REST: its second code for the same', async () => {
      const world = createApiWorld();
      world.graph.intercept(() => ({ status: 404, body: graphError('MailboxNotSupportedForRESTAPI') }));

      const { response } = await world.signIn();

      expectError(response, 'MAILBOX_NOT_AVAILABLE');
      // It is no failure that another try could mend: Graph was asked once.
      expect(world.graph.requests).toHaveLength(1);
      expect(world.handedOver).toEqual([]);
      expect(world.logged[0]).toMatchObject({
        event: 'sign-in-failed',
        fields: { code: 'MAILBOX_NOT_AVAILABLE', providerCode: 'MailboxNotSupportedForRESTAPI' },
      });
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

    // Microsoft has issued the tokens, and Graph takes none of them.
    test('when Graph answers 401 to the new tokens, also after a renewal', async () => {
      const world = createApiWorld();
      world.graph.intercept(() => ({ status: 401, body: graphError('InvalidAuthenticationToken') }));

      const { response, jwt } = await world.signIn();

      expectError(response, 'SYNC_SETUP_FAILED');
      expect(jwt).toBeNull();
    });

    // When the subscription or the Inbox setup fails, step 1 has stored the folder tree
    // already. The next sign-in does not go on from the step that failed (5.3).
    test.each(steps.slice(1))(
      'when %s fails, the next sign-in starts again at step 1: the folder round comes before anything else (5.3)',
      async (_step, isTheStep) => {
        const world = createApiWorld();
        addMail(world.graph, 'inbox-id', 3);
        const stop = world.graph.intercept((request) => (isTheStep(request) ? refused : undefined));
        const failed = await world.signIn();
        expectError(failed.response, 'SYNC_SETUP_FAILED');
        expect(stateRow(world).folders_delta_link).not.toBeNull();
        stop();
        const before = world.graph.requests.length;

        const second = await world.signIn();

        expect(second.jwt).not.toBeNull();
        const sent = world.graph.requests.slice(before);
        // The folder round first, and the step that had failed after it.
        expect(`${sent[0]?.method} ${sent[0]?.path}`).toBe(`GET ${FOLDER_CHANGES}`);
        expect(sent.slice(1).some(isTheStep)).toBe(true);
      },
    );

    test.each<[string, number, string, string]>([
      ['Graph is unavailable', 503, 'ServiceUnavailable', 'PROVIDER_UNAVAILABLE'],
      ['Graph is limiting the requests', 429, 'ApplicationThrottled', 'RATE_LIMITED'],
    ])('when %s through every try of the mailbox work', async (_when, status, graphCode, failure) => {
      const world = createApiWorld();
      world.graph.intercept(() => ({ status, body: graphError(graphCode), headers: { 'retry-after': '0' } }));

      const { response, jwt } = await world.signIn();

      expectError(response, 'SYNC_SETUP_FAILED');
      expect(jwt).toBeNull();
      // Background work: the first call was tried three times before the sign-in gave up (3.4).
      expect(world.graph.requests).toHaveLength(3);
      expect(world.handedOver).toEqual([]);
      expect(world.logged).toHaveLength(1);
      expect(world.logged[0]).toMatchObject({
        event: 'sign-in-failed',
        fields: { code: 'SYNC_SETUP_FAILED', failure, providerCode: graphCode },
      });
    });

    test('when Microsoft cannot reach the webhook, so that Graph creates no subscription', async () => {
      const world = createApiWorld();
      world.graph.webhook = async () => {
        throw new TypeError('fetch failed');
      };

      const { response, jwt } = await world.signIn();

      expectError(response, 'SYNC_SETUP_FAILED');
      expect(jwt).toBeNull();
      expect(world.graph.handshakes).toEqual([TEST_WEBHOOK_URL]);
      expect(world.graph.subscriptions()).toEqual([]);
      expect(stateRow(world).subscription_id).toBeNull();
      expect(world.logged[0]).toMatchObject({
        event: 'sign-in-failed',
        fields: { code: 'SYNC_SETUP_FAILED', failure: 'PROVIDER_REJECTED', providerCode: 'ValidationError' },
      });
    });

    test('when the store cannot write that mailbox setup is complete', async () => {
      const world = createApiWorld({
        stores: (stores) => ({
          ...stores,
          syncStates: {
            ...stores.syncStates,
            completeMailboxSetup: async () => {
              throw new Error('The store could not be written.');
            },
          },
        }),
      });

      const { response, jwt } = await world.signIn();

      // Without that write no catch-up and no daily run takes up the account before the next sign-in.
      expectError(response, 'SYNC_SETUP_FAILED');
      expect(jwt).toBeNull();
      expect(stateRow(world).initial_synced_at).toBeNull();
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

    // Steps 7 and 8 call the stores many times, and any of these calls can fail. If one failed
    // unnoticed, the UI would get a JWT for an account whose new tokens are not stored, or
    // whose subscription nobody has looked at. This engine ends the sign-in when a call fails.
    // An engine that repeated the call, or got both steps done without it, could hand out a JWT
    // (4.1). The contract leaves that open, and this test does not.
    test.each<[string, (world: ApiWorld) => Promise<void>]>([
      ['a first sign-in', async () => undefined],
      [
        // Its subscription is still live. So step 8 asks Graph for nothing, and does not notice
        // when the new tokens are missing.
        'the sign-in of an account that needs one',
        async (world) => {
          await world.signIn();
          await world.settled();
          const row = accountRow(world);
          expect(await world.accounts.markReauthRequired(row.id, row.updated_at)).toBe(true);
        },
      ],
    ])('whichever one call of a store fails, at %s', async (_which, prepare) => {
      /** The sign-in at which the call with this number fails, from 1 on. None fails at 0. */
      const signInWith = async (
        failing: number,
      ): Promise<{ world: ApiWorld; response: Response; calls: string[] }> => {
        const asked: string[] = [];
        let failsAt = 0;
        const world = createApiWorld({ stores: watched(asked, () => asked.length === failsAt) });
        await prepare(world);
        asked.length = 0;
        failsAt = failing;
        const { response } = await world.signIn();
        // What follows the answer has not begun yet, so these are the calls of steps 7 and 8.
        const calls = [...asked];
        failsAt = 0;
        await world.settled();
        return { world, response, calls };
      };
      const { response: usual, calls } = await signInWith(0);
      expect(fragmentOf(usual).has('token')).toBe(true);

      const answers: string[] = [];
      for (const [index, call] of calls.entries()) {
        const { world, response } = await signInWith(index + 1);
        answers.push(`${call}: ${response.headers.get('location')}`);
        // And the next sign-in completes, as after any other failure of these steps.
        expect((await world.signIn()).jwt).not.toBeNull();
      }
      expect(answers).toEqual(calls.map((call) => `${call}: ${TEST_FRONTEND_URL}#error=SYNC_SETUP_FAILED`));
    }, 60_000);

    test('the tokens that step 7 stored are kept, and the account stays active', async () => {
      const world = createApiWorld();
      world.graph.intercept((request) => (request.path === INBOX_MESSAGES ? refused : undefined));

      const { response } = await world.signIn();

      expectError(response, 'SYNC_SETUP_FAILED');
      const row = accountRow(world);
      expect(row.status).toBe('active');
      const issued = world.microsoft.issued[0];
      expect(
        openSealedTokenCache(row.token_cache_ciphertext ?? '', row.id, world.env.ENCRYPTION_KEY ?? ''),
      ).toContain(issued.refreshToken ?? 'no-refresh-token');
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

    // The world gives the engine a log of its own. What reaches the console went around it.
    test('no secret goes to the console, past the log: no JWT, cookie, token or setting', async () => {
      const written: string[] = [];
      for (const method of ['debug', 'error', 'info', 'log', 'warn'] as const) {
        // `format` makes the text that the console would print, also of an object or an error.
        jest.spyOn(console, method).mockImplementation((...given: unknown[]) => {
          written.push(format(...given));
        });
      }
      const world = createApiWorld();

      const attempt = await begin(world);
      const jwt = fragmentOf(await finish(world, attempt)).get('token');
      await world.settled();
      // A JWT and a cookie that hold, and one of each that does not.
      for (const sent of [`${jwt}`, `${jwt}x`]) {
        await world.call(world.handlers.folders, 'GET', FOLDER_LIST, { jwt: sent });
      }
      const next = await begin(world);
      await world.callback({ code: next.code, state: next.state }, `${next.cookie}x`);

      const { env, microsoft } = world;
      const secrets = [
        jwt,
        ...[attempt, next].map(({ cookie }) => cookie.slice('vm_oauth='.length)),
        ...microsoft.issued.flatMap((tokens) => Object.values(tokens)),
        env.MICROSOFT_CLIENT_SECRET,
        env.SUPABASE_SERVICE_ROLE_KEY,
        env.JWT_SECRET,
        env.ENCRYPTION_KEY,
        env.CRON_SECRET,
      ];
      // Every secret of the list exists, and none of them was written.
      const text = written.join('\n');
      expect(secrets.filter((secret) => !secret || text.includes(secret))).toEqual([]);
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
