import { createHash, randomBytes, randomUUID } from 'node:crypto';

import type { AccountRow, TokenStore } from '../../src/db/accounts';
import { createInMemoryAccountStore } from '../../src/db/accounts.memory';
import type { InMemoryAccountStore } from '../../src/db/accounts.memory';
import * as authModule from '../../src/providers/graph/auth';
import { createGraphAuth } from '../../src/providers/graph/auth';
import type {
  GraphAuth,
  GraphAuthConfig,
  GraphAuthOptions,
  TokenLayer,
} from '../../src/providers/graph/auth';
import { ProviderError } from '../../src/types/provider';
import type {
  CodeExchange,
  EmailProvider,
  Mailbox,
  OAuthGrant,
  OAuthStart,
  ProviderErrorCode,
} from '../../src/types/provider';
import {
  AUTHORIZE_ENDPOINT,
  PERSONAL_TENANT_ID,
  SCOPES_AS_SHORT_NAMES,
  SCOPES_AS_URLS,
  TOKEN_ENDPOINT,
  createFakeMicrosoft,
  refusal,
} from '../helpers/fake-microsoft';
import type { FakeMicrosoft } from '../helpers/fake-microsoft';
import {
  openSealedTokenCache,
  parseTokenCache,
  sealTokenCache,
  tokensIn,
} from '../helpers/sealed-token-cache';
import type { SerializedTokenCache } from '../helpers/sealed-token-cache';

// Microsoft is faked at the HTTP boundary (CONTRACT.md 2.2): the engine's own code and the real
// MSAL run, and only `fetch` is replaced. No test here uses a network or a database.

const CLIENT_ID = '11111111-2222-4333-8444-555555555555';
const CLIENT_SECRET = 'client-secret-of-the-test-app';
const REDIRECT_URI = 'http://localhost:3000/api/v1/auth/microsoft/callback';
// A new key for every run, so no key is written down anywhere.
const ENCRYPTION_KEY = randomBytes(32).toString('base64');

// The scopes of CONTRACT.md 3.3.
const SIGN_IN_SCOPES = [
  'openid',
  'profile',
  'email',
  'offline_access',
  'Mail.Read',
  'Mail.ReadWrite',
  'Mail.Send',
];

interface World {
  microsoft: FakeMicrosoft;
  accounts: InMemoryAccountStore;
  auth: GraphAuth;
}

interface WorldOptions {
  config?: Partial<GraphAuthConfig>;
  /** Puts something between the token layer and the store, such as a store that fails. */
  tokenStore?: (accounts: InMemoryAccountStore) => TokenStore;
}

function createWorld(options: WorldOptions = {}): World {
  const microsoft = createFakeMicrosoft({ clientId: CLIENT_ID, clientSecret: CLIENT_SECRET });
  const accounts = createInMemoryAccountStore();
  const auth = createGraphAuth({
    config: {
      clientId: CLIENT_ID,
      clientSecret: CLIENT_SECRET,
      tenant: 'consumers',
      redirectUri: REDIRECT_URI,
      encryptionKey: ENCRYPTION_KEY,
      ...options.config,
    },
    tokenStore: options.tokenStore?.(accounts) ?? accounts,
    fetch: microsoft.fetch,
  });
  return { microsoft, accounts, auth };
}

/** The three values the login route generates for one sign-in attempt (4.5). */
function newSignInAttempt(): OAuthStart {
  return {
    state: randomBytes(32).toString('base64url'),
    nonce: randomBytes(16).toString('base64url'),
    codeVerifier: randomBytes(32).toString('base64url'),
  };
}

/** The user signs in at the address the engine built, and Microsoft sends a code back. */
async function startSignIn(world: World): Promise<{ signInUrl: string; exchange: CodeExchange }> {
  const attempt = newSignInAttempt();
  const signInUrl = await world.auth.initiateOAuth(attempt);
  const { code } = world.microsoft.authorize(signInUrl);
  return {
    signInUrl,
    exchange: { code, nonce: attempt.nonce, codeVerifier: attempt.codeVerifier },
  };
}

async function redeem(world: World): Promise<OAuthGrant> {
  const { exchange } = await startSignIn(world);
  return world.auth.exchangeCode(exchange);
}

async function failureOf(work: Promise<unknown>): Promise<unknown> {
  try {
    await work;
  } catch (error) {
    return error;
  }
  throw new Error('Expected a failure, and there was none.');
}

/** A failure at Microsoft, in the engine's own words: never Microsoft's text, never a token. */
function expectProviderError(error: unknown, code: ProviderErrorCode): ProviderError {
  expect(error).toBeInstanceOf(ProviderError);
  const failure = error as ProviderError;
  expect(failure.code).toBe(code);
  expect(failure.message).not.toMatch(/AADSTS|access-token|refresh-token|signature/);
  return failure;
}

/**
 * What the callback does with a grant (4.1, step 7): it chooses the account's id, has the tokens
 * sealed for that id, and stores them with the rest.
 */
async function signIn(world: World, accountId: string = randomUUID()): Promise<string> {
  const grant = await redeem(world);
  const saved = await world.accounts.saveSignIn({
    accountId,
    microsoftUserId: grant.providerUserId,
    email: grant.email,
    displayName: grant.displayName,
    tokenCacheCiphertext: await grant.sealTokens(accountId),
    grantedScopes: grant.grantedScopes,
  });
  if (saved.status !== 'saved') {
    throw new Error('The sign-in was not stored.');
  }
  return accountId;
}

function rowOf(world: World, accountId: string): AccountRow {
  const row = world.accounts.rows().find((candidate) => candidate.id === accountId);
  if (row === undefined) {
    throw new Error('The store holds no such account.');
  }
  return row;
}

/** The tokens the store holds for an account, read the way CONTRACT.md 3.3 says they are kept. */
function storedTokens(world: World, accountId: string): ReturnType<typeof tokensIn> {
  const sealed = rowOf(world, accountId).token_cache_ciphertext;
  if (sealed === null) {
    throw new Error('The account holds no tokens.');
  }
  return tokensIn(openSealedTokenCache(sealed, accountId, ENCRYPTION_KEY));
}

/** The requests that asked Microsoft for a refresh, in order. */
function refreshesSent(world: World): FakeMicrosoft['requests'] {
  return world.microsoft.requests.filter((request) => request.form.grant_type === 'refresh_token');
}

/** The account store as the token layer sees it, with some of its methods replaced. */
function storeWith(accounts: InMemoryAccountStore, replaced: Partial<TokenStore>): TokenStore {
  return {
    getTokens: (accountId) => accounts.getTokens(accountId),
    updateAccountTokens: (accountId, tokens) => accounts.updateAccountTokens(accountId, tokens),
    markReauthRequired: (accountId, seenUpdatedAt) =>
      accounts.markReauthRequired(accountId, seenUpdatedAt),
    ...replaced,
  };
}

/** Puts another cache in the store for an account, sealed the way CONTRACT.md 3.3 says. */
async function changeStoredCache(
  world: World,
  accountId: string,
  change: (cache: SerializedTokenCache) => void,
): Promise<void> {
  const row = rowOf(world, accountId);
  if (row.token_cache_ciphertext === null) {
    throw new Error('The account holds no tokens.');
  }
  const cache = parseTokenCache(
    openSealedTokenCache(row.token_cache_ciphertext, accountId, ENCRYPTION_KEY),
  );
  change(cache);
  await world.accounts.updateAccountTokens(accountId, {
    tokenCacheCiphertext: sealTokenCache(JSON.stringify(cache), accountId, ENCRYPTION_KEY),
    grantedScopes: row.granted_scopes,
  });
}

/** A failure that is not Microsoft's: the caller answers it with INTERNAL_ERROR. */
function expectInternalError(error: unknown): Error {
  expect(error).toBeInstanceOf(Error);
  expect(error).not.toBeInstanceOf(ProviderError);
  const failure = error as Error;
  expect(failure.message).not.toMatch(/access-token|refresh-token|signature|v1\./);
  return failure;
}

/** Lets everything that is ready to run, run. */
const settle = (): Promise<void> => new Promise((resolve) => setImmediate(resolve));

describe('createGraphAuth', () => {
  test('accepts no tenant but consumers', () => {
    for (const tenant of ['common', 'organizations', 'Consumers', '']) {
      expect(() => createWorld({ config: { tenant } })).toThrow('MICROSOFT_TENANT');
    }
  });

  test.each<[string, Partial<GraphAuthConfig>]>([
    ['MICROSOFT_CLIENT_ID', { clientId: '' }],
    ['MICROSOFT_CLIENT_SECRET', { clientSecret: '' }],
    ['MICROSOFT_REDIRECT_URI', { redirectUri: '' }],
  ])('refuses an empty %s', (variable, config) => {
    expect(() => createWorld({ config })).toThrow(variable);
  });

  test('does not repeat the client secret when another variable is wrong', () => {
    let message = '';
    try {
      createWorld({ config: { tenant: 'common', redirectUri: '' } });
    } catch (error) {
      message = error instanceof Error ? error.message : String(error);
    }

    expect(message).not.toBe('');
    expect(message).not.toContain(CLIENT_SECRET);
  });

  test.each([
    ['of 31 bytes', randomBytes(31).toString('base64')],
    ['of 33 bytes', randomBytes(33).toString('base64')],
    ['of 32 bytes in hexadecimal', randomBytes(32).toString('hex')],
    ['with no base64 character in it', '!'.repeat(44)],
    ['that is empty', ''],
  ])('refuses an encryption key %s, and does not repeat it', (_label, encryptionKey) => {
    let message = '';
    try {
      createWorld({ config: { encryptionKey } });
    } catch (error) {
      message = error instanceof Error ? error.message : String(error);
    }

    expect(message).toContain('ENCRYPTION_KEY');
    if (encryptionKey !== '') {
      expect(message).not.toContain(encryptionKey);
    }
  });
});

describe('initiateOAuth', () => {
  test('builds the sign-in address for personal accounts, with PKCE (T1.1)', async () => {
    const { auth } = createWorld();
    const attempt = newSignInAttempt();

    const address = new URL(await auth.initiateOAuth(attempt));

    expect(address.origin + address.pathname).toBe(AUTHORIZE_ENDPOINT);
    const query = address.searchParams;
    expect(query.get('client_id')).toBe(CLIENT_ID);
    expect(query.get('response_type')).toBe('code');
    expect(query.get('redirect_uri')).toBe(REDIRECT_URI);
    expect(query.get('response_mode')).toBe('query');
    expect(query.get('scope')?.split(' ').sort()).toEqual([...SIGN_IN_SCOPES].sort());
    expect(query.get('state')).toBe(attempt.state);
    expect(query.get('nonce')).toBe(attempt.nonce);
    expect(query.get('code_challenge')).toBe(
      createHash('sha256').update(attempt.codeVerifier).digest('base64url'),
    );
    expect(query.get('code_challenge_method')).toBe('S256');
  });

  test('sends no request to Microsoft', async () => {
    const { auth, microsoft } = createWorld();

    await auth.initiateOAuth(newSignInAttempt());

    expect(microsoft.requests).toEqual([]);
  });

  test('keeps the code verifier and the client secret out of the address', async () => {
    const { auth } = createWorld();
    const attempt = newSignInAttempt();

    const address = await auth.initiateOAuth(attempt);

    expect(address).not.toContain(attempt.codeVerifier);
    expect(address).not.toContain(CLIENT_SECRET);
  });
});

describe('exchangeCode', () => {
  test('redeems the code with the verifier of this attempt and the same redirect address (T1.2)', async () => {
    const world = createWorld();
    const { signInUrl, exchange } = await startSignIn(world);

    await world.auth.exchangeCode(exchange);

    expect(world.microsoft.requests).toHaveLength(1);
    const [request] = world.microsoft.requests;
    const sentAtLogin = new URL(signInUrl).searchParams;
    expect(request.method).toBe('POST');
    expect(request.url).toBe(TOKEN_ENDPOINT);
    expect(request.form.grant_type).toBe('authorization_code');
    expect(request.form.code).toBe(exchange.code);
    expect(request.form.code_verifier).toBe(exchange.codeVerifier);
    expect(createHash('sha256').update(request.form.code_verifier).digest('base64url')).toBe(
      sentAtLogin.get('code_challenge'),
    );
    expect(request.form.redirect_uri).toBe(sentAtLogin.get('redirect_uri'));
    expect(request.form.client_id).toBe(CLIENT_ID);
    expect(request.form.client_secret).toBe(CLIENT_SECRET);
    expect(request.form.scope.split(' ').sort()).toEqual([...SIGN_IN_SCOPES].sort());
  });

  test('reports who signed in and what was granted', async () => {
    const world = createWorld();
    world.microsoft.scope = SCOPES_AS_URLS;

    const grant = await redeem(world);

    expect(grant.providerUserId).toBe(world.microsoft.user.oid);
    expect(grant.email).toBe('someone@example.com');
    expect(grant.displayName).toBe('Some One');
    expect(grant.grantedScopes).toBe(SCOPES_AS_URLS);
  });

  test('hands out no token: a grant holds four facts and a way to seal', async () => {
    const world = createWorld();

    const grant = await redeem(world);

    expect(Object.keys(grant).sort()).toEqual([
      'displayName',
      'email',
      'grantedScopes',
      'providerUserId',
      'sealTokens',
    ]);
    const [issued] = world.microsoft.issued;
    const facts = JSON.stringify(grant);
    expect(facts).not.toContain(issued.accessToken);
    expect(facts).not.toContain(issued.refreshToken);
    expect(facts).not.toContain(issued.idToken);
  });

  test('takes preferred_username when the ID token has no email claim', async () => {
    const world = createWorld();
    world.microsoft.user.email = undefined;

    const grant = await redeem(world);

    expect(grant.email).toBe('someone@outlook.com');
  });

  test('has no display name when the ID token has no name', async () => {
    const world = createWorld();
    world.microsoft.user.name = undefined;

    const grant = await redeem(world);

    expect(grant.displayName).toBeNull();
  });

  test('stores nothing itself: the caller stores the grant (4.1, step 7)', async () => {
    const world = createWorld();

    await redeem(world);

    expect(world.accounts.rows()).toEqual([]);
  });

  describe('fails with OAUTH_CODE_EXCHANGE_FAILED when', () => {
    const otherTenant = '72f988bf-86f1-41af-91ab-2d7cd011db47';
    type Arrange = (world: World, exchange: CodeExchange) => CodeExchange | void;

    test.each<[string, Arrange]>([
      ['Microsoft does not know the code', (_world, exchange) => ({ ...exchange, code: 'made-up' })],
      [
        'the code verifier is not the one of this attempt',
        (_world, exchange) => ({ ...exchange, codeVerifier: newSignInAttempt().codeVerifier }),
      ],
      [
        'the nonce is not the one of this attempt',
        (_world, exchange) => ({ ...exchange, nonce: newSignInAttempt().nonce }),
      ],
      ['Microsoft cannot be reached', (world) => world.microsoft.failNext(new TypeError('fetch failed'))],
      [
        'Microsoft answers with an error page',
        (world) => world.microsoft.answerNext(503, '<html>Service unavailable</html>'),
      ],
      [
        'Microsoft is temporarily unavailable',
        (world) =>
          world.microsoft.answerNext(503, {
            error: 'temporarily_unavailable',
            error_description: 'AADSTS90033: A transient error has occurred.',
          }),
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
        'the ID token is from a tenant that is not the one of personal accounts',
        (world) => {
          world.microsoft.idTokenClaims = {
            tid: otherTenant,
            iss: `https://login.microsoftonline.com/${otherTenant}/v2.0`,
          };
        },
      ],
      [
        'the ID token names the issuer of personal accounts but the tenant of a directory',
        (world) => {
          world.microsoft.idTokenClaims = { tid: otherTenant };
        },
      ],
      [
        'the ID token names another issuer',
        (world) => {
          world.microsoft.idTokenClaims = {
            iss: `https://login.example.com/${PERSONAL_TENANT_ID}/v2.0`,
          };
        },
      ],
      [
        'the ID token names the tenant of personal accounts, and the issuer of a directory',
        (world) => {
          world.microsoft.idTokenClaims = {
            iss: `https://login.microsoftonline.com/${otherTenant}/v2.0`,
          };
        },
      ],
      [
        'the ID token names the issuer without its version',
        (world) => {
          world.microsoft.idTokenClaims = {
            iss: `https://login.microsoftonline.com/${PERSONAL_TENANT_ID}/`,
          };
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
    ])('%s', async (_label, arrange) => {
      const world = createWorld();
      const { exchange } = await startSignIn(world);
      const changed = arrange(world, exchange) ?? exchange;

      const error = await failureOf(world.auth.exchangeCode(changed));

      expectProviderError(error, 'OAUTH_CODE_EXCHANGE_FAILED');
    });

    test('the client secret is wrong', async () => {
      const world = createWorld({ config: { clientSecret: 'not-the-secret-of-the-app' } });
      const { exchange } = await startSignIn(world);

      const error = await failureOf(world.auth.exchangeCode(exchange));

      expectProviderError(error, 'OAUTH_CODE_EXCHANGE_FAILED');
    });

    test('the code has been redeemed before', async () => {
      const world = createWorld();
      const { exchange } = await startSignIn(world);
      await world.auth.exchangeCode(exchange);

      const error = await failureOf(world.auth.exchangeCode(exchange));

      expectProviderError(error, 'OAUTH_CODE_EXCHANGE_FAILED');
    });
  });

  test("keeps Microsoft's error code and the id of the request, for the log (3.7)", async () => {
    const world = createWorld();
    const { exchange } = await startSignIn(world);

    const error = await failureOf(world.auth.exchangeCode({ ...exchange, code: 'made-up' }));

    const failure = expectProviderError(error, 'OAUTH_CODE_EXCHANGE_FAILED');
    expect(failure.providerCode).toBe('invalid_grant');
    expect(failure.providerRequestId).toMatch(/^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/);
  });

  test.each([
    ['Mail.Send was not granted', 'openid profile email Mail.Read Mail.ReadWrite'],
    ['Mail.ReadWrite was not granted', 'openid profile email Mail.Read Mail.Send'],
    ['neither was granted', 'openid profile email Mail.Read'],
    [
      'a scope only looks like Mail.ReadWrite',
      'openid profile email Mail.Read Mail.ReadWrite.Shared Mail.Send',
    ],
  ])('fails with OAUTH_INSUFFICIENT_SCOPE when %s', async (_label, scope) => {
    const world = createWorld();
    world.microsoft.scope = scope;

    const error = await failureOf(redeem(world));

    expectProviderError(error, 'OAUTH_INSUFFICIENT_SCOPE');
  });

  test.each([
    ['short names', SCOPES_AS_SHORT_NAMES],
    ['URLs', SCOPES_AS_URLS],
    ['URLs in lower case', SCOPES_AS_URLS.toLowerCase()],
    ['short names in upper case', 'MAIL.READ MAIL.READWRITE MAIL.SEND'],
  ])('accepts the granted scopes spelled as %s, and reports them unchanged', async (_label, scope) => {
    const world = createWorld();
    world.microsoft.scope = scope;

    const grant = await redeem(world);

    expect(grant.grantedScopes).toBe(scope);
  });
});

describe('sealTokens', () => {
  test('gives text of the form v1.<iv>.<ciphertext>.<tag>, with no token readable in it (T1.3)', async () => {
    const world = createWorld();
    const grant = await redeem(world);

    const sealed = await grant.sealTokens(randomUUID());

    // A 12-byte IV is 16 characters of base64url, and a 16-byte tag is 22.
    expect(sealed).toMatch(/^v1\.[\w-]{16}\.[\w-]+\.[\w-]{22}$/);
    const [issued] = world.microsoft.issued;
    expect(sealed).not.toContain(issued.accessToken);
    expect(sealed).not.toContain(issued.refreshToken);
    expect(sealed).not.toContain(issued.idToken);
  });

  test('the sealed text opens to exactly the tokens Microsoft returned (T1.3)', async () => {
    const world = createWorld();
    const grant = await redeem(world);
    const accountId = randomUUID();

    const sealed = await grant.sealTokens(accountId);

    const [issued] = world.microsoft.issued;
    expect(tokensIn(openSealedTokenCache(sealed, accountId, ENCRYPTION_KEY))).toEqual({
      accessTokens: [issued.accessToken],
      refreshTokens: [issued.refreshToken],
      idTokens: [issued.idToken],
    });
  });

  // One instance of a function serves several requests at a time.
  describe('two accounts at work at the same moment (3.3)', () => {
    /** Two people have signed in. Microsoft spelled the scopes of each in another way. */
    async function twoAccounts(world: World): Promise<[string, string]> {
      world.microsoft.scope = SCOPES_AS_SHORT_NAMES;
      const first = await signIn(world);
      world.microsoft.user = {
        oid: randomUUID(),
        email: 'kim@example.com',
        preferredUsername: 'kim@example.com',
        name: 'Kim',
      };
      world.microsoft.scope = SCOPES_AS_URLS;
      const second = await signIn(world);
      return [first, second];
    }

    test('each is given its own access token, and neither is renewed without need', async () => {
      const world = createWorld();
      const accounts = await twoAccounts(world);

      const given = await Promise.all(accounts.map((id) => world.auth.tokens(id).accessToken()));

      expect(given).toEqual(world.microsoft.issued.map((tokens) => tokens.accessToken));
      expect(refreshesSent(world)).toEqual([]);
    });

    test('when both grants have ended, both accounts are marked for a new sign-in', async () => {
      const world = createWorld();
      const accounts = await twoAccounts(world);
      // The two rows were last written at different times.
      await changeStoredCache(world, accounts[1], () => undefined);
      world.microsoft.revokeGrant();

      const failures = await Promise.all(
        accounts.map((id) => failureOf(world.auth.tokens(id).accessToken({ forceRefresh: true }))),
      );

      failures.forEach((failure) => expectProviderError(failure, 'REAUTH_REQUIRED'));
      expect(accounts.map((id) => rowOf(world, id).status)).toEqual(['reauth_required', 'reauth_required']);
    });
  });

  test('every encryption has 12 bytes of IV of its own, and each of the 12 is random (A3)', async () => {
    const world = createWorld();
    const grant = await redeem(world);
    const accountId = randomUUID();

    const ivs: Buffer[] = [];
    for (let count = 0; count < 64; count += 1) {
      const [, iv] = (await grant.sealTokens(accountId)).split('.');
      ivs.push(Buffer.from(iv, 'base64url'));
    }

    expect(ivs.map((iv) => iv.length)).toEqual(ivs.map(() => 12));
    expect(new Set(ivs.map((iv) => iv.toString('hex'))).size).toBe(ivs.length);
    // Of 64 random bytes at one place, fewer than 32 different ones do not happen by chance. A
    // counter, a clock or a filled-up IV has a place where the byte stands still.
    const differentAt = Array.from({ length: 12 }, (_, at) => new Set(ivs.map((iv) => iv[at])).size);
    expect(Math.min(...differentAt)).toBeGreaterThanOrEqual(32);
  });

  test('two saves of one unit of work have an IV each (A3)', async () => {
    const world = createWorld();
    const accountId = await signIn(world);
    const layer = world.auth.tokens(accountId);
    const ivOfTheRow = (): string => rowOf(world, accountId).token_cache_ciphertext?.split('.')[1] ?? '';
    const ivs = [ivOfTheRow()];

    for (let count = 0; count < 3; count += 1) {
      await layer.accessToken({ forceRefresh: true });
      ivs.push(ivOfTheRow());
    }

    expect(refreshesSent(world)).toHaveLength(3);
    expect(new Set(ivs).size).toBe(4);
  });

  test('sealing the same tokens twice gives two different texts (T1.5)', async () => {
    const grant = await redeem(createWorld());
    const accountId = randomUUID();

    const first = await grant.sealTokens(accountId);
    const second = await grant.sealTokens(accountId);

    const [, firstIv, firstCiphertext] = first.split('.');
    const [, secondIv, secondCiphertext] = second.split('.');
    expect(secondIv).not.toBe(firstIv);
    expect(secondCiphertext).not.toBe(firstCiphertext);
    expect(openSealedTokenCache(second, accountId, ENCRYPTION_KEY)).toBe(
      openSealedTokenCache(first, accountId, ENCRYPTION_KEY),
    );
  });

  test('tokens sealed for one account do not open for another (T1.5)', async () => {
    const grant = await redeem(createWorld());

    const sealed = await grant.sealTokens(randomUUID());

    expect(() => openSealedTokenCache(sealed, randomUUID(), ENCRYPTION_KEY)).toThrow();
  });
});

describe('a stored sign-in', () => {
  test('shows no token in any column (T1.3)', async () => {
    const world = createWorld();
    const accountId = await signIn(world);

    const row = JSON.stringify(rowOf(world, accountId));

    const [issued] = world.microsoft.issued;
    expect(row).not.toContain(issued.accessToken);
    expect(row).not.toContain(issued.refreshToken);
    expect(row).not.toContain(issued.idToken);
  });
});

describe('accessToken', () => {
  test.each([
    ['short names', SCOPES_AS_SHORT_NAMES],
    ['URLs', SCOPES_AS_URLS],
  ])(
    'hands out the stored access token and asks Microsoft for nothing while it is valid for more than 5 minutes, with the scopes as %s (T1.6)',
    async (_label, scope) => {
      const world = createWorld();
      world.microsoft.scope = scope;
      const accountId = await signIn(world);

      // Two units of work, as two requests from the UI are.
      const first = await world.auth.tokens(accountId).accessToken();
      const second = await world.auth.tokens(accountId).accessToken();

      const [issued] = world.microsoft.issued;
      expect(first).toBe(issued.accessToken);
      expect(second).toBe(issued.accessToken);
      // The redemption of the code, and nothing since.
      expect(world.microsoft.requests).toHaveLength(1);
    },
  );

  test('writes nothing to the store when it asked Microsoft for nothing', async () => {
    const world = createWorld();
    const accountId = await signIn(world);
    const before = rowOf(world, accountId);

    await world.auth.tokens(accountId).accessToken();

    expect(rowOf(world, accountId)).toEqual(before);
  });

  test.each([
    [290, 1],
    [310, 0],
  ])(
    'an access token with %i seconds left makes for %i refresh first (T1.4)',
    async (secondsLeft, refreshes) => {
      const world = createWorld();
      world.microsoft.expiresIn = secondsLeft;
      const accountId = await signIn(world);

      await world.auth.tokens(accountId).accessToken();

      expect(refreshesSent(world)).toHaveLength(refreshes);
    },
  );

  test('refreshes with the stored refresh token, and hands out the new access token (T1.4)', async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);

    const token = await world.auth.tokens(accountId).accessToken();

    const [atSignIn, refreshed] = world.microsoft.issued;
    expect(token).toBe(refreshed.accessToken);
    const [request] = refreshesSent(world);
    expect(request.method).toBe('POST');
    expect(request.url).toBe(TOKEN_ENDPOINT);
    expect(request.form.refresh_token).toBe(atSignIn.refreshToken);
    expect(request.form.client_id).toBe(CLIENT_ID);
    expect(request.form.client_secret).toBe(CLIENT_SECRET);
  });

  test('stores the new tokens before it hands out the new access token (T1.4)', async () => {
    let saveHasStarted = (): void => undefined;
    const saveStarted = new Promise<void>((resolve) => {
      saveHasStarted = resolve;
    });
    let letSaveFinish = (): void => undefined;
    const saveMayFinish = new Promise<void>((resolve) => {
      letSaveFinish = resolve;
    });
    const world = createWorld({
      tokenStore: (accounts) =>
        storeWith(accounts, {
          async updateAccountTokens(accountId, tokens) {
            saveHasStarted();
            await saveMayFinish;
            return accounts.updateAccountTokens(accountId, tokens);
          },
        }),
    });
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);

    let handedOut = false;
    const pending = world.auth
      .tokens(accountId)
      .accessToken()
      .then((token) => {
        handedOut = true;
        return token;
      });
    await saveStarted;
    await settle();

    // Microsoft has answered, and the save is still under way: no token yet.
    const [atSignIn, refreshed] = world.microsoft.issued;
    expect(refreshed).toBeDefined();
    expect(handedOut).toBe(false);
    expect(storedTokens(world, accountId).refreshTokens).toEqual([atSignIn.refreshToken]);

    letSaveFinish();
    expect(await pending).toBe(refreshed.accessToken);
    expect(storedTokens(world, accountId)).toEqual({
      accessTokens: [refreshed.accessToken],
      refreshTokens: [refreshed.refreshToken],
      idTokens: [refreshed.idToken],
    });
  });

  test('sends the rotated refresh token with the next refresh, and keeps none of the older ones (T1.4)', async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);

    await world.auth.tokens(accountId).accessToken();
    await world.auth.tokens(accountId).accessToken();

    const [first, second, third] = world.microsoft.issued;
    expect(refreshesSent(world).map((request) => request.form.refresh_token)).toEqual([
      first.refreshToken,
      second.refreshToken,
    ]);
    expect(storedTokens(world, accountId)).toEqual({
      accessTokens: [third.accessToken],
      refreshTokens: [third.refreshToken],
      idTokens: [third.idToken],
    });
  });

  test('shows no token in the store after a refresh either', async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);

    await world.auth.tokens(accountId).accessToken();

    const row = JSON.stringify(rowOf(world, accountId));
    for (const issued of world.microsoft.issued) {
      expect(row).not.toContain(issued.accessToken);
      expect(row).not.toContain(issued.refreshToken);
      expect(row).not.toContain(issued.idToken);
    }
  });

  test('hands out no token when the new tokens cannot be saved, and leaves the account as it was (T1.4)', async () => {
    const storeIsDown = new Error('The store is down.');
    const world = createWorld({
      tokenStore: (accounts) =>
        storeWith(accounts, {
          async updateAccountTokens() {
            throw storeIsDown;
          },
        }),
    });
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);
    const before = rowOf(world, accountId);

    const error = await failureOf(world.auth.tokens(accountId).accessToken());

    expect(error).toBe(storeIsDown);
    expect(rowOf(world, accountId)).toEqual(before);
  });

  test('hands out no token when the account is gone by the time of the save', async () => {
    const world = createWorld({
      tokenStore: (accounts) =>
        storeWith(accounts, {
          async updateAccountTokens() {
            return null;
          },
        }),
    });
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);

    const error = await failureOf(world.auth.tokens(accountId).accessToken());

    expect(error).toBeInstanceOf(Error);
    expect(error).not.toBeInstanceOf(ProviderError);
  });

  test('a call that follows a failed save starts from what the store holds, and uses no token that was not saved (T1.4)', async () => {
    let savesToFail = 1;
    const world = createWorld({
      tokenStore: (accounts) =>
        storeWith(accounts, {
          async updateAccountTokens(accountId, tokens) {
            if (savesToFail > 0) {
              savesToFail -= 1;
              throw new Error('The store is down.');
            }
            return accounts.updateAccountTokens(accountId, tokens);
          },
        }),
    });
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);
    // The refresh comes back in another spelling, so MSAL files its access token beside the
    // stored one and not in its place. That is the token that must not outlive the failed save.
    world.microsoft.scope = SCOPES_AS_URLS;
    world.microsoft.expiresIn = 3600;
    const tokens = world.auth.tokens(accountId);

    await failureOf(tokens.accessToken());
    const token = await tokens.accessToken();

    const [atSignIn, notSaved, saved] = world.microsoft.issued;
    // The second call asked Microsoft again, with the refresh token that the store holds.
    expect(refreshesSent(world).map((request) => request.form.refresh_token)).toEqual([
      atSignIn.refreshToken,
      atSignIn.refreshToken,
    ]);
    expect(token).toBe(saved.accessToken);
    expect(storedTokens(world, accountId).refreshTokens).toEqual([saved.refreshToken]);
    expect(storedTokens(world, accountId).accessTokens).not.toContain(notSaved.accessToken);
  });

  test('keeps the refresh token it has when Microsoft sends no new one', async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);
    world.microsoft.issuesRefreshTokens = false;

    const token = await world.auth.tokens(accountId).accessToken();

    const [atSignIn, refreshed] = world.microsoft.issued;
    expect(token).toBe(refreshed.accessToken);
    expect(storedTokens(world, accountId).refreshTokens).toEqual([atSignIn.refreshToken]);
    expect(storedTokens(world, accountId).accessTokens).toEqual([refreshed.accessToken]);
  });

  test('stores the scopes of the last token response, and asks with those from then on (T1.6)', async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);
    expect(rowOf(world, accountId).granted_scopes).toBe(SCOPES_AS_SHORT_NAMES);
    world.microsoft.scope = SCOPES_AS_URLS;
    world.microsoft.expiresIn = 3600;

    const refreshed = await world.auth.tokens(accountId).accessToken();
    const later = await world.auth.tokens(accountId).accessToken();

    expect(rowOf(world, accountId).granted_scopes).toBe(SCOPES_AS_URLS);
    expect(later).toBe(refreshed);
    expect(refreshesSent(world)).toHaveLength(1);
  });

  test('asks with the scopes of the last token response for the rest of the unit of work too', async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);
    world.microsoft.scope = SCOPES_AS_URLS;
    world.microsoft.expiresIn = 3600;
    const tokens = world.auth.tokens(accountId);

    const refreshed = await tokens.accessToken();
    const later = await tokens.accessToken();

    expect(later).toBe(refreshed);
    expect(refreshesSent(world)).toHaveLength(1);
  });

  test('asks with the scopes of the newest token when Microsoft changed their spelling and then changed it back (T1.6)', async () => {
    const world = createWorld();
    const accountId = await signIn(world);
    // One refresh comes back in the other spelling, with a token that is as good as expired.
    // MSAL keeps that token beside the one of the sign-in, because their scopes share nothing.
    world.microsoft.scope = SCOPES_AS_URLS;
    world.microsoft.expiresIn = 290;
    await world.auth.tokens(accountId).accessToken({ forceRefresh: true });
    // The next refresh comes back in the first spelling again.
    world.microsoft.scope = SCOPES_AS_SHORT_NAMES;
    world.microsoft.expiresIn = 3600;

    const refreshed = await world.auth.tokens(accountId).accessToken();
    const later = await world.auth.tokens(accountId).accessToken();

    expect(rowOf(world, accountId).granted_scopes).toBe(SCOPES_AS_SHORT_NAMES);
    expect(later).toBe(refreshed);
    expect(refreshesSent(world)).toHaveLength(2);
  });

  test('uses the refreshed tokens for a second call in the same unit of work', async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);
    world.microsoft.expiresIn = 3600;
    const tokens = world.auth.tokens(accountId);

    const first = await tokens.accessToken();
    const second = await tokens.accessToken();

    expect(second).toBe(first);
    expect(first).toBe(world.microsoft.issued[1].accessToken);
    expect(refreshesSent(world)).toHaveLength(1);
  });

  test('refreshes a token that is still valid when the caller forces it', async () => {
    const world = createWorld();
    const accountId = await signIn(world);

    const token = await world.auth.tokens(accountId).accessToken({ forceRefresh: true });

    const [, refreshed] = world.microsoft.issued;
    expect(token).toBe(refreshed.accessToken);
    expect(refreshesSent(world)).toHaveLength(1);
    expect(storedTokens(world, accountId).refreshTokens).toEqual([refreshed.refreshToken]);
  });

  test('sends nothing and reads nothing until a method is called', async () => {
    const reads: string[] = [];
    const world = createWorld({
      tokenStore: (accounts) =>
        storeWith(accounts, {
          async getTokens(accountId) {
            reads.push(accountId);
            return accounts.getTokens(accountId);
          },
        }),
    });
    const accountId = await signIn(world);

    world.auth.tokens(accountId);
    await settle();

    expect(reads).toEqual([]);
    expect(world.microsoft.requests).toHaveLength(1);
  });

  test('reads the stored tokens once in a unit of work', async () => {
    const reads: string[] = [];
    const world = createWorld({
      tokenStore: (accounts) =>
        storeWith(accounts, {
          async getTokens(accountId) {
            reads.push(accountId);
            return accounts.getTokens(accountId);
          },
        }),
    });
    const accountId = await signIn(world);
    const tokens = world.auth.tokens(accountId);

    await tokens.accessToken();
    await tokens.accessToken();

    expect(reads).toEqual([accountId]);
  });
});

describe('calls at the same moment', () => {
  test('share one refresh within a unit of work', async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);
    const tokens = world.auth.tokens(accountId);

    const handedOut = await Promise.all([
      tokens.accessToken(),
      tokens.accessToken(),
      tokens.accessToken(),
    ]);

    const [, refreshed] = world.microsoft.issued;
    expect(handedOut).toEqual([
      refreshed.accessToken,
      refreshed.accessToken,
      refreshed.accessToken,
    ]);
    expect(refreshesSent(world)).toHaveLength(1);
  });

  test('share one forced refresh within a unit of work', async () => {
    const world = createWorld();
    const accountId = await signIn(world);
    const tokens = world.auth.tokens(accountId);

    const handedOut = await Promise.all([
      tokens.accessToken({ forceRefresh: true }),
      tokens.accessToken({ forceRefresh: true }),
    ]);

    const [, refreshed] = world.microsoft.issued;
    expect(handedOut).toEqual([refreshed.accessToken, refreshed.accessToken]);
    expect(refreshesSent(world)).toHaveLength(1);
  });

  test('an unforced call that arrives during a forced refresh gets the refreshed token', async () => {
    const world = createWorld();
    const accountId = await signIn(world);
    const tokens = world.auth.tokens(accountId);

    const [forced, unforced] = await Promise.all([
      tokens.accessToken({ forceRefresh: true }),
      tokens.accessToken(),
    ]);

    const [, refreshed] = world.microsoft.issued;
    expect(forced).toBe(refreshed.accessToken);
    expect(unforced).toBe(refreshed.accessToken);
    expect(refreshesSent(world)).toHaveLength(1);
  });

  test('a forced call that arrives while a valid token is handed out gets a new one', async () => {
    const world = createWorld();
    const accountId = await signIn(world);
    const tokens = world.auth.tokens(accountId);

    const [unforced, forced] = await Promise.all([
      tokens.accessToken(),
      tokens.accessToken({ forceRefresh: true }),
    ]);

    const [atSignIn, refreshed] = world.microsoft.issued;
    expect(unforced).toBe(atSignIn.accessToken);
    expect(forced).toBe(refreshed.accessToken);
    expect(refreshesSent(world)).toHaveLength(1);
  });

  test('a forced call that arrives during a refresh waits for it, then refreshes with the token that came back', async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);
    const tokens = world.auth.tokens(accountId);

    const [unforced, forced, joined] = await Promise.all([
      tokens.accessToken(),
      tokens.accessToken({ forceRefresh: true }),
      tokens.accessToken(),
    ]);

    const [atSignIn, first, second] = world.microsoft.issued;
    expect(unforced).toBe(first.accessToken);
    expect(forced).toBe(second.accessToken);
    expect(joined).toBe(second.accessToken);
    expect(refreshesSent(world).map((request) => request.form.refresh_token)).toEqual([
      atSignIn.refreshToken,
      first.refreshToken,
    ]);
    expect(storedTokens(world, accountId).refreshTokens).toEqual([second.refreshToken]);
  });

  test('a call that arrives while the trip in line is under way joins that trip', async () => {
    let saves = 0;
    let secondSaveHasBegun = (): void => undefined;
    const secondSaveBegun = new Promise<void>((resolve) => {
      secondSaveHasBegun = resolve;
    });
    let letItFinish = (): void => undefined;
    const mayFinish = new Promise<void>((resolve) => {
      letItFinish = resolve;
    });
    const world = createWorld({
      tokenStore: (accounts) =>
        storeWith(accounts, {
          async updateAccountTokens(accountId, sealed) {
            saves += 1;
            if (saves === 2) {
              secondSaveHasBegun();
              await mayFinish;
            }
            return accounts.updateAccountTokens(accountId, sealed);
          },
        }),
    });
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);
    const tokens = world.auth.tokens(accountId);

    // The first trip refreshes because of the expiry. The forced one is in line behind it.
    const unforced = tokens.accessToken();
    const forced = tokens.accessToken({ forceRefresh: true });
    // The first trip is over by now, and the forced one is saving its tokens.
    await secondSaveBegun;
    const late = tokens.accessToken();
    letItFinish();

    const [first, second, joined] = await Promise.all([unforced, forced, late]);
    const [, afterFirst, afterSecond] = world.microsoft.issued;
    expect(first).toBe(afterFirst.accessToken);
    expect(second).toBe(afterSecond.accessToken);
    expect(joined).toBe(afterSecond.accessToken);
    expect(refreshesSent(world)).toHaveLength(2);
  });

  test('in two units of work refresh separately, and the store keeps the tokens of one of them whole', async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);

    await Promise.all([
      world.auth.tokens(accountId).accessToken(),
      world.auth.tokens(accountId).accessToken(),
    ]);

    expect(refreshesSent(world)).toHaveLength(2);
    const stored = storedTokens(world, accountId);
    const kept = world.microsoft.issued
      .slice(1)
      .filter((issued) => stored.refreshTokens.includes(issued.refreshToken ?? ''));
    expect(kept).toHaveLength(1);
    expect(stored).toEqual({
      accessTokens: [kept[0].accessToken],
      refreshTokens: [kept[0].refreshToken],
      idTokens: [kept[0].idToken],
    });
  });
});

describe('refreshAccessToken', () => {
  const ISO_UTC = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/;

  test('reports that nothing was refreshed while the access token is valid for more than 5 minutes', async () => {
    const world = createWorld();
    const before = Date.now();
    const accountId = await signIn(world);
    const after = Date.now();

    const status = await world.auth.tokens(accountId).refreshAccessToken();

    expect(status).toEqual({ refreshed: false, expiresAt: expect.stringMatching(ISO_UTC) });
    // The token of the sign-in lasts an hour. MSAL counts in whole seconds.
    const expiresAt = Date.parse(status.expiresAt);
    expect(expiresAt).toBeGreaterThanOrEqual(before + 3_600_000 - 2_000);
    expect(expiresAt).toBeLessThanOrEqual(after + 3_600_000 + 2_000);
    expect(refreshesSent(world)).toHaveLength(0);
  });

  test('reports a refresh that the caller forced: the refresh token was rotated, and the store holds the new one', async () => {
    const world = createWorld();
    const accountId = await signIn(world);

    const status = await world.auth.tokens(accountId).refreshAccessToken({ force: true });

    expect(status).toEqual({
      refreshed: true,
      expiresAt: expect.stringMatching(ISO_UTC),
      refreshTokenRotated: true,
      refreshTokenStored: true,
    });
    expect(refreshesSent(world)).toHaveLength(1);
    expect(storedTokens(world, accountId).refreshTokens).toEqual([
      world.microsoft.issued[1].refreshToken,
    ]);
  });

  test('reports a refresh that the nearness of the expiry caused', async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);

    const status = await world.auth.tokens(accountId).refreshAccessToken();

    expect(status).toMatchObject({ refreshed: true, refreshTokenRotated: true });
  });

  test('reports that the refresh token was not rotated when Microsoft sent no new one', async () => {
    const world = createWorld();
    const accountId = await signIn(world);
    world.microsoft.issuesRefreshTokens = false;

    const status = await world.auth.tokens(accountId).refreshAccessToken({ force: true });

    expect(status).toMatchObject({
      refreshed: true,
      refreshTokenRotated: false,
      refreshTokenStored: true,
    });
  });

  test('reports that the store does not hold the new tokens when it does not', async () => {
    // A store that says it has saved, and has not.
    const world = createWorld({
      tokenStore: (accounts) =>
        storeWith(accounts, {
          async updateAccountTokens() {
            return new Date().toISOString();
          },
        }),
    });
    const accountId = await signIn(world);

    const status = await world.auth.tokens(accountId).refreshAccessToken({ force: true });

    expect(status).toMatchObject({
      refreshed: true,
      refreshTokenRotated: true,
      refreshTokenStored: false,
    });
  });

  test('reports that the store does not hold the new tokens when another write came after them', async () => {
    const world = createWorld({
      tokenStore: (accounts) =>
        storeWith(accounts, {
          async updateAccountTokens(accountId, tokens) {
            const updatedAt = await accounts.updateAccountTokens(accountId, tokens);
            // Someone else's refresh lands right behind this one.
            await accounts.updateAccountTokens(accountId, {
              tokenCacheCiphertext: sealTokenCache(
                JSON.stringify({ RefreshToken: { key: { secret: 'the-refresh-token-of-another' } } }),
                accountId,
                ENCRYPTION_KEY,
              ),
              grantedScopes: tokens.grantedScopes,
            });
            return updatedAt;
          },
        }),
    });
    const accountId = await signIn(world);

    const status = await world.auth.tokens(accountId).refreshAccessToken({ force: true });

    expect(status).toMatchObject({ refreshed: true, refreshTokenStored: false });
  });

  test('reports no token', async () => {
    const world = createWorld();
    const accountId = await signIn(world);

    const status = await world.auth.tokens(accountId).refreshAccessToken({ force: true });

    const report = JSON.stringify(status);
    for (const issued of world.microsoft.issued) {
      expect(report).not.toContain(issued.accessToken);
      expect(report).not.toContain(issued.refreshToken);
    }
  });
});

describe('when Microsoft no longer honours the grant', () => {
  type Arrange = (world: World, accountId: string) => void | Promise<void>;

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
      'Microsoft answers invalid_grant and asks for consent',
      (world) =>
        world.microsoft.answerNext(400, {
          ...refusal('invalid_grant', 65001, 'The user has not consented to this application.'),
          suberror: 'consent_required',
        }),
    ],
    [
      'the stored cache holds no refresh token',
      (world, accountId) =>
        changeStoredCache(world, accountId, (cache) => {
          cache.RefreshToken = {};
        }),
    ],
    [
      'the stored cache holds no account',
      (world, accountId) =>
        changeStoredCache(world, accountId, (cache) => {
          cache.Account = {};
        }),
    ],
  ])('the account needs a new sign-in when %s (T6.3)', async (_label, arrange) => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);
    await arrange(world, accountId);

    const error = await failureOf(world.auth.tokens(accountId).accessToken());

    expectProviderError(error, 'REAUTH_REQUIRED');
    const row = rowOf(world, accountId);
    expect(row.status).toBe('reauth_required');
    expect(row.token_cache_ciphertext).toBeNull();
  });

  test("keeps Microsoft's error code for the log", async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);
    world.microsoft.revokeGrant();

    const error = await failureOf(world.auth.tokens(accountId).accessToken());

    expect(expectProviderError(error, 'REAUTH_REQUIRED').providerCode).toBe('invalid_grant');
  });

  test('the account needs a new sign-in when the refusal follows a refresh in the same unit of work (T6.3)', async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);
    const tokens = world.auth.tokens(accountId);
    // This refresh works. Its token runs out soon as well, so the next call refreshes again.
    await tokens.accessToken();
    world.microsoft.revokeGrant();

    const error = await failureOf(tokens.accessToken());

    expectProviderError(error, 'REAUTH_REQUIRED');
    const row = rowOf(world, accountId);
    expect(row.status).toBe('reauth_required');
    expect(row.token_cache_ciphertext).toBeNull();
  });

  // The store in memory writes a row at the moment it is called, so code that does not wait for
  // it goes unnoticed. A store that is reached over a network writes it later.
  test('an account whose grant has ended is marked before the call fails, also in a store whose writes take a moment (3.3)', async () => {
    const world = createWorld({
      tokenStore: (accounts) =>
        storeWith(accounts, {
          async markReauthRequired(id, seenUpdatedAt) {
            await settle();
            return accounts.markReauthRequired(id, seenUpdatedAt);
          },
        }),
    });
    const accountId = await signIn(world);
    world.microsoft.revokeGrant();

    const error = await failureOf(world.auth.tokens(accountId).accessToken({ forceRefresh: true }));

    expectProviderError(error, 'REAUTH_REQUIRED');
    expect(rowOf(world, accountId)).toMatchObject({ status: 'reauth_required', token_cache_ciphertext: null });
  });

  test('an account that already needs a new sign-in is refused without a request to Microsoft and without a write', async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);
    await world.accounts.markReauthRequired(accountId, rowOf(world, accountId).updated_at);
    const before = rowOf(world, accountId);

    const error = await failureOf(world.auth.tokens(accountId).accessToken());

    expectProviderError(error, 'REAUTH_REQUIRED');
    expect(refreshesSent(world)).toHaveLength(0);
    expect(rowOf(world, accountId)).toEqual(before);
  });

  test('an active account that holds no tokens at all needs a new sign-in', async () => {
    const world = createWorld({
      tokenStore: (accounts) =>
        storeWith(accounts, {
          async getTokens(accountId) {
            const stored = await accounts.getTokens(accountId);
            return stored === null ? null : { ...stored, tokenCacheCiphertext: null };
          },
        }),
    });
    const accountId = await signIn(world);

    const error = await failureOf(world.auth.tokens(accountId).accessToken());

    expectProviderError(error, 'REAUTH_REQUIRED');
    expect(rowOf(world, accountId).status).toBe('reauth_required');
    expect(refreshesSent(world)).toHaveLength(0);
  });

  test('a refusal that arrives after a newer sign-in does not undo that sign-in (T6.5)', async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);

    // A refresh is under way, and Microsoft has not answered it yet.
    const letMicrosoftAnswer = world.microsoft.holdNext();
    const arrived = world.microsoft.nextRequest();
    const refusedLater = failureOf(world.auth.tokens(accountId).accessToken());
    await arrived;
    // Meanwhile the old grant ends, and the user signs in again.
    world.microsoft.revokeGrant();
    await signIn(world, accountId);
    const afterTheNewSignIn = rowOf(world, accountId);
    letMicrosoftAnswer();

    expectProviderError(await refusedLater, 'REAUTH_REQUIRED');
    expect(afterTheNewSignIn.status).toBe('active');
    expect(rowOf(world, accountId)).toEqual(afterTheNewSignIn);
    // The tokens of the new sign-in work.
    const token = await world.auth.tokens(accountId).accessToken();
    const [, newSignIn, refreshed] = world.microsoft.issued;
    expect(token).toBe(refreshed.accessToken);
    expect(refreshesSent(world)[1].form.refresh_token).toBe(newSignIn.refreshToken);
  });

  test('the account needs a new sign-in when Graph refuses a token that a refresh has just brought (3.3)', async () => {
    const world = createWorld();
    const accountId = await signIn(world);
    const tokens = world.auth.tokens(accountId);
    await tokens.accessToken({ forceRefresh: true });

    const error = await tokens.refusedByGraph();

    expectProviderError(error, 'REAUTH_REQUIRED');
    const row = rowOf(world, accountId);
    expect(row.status).toBe('reauth_required');
    expect(row.token_cache_ciphertext).toBeNull();
  });

  test("a refusal by Graph does not undo a sign-in that came after the unit of work's refresh", async () => {
    const world = createWorld();
    const accountId = await signIn(world);
    const tokens = world.auth.tokens(accountId);
    await tokens.accessToken({ forceRefresh: true });
    await signIn(world, accountId);
    const afterTheNewSignIn = rowOf(world, accountId);

    const error = await tokens.refusedByGraph();

    expectProviderError(error, 'REAUTH_REQUIRED');
    expect(afterTheNewSignIn.status).toBe('active');
    expect(rowOf(world, accountId)).toEqual(afterTheNewSignIn);
  });

  test('a refusal by Graph sends nothing to Microsoft', async () => {
    const world = createWorld();
    const accountId = await signIn(world);
    const tokens = world.auth.tokens(accountId);
    await tokens.accessToken({ forceRefresh: true });
    const sentBefore = world.microsoft.requests.length;

    await tokens.refusedByGraph();

    expect(world.microsoft.requests).toHaveLength(sentBefore);
  });
});

describe('when a token request fails for another reason', () => {
  test.each<[string, (world: World) => void, string]>([
    [
      'Microsoft refuses the client with invalid_client',
      (world) =>
        world.microsoft.answerNext(
          401,
          refusal('invalid_client', 7000215, 'Invalid client secret provided.'),
        ),
      'invalid_client',
    ],
    [
      'Microsoft is temporarily unavailable',
      (world) =>
        world.microsoft.answerNext(
          503,
          refusal('temporarily_unavailable', 90033, 'A transient error has occurred.'),
        ),
      'temporarily_unavailable',
    ],
    [
      'Microsoft answers with an error page',
      (world) => world.microsoft.answerNext(503, '<html>Service unavailable</html>'),
      'network_error',
    ],
    [
      'Microsoft cannot be reached',
      (world) => world.microsoft.failNext(new TypeError('fetch failed')),
      'network_error',
    ],
    // JSON, but not an object: nothing that can hold a token or name an error.
    [
      'Microsoft answers 200 with a text in JSON',
      (world) => world.microsoft.answerNext(200, '"a text where the tokens should be"'),
      'network_error',
    ],
    [
      'Microsoft answers 200 with a number',
      (world) => world.microsoft.answerNext(200, 42),
      'network_error',
    ],
    [
      'Microsoft answers 200 with null',
      (world) => world.microsoft.answerNext(200, null),
      'network_error',
    ],
    [
      'Microsoft answers 200 with a list',
      (world) => world.microsoft.answerNext(200, []),
      'network_error',
    ],
  ])(
    'the call fails with PROVIDER_UNAVAILABLE and the account stays as it was when %s (T6.5)',
    async (_label, arrange, providerCode) => {
      const world = createWorld();
      world.microsoft.expiresIn = 290;
      const accountId = await signIn(world);
      const before = rowOf(world, accountId);
      arrange(world);

      const error = await failureOf(world.auth.tokens(accountId).accessToken());

      const failure = expectProviderError(error, 'PROVIDER_UNAVAILABLE');
      expect(failure.providerCode).toBe(providerCode);
      expect(rowOf(world, accountId)).toEqual(before);
    },
  );

  test('the call fails with PROVIDER_UNAVAILABLE when the answer holds no access token, and the account stays active', async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);
    world.microsoft.issuesAccessTokens = false;

    const error = await failureOf(world.auth.tokens(accountId).accessToken());

    expectProviderError(error, 'PROVIDER_UNAVAILABLE');
    expect(rowOf(world, accountId).status).toBe('active');
  });

  test('gives up on a token request that gets no answer within 10 seconds', async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);
    const before = rowOf(world, accountId);
    world.microsoft.hangNext();
    const arrived = world.microsoft.nextRequest();

    jest.useFakeTimers();
    try {
      let failure: unknown = null;
      const gaveUp = failureOf(world.auth.tokens(accountId).accessToken()).then((error) => {
        failure = error;
      });
      await arrived;

      await jest.advanceTimersByTimeAsync(9_999);
      expect(failure).toBeNull();
      await jest.advanceTimersByTimeAsync(1);
      await gaveUp;

      expectProviderError(failure, 'PROVIDER_UNAVAILABLE');
      expect(rowOf(world, accountId)).toEqual(before);
    } finally {
      jest.useRealTimers();
    }
  });

  test('a token request that ran out of time does not take the next one with it (A20)', async () => {
    const world = createWorld();
    const accountId = await signIn(world);
    world.microsoft.hangNext();
    const arrived = world.microsoft.nextRequest();
    jest.useFakeTimers();
    try {
      const gaveUp = failureOf(world.auth.tokens(accountId).accessToken({ forceRefresh: true }));
      await arrived;
      await jest.advanceTimersByTimeAsync(10_000);
      expectProviderError(await gaveUp, 'PROVIDER_UNAVAILABLE');
    } finally {
      jest.useRealTimers();
    }

    const token = await world.auth.tokens(accountId).accessToken({ forceRefresh: true });

    expect(storedTokens(world, accountId).accessTokens).toEqual([token]);
  });

  // One instance of a function serves several requests at a time.
  test('gives up after 10 seconds also when another token request came and went meanwhile (A20)', async () => {
    const world = createWorld();
    const first = await signIn(world);
    world.microsoft.user = { oid: randomUUID(), email: 'kim@example.com', name: 'Kim' };
    const second = await signIn(world);
    world.microsoft.hangNext();
    const arrived = world.microsoft.nextRequest();
    jest.useFakeTimers();
    try {
      let failure: unknown = null;
      void world.auth
        .tokens(first)
        .accessToken({ forceRefresh: true })
        .catch((error: unknown) => {
          failure = error;
        });
      await arrived;

      await world.auth.tokens(second).accessToken({ forceRefresh: true });
      await jest.advanceTimersByTimeAsync(9_999);
      expect(failure).toBeNull();
      await jest.advanceTimersByTimeAsync(1);

      expectProviderError(failure, 'PROVIDER_UNAVAILABLE');
    } finally {
      jest.useRealTimers();
    }
  });

  test('gives up on an answer that starts and does not end within 10 seconds', async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);
    const before = rowOf(world, accountId);
    world.microsoft.stallNext();
    const arrived = world.microsoft.nextRequest();

    jest.useFakeTimers();
    try {
      let failure: unknown = null;
      const gaveUp = failureOf(world.auth.tokens(accountId).accessToken()).then((error) => {
        failure = error;
      });
      await arrived;

      await jest.advanceTimersByTimeAsync(9_999);
      expect(failure).toBeNull();
      await jest.advanceTimersByTimeAsync(1);
      await gaveUp;

      expectProviderError(failure, 'PROVIDER_UNAVAILABLE');
      expect(rowOf(world, accountId)).toEqual(before);
    } finally {
      jest.useRealTimers();
    }
  });

  test('gives up on a sign-in whose code Microsoft does not answer within 10 seconds', async () => {
    const world = createWorld();
    const { exchange } = await startSignIn(world);
    world.microsoft.hangNext();
    const arrived = world.microsoft.nextRequest();

    jest.useFakeTimers();
    try {
      const gaveUp = failureOf(world.auth.exchangeCode(exchange));
      await arrived;
      await jest.advanceTimersByTimeAsync(10_000);

      expectProviderError(await gaveUp, 'OAUTH_CODE_EXCHANGE_FAILED');
    } finally {
      jest.useRealTimers();
    }
  });

  test('stops its 10-second clock once Microsoft has answered or the request has failed', async () => {
    const started = jest.spyOn(globalThis, 'setTimeout');
    const stopped = jest.spyOn(globalThis, 'clearTimeout');
    const world = createWorld();
    world.microsoft.expiresIn = 290;

    const accountId = await signIn(world);
    await world.auth.tokens(accountId).accessToken();
    world.microsoft.failNext(new TypeError('fetch failed'));
    await failureOf(world.auth.tokens(accountId).accessToken());

    const clocks = started.mock.results.filter(
      (_result, call) => started.mock.calls[call][1] === 10_000,
    );
    expect(clocks).toHaveLength(3);
    for (const clock of clocks) {
      expect(stopped).toHaveBeenCalledWith(clock.value);
    }
  });

  test('calls that share a refresh share its failure, and a later call tries again', async () => {
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);
    const tokens = world.auth.tokens(accountId);
    world.microsoft.answerNext(
      503,
      refusal('temporarily_unavailable', 90033, 'A transient error has occurred.'),
    );

    const [first, second, forced] = await Promise.all([
      failureOf(tokens.accessToken()),
      failureOf(tokens.accessToken()),
      failureOf(tokens.accessToken({ forceRefresh: true })),
    ]);

    expectProviderError(first, 'PROVIDER_UNAVAILABLE');
    expect(second).toBe(first);
    expect(forced).toBe(first);
    expect(refreshesSent(world)).toHaveLength(1);

    const token = await tokens.accessToken();
    const [, refreshed] = world.microsoft.issued;
    expect(token).toBe(refreshed.accessToken);
    expect(refreshesSent(world)).toHaveLength(2);
  });
});

describe('what is not a failure at Microsoft', () => {
  test('an account that does not exist', async () => {
    const world = createWorld();

    const error = await failureOf(world.auth.tokens(randomUUID()).accessToken());

    expectInternalError(error);
    expect(world.microsoft.requests).toEqual([]);
  });

  test('a store that cannot be read', async () => {
    const storeIsDown = new Error('The store is down.');
    const world = createWorld({
      tokenStore: (accounts) =>
        storeWith(accounts, {
          async getTokens() {
            throw storeIsDown;
          },
        }),
    });
    const accountId = await signIn(world);

    const error = await failureOf(world.auth.tokens(accountId).accessToken());

    expect(error).toBe(storeIsDown);
    expect(refreshesSent(world)).toHaveLength(0);
  });

  describe('a stored cache that cannot be opened', () => {
    const cutTag = (sealed: string, bytes: number): string => {
      const [version, iv, ciphertext, tag] = sealed.split('.');
      const shorter = Buffer.from(tag, 'base64url').subarray(0, bytes).toString('base64url');
      return [version, iv, ciphertext, shorter].join('.');
    };
    const changeOneByte = (sealed: string): string => {
      const [version, iv, ciphertext, tag] = sealed.split('.');
      const bytes = Buffer.from(ciphertext, 'base64url');
      bytes[0] ^= 1;
      return [version, iv, bytes.toString('base64url'), tag].join('.');
    };
    type Spoil = (sealed: string, plaintext: string, accountId: string) => string;

    test.each<[string, Spoil]>([
      [
        'it was sealed for another account (T1.5)',
        (_sealed, plaintext) => sealTokenCache(plaintext, randomUUID(), ENCRYPTION_KEY),
      ],
      [
        'it was sealed with another key',
        (_sealed, plaintext, accountId) =>
          sealTokenCache(plaintext, accountId, randomBytes(32).toString('base64')),
      ],
      ['one byte of it was changed', (sealed) => changeOneByte(sealed)],
      ['its tag was cut to 4 bytes', (sealed) => cutTag(sealed, 4)],
      ['its tag was cut to 12 bytes', (sealed) => cutTag(sealed, 12)],
      ['it claims another version', (sealed) => sealed.replace(/^v1\./, 'v2.')],
      ['it has a part too many', (sealed) => `${sealed}.AAAA`],
      ['it has a part too few', (sealed) => sealed.split('.').slice(0, 3).join('.')],
      ['it is not sealed at all', (_sealed, plaintext) => plaintext],
      ['it is empty', () => ''],
    ])('because %s', async (_label, spoil) => {
      const world = createWorld();
      world.microsoft.expiresIn = 290;
      const accountId = await signIn(world);
      const sealed = rowOf(world, accountId).token_cache_ciphertext ?? '';
      const plaintext = openSealedTokenCache(sealed, accountId, ENCRYPTION_KEY);
      await world.accounts.updateAccountTokens(accountId, {
        tokenCacheCiphertext: spoil(sealed, plaintext, accountId),
        grantedScopes: rowOf(world, accountId).granted_scopes,
      });
      const before = rowOf(world, accountId);

      const error = await failureOf(world.auth.tokens(accountId).accessToken());

      const failure = expectInternalError(error);
      expect(failure.message).toBe('The stored tokens of the account cannot be read.');
      expect(refreshesSent(world)).toHaveLength(0);
      expect(rowOf(world, accountId)).toEqual(before);
    });
  });

  test("a ciphertext copied from one account's row to another's does not open there (T1.5)", async () => {
    const world = createWorld();
    const first = await signIn(world);
    world.microsoft.user = { oid: '00000000-0000-0000-3333-444444444444', email: 'other@example.com' };
    const second = await signIn(world);
    await world.accounts.updateAccountTokens(second, {
      tokenCacheCiphertext: rowOf(world, first).token_cache_ciphertext ?? '',
      grantedScopes: rowOf(world, second).granted_scopes,
    });
    const before = rowOf(world, second);

    const error = await failureOf(world.auth.tokens(second).accessToken());

    expectInternalError(error);
    expect(rowOf(world, second)).toEqual(before);
    // The first account is as usable as before.
    expect(await world.auth.tokens(first).accessToken()).toBe(world.microsoft.issued[0].accessToken);
  });

  test('a token check reports that the store does not hold the new tokens when what it holds cannot be opened', async () => {
    const world = createWorld({
      tokenStore: (accounts) =>
        storeWith(accounts, {
          updateAccountTokens: (accountId, tokens) =>
            accounts.updateAccountTokens(accountId, { ...tokens, tokenCacheCiphertext: 'v1.AAAA' }),
        }),
    });
    const accountId = await signIn(world);

    const status = await world.auth.tokens(accountId).refreshAccessToken({ force: true });

    expect(status).toMatchObject({ refreshed: true, refreshTokenStored: false });
  });
});

describe('what the module gives away', () => {
  test('it writes nothing to the console, whatever happens', async () => {
    const methods = ['log', 'info', 'warn', 'error', 'debug', 'trace'] as const;
    const spies = methods.map((method) =>
      jest.spyOn(console, method).mockImplementation(() => undefined),
    );
    const world = createWorld();
    world.microsoft.expiresIn = 290;
    const accountId = await signIn(world);

    await world.auth.tokens(accountId).refreshAccessToken();
    world.microsoft.failNext(new TypeError('fetch failed'));
    await failureOf(world.auth.tokens(accountId).accessToken());
    world.microsoft.revokeGrant();
    await failureOf(world.auth.tokens(accountId).accessToken());
    await failureOf(world.auth.exchangeCode({ ...newSignInAttempt(), code: 'made-up' }));

    for (const spy of spies) {
      expect(spy).not.toHaveBeenCalled();
    }
  });

  test('it exports one thing at run time, and that is createGraphAuth', () => {
    expect(Object.keys(authModule)).toEqual(['createGraphAuth']);
  });
});

// The shapes this file exports, pinned at compile time. None of them mentions a type of MSAL or
// of the Graph client: they are made of the engine's own types and of plain text. A change to
// one of them means changing this list on purpose.
type Equal<A, B> =
  (<T>() => T extends A ? 1 : 2) extends (<T>() => T extends B ? 1 : 2) ? true : false;
type Assert<Proof extends true> = Proof;

export type AuthHasTheTwoSignInMethodsAndTheTokens = Assert<
  Equal<keyof GraphAuth, 'initiateOAuth' | 'exchangeCode' | 'tokens'>
>;
export type SignInIsTheProviderInterfaces = [
  Assert<Equal<GraphAuth['initiateOAuth'], EmailProvider['initiateOAuth']>>,
  Assert<Equal<GraphAuth['exchangeCode'], EmailProvider['exchangeCode']>>,
];
export type TokensAreForOneAccount = Assert<
  Equal<GraphAuth['tokens'], (accountId: string) => TokenLayer>
>;
export type TokenLayerHasThreeMethods = Assert<
  Equal<keyof TokenLayer, 'accessToken' | 'refreshAccessToken' | 'refusedByGraph'>
>;
export type ARefusalByGraphIsTheEnginesOwnError = Assert<
  Equal<TokenLayer['refusedByGraph'], () => Promise<ProviderError>>
>;
export type TokenCheckIsTheProviderInterfaces = Assert<
  Equal<TokenLayer['refreshAccessToken'], Mailbox['refreshAccessToken']>
>;
export type AccessTokenIsPlainText = Assert<
  Equal<TokenLayer['accessToken'], (options?: { forceRefresh?: boolean }) => Promise<string>>
>;
export type ConfigIsFiveTexts = Assert<
  Equal<
    GraphAuthConfig,
    {
      clientId: string;
      clientSecret: string;
      tenant: string;
      redirectUri: string;
      encryptionKey: string;
    }
  >
>;
export type OptionsAreConfigStoreAndFetch = Assert<
  Equal<GraphAuthOptions, { config: GraphAuthConfig; tokenStore: TokenStore; fetch: typeof fetch }>
>;
