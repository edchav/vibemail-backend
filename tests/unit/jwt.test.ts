import { createHmac, randomBytes, randomUUID } from 'node:crypto';

import { sign } from 'jsonwebtoken';
import type { Secret, SignOptions } from 'jsonwebtoken';

import { createInMemoryAccountStore } from '../../src/db/accounts.memory';
import type { InMemoryAccountStore } from '../../src/db/accounts.memory';
import { ApiError, withErrors } from '../../src/middleware/error';
import * as jwtModule from '../../src/middleware/jwt';
import { authenticate, issueJwt, readToken, signToken } from '../../src/middleware/jwt';
import { ProviderError } from '../../src/types/provider';
import { untouchable } from '../helpers/webhook-world';

// The JWT of CONTRACT.md 3.2: what the engine hands out at sign-in, and what "authenticated by
// JWT" means on every endpoint that takes one (T6.2, T6.3). The tests make their own tokens
// with the library, or by hand, and never with the engine's code.

const DAY_S = 24 * 60 * 60;

interface World {
  key: Buffer;
  accounts: InMemoryAccountStore;
  /** An account that has signed in. */
  accountId: string;
}

async function createWorld(): Promise<World> {
  const accounts = createInMemoryAccountStore();
  const accountId = randomUUID();
  const saved = await accounts.saveSignIn({
    accountId,
    microsoftUserId: 'oid-of-the-test-user',
    email: 'someone@outlook.com',
    displayName: 'Some One',
    tokenCacheCiphertext: 'a-sealed-token-cache',
    grantedScopes: 'Mail.ReadWrite Mail.Send',
  });
  if (saved.status !== 'saved') {
    throw new Error('The sign-in was not stored.');
  }
  return { key: randomBytes(32), accounts, accountId };
}

const requestWith = (authorization: string | null): Request =>
  new Request('https://engine.example.com/api/v1/messages', {
    headers: authorization === null ? {} : { Authorization: authorization },
  });

const partsOf = (token: string): { header: unknown; payload: Record<string, unknown> } => {
  const [header, payload] = token.split('.');
  return {
    header: JSON.parse(Buffer.from(header, 'base64url').toString('utf8')) as unknown,
    payload: JSON.parse(Buffer.from(payload, 'base64url').toString('utf8')) as Record<string, unknown>,
  };
};

/** A token as the engine makes one, made here with the library: a test then changes one thing. */
const tokenFor = (
  world: World,
  changes: { key?: Secret; payload?: object; options?: SignOptions } = {},
): string => {
  const options: SignOptions = {
    algorithm: 'HS256',
    audience: 'vibemail-api',
    subject: world.accountId,
    expiresIn: DAY_S,
    ...changes.options,
  };
  // The library refuses an option that is there without a value. What a test takes away from
  // the token is left out.
  for (const name of Object.keys(options) as Array<keyof SignOptions>) {
    if (options[name] === undefined) {
      delete options[name];
    }
  }
  return sign(changes.payload ?? {}, changes.key ?? world.key, options);
};

/** A token that says it needs no signature. */
const unsigned = (accountId: string): string => {
  const now = Math.floor(Date.now() / 1000);
  const part = (value: object): string => Buffer.from(JSON.stringify(value)).toString('base64url');
  return `${part({ alg: 'none', typ: 'JWT' })}.${part({
    sub: accountId,
    aud: 'vibemail-api',
    iat: now,
    exp: now + DAY_S,
  })}.`;
};

async function refusalOf(work: Promise<unknown>): Promise<ApiError> {
  try {
    await work;
  } catch (error) {
    expect(error).toBeInstanceOf(ApiError);
    return error as ApiError;
  }
  throw new Error('Expected a refusal, and there was none.');
}

describe('issueJwt (3.2)', () => {
  test('is signed with HS256 and the key', async () => {
    const world = await createWorld();

    const token = issueJwt(world.key, world.accountId);

    const [header, payload, signature] = token.split('.');
    expect(partsOf(token).header).toEqual({ alg: 'HS256', typ: 'JWT' });
    expect(signature).toBe(
      createHmac('sha256', world.key).update(`${header}.${payload}`).digest('base64url'),
    );
  });

  test('names the account and the audience, lasts 24 hours, and carries nothing else (D22)', async () => {
    const world = await createWorld();
    const before = Math.floor(Date.now() / 1000);

    const { payload } = partsOf(issueJwt(world.key, world.accountId));

    const after = Math.floor(Date.now() / 1000);
    expect(Object.keys(payload).sort()).toEqual(['aud', 'exp', 'iat', 'sub']);
    expect(payload.sub).toBe(world.accountId);
    expect(payload.aud).toBe('vibemail-api');
    expect(payload.iat).toBeGreaterThanOrEqual(before);
    expect(payload.iat).toBeLessThanOrEqual(after);
    expect(Number(payload.exp) - Number(payload.iat)).toBe(DAY_S);
  });
});

describe('authenticate (3.2)', () => {
  test('returns the account of a JWT that the engine issued', async () => {
    const world = await createWorld();

    const accountId = await authenticate(
      requestWith(`Bearer ${issueJwt(world.key, world.accountId)}`),
      world,
    );

    expect(accountId).toBe(world.accountId);
  });

  test.each(['bearer', 'BEARER', 'Bearer  '])('reads the scheme "%s" as Bearer', async (scheme) => {
    const world = await createWorld();

    const accountId = await authenticate(
      requestWith(`${scheme} ${issueJwt(world.key, world.accountId)}`),
      world,
    );

    expect(accountId).toBe(world.accountId);
  });

  test('accepts a token with one second left, and refuses it once that second is over', async () => {
    const world = await createWorld();
    const now = Math.floor(Date.now() / 1000);
    const lastSecond = tokenFor(world, {
      payload: { iat: now - DAY_S + 1, exp: now + 1 },
      options: { expiresIn: undefined },
    });
    const over = tokenFor(world, {
      payload: { iat: now - DAY_S, exp: now },
      options: { expiresIn: undefined },
    });

    expect(await authenticate(requestWith(`Bearer ${lastSecond}`), world)).toBe(world.accountId);
    expect((await refusalOf(authenticate(requestWith(`Bearer ${over}`), world))).code).toBe(
      'UNAUTHENTICATED',
    );
  });

  describe('answers 401 UNAUTHENTICATED (T6.2)', () => {
    const cases: Array<[string, (world: World) => string | null]> = [
      ['when there is no Authorization header', () => null],
      ['when the header is empty', () => ''],
      ['when the header has another scheme', (world) => `Basic ${tokenFor(world)}`],
      ['when the scheme stands alone', () => 'Bearer'],
      ['when the scheme is followed by nothing', () => 'Bearer '],
      ['when the token is not the last word', (world) => `Bearer ${tokenFor(world)} more`],
      ['when the token comes without a scheme', (world) => tokenFor(world)],
      ['when the token is no JWT', () => 'Bearer not-a-token'],
      ['when the token has three parts that say nothing', () => 'Bearer a.b.c'],
      [
        'when the token has expired',
        (world) => {
          const now = Math.floor(Date.now() / 1000);
          return `Bearer ${tokenFor(world, {
            payload: { iat: now - DAY_S - 60, exp: now - 60 },
            options: { expiresIn: undefined },
          })}`;
        },
      ],
      [
        'when the token never expires',
        (world) => `Bearer ${tokenFor(world, { options: { expiresIn: undefined } })}`,
      ],
      ['when it was signed with another key', (world) => `Bearer ${tokenFor(world, { key: randomBytes(32) })}`],
      [
        'when it was signed with the text of the key and not with its bytes',
        (world) => `Bearer ${tokenFor(world, { key: world.key.toString('base64') })}`,
      ],
      [
        'when it was signed with HS384',
        (world) => `Bearer ${tokenFor(world, { options: { algorithm: 'HS384' } })}`,
      ],
      [
        'when it was signed with HS512',
        (world) => `Bearer ${tokenFor(world, { options: { algorithm: 'HS512' } })}`,
      ],
      ['when it says that it needs no signature', (world) => `Bearer ${unsigned(world.accountId)}`],
      [
        'when its signature was cut off',
        (world) => `Bearer ${tokenFor(world).split('.').slice(0, 2).join('.')}.`,
      ],
      [
        'when its payload was changed after signing',
        (world) => {
          const [header, , signature] = tokenFor(world).split('.');
          const now = Math.floor(Date.now() / 1000);
          const payload = Buffer.from(
            JSON.stringify({ sub: randomUUID(), aud: 'vibemail-api', iat: now, exp: now + DAY_S }),
          ).toString('base64url');
          return `Bearer ${header}.${payload}.${signature}`;
        },
      ],
      [
        'when it was issued for another audience',
        (world) => `Bearer ${tokenFor(world, { options: { audience: 'another-api' } })}`,
      ],
      [
        'when it is the value of a vm_oauth cookie',
        (world) =>
          `Bearer ${signToken(world.key, {
            audience: 'vibemail-oauth',
            lifetimeSeconds: 600,
            claims: { state: 'state', codeVerifier: 'verifier', nonce: 'nonce' },
          })}`,
      ],
      [
        'when it names no audience',
        (world) => `Bearer ${tokenFor(world, { options: { audience: undefined } })}`,
      ],
      [
        'when the audience is one of several',
        (world) => `Bearer ${tokenFor(world, { options: { audience: ['vibemail-api', 'another-api'] } })}`,
      ],
      [
        'when it names an account that does not exist',
        (world) => `Bearer ${tokenFor(world, { options: { subject: randomUUID() } })}`,
      ],
      [
        'when it names something that is no account id',
        (world) => `Bearer ${tokenFor(world, { options: { subject: "x' or '1'='1" } })}`,
      ],
      [
        'when it names no account',
        (world) => `Bearer ${tokenFor(world, { options: { subject: undefined } })}`,
      ],
      [
        'when it is not valid yet',
        (world) => `Bearer ${tokenFor(world, { options: { notBefore: 60 } })}`,
      ],
    ];

    test.each(cases)('%s', async (_when, authorization) => {
      const world = await createWorld();
      const header = authorization(world);

      const refusal = await refusalOf(authenticate(requestWith(header), world));

      expect(refusal.code).toBe('UNAUTHENTICATED');
      expect(refusal.status).toBe(401);
      expect(refusal.details).toEqual([]);
      // Nothing of what was sent comes back (3.1).
      if (header !== null && header.length > 10) {
        expect(refusal.message).not.toContain(header.slice(7));
      }
    });
  });

  test.each<[string, (token: string) => Request]>([
    ['in the query as access_token', (token) => new Request(`https://engine.example.com/api/v1/messages?access_token=${token}`)],
    ['in the query as token', (token) => new Request(`https://engine.example.com/api/v1/messages?token=${token}`)],
    ['in the query as jwt', (token) => new Request(`https://engine.example.com/api/v1/messages?jwt=${token}`)],
    [
      'in a cookie',
      (token) =>
        new Request('https://engine.example.com/api/v1/messages', {
          headers: { Cookie: `token=${token}; jwt=${token}; access_token=${token}; vm_oauth=${token}` },
        }),
    ],
    [
      'in a header of another name',
      (token) =>
        new Request('https://engine.example.com/api/v1/messages', {
          headers: { 'X-Access-Token': token, 'X-Authorization': `Bearer ${token}` },
        }),
    ],
    [
      'under the scheme Token',
      (token) =>
        new Request('https://engine.example.com/api/v1/messages', {
          headers: { Authorization: `Token ${token}` },
        }),
    ],
  ])('a good JWT %s, and not as `Authorization: Bearer`, is 401 UNAUTHENTICATED', async (_where, requestOf) => {
    const world = await createWorld();

    const refusal = await refusalOf(
      authenticate(requestOf(tokenFor(world)), { key: world.key, accounts: world.accounts }),
    );

    expect(refusal.code).toBe('UNAUTHENTICATED');
  });

  test('does not ask the store about a token that it refuses', async () => {
    const world = await createWorld();
    const touched: string[] = [];
    const accounts = untouchable(world.accounts, touched);

    const refused = [
      null,
      'Bearer a.b.c',
      `Bearer ${tokenFor(world, { key: randomBytes(32) })}`,
      // Rightly signed, and no id of an account: the database would fail on the question.
      `Bearer ${tokenFor(world, { options: { subject: 'not-an-account-id' } })}`,
    ];
    for (const header of refused) {
      await refusalOf(authenticate(requestWith(header), { key: world.key, accounts }));
    }

    expect(touched).toEqual([]);
  });

  test('answers 401 REAUTH_REQUIRED for an account that needs a new sign-in (A14, T6.3)', async () => {
    const world = await createWorld();
    const stored = await world.accounts.getTokens(world.accountId);
    expect(await world.accounts.markReauthRequired(world.accountId, stored?.updatedAt ?? '')).toBe(true);

    const refusal = await refusalOf(
      authenticate(requestWith(`Bearer ${issueJwt(world.key, world.accountId)}`), world),
    );

    expect(refusal.code).toBe('REAUTH_REQUIRED');
    expect(refusal.status).toBe(401);
  });

  test('says REAUTH_REQUIRED in the words that a refusal by the provider gets', async () => {
    const world = await createWorld();
    const stored = await world.accounts.getTokens(world.accountId);
    await world.accounts.markReauthRequired(world.accountId, stored?.updatedAt ?? '');
    const refusal = await refusalOf(
      authenticate(requestWith(`Bearer ${issueJwt(world.key, world.accountId)}`), world),
    );

    const byTheProvider = await withErrors(
      async () => {
        throw new ProviderError('REAUTH_REQUIRED', 'Microsoft no longer honours the sign-in.');
      },
      () => undefined,
    )(requestWith(null));

    expect(await byTheProvider.json()).toEqual({
      error: { code: 'REAUTH_REQUIRED', message: refusal.message, details: [] },
    });
  });

  test('a failure of the store is no refusal: it is not answered 401', async () => {
    const world = await createWorld();
    const accounts = untouchable(world.accounts, []);

    const work = authenticate(requestWith(`Bearer ${issueJwt(world.key, world.accountId)}`), {
      key: world.key,
      accounts,
    });

    await expect(work).rejects.not.toBeInstanceOf(ApiError);
  });
});

describe('signToken and readToken', () => {
  test('a token is read with its key and its audience, and gives its claims back', () => {
    const key = randomBytes(32);

    const token = signToken(key, {
      audience: 'vibemail-oauth',
      lifetimeSeconds: 600,
      claims: { state: 'the-state' },
    });

    expect(readToken(key, 'vibemail-oauth', token)).toMatchObject({
      state: 'the-state',
      aud: 'vibemail-oauth',
    });
    const { payload } = partsOf(token);
    expect(Number(payload.exp) - Number(payload.iat)).toBe(600);
  });

  test('a token is not read with another key, for another audience, or after its time', () => {
    const key = randomBytes(32);
    const token = signToken(key, { audience: 'vibemail-oauth', lifetimeSeconds: 600 });
    const now = Math.floor(Date.now() / 1000);
    const expired = sign({ iat: now - 700, exp: now - 100 }, key, {
      algorithm: 'HS256',
      audience: 'vibemail-oauth',
    });

    expect(readToken(randomBytes(32), 'vibemail-oauth', token)).toBeNull();
    expect(readToken(key, 'vibemail-api', token)).toBeNull();
    expect(readToken(key, 'vibemail-oauth', expired)).toBeNull();
    expect(readToken(key, 'vibemail-oauth', '')).toBeNull();
    expect(readToken(key, 'vibemail-oauth', 'not-a-token')).toBeNull();
  });
});

describe('what the module gives away', () => {
  test('the four functions, and nothing of the library', () => {
    expect(Object.keys(jwtModule).sort()).toEqual([
      'authenticate',
      'issueJwt',
      'readToken',
      'signToken',
    ]);
  });
});
