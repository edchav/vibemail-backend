import { randomBytes, randomUUID } from 'node:crypto';

import { createInMemoryAccountStore } from '../../src/db/accounts.memory';
import type { InMemoryAccountStore } from '../../src/db/accounts.memory';
import { withCors } from '../../src/middleware/cors';
import { jwtEndpoint } from '../../src/middleware/endpoint';
import type { AccountHandler, JwtEndpointOptions } from '../../src/middleware/endpoint';
import { ApiError } from '../../src/middleware/error';
import { issueJwt } from '../../src/middleware/jwt';
import { notFound } from '../../src/middleware/not-found';
import { dataResponse } from '../../src/middleware/response';
import { ProviderError } from '../../src/types/provider';
import type { LoggedLine } from '../helpers/webhook-world';
import { untouchable } from '../helpers/webhook-world';

// What every endpoint that takes a JWT shares (CONTRACT.md 3.2): the preflight, the method, the
// JWT check and the headers for cross-origin calls (A30, C-7), around the error envelope (3.1).

const ORIGIN = 'https://mail.example.com';
const URL_OF_THE_ENDPOINT = 'https://engine.example.com/api/v1/messages';

const CORS = {
  'access-control-allow-origin': ORIGIN,
  'access-control-allow-methods': 'GET, POST, PATCH',
  'access-control-allow-headers': 'Authorization, Content-Type',
  'access-control-expose-headers': 'Retry-After',
};

const corsOf = (response: Response): Record<string, string | null> => ({
  'access-control-allow-origin': response.headers.get('access-control-allow-origin'),
  'access-control-allow-methods': response.headers.get('access-control-allow-methods'),
  'access-control-allow-headers': response.headers.get('access-control-allow-headers'),
  'access-control-expose-headers': response.headers.get('access-control-expose-headers'),
});

const NO_CORS = {
  'access-control-allow-origin': null,
  'access-control-allow-methods': null,
  'access-control-allow-headers': null,
  'access-control-expose-headers': null,
};

interface World {
  key: Buffer;
  accounts: InMemoryAccountStore;
  accountId: string;
  jwt: string;
  logged: LoggedLine[];
  /** Every call of a route: the method, and the account it was given. */
  calls: Array<{ method: string; accountId: string }>;
  options(changes?: Partial<JwtEndpointOptions>): JwtEndpointOptions;
  route(answer?: () => Response | Promise<Response>): AccountHandler;
}

async function createWorld(): Promise<World> {
  const accounts = createInMemoryAccountStore();
  const accountId = randomUUID();
  await accounts.saveSignIn({
    accountId,
    microsoftUserId: 'oid-of-the-test-user',
    email: 'someone@outlook.com',
    displayName: 'Some One',
    tokenCacheCiphertext: 'a-sealed-token-cache',
    grantedScopes: 'Mail.ReadWrite Mail.Send',
  });
  const key = randomBytes(32);
  const logged: LoggedLine[] = [];
  const calls: World['calls'] = [];
  return {
    key,
    accounts,
    accountId,
    jwt: issueJwt(key, accountId),
    logged,
    calls,
    options: (changes = {}) => ({
      origin: ORIGIN,
      check: () => ({ key, accounts }),
      log: (level, event, fields = {}) => {
        logged.push({ level, event, fields });
      },
      ...changes,
    }),
    route:
      (answer = () => dataResponse({ done: true })) =>
      async (request, account) => {
        calls.push({ method: request.method, accountId: account });
        return answer();
      },
  };
}

const call = (method: string, jwt: string | null = null): Request =>
  new Request(URL_OF_THE_ENDPOINT, {
    method,
    headers: jwt === null ? {} : { Authorization: `Bearer ${jwt}` },
  });

describe('withCors (3.2, A30)', () => {
  test('adds the four headers for the one origin, and keeps the answer as it was', async () => {
    const answer = new Response('{"data":1,"meta":{}}', {
      status: 429,
      headers: { 'Content-Type': 'application/json; charset=utf-8', 'Retry-After': '30' },
    });

    const shared = withCors(answer, ORIGIN);

    expect(corsOf(shared)).toEqual(CORS);
    expect(shared.status).toBe(429);
    expect(shared.headers.get('content-type')).toBe('application/json; charset=utf-8');
    expect(shared.headers.get('retry-after')).toBe('30');
    expect(await shared.text()).toBe('{"data":1,"meta":{}}');
  });

  test('allows no credentials, and no origin but the one', () => {
    const shared = withCors(new Response(null, { status: 204 }), ORIGIN);

    expect(shared.headers.has('access-control-allow-credentials')).toBe(false);
    expect(shared.headers.get('access-control-allow-origin')).not.toBe('*');
    expect(shared.status).toBe(204);
  });

  test('adds nothing when there is no origin to allow', () => {
    const shared = withCors(new Response('x', { status: 200 }), null);

    expect(corsOf(shared)).toEqual(NO_CORS);
  });
});

describe('jwtEndpoint (3.2)', () => {
  test('gives the request to the route of its method, with the account of the JWT', async () => {
    const world = await createWorld();
    const endpoint = jwtEndpoint({ GET: world.route(), PATCH: world.route() }, world.options());

    const answer = await endpoint(call('PATCH', world.jwt));

    expect(answer.status).toBe(200);
    expect(await answer.json()).toEqual({ data: { done: true }, meta: {} });
    expect(world.calls).toEqual([{ method: 'PATCH', accountId: world.accountId }]);
  });

  test('the answer of a route carries the headers for cross-origin calls (C-7)', async () => {
    const world = await createWorld();
    const endpoint = jwtEndpoint({ GET: world.route() }, world.options());

    const answer = await endpoint(call('GET', world.jwt));

    expect(corsOf(answer)).toEqual(CORS);
    expect(answer.headers.has('access-control-allow-credentials')).toBe(false);
    expect(answer.headers.get('content-type')).toBe('application/json; charset=utf-8');
  });

  // What these endpoints answer is one user's mail, so no cache may keep it (3.2, D34).
  test.each<[string, number, string, boolean, Partial<JwtEndpointOptions>]>([
    ['an answer of the route', 200, 'GET', true, {}],
    ['an answer when no origin can be allowed', 200, 'GET', true, { origin: null }],
    ['a refusal without a JWT', 401, 'GET', false, {}],
    ['a method that the endpoint does not have', 404, 'PATCH', true, {}],
    ['a preflight', 204, 'OPTIONS', false, {}],
  ])('%s may be kept by no cache', async (_what, status, method, withJwt, changes) => {
    const world = await createWorld();
    const endpoint = jwtEndpoint({ GET: world.route() }, world.options(changes));

    const answer = await endpoint(call(method, withJwt ? world.jwt : null));

    expect(answer.status).toBe(status);
    expect(answer.headers.get('cache-control')).toBe('no-store');
  });

  describe('a preflight (A30)', () => {
    test('is answered 204 with the headers, without a JWT', async () => {
      const world = await createWorld();
      const endpoint = jwtEndpoint({ GET: world.route() }, world.options());

      const answer = await endpoint(call('OPTIONS'));

      expect(answer.status).toBe(204);
      expect(await answer.text()).toBe('');
      expect(corsOf(answer)).toEqual(CORS);
      expect(world.calls).toEqual([]);
    });

    test('does not touch the store, and does not ask for the settings', async () => {
      const world = await createWorld();
      const touched: string[] = [];
      let asked = 0;
      const endpoint = jwtEndpoint(
        { GET: world.route() },
        world.options({
          check: () => {
            asked += 1;
            return { key: world.key, accounts: untouchable(world.accounts, touched) };
          },
        }),
      );

      const answer = await endpoint(call('OPTIONS', 'not-a-token'));

      expect(answer.status).toBe(204);
      expect(asked).toBe(0);
      expect(touched).toEqual([]);
    });

    test('is the answer for an endpoint that does not have the method asked about', async () => {
      const world = await createWorld();
      const endpoint = jwtEndpoint({ GET: world.route() }, world.options());

      const answer = await endpoint(
        new Request(URL_OF_THE_ENDPOINT, {
          method: 'OPTIONS',
          headers: { Origin: 'https://elsewhere.example.com', 'Access-Control-Request-Method': 'DELETE' },
        }),
      );

      // The headers say what is allowed. The browser does the refusing.
      expect(answer.status).toBe(204);
      expect(corsOf(answer)).toEqual(CORS);
    });
  });

  // The first four begin or end like the origin of the UI, or differ from it in one part. A
  // browser sends the last for a page with no origin to name, such as one in a sandboxed frame.
  test.each([
    'https://mail.example.com.attacker.example',
    'https://mail.example.com:8443',
    'http://mail.example.com',
    'https://evil-mail.example.com',
    'null',
  ])('a call from %s is never allowed for its own origin (3.2)', async (from) => {
    const world = await createWorld();
    const endpoint = jwtEndpoint({ GET: world.route() }, world.options());

    for (const method of ['OPTIONS', 'GET']) {
      const answer = await endpoint(
        new Request(URL_OF_THE_ENDPOINT, {
          method,
          headers: { Origin: from, Authorization: `Bearer ${world.jwt}` },
        }),
      );

      // The one origin that may call, or none: a browser then refuses the page at `from`.
      expect([ORIGIN, null]).toContain(answer.headers.get('access-control-allow-origin'));
    }
  });

  describe('a method that the endpoint does not have', () => {
    test.each(['DELETE', 'PUT', 'POST', 'HEAD'])('%s is answered 404 NOT_FOUND', async (method) => {
      const world = await createWorld();
      const endpoint = jwtEndpoint({ GET: world.route(), PATCH: world.route() }, world.options());

      const answer = await endpoint(call(method, world.jwt));

      expect(answer.status).toBe(404);
      expect(await answer.json()).toEqual({
        error: { code: 'NOT_FOUND', message: 'No such route.', details: [] },
      });
      expect(corsOf(answer)).toEqual(CORS);
      expect(world.calls).toEqual([]);
    });

    test('is answered before the JWT is looked at, and without the store', async () => {
      const world = await createWorld();
      const touched: string[] = [];
      const endpoint = jwtEndpoint(
        { GET: world.route() },
        world.options({
          check: () => ({ key: world.key, accounts: untouchable(world.accounts, touched) }),
        }),
      );

      const answer = await endpoint(call('DELETE'));

      expect(answer.status).toBe(404);
      expect(touched).toEqual([]);
    });

    // Names that every object has: none of them is a route.
    test.each(['constructor', 'toString', '__proto__', 'hasOwnProperty'])(
      'a method named %s is no route',
      async (method) => {
        const world = await createWorld();
        const endpoint = jwtEndpoint({ GET: world.route() }, world.options());

        const answer = await endpoint(call(method, world.jwt));

        expect(answer.status).toBe(404);
        expect(((await answer.json()) as { error: { code: string } }).error.code).toBe('NOT_FOUND');
      },
    );
  });

  describe('the JWT check', () => {
    test('a request without a JWT is answered 401 UNAUTHENTICATED, with the headers', async () => {
      const world = await createWorld();
      const endpoint = jwtEndpoint({ GET: world.route() }, world.options());

      const answer = await endpoint(call('GET'));

      expect(answer.status).toBe(401);
      expect(((await answer.json()) as { error: { code: string } }).error.code).toBe('UNAUTHENTICATED');
      expect(corsOf(answer)).toEqual(CORS);
      expect(world.calls).toEqual([]);
      // A refusal of the engine's own is not an event for the log.
      expect(world.logged).toEqual([]);
    });

    test('a JWT that is signed with another key is answered 401 UNAUTHENTICATED', async () => {
      const world = await createWorld();
      const endpoint = jwtEndpoint({ GET: world.route() }, world.options());

      const answer = await endpoint(call('GET', issueJwt(randomBytes(32), world.accountId)));

      expect(answer.status).toBe(401);
      expect(world.calls).toEqual([]);
    });

    test('an account that needs a new sign-in is answered 401 REAUTH_REQUIRED (A14)', async () => {
      const world = await createWorld();
      const stored = await world.accounts.getTokens(world.accountId);
      await world.accounts.markReauthRequired(world.accountId, stored?.updatedAt ?? '');
      const endpoint = jwtEndpoint({ GET: world.route() }, world.options());

      const answer = await endpoint(call('GET', world.jwt));

      expect(answer.status).toBe(401);
      expect(((await answer.json()) as { error: { code: string } }).error.code).toBe('REAUTH_REQUIRED');
      expect(corsOf(answer)).toEqual(CORS);
      expect(world.calls).toEqual([]);
    });
  });

  describe('a route that fails', () => {
    test('a typed error is answered in the envelope, with the headers', async () => {
      const world = await createWorld();
      const endpoint = jwtEndpoint(
        {
          GET: world.route(() => {
            throw new ApiError('FOLDER_NOT_FOUND', 'The account has no such folder.');
          }),
        },
        world.options(),
      );

      const answer = await endpoint(call('GET', world.jwt));

      expect(answer.status).toBe(404);
      expect(await answer.json()).toEqual({
        error: { code: 'FOLDER_NOT_FOUND', message: 'The account has no such folder.', details: [] },
      });
      expect(corsOf(answer)).toEqual(CORS);
    });

    test('a limit of the provider is answered 429 with Retry-After, which the UI may read', async () => {
      const world = await createWorld();
      const endpoint = jwtEndpoint(
        {
          POST: world.route(() => {
            throw new ProviderError('RATE_LIMITED', 'Graph limits the mailbox.', { retryAfter: '17' });
          }),
        },
        world.options(),
      );

      const answer = await endpoint(call('POST', world.jwt));

      expect(answer.status).toBe(429);
      expect(answer.headers.get('retry-after')).toBe('17');
      expect(corsOf(answer)).toEqual(CORS);
    });

    test('any other failure is answered 500 INTERNAL_ERROR, with the headers, and logged', async () => {
      const world = await createWorld();
      const endpoint = jwtEndpoint(
        {
          GET: world.route(() => {
            throw new Error('The store could not be read.');
          }),
        },
        world.options(),
      );

      const answer = await endpoint(call('GET', world.jwt));

      expect(answer.status).toBe(500);
      expect(await answer.json()).toEqual({
        error: { code: 'INTERNAL_ERROR', message: 'The engine could not handle the request.', details: [] },
      });
      expect(corsOf(answer)).toEqual(CORS);
      expect(world.logged).toEqual([
        {
          level: 'error',
          event: 'request-failed',
          fields: { failure: 'Error', message: 'The store could not be read.' },
        },
      ]);
    });
  });

  describe('settings that cannot be read (8.1)', () => {
    const broken = (): never => {
      throw new Error('JWT_SECRET is not set.');
    };

    test('every request is answered 500 INTERNAL_ERROR, and the log names the variable', async () => {
      const world = await createWorld();
      const endpoint = jwtEndpoint({ GET: world.route() }, world.options({ check: broken }));

      const answer = await endpoint(call('GET', world.jwt));

      expect(answer.status).toBe(500);
      expect(((await answer.json()) as { error: { code: string } }).error.code).toBe('INTERNAL_ERROR');
      // The origin could still be read, so the UI can read the code.
      expect(corsOf(answer)).toEqual(CORS);
      expect(world.calls).toEqual([]);
      expect(world.logged).toEqual([
        { level: 'error', event: 'request-failed', fields: { failure: 'Error', message: 'JWT_SECRET is not set.' } },
      ]);
    });

    test('without an origin no answer carries the headers', async () => {
      const world = await createWorld();
      const endpoint = jwtEndpoint(
        { GET: world.route() },
        world.options({ origin: null, check: broken }),
      );

      const answer = await endpoint(call('GET', world.jwt));

      expect(answer.status).toBe(500);
      expect(corsOf(answer)).toEqual(NO_CORS);
    });

    test('without an origin a preflight is answered 500 as well: nothing can be allowed', async () => {
      const world = await createWorld();
      const endpoint = jwtEndpoint(
        { GET: world.route() },
        world.options({
          origin: null,
          check: () => {
            throw new Error('FRONTEND_URL is not set.');
          },
        }),
      );

      const answer = await endpoint(call('OPTIONS'));

      expect(answer.status).toBe(500);
      expect(corsOf(answer)).toEqual(NO_CORS);
      expect(world.logged).toEqual([
        { level: 'error', event: 'request-failed', fields: { failure: 'Error', message: 'FRONTEND_URL is not set.' } },
      ]);
    });
  });
});

describe('dataResponse (3.1)', () => {
  test('puts the data and the meta into the envelope of a success', async () => {
    const answer = dataResponse([{ id: 'a' }], { pageSize: 20, nextCursor: null });

    expect(answer.status).toBe(200);
    expect(answer.headers.get('content-type')).toBe('application/json; charset=utf-8');
    expect(await answer.text()).toBe('{"data":[{"id":"a"}],"meta":{"pageSize":20,"nextCursor":null}}');
  });

  test('the meta of an answer that has none is an empty object', async () => {
    expect(await dataResponse({ id: 'a' }).text()).toBe('{"data":{"id":"a"},"meta":{}}');
  });
});

describe('notFound (3.5, 8.5)', () => {
  test.each(['GET', 'POST', 'PATCH', 'DELETE', 'OPTIONS'])(
    'answers %s to any path with 404 NOT_FOUND in the envelope',
    async (method) => {
      const answer = await notFound(new Request('https://engine.example.com/anything/else', { method }));

      expect(answer.status).toBe(404);
      expect(answer.headers.get('content-type')).toBe('application/json; charset=utf-8');
      expect(await answer.json()).toEqual({
        error: { code: 'NOT_FOUND', message: 'No such route.', details: [] },
      });
      expect(corsOf(answer)).toEqual(NO_CORS);
    },
  );
});
