import crypto, { createHash, createHmac, randomBytes } from 'node:crypto';

import { createLoginHandler } from '../../src/auth/login';
import type { Stores } from '../../src/handlers';
import { claimsOf, cookieOf, createApiWorld, fragmentOf, LOGIN_PATH } from '../helpers/api-world';
import { AUTHORIZE_ENDPOINT } from '../helpers/fake-microsoft';
import { TEST_CLIENT_ID, TEST_REDIRECT_URI } from '../helpers/test-env';
import { untouchable } from '../helpers/webhook-world';

// The login route (CONTRACT.md 4.5): `GET /api/v1/auth/microsoft/login`. It is public, because
// a user who signs in has no JWT yet. It makes the three values of a sign-in attempt, puts them
// into the `vm_oauth` cookie, and sends the browser to Microsoft.

const SCOPES = ['openid', 'profile', 'email', 'offline_access', 'Mail.Read', 'Mail.ReadWrite', 'Mail.Send'];

const REQUIRED_VARIABLES = [
  'MICROSOFT_CLIENT_ID',
  'MICROSOFT_CLIENT_SECRET',
  'MICROSOFT_TENANT',
  'MICROSOFT_REDIRECT_URI',
  'GRAPH_WEBHOOK_URL',
  'CRON_SECRET',
  'SUPABASE_URL',
  'SUPABASE_SERVICE_ROLE_KEY',
  'JWT_SECRET',
  'ENCRYPTION_KEY',
  'FRONTEND_URL',
];

/** Every store as one that must not be touched. */
const untouchableStores = (touched: string[]) => (stores: Stores): Stores => ({
  accounts: untouchable(stores.accounts, touched),
  syncStates: untouchable(stores.syncStates, touched),
  folders: untouchable(stores.folders, touched),
  messages: untouchable(stores.messages, touched),
  deliveries: untouchable(stores.deliveries, touched),
});

const attributesOf = (response: Response): string[] =>
  (response.headers.getSetCookie()[0] ?? '')
    .split('; ')
    .slice(1)
    .map((attribute) => attribute.toLowerCase())
    .sort();

describe('GET /api/v1/auth/microsoft/login (4.5)', () => {
  test('redirects to Microsoft, for personal accounts, with PKCE (T1.1)', async () => {
    const world = createApiWorld();

    const response = await world.login();

    expect(response.status).toBe(302);
    const location = new URL(response.headers.get('location') ?? '');
    expect(location.origin + location.pathname).toBe(AUTHORIZE_ENDPOINT);
    const query = location.searchParams;
    expect(query.get('response_type')).toBe('code');
    expect(query.get('client_id')).toBe(TEST_CLIENT_ID);
    expect(query.get('redirect_uri')).toBe(TEST_REDIRECT_URI);
    expect(query.get('scope')?.split(' ').sort()).toEqual([...SCOPES].sort());
    expect(query.get('code_challenge_method')).toBe('S256');
    // 32 random bytes, 16 for the nonce, each in base64url.
    expect(query.get('state')).toMatch(/^[A-Za-z0-9_-]{43}$/);
    expect(query.get('nonce')).toMatch(/^[A-Za-z0-9_-]{22}$/);
    expect(query.get('code_challenge')).toMatch(/^[A-Za-z0-9_-]{43}$/);
  });

  test('every value in the address is percent-encoded', async () => {
    const world = createApiWorld();

    const response = await world.login();

    // The text of the header itself: `new URL` reads a raw value and an encoded one alike.
    const location = response.headers.get('location') ?? '';
    const query = location.slice(location.indexOf('?') + 1);
    expect(query).toContain(`redirect_uri=${encodeURIComponent(TEST_REDIRECT_URI)}`);
    expect(query).toMatch(/(^|&)scope=openid%20/);
    for (const field of query.split('&')) {
      // Nothing but the characters that need no encoding, and percent escapes.
      expect(field.slice(field.indexOf('=') + 1)).toMatch(/^(?:[A-Za-z0-9._~-]|%[0-9A-F]{2})*$/);
    }
  });

  test('has an empty body and is not kept by any cache', async () => {
    const world = createApiWorld();

    const response = await world.login();

    expect(response.headers.get('cache-control')).toBe('no-store');
    expect(await response.text()).toBe('');
  });

  test('sets the vm_oauth cookie with the values of the attempt that the address carries', async () => {
    const world = createApiWorld();

    const response = await world.login();

    const query = new URL(response.headers.get('location') ?? '').searchParams;
    const claims = claimsOf(cookieOf(response).slice('vm_oauth='.length));
    expect(claims.state).toBe(query.get('state'));
    expect(claims.nonce).toBe(query.get('nonce'));
    // The verifier is 32 random bytes in base64url, and the address carries its SHA-256.
    expect(claims.codeVerifier).toMatch(/^[A-Za-z0-9_-]{43}$/);
    expect(createHash('sha256').update(String(claims.codeVerifier)).digest('base64url')).toBe(
      query.get('code_challenge'),
    );
    expect(claims.aud).toBe('vibemail-oauth');
    expect(Number(claims.exp) - Number(claims.iat)).toBe(600);
  });

  test('the cookie is signed with the bytes that JWT_SECRET holds', async () => {
    const world = createApiWorld();

    const response = await world.login();

    const [header, payload, signature] = cookieOf(response).slice('vm_oauth='.length).split('.');
    const key = Buffer.from(world.env.JWT_SECRET ?? '', 'base64');
    expect(signature).toBe(createHmac('sha256', key).update(`${header}.${payload}`).digest('base64url'));
  });

  test('keeps the code verifier out of the address', async () => {
    const world = createApiWorld();

    const response = await world.login();

    const claims = claimsOf(cookieOf(response).slice('vm_oauth='.length));
    expect(response.headers.get('location')).not.toContain(String(claims.codeVerifier));
  });

  test('the cookie has the attributes of 3.2, without Secure on http://localhost', async () => {
    const world = createApiWorld();

    const response = await world.login();

    expect(response.headers.getSetCookie()).toHaveLength(1);
    expect(attributesOf(response)).toEqual([
      'httponly',
      'max-age=600',
      'path=/api/v1/auth/microsoft',
      'samesite=lax',
    ]);
  });

  test('the cookie is Secure wherever the callback is not served by http://localhost', async () => {
    const world = createApiWorld({
      env: { MICROSOFT_REDIRECT_URI: 'https://engine.example.com/api/v1/auth/microsoft/callback' },
    });

    const response = await world.login();

    expect(attributesOf(response)).toEqual([
      'httponly',
      'max-age=600',
      'path=/api/v1/auth/microsoft',
      'samesite=lax',
      'secure',
    ]);
  });

  test('every attempt has values of its own', async () => {
    const world = createApiWorld();

    const first = new URL((await world.login()).headers.get('location') ?? '').searchParams;
    const second = new URL((await world.login()).headers.get('location') ?? '').searchParams;

    for (const name of ['state', 'nonce', 'code_challenge']) {
      expect(first.get(name)).not.toBe(second.get(name));
    }
  });

  // One instance of a function serves several requests at a time.
  test('two browsers that start at the same moment each get the cookie of their own attempt, and both sign-ins complete (3.2)', async () => {
    const world = createApiWorld();

    const started = await Promise.all([world.login(), world.login()]);

    for (const answer of started) {
      const { code, state } = world.microsoft.authorize(answer.headers.get('location') ?? '');
      const ended = await world.callback({ code, state: state ?? '' }, cookieOf(answer));
      expect(fragmentOf(ended).get('error')).toBeNull();
      expect(fragmentOf(ended).get('token')).not.toBeNull();
    }
  });

  test('a browser that holds the cookie of an attempt gets a new cookie and new values, and that sign-in completes (3.2)', async () => {
    const world = createApiWorld();
    const first = await world.login();

    const second = await world.call(world.handlers.login, 'GET', LOGIN_PATH, {
      headers: { Cookie: cookieOf(first) },
    });

    expect(second.status).toBe(302);
    const [before, now] = [first, second].map(
      (answer) => new URL(answer.headers.get('location') ?? '').searchParams,
    );
    for (const name of ['state', 'nonce', 'code_challenge']) {
      expect(now.get(name)).not.toBeNull();
      expect(now.get(name)).not.toBe(before.get(name));
    }
    // The browser now holds the cookie of the second answer, and Microsoft sends it back.
    const { code, state } = world.microsoft.authorize(second.headers.get('location') ?? '');
    const answer = await world.callback({ code, state: state ?? '' }, cookieOf(second));
    expect(fragmentOf(answer).get('error')).toBeNull();
    expect(fragmentOf(answer).get('token')).not.toBeNull();
  });

  test('the address carries no prompt, no hint, no age and no acr_values, none of which 4.5 lists', async () => {
    const world = createApiWorld();

    const response = await world.login();

    const query = new URL(response.headers.get('location') ?? '').searchParams;
    const changesTheSignIn = ['prompt', 'login_hint', 'domain_hint', 'id_token_hint', 'max_age', 'acr_values'];
    expect(changesTheSignIn.filter((name) => query.has(name))).toEqual([]);
  });

  test('sends no request to Microsoft and touches no store', async () => {
    const touched: string[] = [];
    const world = createApiWorld({ stores: untouchableStores(touched) });

    const response = await world.login();

    expect(response.status).toBe(302);
    expect(world.microsoft.requests).toEqual([]);
    expect(world.graph.requests).toEqual([]);
    expect(touched).toEqual([]);
  });

  test('is public: it needs no JWT, and it allows no cross-origin call', async () => {
    const world = createApiWorld();

    const response = await world.login();

    expect(response.status).toBe(302);
    expect(response.headers.has('access-control-allow-origin')).toBe(false);
  });

  test('ignores a query it does not know (3.1)', async () => {
    const world = createApiWorld();

    const response = await world.call(world.handlers.login, 'GET', `${LOGIN_PATH}?prompt=none&x=1`);

    expect(response.status).toBe(302);
    expect(new URL(response.headers.get('location') ?? '').searchParams.get('prompt')).not.toBe('none');
  });

  test.each(['POST', 'PUT', 'PATCH', 'DELETE', 'OPTIONS', 'HEAD'])(
    '%s is answered 404 NOT_FOUND, and starts no attempt',
    async (method) => {
      const world = createApiWorld();

      const response = await world.call(world.handlers.login, method, LOGIN_PATH);

      expect(response.status).toBe(404);
      expect(response.headers.getSetCookie()).toEqual([]);
      expect(response.headers.has('location')).toBe(false);
      if (method !== 'HEAD') {
        expect(await response.json()).toEqual({
          error: { code: 'NOT_FOUND', message: 'No such route.', details: [] },
        });
      }
    },
  );

  describe('500 INTERNAL_ERROR (8.1)', () => {
    test.each(REQUIRED_VARIABLES)('without %s the answer is the envelope, and the log names it', async (name) => {
      const world = createApiWorld({ env: { [name]: undefined } });

      const response = await world.login();

      expect(response.status).toBe(500);
      expect(response.headers.get('content-type')).toBe('application/json; charset=utf-8');
      expect(await response.json()).toEqual({
        error: { code: 'INTERNAL_ERROR', message: 'The engine could not handle the request.', details: [] },
      });
      expect(response.headers.has('location')).toBe(false);
      expect(response.headers.getSetCookie()).toEqual([]);
      expect(world.logged).toEqual([
        { level: 'error', event: 'request-failed', fields: { failure: 'Error', message: `${name} is not set.` } },
      ]);
    });

    test('the log never holds the value of a variable', async () => {
      const world = createApiWorld({ env: { FRONTEND_URL: 'not-an-address-of-the-web' } });

      await world.login();

      const log = JSON.stringify(world.logged);
      expect(log).toContain('FRONTEND_URL');
      for (const value of Object.values(world.env)) {
        if (value !== undefined && value.length > 8) {
          expect(log).not.toContain(value);
        }
      }
    });

    test('settings that cannot be read are read again at the next request', async () => {
      const world = createApiWorld({ env: { JWT_SECRET: undefined } });

      await world.login();
      await world.login();

      expect(world.logged).toHaveLength(2);
      expect(world.storesAskedFor()).toBe(0);
    });
  });

  test('a failure of the route itself is answered 500 INTERNAL_ERROR too, with no redirect and no cookie', async () => {
    const world = createApiWorld();
    // The settings are read, and the first attempt goes through.
    expect((await world.login()).status).toBe(302);
    jest.spyOn(crypto, 'randomBytes').mockImplementationOnce(() => {
      throw new Error('No random bytes can be had.');
    });

    const response = await world.login();

    expect(response.status).toBe(500);
    expect(response.headers.get('content-type')).toBe('application/json; charset=utf-8');
    expect(await response.json()).toEqual({
      error: { code: 'INTERNAL_ERROR', message: 'The engine could not handle the request.', details: [] },
    });
    expect(response.headers.has('location')).toBe(false);
    expect(response.headers.getSetCookie()).toEqual([]);
    expect(world.logged).toEqual([
      { level: 'error', event: 'request-failed', fields: { failure: 'Error', message: 'No random bytes can be had.' } },
    ]);
  });

  test.each(['POST', 'PUT', 'PATCH', 'DELETE', 'OPTIONS'])(
    'the handler checks the method itself: %s (8.5)',
    async (method) => {
      let asked = 0;
      const handler = createLoginHandler({
        provider: {
          initiateOAuth: async () => {
            asked += 1;
            return 'https://login.example.com/';
          },
        },
        jwtKey: randomBytes(32),
        secureCookie: true,
      });

      const answer = handler(new Request(`http://localhost:3000${LOGIN_PATH}`, { method }));

      await expect(answer).rejects.toMatchObject({ code: 'NOT_FOUND', message: 'No such route.' });
      expect(asked).toBe(0);
    },
  );

  test('the settings are read once, and the stores are asked for once', async () => {
    const world = createApiWorld();

    await world.login();
    await world.login();
    await world.login();

    expect(world.storesAskedFor()).toBe(1);
  });
});
