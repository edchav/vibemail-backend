import { createHmac, randomBytes } from 'node:crypto';

import { sign } from 'jsonwebtoken';

import * as cookieModule from '../../src/auth/cookie';
import { clearedSignInCookie, readSignInCookie, signInCookie } from '../../src/auth/cookie';

// The sign-in cookie of CONTRACT.md 3.2: `vm_oauth`, which lives for one sign-in attempt. The
// login route sets it and the callback clears it. It holds the three values of the attempt,
// signed like a JWT of the API but for another audience, so that neither can stand in for the
// other.

const ATTEMPT = {
  state: 'the-state-of-this-attempt',
  codeVerifier: 'the-code-verifier-of-this-attempt',
  nonce: 'the-nonce-of-this-attempt',
};

/** The cookie as a browser holds it: its value, and its attributes in lower case. */
function parsed(setCookie: string): { name: string; value: string; attributes: string[] } {
  const [pair, ...attributes] = setCookie.split('; ');
  const at = pair.indexOf('=');
  return {
    name: pair.slice(0, at),
    value: pair.slice(at + 1),
    attributes: attributes.map((attribute) => attribute.toLowerCase()).sort(),
  };
}

const requestWith = (cookie: string | null): Request =>
  new Request('http://localhost:3000/api/v1/auth/microsoft/callback', {
    headers: cookie === null ? {} : { Cookie: cookie },
  });

/** What a browser sends back of a `Set-Cookie`: the name and the value. */
const sentBack = (setCookie: string): string => setCookie.split(';')[0];

const jsonOf = (part: string): Record<string, unknown> =>
  JSON.parse(Buffer.from(part, 'base64url').toString('utf8')) as Record<string, unknown>;

describe('signInCookie (3.2)', () => {
  test('is named vm_oauth and has the attributes of the contract', () => {
    const cookie = parsed(signInCookie(randomBytes(32), ATTEMPT, true));

    expect(cookie.name).toBe('vm_oauth');
    expect(cookie.attributes).toEqual([
      'httponly',
      'max-age=600',
      'path=/api/v1/auth/microsoft',
      'samesite=lax',
      'secure',
    ]);
  });

  test('leaves Secure out where the callback is served by http://localhost', () => {
    const cookie = parsed(signInCookie(randomBytes(32), ATTEMPT, false));

    expect(cookie.attributes).toEqual([
      'httponly',
      'max-age=600',
      'path=/api/v1/auth/microsoft',
      'samesite=lax',
    ]);
  });

  test('holds the three values of the attempt, for the audience vibemail-oauth and for 600 seconds', () => {
    const { value } = parsed(signInCookie(randomBytes(32), ATTEMPT, true));

    const [header, payload] = value.split('.');
    expect(jsonOf(header)).toEqual({ alg: 'HS256', typ: 'JWT' });
    const claims = jsonOf(payload);
    expect(Object.keys(claims).sort()).toEqual(['aud', 'codeVerifier', 'exp', 'iat', 'nonce', 'state']);
    expect(claims).toMatchObject({ ...ATTEMPT, aud: 'vibemail-oauth' });
    expect(Number(claims.exp) - Number(claims.iat)).toBe(600);
  });

  test('is signed with the key, like a JWT of the API', () => {
    const key = randomBytes(32);

    const { value } = parsed(signInCookie(key, ATTEMPT, true));

    const [header, payload, signature] = value.split('.');
    expect(signature).toBe(createHmac('sha256', key).update(`${header}.${payload}`).digest('base64url'));
  });

  test('has a value that a cookie can hold as it is', () => {
    const { value } = parsed(signInCookie(randomBytes(32), ATTEMPT, true));

    expect(value).toMatch(/^[A-Za-z0-9._-]+$/);
  });
});

describe('clearedSignInCookie (4.1)', () => {
  test.each([true, false])('ends the cookie at once, under the same path (secure: %p)', (secure) => {
    const cookie = parsed(clearedSignInCookie(secure));

    expect(cookie.name).toBe('vm_oauth');
    expect(cookie.value).toBe('');
    expect(cookie.attributes).toEqual(
      ['httponly', 'max-age=0', 'path=/api/v1/auth/microsoft', 'samesite=lax', ...(secure ? ['secure'] : [])].sort(),
    );
  });
});

describe('readSignInCookie (3.2)', () => {
  test('gives back the three values of the attempt', () => {
    const key = randomBytes(32);
    const cookie = sentBack(signInCookie(key, ATTEMPT, true));

    expect(readSignInCookie(key, requestWith(cookie))).toEqual(ATTEMPT);
  });

  test.each([
    ['first', (cookie: string) => `${cookie}; theme=dark; lang=en`],
    ['last', (cookie: string) => `theme=dark; lang=en; ${cookie}`],
    ['without a space before it', (cookie: string) => `theme=dark;${cookie}`],
  ])('finds the cookie among others: %s', (_where, header) => {
    const key = randomBytes(32);
    const cookie = sentBack(signInCookie(key, ATTEMPT, true));

    expect(readSignInCookie(key, requestWith(header(cookie)))).toEqual(ATTEMPT);
  });

  test('reads the first of two cookies with the name', () => {
    const key = randomBytes(32);
    const first = sentBack(signInCookie(key, ATTEMPT, true));
    const second = sentBack(signInCookie(key, { ...ATTEMPT, state: 'the-state-of-another-attempt' }, true));

    expect(readSignInCookie(key, requestWith(`${first}; ${second}`))).toEqual(ATTEMPT);
  });

  test.each([
    ['after it', (cookie: string) => `${cookie} ; theme=dark`],
    ['before it', (cookie: string) => cookie.replace('=', '= ')],
  ])('takes white space around the value as no part of it: %s', (_where, header) => {
    const key = randomBytes(32);
    const cookie = sentBack(signInCookie(key, ATTEMPT, true));

    expect(readSignInCookie(key, requestWith(header(cookie)))).toEqual(ATTEMPT);
  });

  describe('treats the cookie as absent', () => {
    const key = randomBytes(32);
    const good = sentBack(signInCookie(key, ATTEMPT, true));
    const value = good.slice('vm_oauth='.length);
    const now = Math.floor(Date.now() / 1000);
    // An audience of null leaves the claim out.
    const signed = (payload: object, audience: string | null = 'vibemail-oauth'): string =>
      `vm_oauth=${sign(payload, key, { algorithm: 'HS256', ...(audience === null ? {} : { audience }) })}`;

    const cases: Array<[string, string | null]> = [
      ['when the request has no cookie', null],
      ['when the request has other cookies only', 'theme=dark; lang=en'],
      ['when a cookie has a name that only ends in vm_oauth', `not_vm_oauth=${value}`],
      ['when the name is spelled in another case', `VM_OAUTH=${value}`],
      ['when its value is empty', 'vm_oauth='],
      ['when its value is no token', 'vm_oauth=not-a-token'],
      ['when it was signed with another key', sentBack(signInCookie(randomBytes(32), ATTEMPT, true))],
      [
        'when its payload was changed after signing',
        (() => {
          const [header, , signature] = value.split('.');
          const payload = Buffer.from(
            JSON.stringify({ ...ATTEMPT, state: 'another-state', aud: 'vibemail-oauth', iat: now, exp: now + 600 }),
          ).toString('base64url');
          return `vm_oauth=${header}.${payload}.${signature}`;
        })(),
      ],
      ['when it has expired', signed({ ...ATTEMPT, iat: now - 700, exp: now - 100 })],
      ['when it never expires', signed({ ...ATTEMPT })],
      ['when it is for the audience of the API', signed({ ...ATTEMPT, iat: now, exp: now + 600 }, 'vibemail-api')],
      ['when it names no audience', signed({ ...ATTEMPT, iat: now, exp: now + 600 }, null)],
      ['when the state is missing', signed({ codeVerifier: 'v', nonce: 'n', iat: now, exp: now + 600 })],
      ['when the code verifier is missing', signed({ state: 's', nonce: 'n', iat: now, exp: now + 600 })],
      ['when the nonce is missing', signed({ state: 's', codeVerifier: 'v', iat: now, exp: now + 600 })],
      ['when a value is empty', signed({ state: '', codeVerifier: 'v', nonce: 'n', iat: now, exp: now + 600 })],
      ['when a value is no text', signed({ state: 7, codeVerifier: 'v', nonce: 'n', iat: now, exp: now + 600 })],
    ];

    test.each(cases)('%s', (_when, header) => {
      expect(readSignInCookie(key, requestWith(header))).toBeNull();
    });
  });
});

describe('what the module gives away', () => {
  test('the three functions', () => {
    expect(Object.keys(cookieModule).sort()).toEqual([
      'clearedSignInCookie',
      'readSignInCookie',
      'signInCookie',
    ]);
  });
});
