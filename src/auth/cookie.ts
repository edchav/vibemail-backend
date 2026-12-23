/**
 * The sign-in cookie (CONTRACT.md 3.2): `vm_oauth`, the one cookie the engine sets. It lives
 * for one sign-in attempt. The login route sets it (4.5) and the callback clears it (4.1). It
 * carries the three values of the attempt from the one to the other in the user's browser, so
 * nothing of an attempt is kept in the database.
 *
 * Its value is signed like a JWT of the API, with the same key, but for the audience
 * `vibemail-oauth`: a cookie is no JWT of the API, and a JWT of the API is no cookie.
 *
 * Where this differs from the course's repository (D29): the course's function files hold the
 * sign-in themselves, in `api/v1/auth/google/`. Here a function file only builds its handler
 * from `src/` (8.5), so the sign-in has a folder of its own, named as the course names the
 * subject.
 */
import { readToken, signToken } from '../middleware/jwt';
import type { OAuthStart } from '../types/provider';

const NAME = 'vm_oauth';
const AUDIENCE = 'vibemail-oauth';
/** Ten minutes: how long a sign-in attempt may take. */
const LIFETIME_S = 600;
// Sent to the two routes of the sign-in and to no other path.
const PATH = '/api/v1/auth/microsoft';

/**
 * `HttpOnly`: no script of a page can read it. `SameSite=Lax`: the browser sends it when
 * Microsoft sends the user back to the callback, and with no request that another site makes
 * on its own. `Secure` is left out only where the callback is served by `http://localhost`.
 */
function cookie(value: string, maxAge: number, secure: boolean): string {
  const attributes = [`Max-Age=${maxAge}`, `Path=${PATH}`, 'HttpOnly'];
  if (secure) {
    attributes.push('Secure');
  }
  attributes.push('SameSite=Lax');
  return `${NAME}=${value}; ${attributes.join('; ')}`;
}

/** The `Set-Cookie` of the login route: the attempt, signed, for ten minutes. */
export function signInCookie(key: Buffer, attempt: OAuthStart, secure: boolean): string {
  const value = signToken(key, {
    audience: AUDIENCE,
    lifetimeSeconds: LIFETIME_S,
    claims: { state: attempt.state, codeVerifier: attempt.codeVerifier, nonce: attempt.nonce },
  });
  return cookie(value, LIFETIME_S, secure);
}

/** The `Set-Cookie` of the callback: it ends the cookie, under the path it was set for. */
export function clearedSignInCookie(secure: boolean): string {
  return cookie('', 0, secure);
}

/** The value of the cookie with this name in a `Cookie` header: the first, when there are two. */
function valueOf(header: string, name: string): string | null {
  for (const pair of header.split(';')) {
    const at = pair.indexOf('=');
    if (at !== -1 && pair.slice(0, at).trim() === name) {
      return pair.slice(at + 1).trim();
    }
  }
  return null;
}

const isText = (value: unknown): value is string => typeof value === 'string' && value !== '';

/**
 * The attempt that the request's cookie holds. Null when the cookie is missing, has expired or
 * fails its signature: such a cookie is treated as absent (3.2).
 */
export function readSignInCookie(key: Buffer, request: Request): OAuthStart | null {
  const value = valueOf(request.headers.get('cookie') ?? '', NAME);
  const claims = value === null ? null : readToken(key, AUDIENCE, value);
  if (claims === null) {
    return null;
  }
  const { state, codeVerifier, nonce } = claims;
  if (!isText(state) || !isText(codeVerifier) || !isText(nonce)) {
    return null;
  }
  return { state, codeVerifier, nonce };
}
