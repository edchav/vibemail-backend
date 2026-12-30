/**
 * The login route (CONTRACT.md 4.5): `GET /api/v1/auth/microsoft/login`. It starts a sign-in
 * with Microsoft: it makes the three values of the attempt, puts them into the `vm_oauth`
 * cookie (3.2), and sends the browser to the address that the provider builds. It sends no
 * request to Microsoft itself and reads no store.
 *
 * The handler is built from what it is given (7.2) and throws typed errors. `src/handlers.ts`
 * puts the settings in and wraps it in the error envelope.
 *
 * Where this differs from the course's `api/v1/auth/google/index.ts` (D29): the course builds
 * the address in the function file, and sends neither a `state` nor a PKCE challenge. Here the
 * logic is in `src/` (8.5), the address comes from the provider (7.6), and an attempt is tied
 * to the browser that started it.
 */
import { randomBytes } from 'node:crypto';

import { noSuchRoute } from '../middleware/error';
import type { Handler } from '../middleware/error';
import type { EmailProvider, OAuthStart } from '../types/provider';
import { signInCookie } from './cookie';

export interface LoginOptions {
  provider: Pick<EmailProvider, 'initiateOAuth'>;
  /** The key that signs the cookie (`JWT_SECRET`, 8.1). */
  jwtKey: Buffer;
  /** False only where the callback is served by `http://localhost` (3.2). */
  secureCookie: boolean;
}

const random = (bytes: number): string => randomBytes(bytes).toString('base64url');

export function createLoginHandler(options: LoginOptions): Handler {
  // Public: a user who signs in has no JWT yet (3.2). The route gives nothing away, and what
  // it starts is completed only by the browser that holds the cookie.
  return async (request) => {
    if (request.method !== 'GET') {
      throw noSuchRoute();
    }
    const attempt: OAuthStart = {
      state: random(32),
      nonce: random(16),
      // 32 bytes give the 43 characters that PKCE asks for at the least.
      codeVerifier: random(32),
    };
    const location = await options.provider.initiateOAuth(attempt);
    return new Response(null, {
      status: 302,
      headers: {
        Location: location,
        'Cache-Control': 'no-store',
        'Set-Cookie': signInCookie(options.jwtKey, attempt, options.secureCookie),
      },
    });
  };
}
