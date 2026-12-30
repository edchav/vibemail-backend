/**
 * The engine's own tokens (CONTRACT.md 3.2): the JWT that a client gets at sign-in and sends
 * with every request, and the check that "authenticated by JWT" stands for. A token is signed
 * with HS256 and the key in `JWT_SECRET`, names one audience and runs out. The sign-in cookie
 * is signed the same way for another audience (`src/auth/cookie.ts`), so that neither can
 * stand in for the other.
 *
 * Where this differs from the course's repository (D29): the course's `jwt.ts` puts the user's
 * email and name into a token that lasts seven days, and its check ends at the signature. Here
 * a JWT names the account and nothing else and lasts 24 hours (D22), and the check also looks
 * the account up: one that is gone is refused, and one that needs a new sign-in is told so.
 */
import { sign, verify } from 'jsonwebtoken';
import type { JwtPayload } from 'jsonwebtoken';

import type { AccountStore } from '../db/accounts';
import { ApiError, reauthRequired } from './error';

// The only algorithm the engine signs with, and the only one it accepts.
const ALGORITHM = 'HS256';
const API_AUDIENCE = 'vibemail-api';
/** 24 hours (D22). */
const JWT_LIFETIME_S = 24 * 60 * 60;

// The scheme is compared without regard to case, as HTTP has it.
const BEARER = /^Bearer +(\S+)$/i;
// An account id is a UUID. Anything else is not looked for: the database would fail on it.
const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

export interface TokenRequest {
  audience: string;
  lifetimeSeconds: number;
  /** The `sub` claim. */
  subject?: string;
  /** What else the token is to carry. */
  claims?: Record<string, string>;
}

/** A token with `iat` and `exp`, signed with the key. */
export function signToken(key: Buffer, request: TokenRequest): string {
  return sign(request.claims ?? {}, key, {
    algorithm: ALGORITHM,
    audience: request.audience,
    expiresIn: request.lifetimeSeconds,
    ...(request.subject === undefined ? {} : { subject: request.subject }),
  });
}

/**
 * The claims of a token, or null when it does not hold: when its signature is not right for
 * HS256 and this key, when it is not for this audience and no other, or when its time is over.
 */
export function readToken(
  key: Buffer,
  audience: string,
  token: string,
): Record<string, unknown> | null {
  let claims: string | JwtPayload;
  try {
    claims = verify(token, key, { algorithms: [ALGORITHM], audience });
  } catch {
    return null;
  }
  // The library looks at `exp` only when a token has one, and it takes an audience that is one
  // of several. The engine's tokens always run out and name one audience.
  if (typeof claims === 'string' || typeof claims.exp !== 'number' || claims.aud !== audience) {
    return null;
  }
  return claims;
}

/** The JWT of a sign-in (4.1, step 9). It names the account and carries nothing else. */
export function issueJwt(key: Buffer, accountId: string): string {
  return signToken(key, {
    audience: API_AUDIENCE,
    lifetimeSeconds: JWT_LIFETIME_S,
    subject: accountId,
  });
}

export interface JwtCheck {
  /** The bytes that `JWT_SECRET` holds (8.1). */
  key: Buffer;
  accounts: Pick<AccountStore, 'getTokens'>;
}

// Nothing of what was sent is repeated, and nothing says which of the checks failed (3.1).
const unauthenticated = (): ApiError =>
  new ApiError('UNAUTHENTICATED', 'The request carries no valid token. Sign in to get one.');

/**
 * "Authenticated by JWT" (3.2). Returns the id of the account that the request acts for. It
 * throws `401 UNAUTHENTICATED` when the header, the token or the account is not there, and
 * `401 REAUTH_REQUIRED` when the account needs a new sign-in (A14). The store is asked only
 * about a token that holds.
 */
export async function authenticate(request: Request, check: JwtCheck): Promise<string> {
  const token = BEARER.exec(request.headers.get('authorization') ?? '')?.[1];
  const claims = token === undefined ? null : readToken(check.key, API_AUDIENCE, token);
  const accountId = claims?.sub;
  if (typeof accountId !== 'string' || !UUID.test(accountId)) {
    throw unauthenticated();
  }
  const account = await check.accounts.getTokens(accountId);
  if (account === null) {
    throw unauthenticated();
  }
  if (account.status === 'reauth_required') {
    throw reauthRequired();
  }
  return accountId;
}
