/**
 * Microsoft's identity platform for personal accounts, faked at the HTTP boundary
 * (CONTRACT.md 2.2). `fetch` answers the token endpoint the way Microsoft does, and `authorize`
 * stands for the user who signs in at the address the login route redirects to. Nothing here
 * uses a network, and every token is made up.
 */
import { createHash } from 'node:crypto';

export const AUTHORIZE_ENDPOINT =
  'https://login.microsoftonline.com/consumers/oauth2/v2.0/authorize';
export const TOKEN_ENDPOINT = 'https://login.microsoftonline.com/consumers/oauth2/v2.0/token';

/** The tenant of every personal Microsoft account (4.1, step 4). */
export const PERSONAL_TENANT_ID = '9188040d-6c67-4c5b-b112-36a304b66dad';

// How Microsoft spells the scopes for a personal account is not confirmed (10.3), so the tests
// run with both spellings.
export const SCOPES_AS_SHORT_NAMES = 'openid profile email Mail.Read Mail.ReadWrite Mail.Send';
export const SCOPES_AS_URLS =
  'openid profile email https://graph.microsoft.com/Mail.Read https://graph.microsoft.com/Mail.ReadWrite https://graph.microsoft.com/Mail.Send';

export interface RecordedRequest {
  method: string;
  /** Without the query string. */
  url: string;
  /** Names in lower case. */
  headers: Record<string, string>;
  /** The fields of a form body. */
  form: Record<string, string>;
}

export interface IssuedTokens {
  accessToken: string;
  refreshToken: string | null;
  idToken: string | null;
}

export interface FakeUser {
  oid: string;
  email?: string;
  preferredUsername?: string;
  name?: string;
}

export interface FakeMicrosoft {
  /** Give this to the code under test in place of the real `fetch`. */
  fetch: typeof fetch;
  /** Every request that arrived, in order. */
  requests: RecordedRequest[];
  /** Every set of tokens that was issued, in order. */
  issued: IssuedTokens[];
  /** The user who signs in. */
  user: FakeUser;
  /** The `scope` text of every token response. */
  scope: string;
  /** How long an access token lasts, in seconds. */
  expiresIn: number;
  /** Whether a token response brings an access token. */
  issuesAccessTokens: boolean;
  /** Whether a token response brings a refresh token. */
  issuesRefreshTokens: boolean;
  /** Whether a token response brings an ID token. */
  issuesIdTokens: boolean;
  /** Replaces claims of the ID token. A claim set to `undefined` is left out. */
  idTokenClaims: Record<string, unknown>;
  /** The user signs in at the address the login route built. Returns what Microsoft sends back. */
  authorize(signInUrl: string): { code: string; state: string | null };
  /** The grant ends: every refresh token issued so far is refused from now on. */
  revokeGrant(): void;
  /** The next request gets this answer. A string is sent as it is, anything else as JSON. */
  answerNext(status: number, body: unknown): void;
  /** The next request fails before any answer, as when the network is down. */
  failNext(error: Error): void;
  /** The next request gets no answer at all. */
  hangNext(): void;
  /** The next request gets the start of an answer, and the rest of it never comes. */
  stallNext(): void;
  /**
   * The next request waits until the returned function is called. It is answered then, by what
   * is queued at that moment or else in the usual way.
   */
  holdNext(): () => void;
  /** Resolves when the next request has arrived. */
  nextRequest(): Promise<void>;
}

type Answer =
  | { kind: 'response'; status: number; body: unknown }
  | { kind: 'failure'; error: Error }
  | { kind: 'silence' }
  | { kind: 'stall' }
  | { kind: 'hold'; released: Promise<void> };

interface PendingCode {
  nonce: string | null;
  codeChallenge: string | null;
  redirectUri: string;
}

const base64UrlJson = (value: unknown): string =>
  Buffer.from(JSON.stringify(value)).toString('base64url');

const respond = (status: number, body: unknown): Response =>
  typeof body === 'string'
    ? new Response(body, { status, headers: { 'content-type': 'text/html' } })
    : new Response(JSON.stringify(body), {
        status,
        headers: { 'content-type': 'application/json' },
      });

/** The body of a refusal, as the token endpoint sends it. */
export const refusal = (
  error: string,
  code: number,
  description: string,
): Record<string, unknown> => ({
  error,
  error_description: `AADSTS${code}: ${description}`,
  error_codes: [code],
  timestamp: '2026-12-20 10:00:00Z',
  trace_id: '00000000-0000-4000-8000-00000000aaaa',
  correlation_id: '00000000-0000-4000-8000-00000000bbbb',
});

export function createFakeMicrosoft(app: { clientId: string; clientSecret: string }): FakeMicrosoft {
  const codes = new Map<string, PendingCode>();
  const refreshTokens = new Set<string>();
  const queued: Answer[] = [];
  const waiting: Array<() => void> = [];
  let codeCount = 0;

  const idTokenFor = (nonce: string | null, number: number): string => {
    const now = Math.floor(Date.now() / 1000);
    const claims: Record<string, unknown> = {
      aud: app.clientId,
      iss: `https://login.microsoftonline.com/${PERSONAL_TENANT_ID}/v2.0`,
      tid: PERSONAL_TENANT_ID,
      oid: microsoft.user.oid,
      sub: 'subject-of-the-fake-user',
      email: microsoft.user.email,
      preferred_username: microsoft.user.preferredUsername,
      name: microsoft.user.name,
      iat: now,
      exp: now + 3600,
      ...(nonce === null ? {} : { nonce }),
      ...microsoft.idTokenClaims,
    };
    const signature = Buffer.from(`signature-${number}`).toString('base64url');
    return `${base64UrlJson({ typ: 'JWT', alg: 'RS256' })}.${base64UrlJson(claims)}.${signature}`;
  };

  const issue = (nonce: string | null): Record<string, unknown> => {
    const number = microsoft.issued.length + 1;
    const accessToken = `access-token-${number}`;
    const refreshToken = microsoft.issuesRefreshTokens ? `refresh-token-${number}` : null;
    const idToken = microsoft.issuesIdTokens ? idTokenFor(nonce, number) : null;
    if (refreshToken !== null) {
      refreshTokens.add(refreshToken);
    }
    microsoft.issued.push({ accessToken, refreshToken, idToken });
    return {
      token_type: 'Bearer',
      scope: microsoft.scope,
      expires_in: microsoft.expiresIn,
      ext_expires_in: microsoft.expiresIn,
      ...(microsoft.issuesAccessTokens ? { access_token: accessToken } : {}),
      ...(refreshToken === null ? {} : { refresh_token: refreshToken }),
      ...(idToken === null ? {} : { id_token: idToken }),
      client_info: base64UrlJson({ uid: microsoft.user.oid, utid: PERSONAL_TENANT_ID }),
    };
  };

  const tokenEndpoint = (form: Record<string, string>): Response => {
    if (form.client_id !== app.clientId || form.client_secret !== app.clientSecret) {
      return respond(401, refusal('invalid_client', 7000215, 'Invalid client secret provided.'));
    }
    if (form.grant_type === 'authorization_code') {
      const pending = codes.get(form.code);
      codes.delete(form.code);
      if (pending === undefined) {
        return respond(
          400,
          refusal('invalid_grant', 70008, 'The code has expired or was already redeemed.'),
        );
      }
      if (form.redirect_uri !== pending.redirectUri) {
        return respond(400, refusal('invalid_grant', 50011, 'The redirect URI does not match.'));
      }
      const challenge = createHash('sha256')
        .update(form.code_verifier ?? '')
        .digest('base64url');
      if (pending.codeChallenge !== null && challenge !== pending.codeChallenge) {
        return respond(
          400,
          refusal('invalid_grant', 501481, 'The Code_Verifier does not match the code_challenge.'),
        );
      }
      return respond(200, issue(pending.nonce));
    }
    if (form.grant_type === 'refresh_token') {
      if (!refreshTokens.has(form.refresh_token)) {
        return respond(400, refusal('invalid_grant', 70000, 'The grant has been revoked.'));
      }
      return respond(200, issue(null));
    }
    return respond(400, refusal('unsupported_grant_type', 70003, 'Unsupported grant type.'));
  };

  const microsoft: FakeMicrosoft = {
    requests: [],
    issued: [],
    user: {
      oid: '00000000-0000-0000-1111-222222222222',
      email: 'Someone@Example.com',
      preferredUsername: 'Someone@Outlook.com',
      name: 'Some One',
    },
    scope: SCOPES_AS_SHORT_NAMES,
    expiresIn: 3600,
    issuesAccessTokens: true,
    issuesRefreshTokens: true,
    issuesIdTokens: true,
    idTokenClaims: {},

    async fetch(input, init) {
      // Like the real fetch: a request whose signal has fired already is not sent.
      init?.signal?.throwIfAborted();
      const address = new URL(input instanceof Request ? input.url : String(input));
      const url = address.origin + address.pathname;
      const method = init?.method ?? 'GET';
      const headers: Record<string, string> = {};
      new Headers(init?.headers).forEach((value, name) => {
        headers[name] = value;
      });
      const body = typeof init?.body === 'string' ? init.body : '';
      const form = Object.fromEntries(new URLSearchParams(body));
      microsoft.requests.push({ method, url, headers, form });
      waiting.splice(0).forEach((resolve) => resolve());

      let answer = queued.shift();
      while (answer?.kind === 'hold') {
        await answer.released;
        answer = queued.shift();
      }
      if (answer?.kind === 'failure') {
        throw answer.error;
      }
      if (answer?.kind === 'silence') {
        // Like the real fetch: no answer until the caller gives up.
        return new Promise<Response>((_resolve, reject) => {
          const signal = init?.signal;
          signal?.addEventListener('abort', () => reject(signal.reason));
        });
      }
      if (answer?.kind === 'stall') {
        // Like the real fetch: the body ends when the caller gives up, and not before.
        const signal = init?.signal;
        const body = new ReadableStream<Uint8Array>({
          start(controller) {
            signal?.addEventListener('abort', () => controller.error(signal.reason));
          },
        });
        return new Response(body, { status: 200, headers: { 'content-type': 'application/json' } });
      }
      if (answer?.kind === 'response') {
        return respond(answer.status, answer.body);
      }
      if (url !== TOKEN_ENDPOINT || method !== 'POST') {
        return respond(404, { error: 'not_found' });
      }
      return tokenEndpoint(form);
    },

    authorize(signInUrl) {
      const address = new URL(signInUrl);
      const query = address.searchParams;
      if (address.origin + address.pathname !== AUTHORIZE_ENDPOINT) {
        throw new Error('The fake user was sent to an address that is not the authorize endpoint.');
      }
      const redirectUri = query.get('redirect_uri');
      if (
        query.get('client_id') !== app.clientId ||
        query.get('response_type') !== 'code' ||
        redirectUri === null
      ) {
        throw new Error('The sign-in address is not a request for a code for this app.');
      }
      codeCount += 1;
      const code = `authorization-code-${codeCount}`;
      codes.set(code, {
        nonce: query.get('nonce'),
        codeChallenge: query.get('code_challenge'),
        redirectUri,
      });
      return { code, state: query.get('state') };
    },

    revokeGrant() {
      refreshTokens.clear();
    },

    answerNext(status, body) {
      queued.push({ kind: 'response', status, body });
    },

    failNext(error) {
      queued.push({ kind: 'failure', error });
    },

    hangNext() {
      queued.push({ kind: 'silence' });
    },

    stallNext() {
      queued.push({ kind: 'stall' });
    },

    holdNext() {
      let release = (): void => undefined;
      const released = new Promise<void>((resolve) => {
        release = resolve;
      });
      queued.push({ kind: 'hold', released });
      return release;
    },

    nextRequest() {
      return new Promise<void>((resolve) => {
        waiting.push(resolve);
      });
    },
  };

  return microsoft;
}
