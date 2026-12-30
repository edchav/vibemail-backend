/**
 * Sign-in with Microsoft and the token layer (CONTRACT.md 3.3, 4.1, 4.5). Every dealing with
 * the Microsoft identity platform goes through MSAL here, and this folder is the only place
 * that uses it (7.6).
 *
 * No token leaves this file except through `TokenLayer.accessToken`, which is for the code in
 * this folder that calls Graph.
 */
import { createCipheriv, createDecipheriv, createHash, randomBytes } from 'node:crypto';

import {
  AuthError,
  ConfidentialClientApplication,
  InteractionRequiredAuthError,
  ResponseMode,
  ServerError,
} from '@azure/msal-node';
import type {
  AuthenticationResult,
  ICachePlugin,
  INetworkModule,
  JsonCache,
  NetworkRequestOptions,
  NetworkResponse,
} from '@azure/msal-node';

import type { TokenStore } from '../../db/accounts';
import { ProviderError } from '../../types/provider';
import type {
  CodeExchange,
  EmailProvider,
  Mailbox,
  OAuthGrant,
  OAuthStart,
  ProviderErrorInfo,
  TokenStatus,
} from '../../types/provider';

/** The values of the variables of the same names (8.1), as text. */
export interface GraphAuthConfig {
  /** MICROSOFT_CLIENT_ID */
  clientId: string;
  /** MICROSOFT_CLIENT_SECRET */
  clientSecret: string;
  /** MICROSOFT_TENANT */
  tenant: string;
  /** MICROSOFT_REDIRECT_URI */
  redirectUri: string;
  /** ENCRYPTION_KEY */
  encryptionKey: string;
}

export interface GraphAuthOptions {
  config: GraphAuthConfig;
  tokenStore: TokenStore;
  /** What sends the requests to Microsoft. The tests pass a fake (2.2). */
  fetch: typeof fetch;
}

/** The tokens of one account during one unit of work (3.3). */
export interface TokenLayer extends Pick<Mailbox, 'refreshAccessToken'> {
  /**
   * The account's access token, refreshed first when it runs out within 5 minutes or when the
   * caller forces it. For the code in this folder that calls Graph, and for nothing else.
   */
  accessToken(options?: { forceRefresh?: boolean }): Promise<string>;

  /**
   * Graph has refused a token that a forced refresh brought a moment ago. That counts as a
   * failed refresh (3.3): the account is marked for a new sign-in, under the same condition as
   * after a refused refresh, and the error to throw is returned. Nothing is sent to Microsoft.
   */
  refusedByGraph(): Promise<ProviderError>;
}

export type GraphAuth = Pick<EmailProvider, 'initiateOAuth' | 'exchangeCode'> & {
  /** One account's tokens for one unit of work. It reads and sends nothing until it is used. */
  tokens(accountId: string): TokenLayer;
};

// Personal accounts only: the checks of a sign-in are the ones for personal accounts (3.3).
const TENANT = 'consumers';
const AUTHORITY = `https://login.microsoftonline.com/${TENANT}`;
/** The tenant of every personal Microsoft account (4.1, step 4). */
const PERSONAL_TENANT_ID = '9188040d-6c67-4c5b-b112-36a304b66dad';
const PERSONAL_ISSUER = `https://login.microsoftonline.com/${PERSONAL_TENANT_ID}/v2.0`;

// Requested at login, and again when the code is redeemed (3.3).
const SIGN_IN_SCOPES = [
  'openid',
  'profile',
  'email',
  'offline_access',
  'Mail.Read',
  'Mail.ReadWrite',
  'Mail.Send',
];
// A sign-in without these two is refused (4.1, step 5). Compared in lower case.
const REQUIRED_SCOPES = ['mail.readwrite', 'mail.send'];

const ENCRYPTION_KEY_BYTES = 32;
const IV_BYTES = 12;
const AUTH_TAG_BYTES = 16;

// A request to Microsoft's token endpoint is given up after this long (3.3).
const TOKEN_REQUEST_TIMEOUT_MS = 10_000;

/** MSAL's error code and the id of its request. Both are for the log, and neither is a secret (3.7). */
function providerDetails(error: unknown): ProviderErrorInfo {
  if (!(error instanceof AuthError)) {
    return {};
  }
  return {
    providerCode: error.errorCode,
    ...(error.correlationId === '' ? {} : { providerRequestId: error.correlationId }),
  };
}

function exchangeFailed(reason: string, cause?: unknown): ProviderError {
  return new ProviderError(
    'OAUTH_CODE_EXCHANGE_FAILED',
    `The sign-in with Microsoft could not be completed: ${reason}.`,
    providerDetails(cause),
  );
}

function reauthRequired(cause?: unknown): ProviderError {
  return new ProviderError(
    'REAUTH_REQUIRED',
    'Microsoft no longer honours the sign-in of this account. The user has to sign in again.',
    providerDetails(cause),
  );
}

function unavailable(cause?: unknown): ProviderError {
  return new ProviderError(
    'PROVIDER_UNAVAILABLE',
    'A token request to Microsoft failed.',
    providerDetails(cause),
  );
}

const textOrNull = (value: unknown): string | null =>
  typeof value === 'string' && value !== '' ? value : null;

/** What one trip to MSAL gave. It stays inside this file, because it holds tokens. */
interface Acquired {
  accessToken: string;
  /** ISO 8601, in UTC. */
  expiresAt: string;
  /** False when MSAL answered from its cache. */
  refreshed: boolean;
  refreshTokenRotated: boolean;
  /** MSAL's cache right after the trip. */
  tokenCache: string;
}

/** The refresh tokens in a serialised cache. MSAL keeps one for an account. */
function refreshTokensIn(tokenCache: string): string[] {
  const cached = JSON.parse(tokenCache) as Partial<JsonCache>;
  return Object.values(cached.RefreshToken ?? {}).map((entry) => entry.secret);
}

/**
 * The scopes of the access token that a change of the cache brought, as Microsoft returned
 * them. Null when the change brought none.
 *
 * The cache can hold an older access token as well: MSAL keeps one whose scopes share nothing
 * with the new one's, which is the case when Microsoft spelled them another way. So the new
 * token is found by what changed, and not by its place in the cache.
 */
function scopesBroughtBy(changed: string, previous: string): string | null {
  const before = (JSON.parse(previous) as Partial<JsonCache>).AccessToken ?? {};
  const after = (JSON.parse(changed) as Partial<JsonCache>).AccessToken ?? {};
  for (const [key, accessToken] of Object.entries(after)) {
    if (!(key in before) || before[key].secret !== accessToken.secret) {
      return accessToken.target;
    }
  }
  return null;
}

export function createGraphAuth(options: GraphAuthOptions): GraphAuth {
  const { config } = options;

  // The messages name the variable and never its value (8.1).
  if (config.clientId === '') {
    throw new Error('MICROSOFT_CLIENT_ID is empty.');
  }
  if (config.clientSecret === '') {
    throw new Error('MICROSOFT_CLIENT_SECRET is empty.');
  }
  if (config.redirectUri === '') {
    throw new Error('MICROSOFT_REDIRECT_URI is empty.');
  }
  if (config.tenant !== TENANT) {
    throw new Error(`MICROSOFT_TENANT must be "${TENANT}".`);
  }
  const key = Buffer.from(config.encryptionKey, 'base64');
  if (key.length !== ENCRYPTION_KEY_BYTES) {
    throw new Error(`ENCRYPTION_KEY must hold exactly ${ENCRYPTION_KEY_BYTES} bytes, in base64.`);
  }

  // Bound into the encryption, so that a ciphertext copied to another account does not open.
  const associatedData = (accountId: string): Buffer =>
    Buffer.from(`${accountId}:token-cache`, 'utf8');

  /** Encrypts a token cache for one account, in the stored form of 3.3. */
  const seal = (plaintext: string, accountId: string): string => {
    const iv = randomBytes(IV_BYTES);
    const cipher = createCipheriv('aes-256-gcm', key, iv, { authTagLength: AUTH_TAG_BYTES });
    cipher.setAAD(associatedData(accountId));
    const ciphertext = Buffer.concat([cipher.update(plaintext, 'utf8'), cipher.final()]);
    const parts = [iv, ciphertext, cipher.getAuthTag()].map((part) => part.toString('base64url'));
    return ['v1', ...parts].join('.');
  };

  /** Decrypts what `seal` made for this account. Null for anything else. */
  const open = (sealed: string, accountId: string): string | null => {
    const parts = sealed.split('.');
    if (parts.length !== 4 || parts[0] !== 'v1') {
      return null;
    }
    const [iv, ciphertext, tag] = parts.slice(1).map((part) => Buffer.from(part, 'base64url'));
    try {
      // With the tag's length fixed here, a tag that was cut short is refused and not compared.
      const decipher = createDecipheriv('aes-256-gcm', key, iv, { authTagLength: AUTH_TAG_BYTES });
      decipher.setAAD(associatedData(accountId));
      decipher.setAuthTag(tag);
      return Buffer.concat([decipher.update(ciphertext), decipher.final()]).toString('utf8');
    } catch {
      return null;
    }
  };

  const send = async <T>(
    method: 'GET' | 'POST',
    url: string,
    request: NetworkRequestOptions = {},
  ): Promise<NetworkResponse<T>> => {
    const giveUp = new AbortController();
    const timer = setTimeout(() => giveUp.abort(), TOKEN_REQUEST_TIMEOUT_MS);
    try {
      const response = await options.fetch(url, {
        method,
        headers: request.headers,
        signal: giveUp.signal,
        ...(method === 'POST' ? { body: request.body ?? '' } : {}),
      });
      const headers: Record<string, string> = {};
      response.headers.forEach((value, name) => {
        headers[name] = value;
      });
      const body: unknown = await response.json();
      // A token response and a refusal are both JSON objects. Anything else is no answer to a
      // token request, and MSAL takes an error from here for a failure of the network.
      if (typeof body !== 'object' || body === null || Array.isArray(body)) {
        throw new Error('Microsoft answered with JSON that is not an object.');
      }
      // Which object it is, is MSAL's to name.
      return { status: response.status, headers, body: body as T };
    } finally {
      clearTimeout(timer);
    }
  };

  // MSAL sends its requests through this, so that nothing reaches Microsoft by another way.
  const networkClient: INetworkModule = {
    sendGetRequestAsync: (url, request) => send('GET', url, request),
    sendPostRequestAsync: (url, request) => send('POST', url, request),
  };

  const newApplication = (cachePlugin?: ICachePlugin): ConfidentialClientApplication =>
    new ConfidentialClientApplication({
      auth: {
        clientId: config.clientId,
        clientSecret: config.clientSecret,
        authority: AUTHORITY,
      },
      // No logger is set, so MSAL logs nothing. Its option to log personal data stays off (3.7).
      system: { networkClient, loggerOptions: { piiLoggingEnabled: false } },
      ...(cachePlugin === undefined ? {} : { cache: { cachePlugin } }),
    });

  const tokens = (accountId: string): TokenLayer => {
    // What this unit of work knows of the account: MSAL's cache as it last read or saved it,
    // the scopes to ask with, and the row's `updated_at` as it last read or wrote it.
    let tokenCache = '';
    let grantedScopes = '';
    let seenUpdatedAt = '';
    // The MSAL object of this unit of work, once a call has needed it.
    let started: Promise<ConfidentialClientApplication> | null = null;

    /**
     * A failed refresh (3.3): the account needs a new sign-in. The row is changed only if
     * nobody has written it since this unit of work last did or last read it, so that a
     * refusal which arrives late does not undo a newer sign-in. If the store fails here, its
     * error goes to the caller, and the next call finds the grant ended again (D33).
     */
    const grantEnded = async (cause?: unknown): Promise<ProviderError> => {
      await options.tokenStore.markReauthRequired(accountId, seenUpdatedAt);
      return reauthRequired(cause);
    };

    const cachePlugin: ICachePlugin = {
      // MSAL reads this text every time it uses its cache. Before it looks for a token it
      // empties its memory first; before it lists the accounts it lays the text over what it
      // holds. So it is given the current cache each time, not only at the start.
      async beforeCacheAccess(context) {
        context.tokenCache.deserialize(tokenCache);
      },
      // MSAL waits for this before it returns a token, so the new tokens are in the store
      // before anything uses them. If the save fails, MSAL fails with the same error.
      async afterCacheAccess(context) {
        const changed = context.tokenCache.serialize();
        if (changed === tokenCache) {
          return;
        }
        try {
          const scopes = scopesBroughtBy(changed, tokenCache) ?? grantedScopes;
          const updatedAt = await options.tokenStore.updateAccountTokens(accountId, {
            tokenCacheCiphertext: seal(changed, accountId),
            grantedScopes: scopes,
          });
          if (updatedAt === null) {
            throw new Error('The account is gone, so its new tokens were not stored.');
          }
          tokenCache = changed;
          grantedScopes = scopes;
          seenUpdatedAt = updatedAt;
        } catch (error) {
          // MSAL still holds the tokens that were not saved, and it would hand some of them
          // out again. So this MSAL object is given up: the next call starts from the store.
          started = null;
          throw error;
        }
      },
    };

    const start = async (): Promise<ConfidentialClientApplication> => {
      const stored = await options.tokenStore.getTokens(accountId);
      if (stored === null) {
        throw new Error('The account does not exist.');
      }
      seenUpdatedAt = stored.updatedAt;
      if (stored.status === 'reauth_required') {
        // Dealt with before: nothing is sent to Microsoft, and nothing is written.
        throw reauthRequired();
      }
      if (stored.tokenCacheCiphertext === null) {
        throw await grantEnded();
      }
      const opened = open(stored.tokenCacheCiphertext, accountId);
      if (opened === null) {
        throw new Error('The stored tokens of the account cannot be read.');
      }
      tokenCache = opened;
      grantedScopes = stored.grantedScopes;
      return newApplication(cachePlugin);
    };

    /** One trip to MSAL. `acquire` sees to it that no two overlap. */
    const acquireNow = async (forceRefresh: boolean): Promise<Acquired> => {
      started ??= start();
      const application = await started;
      const refreshTokensBefore = refreshTokensIn(tokenCache).join(' ');
      const accounts = await application.getTokenCache().getAllAccounts();
      if (accounts.length === 0) {
        throw await grantEnded();
      }
      let result: AuthenticationResult;
      try {
        // The scopes are asked as Microsoft returned them. With any other spelling MSAL finds
        // no cached token and refreshes on every call, without an error (3.3).
        result = await application.acquireTokenSilent({
          account: accounts[0],
          scopes: grantedScopes.split(' '),
          forceRefresh,
        });
      } catch (error) {
        // Microsoft wants the user back, or MSAL holds no refresh token to send.
        const refused =
          error instanceof InteractionRequiredAuthError ||
          (error instanceof ServerError && error.errorCode === 'invalid_grant');
        if (refused) {
          throw await grantEnded(error);
        }
        // Any other failure of a token request leaves the account as it is (3.3).
        if (error instanceof AuthError) {
          throw unavailable(error);
        }
        // Not MSAL's: the save of the new tokens failed, and the error is the store's.
        throw error;
      }
      if (result.accessToken === '' || result.expiresOn === null) {
        throw unavailable();
      }
      return {
        accessToken: result.accessToken,
        expiresAt: result.expiresOn.toISOString(),
        refreshed: !result.fromCache,
        refreshTokenRotated: refreshTokensIn(tokenCache).join(' ') !== refreshTokensBefore,
        tokenCache,
      };
    };

    // The trip to MSAL that is under way or next in line.
    let pending: { forced: boolean; outcome: Promise<Acquired> } | null = null;

    /**
     * Calls that need a token at the same moment share one trip to MSAL (3.3). Two trips never
     * overlap, because the second would rebuild MSAL's cache under the first.
     */
    const acquire = (forceRefresh: boolean): Promise<Acquired> => {
      const before = pending;
      if (before !== null && (before.forced || !forceRefresh)) {
        return before.outcome;
      }
      // A forced call does not join an unforced one: it would be handed the very token that
      // its caller has just seen refused. It waits for that trip and then makes its own. If
      // that trip fails, it fails the same way and sends nothing.
      const outcome =
        before === null
          ? acquireNow(forceRefresh)
          : before.outcome.then(() => acquireNow(forceRefresh));
      const trip = { forced: forceRefresh, outcome };
      pending = trip;
      const leave = (): void => {
        if (pending === trip) {
          pending = null;
        }
      };
      outcome.then(leave, leave);
      return outcome;
    };

    return {
      async accessToken({ forceRefresh = false } = {}): Promise<string> {
        return (await acquire(forceRefresh)).accessToken;
      },

      async refreshAccessToken({ force = false } = {}): Promise<TokenStatus> {
        const acquired = await acquire(force);
        if (!acquired.refreshed) {
          return { refreshed: false, expiresAt: acquired.expiresAt };
        }
        // The proof is read back from the store and is not taken from memory.
        const stored = await options.tokenStore.getTokens(accountId);
        const sealed = stored === null ? null : stored.tokenCacheCiphertext;
        const holds = sealed === null ? null : open(sealed, accountId);
        return {
          refreshed: true,
          expiresAt: acquired.expiresAt,
          refreshTokenRotated: acquired.refreshTokenRotated,
          refreshTokenStored: holds === acquired.tokenCache,
        };
      },

      async refusedByGraph(): Promise<ProviderError> {
        return grantEnded();
      },
    };
  };

  return {
    tokens,

    async initiateOAuth(request: OAuthStart): Promise<string> {
      return newApplication().getAuthCodeUrl({
        scopes: SIGN_IN_SCOPES,
        redirectUri: config.redirectUri,
        responseMode: ResponseMode.QUERY,
        state: request.state,
        nonce: request.nonce,
        codeChallenge: createHash('sha256').update(request.codeVerifier).digest('base64url'),
        codeChallengeMethod: 'S256',
      });
    },

    async exchangeCode(request: CodeExchange): Promise<OAuthGrant> {
      const application = newApplication();
      let result: AuthenticationResult;
      try {
        // The nonce has to be in this object: MSAL compares it with the ID token's (4.1, step 3).
        result = await application.acquireTokenByCode({
          code: request.code,
          scopes: SIGN_IN_SCOPES,
          redirectUri: config.redirectUri,
          codeVerifier: request.codeVerifier,
          nonce: request.nonce,
        });
      } catch (error) {
        throw exchangeFailed('Microsoft did not exchange the code for tokens', error);
      }

      // Step 3: an access token, and a refresh token in MSAL's cache. Until the caller stores
      // the sealed text, that cache exists only in memory.
      const tokenCache = application.getTokenCache().serialize();
      if (result.accessToken === '') {
        throw exchangeFailed('the response held no access token');
      }
      if (refreshTokensIn(tokenCache).length === 0) {
        throw exchangeFailed('the response held no refresh token');
      }

      // Step 4: the ID token's claims. They are JSON from Microsoft, so each one is checked
      // before it is used. MSAL has compared the nonce already and checks none of the others.
      const claims: Record<string, unknown> = { ...result.idTokenClaims };
      if (claims.aud !== config.clientId) {
        throw exchangeFailed('the ID token is for another application');
      }
      if (claims.tid !== PERSONAL_TENANT_ID || claims.iss !== PERSONAL_ISSUER) {
        throw exchangeFailed('the ID token is not from a personal Microsoft account');
      }
      if (typeof claims.exp !== 'number' || claims.exp * 1000 <= Date.now()) {
        throw exchangeFailed('the ID token has expired');
      }
      if (claims.nonce !== request.nonce) {
        throw exchangeFailed('the ID token belongs to another sign-in attempt');
      }
      const providerUserId = textOrNull(claims.oid);
      const email = textOrNull(claims.email) ?? textOrNull(claims.preferred_username);
      if (providerUserId === null || email === null) {
        throw exchangeFailed('the ID token does not say who signed in');
      }

      // Step 5: only the last path segment counts, in any letter case, because Microsoft may
      // return a scope as a short name or as a URL.
      const granted = result.scopes.map((scope) =>
        scope.slice(scope.lastIndexOf('/') + 1).toLowerCase(),
      );
      if (!REQUIRED_SCOPES.every((scope) => granted.includes(scope))) {
        throw new ProviderError(
          'OAUTH_INSUFFICIENT_SCOPE',
          'The sign-in did not grant the permissions to change and to send mail.',
        );
      }

      return {
        providerUserId,
        email: email.toLowerCase(),
        displayName: textOrNull(claims.name),
        grantedScopes: result.scopes.join(' '),
        sealTokens: async (accountId: string) => seal(tokenCache, accountId),
      };
    },
  };
}
