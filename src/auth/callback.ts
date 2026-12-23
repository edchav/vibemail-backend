/**
 * The callback (CONTRACT.md 4.1): `GET /api/v1/auth/microsoft/callback`. Microsoft sends the
 * user's browser here after the sign-in. The steps run in the order of 4.1, and the first one
 * that fails ends the request: the browser is sent to the UI with the code of that step in the
 * fragment of the address, and with no JWT. When every step has passed, the browser is sent on
 * with a JWT, and the catch-up that is requested runs after the answer (step 10).
 *
 * Public: Microsoft sends the browser here, and the user has no JWT yet (3.2). What protects
 * the route is step 1: the `state` in the query has to be the one in the signed cookie that the
 * login route gave this browser.
 *
 * The handler is built from what it is given (7.2). It works with the provider interface and
 * the stores alone, and knows nothing of Microsoft Graph (7.6).
 *
 * Where this differs from the course's `api/v1/auth/google/callback.ts` (D29): the course holds
 * the callback in its function file and answers with JSON. Here the logic is in `src/` (8.5),
 * and every outcome is a redirect to the UI (D21).
 */
import { createHash, randomUUID, timingSafeEqual } from 'node:crypto';

import type { AccountStore, SignIn } from '../db/accounts';
import type { FolderStore } from '../db/folders';
import type { MessageStore } from '../db/messages';
import type { SyncStateStore } from '../db/sync-states';
import type { WebhookDeliveryStore } from '../db/webhook-deliveries';
import { afterTheAnswer } from '../middleware/background';
import { noSuchRoute } from '../middleware/error';
import type { Handler } from '../middleware/error';
import { issueJwt } from '../middleware/jwt';
import { consoleLog, failureFields } from '../middleware/log';
import type { Log, LogFields } from '../middleware/log';
import { createSync } from '../sync';
import type { Sync } from '../sync';
import { logSyncFailure } from '../sync/report';
import { timeNow } from '../sync/work';
import { ProviderError } from '../types/provider';
import type { EmailProvider, OAuthGrant } from '../types/provider';
import { clearedSignInCookie, readSignInCookie } from './cookie';

/** The eight codes of 4.1. The UI reads one of them from the fragment of the address. */
export type SignInErrorCode =
  | 'OAUTH_STATE_INVALID'
  | 'OAUTH_ACCESS_DENIED'
  | 'OAUTH_PROVIDER_ERROR'
  | 'OAUTH_CODE_EXCHANGE_FAILED'
  | 'OAUTH_INSUFFICIENT_SCOPE'
  | 'ACCOUNT_NOT_ALLOWED'
  | 'MAILBOX_NOT_AVAILABLE'
  | 'SYNC_SETUP_FAILED';

export interface CallbackOptions {
  provider: Pick<EmailProvider, 'exchangeCode' | 'mailbox'>;
  accounts: Pick<AccountStore, 'saveSignIn' | 'getTokens'>;
  syncStates: SyncStateStore;
  folders: FolderStore;
  messages: MessageStore;
  deliveries: Pick<WebhookDeliveryStore, 'hasOlderThan' | 'removeOlderThan'>;
  /** The key that signs the cookie and the JWT (`JWT_SECRET`, 8.1). */
  jwtKey: Buffer;
  /** Where the browser is sent (`FRONTEND_URL`). It has no fragment (8.1). */
  frontendUrl: string;
  /** In lower case. Null when every account may sign in (A1). */
  allowedEmails: readonly string[] | null;
  /** False only where the callback is served by `http://localhost` (3.2). */
  secureCookie: boolean;
  /** Keeps the function alive until the work that follows the answer has ended (8.5). */
  waitUntil: (work: Promise<unknown>) => void;
  log?: Log;
}

/** How steps 1 to 8 ended: with the account and its unit of work, or at one of the steps. */
type Outcome =
  | { signedIn: true; accountId: string; sync: Sync }
  | { signedIn: false; code: SignInErrorCode; fields: LogFields };

// The name of an OAuth error is a short word, such as `access_denied`. Anything else that
// stands in its place is not written to the log.
const ERROR_NAME = /^[A-Za-z0-9_.-]{1,64}$/;
/** How much of Microsoft's description of an error the log keeps. */
const LONGEST_DESCRIPTION = 300;

/**
 * Whether two texts are the same, in a time that does not depend on where they differ. Both are
 * hashed first, so that neither their length nor their content decides how long this takes.
 */
function sameText(one: string, other: string): boolean {
  const digest = (text: string): Buffer => createHash('sha256').update(text, 'utf8').digest();
  return timingSafeEqual(digest(one), digest(other));
}

export function createCallbackHandler(options: CallbackOptions): Handler {
  const log = options.log ?? consoleLog;

  /** Every answer of the callback: the UI's address with a fragment, and the cookie cleared. */
  const redirect = (fragment: string): Response =>
    new Response(null, {
      status: 302,
      headers: {
        Location: `${options.frontendUrl}#${fragment}`,
        'Cache-Control': 'no-store',
        'Set-Cookie': clearedSignInCookie(options.secureCookie),
      },
    });

  /** Step 7. Returns the id of the account that the Microsoft user has from now on. */
  async function storeAccount(grant: OAuthGrant): Promise<string> {
    const signInOf = async (accountId: string): Promise<SignIn> => ({
      accountId,
      microsoftUserId: grant.providerUserId,
      email: grant.email,
      displayName: grant.displayName,
      // Sealed for this id: the text opens for no other account (3.3).
      tokenCacheCiphertext: await grant.sealTokens(accountId),
      grantedScopes: grant.grantedScopes,
    });

    // A Microsoft user who signs in for the first time gets a new id.
    const newId = randomUUID();
    const first = await options.accounts.saveSignIn(await signInOf(newId));
    if (first.status === 'saved') {
      return newId;
    }

    // The user has an account already, and nothing was stored. While that account needed a new
    // sign-in it could not renew its subscription, so changes in Outlook may have been missed.
    // The catch-up is requested before the write that makes the account active again: there is
    // then no moment in which the account is active and the request is missing (5.11).
    const accountId = first.accountId;
    const before = await options.accounts.getTokens(accountId);
    if (before?.status === 'reauth_required') {
      await options.syncStates.requestCatchUp(accountId, timeNow());
    }
    const second = await options.accounts.saveSignIn(await signInOf(accountId));
    if (second.status !== 'saved') {
      throw new Error('The account of the Microsoft user changed during the sign-in.');
    }
    return accountId;
  }

  /** Steps 1 to 8 of 4.1. */
  async function signIn(request: Request): Promise<Outcome> {
    const failed = (code: SignInErrorCode, fields: LogFields = {}): Outcome => ({
      signedIn: false,
      code,
      fields,
    });
    const query = new URL(request.url).searchParams;

    // Step 1: the browser is the one that started this attempt. A cookie that is missing, has
    // expired or fails its signature is treated as absent (3.2).
    const attempt = readSignInCookie(options.jwtKey, request);
    const state = query.get('state');
    if (attempt === null || state === null || !sameText(attempt.state, state)) {
      return failed('OAUTH_STATE_INVALID');
    }

    // Step 2: what Microsoft reports. Its description is logged and never sent on to the UI.
    const error = query.get('error');
    const code = query.get('code');
    if (error !== null || code === null || code === '') {
      return failed(error === 'access_denied' ? 'OAUTH_ACCESS_DENIED' : 'OAUTH_PROVIDER_ERROR', {
        error: error !== null && ERROR_NAME.test(error) ? error : null,
        description: query.get('error_description')?.slice(0, LONGEST_DESCRIPTION) ?? null,
      });
    }

    // Steps 3 to 5: the provider redeems the code, checks the ID token and the scopes, and
    // hands out no token. Until step 7 the tokens exist only in memory.
    let grant: OAuthGrant;
    try {
      grant = await options.provider.exchangeCode({
        code,
        nonce: attempt.nonce,
        codeVerifier: attempt.codeVerifier,
      });
    } catch (failure) {
      const tooFewScopes =
        failure instanceof ProviderError && failure.code === 'OAUTH_INSUFFICIENT_SCOPE';
      return failed(
        tooFewScopes ? 'OAUTH_INSUFFICIENT_SCOPE' : 'OAUTH_CODE_EXCHANGE_FAILED',
        failureFields(failure),
      );
    }

    // Step 6: nothing is stored for an account that is not on the list (A1).
    if (options.allowedEmails !== null && !options.allowedEmails.includes(grant.email)) {
      return failed('ACCOUNT_NOT_ALLOWED');
    }

    // Steps 7 and 8. A failure leaves what was stored: the next sign-in starts the mailbox work
    // again, and mailbox setup starts again at its first step (5.3).
    let accountId: string | null = null;
    try {
      accountId = await storeAccount(grant);
      // One unit of work for steps 8 and 10 (3.3). The mailbox work of a sign-in is background
      // work: a call to Graph is tried up to 3 times (3.4).
      const sync = createSync({
        accountId,
        mailbox: options.provider.mailbox(accountId, { mode: 'background' }),
        accounts: options.accounts,
        syncStates: options.syncStates,
        folders: options.folders,
        messages: options.messages,
        deliveries: options.deliveries,
      });
      const syncState = await options.syncStates.get(accountId);
      if (syncState === null || syncState.initialSyncedAt === null) {
        await sync.setUpMailbox();
      } else {
        await sync.repair();
      }
      return { signedIn: true, accountId, sync };
    } catch (failure) {
      const noMailbox =
        failure instanceof ProviderError && failure.code === 'MAILBOX_NOT_AVAILABLE';
      return failed(noMailbox ? 'MAILBOX_NOT_AVAILABLE' : 'SYNC_SETUP_FAILED', {
        ...(accountId === null ? {} : { accountId }),
        ...failureFields(failure),
      });
    }
  }

  /** Step 10: the catch-up, if one is requested (5.10). It never rejects. */
  async function catchUp(accountId: string, sync: Sync): Promise<void> {
    try {
      const result = await sync.runCatchUp();
      if (result.status === 'incomplete') {
        for (const failure of result.failures) {
          logSyncFailure(log, 'catch-up-step-failed', accountId, failure);
        }
      }
    } catch (failure) {
      // The request stays in the store, and a later catch-up does the work (5.10).
      log('error', 'sign-in-work-failed', { accountId, ...failureFields(failure) });
    }
  }

  return async (request) => {
    if (request.method !== 'GET') {
      throw noSuchRoute();
    }

    const outcome = await signIn(request);
    if (!outcome.signedIn) {
      // The code, and what the log may hold of the failure. Nothing of the query, of the
      // cookie or of a token is written (3.7).
      log('warn', 'sign-in-failed', { code: outcome.code, ...outcome.fields });
      return redirect(`error=${outcome.code}`);
    }

    // Step 9. The JWT travels in the fragment, which a browser sends to no server (D21).
    const { accountId, sync } = outcome;
    const answer = redirect(`token=${issueJwt(options.jwtKey, accountId)}`);

    // Step 10. Nothing that happens from here on changes the answer.
    const work = afterTheAnswer(() => catchUp(accountId, sync));
    try {
      options.waitUntil(work);
    } catch (failure) {
      log('error', 'sign-in-wait-failed', { accountId, ...failureFields(failure) });
    }
    return answer;
  };
}
