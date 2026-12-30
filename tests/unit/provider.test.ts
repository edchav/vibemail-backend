import { ProviderError } from '../../src/types/provider';
import type {
  EmailProvider,
  GetMessageResult,
  Mailbox,
  MarkReadResult,
  MessageChangesRequest,
  OAuthGrant,
  ProviderErrorCode,
  ProviderErrorInfo,
  ProviderOperations,
  TokenStatus,
} from '../../src/types/provider';

// --- Compile-time checks ----------------------------------------------------------------------
// Jest does not run these: it strips types without checking them (D30). The type check that
// covers tests/ does: `npx tsc --noEmit -p tsconfig.test.json`. A line under @ts-expect-error
// must fail to compile, and the type check reports it when it no longer does.

type Equal<A, B> =
  (<T>() => T extends A ? 1 : 2) extends (<T>() => T extends B ? 1 : 2) ? true : false;
type Assert<Proof extends true> = Proof;

// No token crosses the interface (3.3). The shapes that describe a sign-in and a token check
// have exactly these properties, so adding one means changing this list on purpose.
export type GrantHoldsNoToken = Assert<
  Equal<
    keyof OAuthGrant,
    'providerUserId' | 'email' | 'displayName' | 'grantedScopes' | 'sealTokens'
  >
>;
export type RefreshHoldsNoToken = Assert<
  Equal<
    keyof Extract<TokenStatus, { refreshed: true }>,
    'refreshed' | 'expiresAt' | 'refreshTokenRotated' | 'refreshTokenStored'
  >
>;
export type CheckHoldsNoToken = Assert<
  Equal<keyof Extract<TokenStatus, { refreshed: false }>, 'refreshed' | 'expiresAt'>
>;

// The same rule, from the side of the methods. A sign-in and a token check return those
// shapes and nothing wider.
export type SignInReturnsTheGrant = Assert<
  Equal<Awaited<ReturnType<EmailProvider['exchangeCode']>>, OAuthGrant>
>;
export type TokenCheckReturnsTheStatus = Assert<
  Equal<Awaited<ReturnType<Mailbox['refreshAccessToken']>>, TokenStatus>
>;

// The shapes themselves, by the type of each property and not only by its name. A grant holds
// text, and its tokens are one sealed string. A status has these two forms and no third.
export type GrantHoldsTextOnly = Assert<
  Equal<
    OAuthGrant,
    {
      providerUserId: string;
      email: string;
      displayName: string | null;
      grantedScopes: string;
      sealTokens(accountId: string): Promise<string>;
    }
  >
>;
export type StatusHasNoThirdForm = Assert<
  Equal<
    TokenStatus,
    | { refreshed: false; expiresAt: string }
    | {
        refreshed: true;
        expiresAt: string;
        refreshTokenRotated: boolean;
        refreshTokenStored: boolean;
      }
  >
>;

// The two interfaces have exactly these methods, so none can be added that hands a token out.
// A new method means changing these lists on purpose.
export type ProviderHasNoOtherMethod = Assert<
  Equal<keyof EmailProvider, 'initiateOAuth' | 'exchangeCode' | 'mailbox'>
>;
export type MailboxHasNoOtherMethod = Assert<
  Equal<
    keyof Mailbox,
    | 'refreshAccessToken'
    | 'findWellKnownFolder'
    | 'listFolderChanges'
    | 'listMessages'
    | 'listMessageChanges'
    | 'getMessage'
    | 'sendMessage'
    | 'markRead'
    | 'createWatch'
    | 'renewWatch'
    | 'listWatches'
    | 'stopWatch'
  >
>;

// An error carries nothing of the provider beyond what may be logged (3.7).
export type ErrorHoldsNoPayload = Assert<
  Equal<keyof ProviderErrorInfo, 'retryAfter' | 'providerCode' | 'providerRequestId'>
>;

// The error class itself: beyond what every Error has, it holds the engine's code and those
// three, each of them text or null.
export type ErrorClassHoldsNoPayload = Assert<
  Equal<
    Pick<ProviderError, Exclude<keyof ProviderError, keyof Error>>,
    {
      readonly code: ProviderErrorCode;
      readonly retryAfter: string | null;
      readonly providerCode: string | null;
      readonly providerRequestId: string | null;
    }
  >
>;

// A request for message changes names a start or a cursor: one of them, never both.
export const messageChangesRequests: MessageChangesRequest[] = [
  { folderId: 'folder-1', since: '1970-01-01T00:00:00Z' },
  { folderId: 'folder-1', cursor: 'opaque' },
  // @ts-expect-error a start and a cursor together
  { folderId: 'folder-1', since: '1970-01-01T00:00:00Z', cursor: 'opaque' },
  // @ts-expect-error neither
  { folderId: 'folder-1' },
];

// A removal is ordered by the time of the request that found the message gone (5.12), so a
// "gone" answer always carries that time.
export const goneAnswers: Array<GetMessageResult | MarkReadResult> = [
  { status: 'gone', requestedAt: '2026-12-19T10:00:00.000Z' },
  // @ts-expect-error no request time
  { status: 'gone' },
];

// --- Run-time tests ---------------------------------------------------------------------------

describe('ProviderError', () => {
  test('is an Error that carries the engine error code', () => {
    const error = new ProviderError('PROVIDER_TIMEOUT', 'The mail provider did not answer.');

    expect(error).toBeInstanceOf(Error);
    expect(error).toBeInstanceOf(ProviderError);
    expect(error.name).toBe('ProviderError');
    expect(error.code).toBe('PROVIDER_TIMEOUT');
    expect(error.message).toBe('The mail provider did not answer.');
    expect(error.retryAfter).toBeNull();
    expect(error.providerCode).toBeNull();
    expect(error.providerRequestId).toBeNull();
  });

  test('keeps the Retry-After value and the two provider details that may be logged', () => {
    const error = new ProviderError('RATE_LIMITED', 'The mail provider is throttling.', {
      retryAfter: '30',
      providerCode: 'ApplicationThrottled',
      providerRequestId: '00000000-0000-4000-8000-000000000001',
    });

    expect(error.retryAfter).toBe('30');
    expect(error.providerCode).toBe('ApplicationThrottled');
    expect(error.providerRequestId).toBe('00000000-0000-4000-8000-000000000001');
  });
});

describe('the provider interface', () => {
  test('has a method for each of the fourteen operations of CONTRACT.md 7.6', () => {
    const operations = [
      'buildSignInUrl',
      'redeemAuthorizationCode',
      'getAccessToken',
      'findWellKnownFolder',
      'readFolderChanges',
      'readNewestMessages',
      'readMessageChanges',
      'readOneMessage',
      'sendMessage',
      'setReadState',
      'createSubscription',
      'renewSubscription',
      'listSubscriptions',
      'deleteSubscription',
    ] as const;

    // Compile time: this list and the checklist in src/types/provider.ts name the same
    // operations, and the checklist ties each one to a method that exists.
    const sameAsTheChecklist: Equal<(typeof operations)[number], keyof ProviderOperations> = true;

    expect(sameAsTheChecklist).toBe(true);
    expect(new Set(operations).size).toBe(14);
  });
});
