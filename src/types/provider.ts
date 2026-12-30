/**
 * The provider interface (CONTRACT.md 7.6): the one place through which the engine reaches a
 * mail provider. The first implementation is Microsoft Graph, in src/providers/graph/.
 *
 * Four rules hold for every implementation:
 *
 * 1. Nothing of a provider's SDK, JSON or status codes crosses this interface. A message has
 *    the shape of CONTRACT.md 6.3.
 * 2. No token crosses it, in either direction (3.3).
 * 3. A cursor or a watch id is an opaque string. Callers keep it and hand it back whole and
 *    unchanged. They never build one and never read one.
 * 4. An outcome the engine acts on, such as a message that is gone, is a returned value. A
 *    failure is a thrown ProviderError.
 *
 * The webhook is the exception: it reads the provider's payloads outside this interface (4.8).
 * Every timestamp is ISO 8601 in UTC.
 */
import type { Message } from './message';

// --- Opaque strings ---------------------------------------------------------------------------

/** Continues a listing that is still being read. Used at once, never stored. */
export type PageCursor = string; // Graph: an @odata.nextLink

/** Resumes change tracking in a later round. Stored whole and unchanged. */
export type SyncCursor = string; // Graph: an @odata.deltaLink

/** Names a watch at the provider. */
export type WatchId = string; // Graph: a subscription id

// --- Sign-in ----------------------------------------------------------------------------------

/** The three values the login route generates for one sign-in attempt (4.5). */
export interface OAuthStart {
  state: string;
  nonce: string;
  /** PKCE. The provider derives the challenge from it. */
  codeVerifier: string;
}

/** What the callback holds when the browser comes back (4.1, step 3). */
export interface CodeExchange {
  code: string;
  /** The two values that went into initiateOAuth for this attempt. */
  nonce: string;
  codeVerifier: string;
}

/**
 * Who signed in and what they granted. It holds no token: the tokens stay inside the provider,
 * and `sealTokens` hands them out encrypted.
 */
export interface OAuthGrant {
  /** The provider's lasting id for the user. Microsoft: the `oid` claim. */
  providerUserId: string;
  /** Lower-cased. */
  email: string;
  displayName: string | null;
  /** As the provider returned them, separated by spaces. Stored whole, never parsed here. */
  grantedScopes: string;
  /**
   * The tokens of this sign-in, encrypted for the account with this id. The caller stores the
   * text unchanged, in the write that stores the rest of the grant (4.1, step 7).
   */
  sealTokens(accountId: string): Promise<string>;
}

// --- Tokens -----------------------------------------------------------------------------------

/** What a token check did. `expiresAt` is when the account's access token now runs out. */
export type TokenStatus =
  | { refreshed: false; expiresAt: string }
  | {
      refreshed: true;
      expiresAt: string;
      /** The provider issued a new refresh token with this refresh. */
      refreshTokenRotated: boolean;
      /** The store now holds exactly the tokens this refresh returned. */
      refreshTokenStored: boolean;
    };

// --- Folders ----------------------------------------------------------------------------------

/** The folder names of CONTRACT.md 5.1, as the store keeps them in `folders.well_known_name`. */
export type WellKnownFolderName =
  | 'msgfolderroot'
  | 'inbox'
  | 'archive'
  | 'drafts'
  | 'sentitems'
  | 'deleteditems'
  | 'junkemail'
  | 'outbox'
  | 'conversationhistory'
  | 'syncissues'
  | 'conflicts'
  | 'localfailures'
  | 'serverfailures'
  | 'scheduled'
  | 'clutter'
  | 'searchfolders'
  | 'recoverableitemsdeletions';

/** One entry of a folder listing: a folder that is gone, or one that is new or has changed. */
export type FolderChange =
  | { id: string; removed: true }
  | {
      id: string;
      removed: false;
      /**
       * Each of the three is null when the provider did not report it. A provider may describe a
       * folder that has changed by what changed alone, so what is missing has stayed as it was.
       * For a top-level folder, Graph gives the id of the root as the parent.
       */
      parentFolderId: string | null;
      displayName: string | null;
      isHidden: boolean | null;
    };

/** `cursor: null` lists every folder. Otherwise it is the stored cursor, or a `nextCursor`. */
export interface FolderChangesRequest {
  cursor: PageCursor | SyncCursor | null;
}

// --- Messages ---------------------------------------------------------------------------------

export interface ListMessagesRequest {
  folderId: string;
  /** The most messages one page may hold. */
  limit: number;
  /** Left out for the newest messages. */
  cursor?: PageCursor;
}

export type ListMessagesResult =
  | { status: 'page'; messages: Message[]; nextCursor: PageCursor | null }
  | { status: 'folder-gone' };

/**
 * One entry of a change listing. It says which message changed, not what the message holds
 * now: the engine reads that with `getMessage` (5.7).
 */
export type MessageChange =
  | { id: string; removed: true }
  | {
      id: string;
      removed: false;
      /** null when the provider did not report it. */
      isRead: boolean | null;
      lastModifiedDateTime: string | null;
    };

/**
 * Either a start, for a new baseline, or a cursor: the stored one, or a `nextCursor`.
 * Never both.
 */
export type MessageChangesRequest =
  | { folderId: string; since: string; cursor?: never }
  | { folderId: string; cursor: PageCursor | SyncCursor; since?: never };

/**
 * One page of changes.
 * - `more`: the listing goes on. Call again at once with `nextCursor`.
 * - `complete`: the listing has ended. `syncCursor` is what the caller stores for next time.
 */
export type ChangesPage<Change> =
  | { status: 'more'; changes: Change[]; nextCursor: PageCursor }
  | { status: 'complete'; changes: Change[]; syncCursor: SyncCursor };

/** `cursor-expired`: the provider no longer accepts the cursor. Start again without one. */
export type FolderChangesResult = ChangesPage<FolderChange> | { status: 'cursor-expired' };

export type MessageChangesResult =
  | ChangesPage<MessageChange>
  | { status: 'cursor-expired' }
  | { status: 'folder-gone' };

/** `requestedAt` is when the request was sent. A removal is ordered by it (5.12). */
export type GetMessageResult =
  | { status: 'found'; message: Message }
  | { status: 'gone'; requestedAt: string };

/** `isRead` is the state the provider reports after the change. */
export type MarkReadResult =
  | { status: 'updated'; isRead: boolean; requestedAt: string }
  | { status: 'gone'; requestedAt: string };

export interface OutgoingRecipient {
  address: string;
  name?: string;
}

/** A new message, as the send endpoint takes it (4.3). */
export interface OutgoingMessage {
  subject: string;
  body: { contentType: 'text' | 'html'; content: string };
  toRecipients: OutgoingRecipient[];
  ccRecipients: OutgoingRecipient[];
  bccRecipients: OutgoingRecipient[];
}

// --- Watches ----------------------------------------------------------------------------------

export interface Watch {
  id: WatchId;
  expiresAt: string;
}

export interface CreateWatchRequest {
  /**
   * A random value from the caller. The provider sends it back with every notification, and
   * the webhook checks it. Graph: `clientState`. Never logged (3.7).
   */
  secret: string;
}

/** `already-exists`: the provider holds such a watch already and will not add a second. */
export type CreateWatchResult = { status: 'created'; watch: Watch } | { status: 'already-exists' };

export type RenewWatchResult = { status: 'renewed'; watch: Watch } | { status: 'gone' };

// --- Failures ---------------------------------------------------------------------------------

/** The engine's error codes that a provider can cause (3.5, 4.1). */
export type ProviderErrorCode =
  | 'OAUTH_CODE_EXCHANGE_FAILED'
  | 'OAUTH_INSUFFICIENT_SCOPE'
  | 'REAUTH_REQUIRED'
  | 'PROVIDER_REJECTED'
  | 'PROVIDER_FORBIDDEN'
  | 'MAILBOX_NOT_AVAILABLE'
  | 'PAYLOAD_TOO_LARGE'
  | 'RATE_LIMITED'
  | 'PROVIDER_UNAVAILABLE'
  | 'PROVIDER_TIMEOUT';

export interface ProviderErrorInfo {
  /** With RATE_LIMITED: the provider's `Retry-After` value, copied as it came. */
  retryAfter?: string;
  /** The provider's own error code. Opaque: for the log (3.7), never for a decision. */
  providerCode?: string;
  /** The provider's id for the request. For the log as well. */
  providerRequestId?: string;
}

/**
 * A failure at the provider, in the engine's terms. `message` is the engine's own wording and
 * never repeats the provider's text (3.1). Whatever else a method throws is not the provider's
 * failure, and ends as INTERNAL_ERROR.
 */
export class ProviderError extends Error {
  readonly code: ProviderErrorCode;
  readonly retryAfter: string | null;
  readonly providerCode: string | null;
  readonly providerRequestId: string | null;

  constructor(code: ProviderErrorCode, message: string, info: ProviderErrorInfo = {}) {
    super(message);
    this.name = 'ProviderError';
    this.code = code;
    this.retryAfter = info.retryAfter ?? null;
    this.providerCode = info.providerCode ?? null;
    this.providerRequestId = info.providerRequestId ?? null;
  }
}

// --- The interface ----------------------------------------------------------------------------

export interface MailboxOptions {
  /**
   * Which retry rule applies (3.4).
   * - `interactive`: a request from the UI. No call is repeated.
   * - `background`: background work, the daily run and the mailbox work inside the callback.
   *   A call is tried up to 3 times.
   *
   * Under both, a call whose token the provider refuses is repeated once after a forced
   * refresh. A send is repeated for no other reason.
   */
  mode: 'interactive' | 'background';
}

export interface EmailProvider {
  /** Builds the address the login route redirects to. It sends no request to the provider. */
  initiateOAuth(request: OAuthStart): Promise<string>;

  /**
   * Redeems an authorization code, then checks the provider's answer and the granted scopes
   * (4.1, steps 3 to 5). Throws OAUTH_CODE_EXCHANGE_FAILED or OAUTH_INSUFFICIENT_SCOPE.
   */
  exchangeCode(request: CodeExchange): Promise<OAuthGrant>;

  /** One account's mailbox for one unit of work. It sends nothing until a method is called. */
  mailbox(accountId: string, options: MailboxOptions): Mailbox;
}

/**
 * One account's mailbox for one unit of work (3.3): a request from the UI, the mailbox work of
 * a sign-in, one account after a webhook delivery, or one account in the daily run. It is not
 * kept beyond that work and never serves a second account.
 *
 * Every method fetches the access token it needs itself, and can throw a ProviderError.
 * REAUTH_REQUIRED means the provider no longer honours the account's grant. The account's
 * status has been dealt with by then (3.3).
 */
export interface Mailbox {
  /**
   * Makes sure the account holds a usable access token, refreshing it first when it is close
   * to expiry or when `force` is set. Callers need this only to force a refresh or prove one.
   */
  refreshAccessToken(options?: { force?: boolean }): Promise<TokenStatus>;

  /** The id of a well-known folder, or null when the mailbox has no folder by that name. */
  findWellKnownFolder(name: WellKnownFolderName): Promise<string | null>;

  /** One page of the changes to the folder tree (5.5). */
  listFolderChanges(request: FolderChangesRequest): Promise<FolderChangesResult>;

  /** One page of a folder's messages with their bodies, newest first (5.6). */
  listMessages(request: ListMessagesRequest): Promise<ListMessagesResult>;

  /** One page of the changes to a folder's messages (5.6, 5.10). */
  listMessageChanges(request: MessageChangesRequest): Promise<MessageChangesResult>;

  /** One message as it is now, in whichever folder it is now (5.7). */
  getMessage(messageId: string): Promise<GetMessageResult>;

  /** Hands a new message over for delivery (4.3). The provider returns no id, so none is here. */
  sendMessage(message: OutgoingMessage): Promise<void>;

  /** Sets a message's read state at the provider (4.4). */
  markRead(messageId: string, isRead: boolean): Promise<MarkReadResult>;

  /**
   * Asks the provider to tell the engine of every change to the mailbox's messages (5.4).
   * Where the notifications go and how long a watch lasts are the implementation's settings.
   */
  createWatch(request: CreateWatchRequest): Promise<CreateWatchResult>;

  /** Extends a watch to its full lifetime, counted from now (5.9, 5.13). */
  renewWatch(watchId: WatchId): Promise<RenewWatchResult>;

  /** Every watch this app holds on the mailbox (5.4). */
  listWatches(): Promise<Watch[]>;

  /** Ends a watch. It resolves when the watch no longer exists, also when it was gone before. */
  stopWatch(watchId: WatchId): Promise<void>;
}

/**
 * The fourteen operations of CONTRACT.md 7.6, each tied to the method that carries it out.
 * This is the list unit 1's check counts against: remove or rename a method, and this file no
 * longer compiles.
 */
export interface ProviderOperations {
  buildSignInUrl: EmailProvider['initiateOAuth'];
  redeemAuthorizationCode: EmailProvider['exchangeCode'];
  getAccessToken: Mailbox['refreshAccessToken'];
  findWellKnownFolder: Mailbox['findWellKnownFolder'];
  readFolderChanges: Mailbox['listFolderChanges'];
  readNewestMessages: Mailbox['listMessages'];
  readMessageChanges: Mailbox['listMessageChanges'];
  readOneMessage: Mailbox['getMessage'];
  sendMessage: Mailbox['sendMessage'];
  setReadState: Mailbox['markRead'];
  createSubscription: Mailbox['createWatch'];
  renewSubscription: Mailbox['renewWatch'];
  listSubscriptions: Mailbox['listWatches'];
  deleteSubscription: Mailbox['stopWatch'];
}
