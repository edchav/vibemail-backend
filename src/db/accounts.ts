/**
 * The account store: the part of the `accounts` table that sign-in, the token layer and the
 * daily run use (CONTRACT.md 6.5). Server code reaches the table only through this interface (7.2).
 * The version on Supabase is in `accounts.supabase.ts` and the one in memory, for the tests, in
 * `accounts.memory.ts`. Both pass the same tests (`tests/helpers/account-store-suite.ts`).
 *
 * Every time is ISO 8601 in UTC and ends in `Z` (6.7).
 */
import type { RowOf } from './rows';

export type AccountStatus = 'active' | 'reauth_required';

/** One row of `accounts`. */
export type AccountRow = RowOf<'accounts', { status: AccountStatus }>;

/**
 * The time of a write, for `updated_at`. It is later than that of the write before, also when both
 * fall into one millisecond or the clock was put back: the column changes with every write (6.5),
 * and a failed refresh tells by it whether the row is still the one that it read (3.3).
 */
export const timeAfter = (previous?: string): string => {
  const earliest = previous === undefined ? 0 : Date.parse(previous) + 1;
  return new Date(Math.max(Date.now(), earliest)).toISOString();
};

/** What a completed sign-in stores (4.1, step 7). */
export interface SignIn {
  /**
   * The engine chooses the id, because the sealed tokens are bound to it (3.3). The tokens in
   * `tokenCacheCiphertext` must have been sealed for this id.
   */
  accountId: string;
  /** The `oid` claim. One Microsoft user has one account. */
  microsoftUserId: string;
  /** Lower-cased by the caller. */
  email: string;
  displayName: string | null;
  tokenCacheCiphertext: string;
  /** As Microsoft returned them, separated by spaces (3.3). */
  grantedScopes: string;
}

export type SaveSignInResult =
  | { status: 'saved'; updatedAt: string }
  /**
   * The Microsoft user already has an account under another id. Nothing was stored. The caller
   * seals the tokens again for `accountId` and saves once more.
   */
  | { status: 'other-account-id'; accountId: string };

/** What the token layer reads at the start of a unit of work (3.3). */
export interface AccountTokens {
  status: AccountStatus;
  tokenCacheCiphertext: string | null;
  grantedScopes: string;
  updatedAt: string;
}

/** What the token layer stores after MSAL has changed its cache (3.3). */
export interface SealedTokens {
  tokenCacheCiphertext: string;
  grantedScopes: string;
}

export interface AccountStore {
  /**
   * Creates the account, or updates the one with this id: email, name, tokens and scopes, and
   * the status `active`. Rejects when the id belongs to another Microsoft user.
   */
  saveSignIn(signIn: SignIn): Promise<SaveSignInResult>;

  /** Null when there is no such account. */
  getTokens(accountId: string): Promise<AccountTokens | null>;

  /**
   * Stores the tokens and the scopes, and leaves the status as it is. Returns the row's new
   * `updatedAt`, or null when there is no such account.
   */
  updateAccountTokens(accountId: string, tokens: SealedTokens): Promise<string | null>;

  /**
   * Sets the status `reauth_required` and clears the tokens, but only while the row's
   * `updatedAt` is still `seenUpdatedAt`: a refresh that failed must not undo a sign-in that
   * came after it (3.3). Returns whether the row was changed.
   */
  markReauthRequired(accountId: string, seenUpdatedAt: string): Promise<boolean>;

  /**
   * The id of every account, whatever its status, in ascending order. The daily run goes
   * through them (5.13). It asks for the state of an account when that account's turn comes,
   * because the state can have changed by then.
   *
   * The Supabase client returns at most 1,000 rows of a `select`, and does not say that it has
   * cut off the rest (6.7). On Supabase this is therefore read in pages, ordered by `id`, each
   * page from the last id of the one before, until a page comes back empty. A page that is
   * shorter than was asked for is no sign of the end: the 1,000 are a setting of the project,
   * which can be lower than the size of a page. A page names the one column, so that no sealed
   * token is read. When a page cannot be read, the list is not returned as far as it got: the
   * method rejects, because a list that ends early would let the daily run pass accounts over
   * without a word.
   */
  listIds(): Promise<string[]>;
}

/** The part of the account store that the token layer works with (3.3, 7.6). */
export type TokenStore = Pick<
  AccountStore,
  'getTokens' | 'updateAccountTokens' | 'markReauthRequired'
>;
