/**
 * The account store in memory, for `npm test` (CONTRACT.md 7.2). It keeps rows in the shape of
 * the `accounts` table and follows the same rules as the version on Supabase.
 */
import type {
  AccountRow,
  AccountStore,
  AccountTokens,
  SaveSignInResult,
  SealedTokens,
  SignIn,
} from './accounts';

export interface InMemoryAccountStore extends AccountStore {
  /** A copy of every row, for a test that looks at what is stored. */
  rows(): AccountRow[];
}

export function createInMemoryAccountStore(): InMemoryAccountStore {
  const rows = new Map<string, AccountRow>();

  // `updated_at` changes with every write (6.5), also when two writes fall into one millisecond.
  const timeOfWrite = (previous?: string): string => {
    const earliest = previous === undefined ? 0 : Date.parse(previous) + 1;
    return new Date(Math.max(Date.now(), earliest)).toISOString();
  };

  return {
    async saveSignIn(signIn: SignIn): Promise<SaveSignInResult> {
      for (const row of rows.values()) {
        if (row.microsoft_user_id === signIn.microsoftUserId && row.id !== signIn.accountId) {
          return { status: 'other-account-id', accountId: row.id };
        }
      }

      const existing = rows.get(signIn.accountId);
      if (existing !== undefined && existing.microsoft_user_id !== signIn.microsoftUserId) {
        throw new Error('The account id belongs to another Microsoft user.');
      }

      const now = timeOfWrite(existing?.updated_at);
      rows.set(signIn.accountId, {
        id: signIn.accountId,
        microsoft_user_id: signIn.microsoftUserId,
        email: signIn.email,
        display_name: signIn.displayName,
        status: 'active',
        token_cache_ciphertext: signIn.tokenCacheCiphertext,
        granted_scopes: signIn.grantedScopes,
        created_at: existing?.created_at ?? now,
        updated_at: now,
      });
      return { status: 'saved', updatedAt: now };
    },

    async getTokens(accountId: string): Promise<AccountTokens | null> {
      const row = rows.get(accountId);
      if (row === undefined) {
        return null;
      }
      return {
        status: row.status,
        tokenCacheCiphertext: row.token_cache_ciphertext,
        grantedScopes: row.granted_scopes,
        updatedAt: row.updated_at,
      };
    },

    async updateAccountTokens(accountId: string, tokens: SealedTokens): Promise<string | null> {
      const row = rows.get(accountId);
      if (row === undefined) {
        return null;
      }
      row.token_cache_ciphertext = tokens.tokenCacheCiphertext;
      row.granted_scopes = tokens.grantedScopes;
      row.updated_at = timeOfWrite(row.updated_at);
      return row.updated_at;
    },

    async markReauthRequired(accountId: string, seenUpdatedAt: string): Promise<boolean> {
      const row = rows.get(accountId);
      if (row === undefined || row.updated_at !== seenUpdatedAt) {
        return false;
      }
      row.status = 'reauth_required';
      row.token_cache_ciphertext = null;
      row.updated_at = timeOfWrite(row.updated_at);
      return true;
    },

    async listIds(): Promise<string[]> {
      return [...rows.keys()].sort();
    },

    rows(): AccountRow[] {
      return [...rows.values()].map((row) => ({ ...row }));
    },
  };
}
