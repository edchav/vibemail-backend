/**
 * The account store on Supabase: the `accounts` table (CONTRACT.md 6.5).
 *
 * It is the only code that writes tokens to the database, and it receives them sealed (3.3). A
 * write that rests on what was read before names the time of that row in its filter, so of two
 * writes at the same moment the second is made on what the first has left.
 */
import { timeAfter } from './accounts';
import type {
  AccountStore,
  AccountTokens,
  SaveSignInResult,
  SealedTokens,
  SignIn,
} from './accounts';
import { everyRow, inUtc, quoted, rowsOf, UNIQUE_VIOLATION, wasRefusedWith } from './client';
import type { DatabaseClient } from './client';
import { storableText } from './text';

/** How often a write is made again that found the row changed since it was read. */
const ATTEMPTS = 5;

const changedEachTime = (): Error => new Error('The account was changed by others each time.');

export function createSupabaseAccountStore(client: DatabaseClient): AccountStore {
  return {
    async saveSignIn(signIn: SignIn): Promise<SaveSignInResult> {
      const { accountId, microsoftUserId } = signIn;
      const changes = {
        email: signIn.email,
        display_name: storableText(signIn.displayName),
        status: 'active',
        token_cache_ciphertext: signIn.tokenCacheCiphertext,
        granted_scopes: signIn.grantedScopes,
      };

      for (let attempt = 1; attempt <= ATTEMPTS; attempt += 1) {
        const held = await rowsOf(
          client
            .from('accounts')
            .select('id, microsoft_user_id, updated_at')
            .or(`id.eq.${quoted(accountId)},microsoft_user_id.eq.${quoted(microsoftUserId)}`),
        );
        const ofThisUser = held.find((row) => row.microsoft_user_id === microsoftUserId);
        if (ofThisUser !== undefined && ofThisUser.id !== accountId) {
          return { status: 'other-account-id', accountId: ofThisUser.id };
        }
        if (ofThisUser === undefined && held.length > 0) {
          throw new Error('The account id belongs to another Microsoft user.');
        }

        const now = timeAfter(ofThisUser?.updated_at);
        const written =
          ofThisUser === undefined
            ? await rowsOf(
                client
                  .from('accounts')
                  .insert({
                    ...changes,
                    id: accountId,
                    microsoft_user_id: microsoftUserId,
                    created_at: now,
                    updated_at: now,
                  })
                  .select('updated_at'),
              ).catch((error: unknown) => {
                // Another sign-in has taken the id or the user in the meantime.
                if (wasRefusedWith(UNIQUE_VIOLATION, error)) {
                  return [];
                }
                throw error;
              })
            : await rowsOf(
                client
                  .from('accounts')
                  .update({ ...changes, updated_at: now })
                  .eq('id', accountId)
                  .lt('updated_at', now)
                  .select('updated_at'),
              );
        if (written.length > 0) {
          return { status: 'saved', updatedAt: inUtc(written[0].updated_at) };
        }
      }
      throw changedEachTime();
    },

    async getTokens(accountId: string): Promise<AccountTokens | null> {
      const [row] = await rowsOf(
        client
          .from('accounts')
          .select('status, token_cache_ciphertext, granted_scopes, updated_at')
          .eq('id', accountId),
      );
      if (row === undefined) {
        return null;
      }
      return {
        status: row.status,
        tokenCacheCiphertext: row.token_cache_ciphertext,
        grantedScopes: row.granted_scopes,
        updatedAt: inUtc(row.updated_at),
      };
    },

    // Of two refreshes at once the last one stored wins (3.3), so nothing is read before the write.
    // Only when the row's time is not before the clock's does the write change nothing.
    async updateAccountTokens(accountId: string, tokens: SealedTokens): Promise<string | null> {
      let held: string | undefined;
      for (let attempt = 1; attempt <= ATTEMPTS; attempt += 1) {
        const now = timeAfter(held);
        const [written] = await rowsOf(
          client
            .from('accounts')
            .update({
              token_cache_ciphertext: tokens.tokenCacheCiphertext,
              granted_scopes: tokens.grantedScopes,
              updated_at: now,
            })
            .eq('id', accountId)
            .lt('updated_at', now)
            .select('updated_at'),
        );
        if (written !== undefined) {
          return inUtc(written.updated_at);
        }
        const [row] = await rowsOf(client.from('accounts').select('updated_at').eq('id', accountId));
        if (row === undefined) {
          return null;
        }
        held = row.updated_at;
      }
      throw changedEachTime();
    },

    async markReauthRequired(accountId: string, seenUpdatedAt: string): Promise<boolean> {
      const written = await rowsOf(
        client
          .from('accounts')
          .update({
            status: 'reauth_required',
            token_cache_ciphertext: null,
            updated_at: timeAfter(seenUpdatedAt),
          })
          .eq('id', accountId)
          .eq('updated_at', seenUpdatedAt)
          .select('id'),
      );
      return written.length > 0;
    },

    async listIds(): Promise<string[]> {
      const rows = await everyRow(() => client.from('accounts').select('id'));
      return rows.map((row) => row.id);
    },
  };
}
