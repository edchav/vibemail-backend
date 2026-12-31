/**
 * The sync state store on Supabase: the `sync_states` table (CONTRACT.md 6.6). Every write is one
 * `update` whose filter names the condition, so two pieces of work cannot both find it true.
 */
import {
  BEFORE_THE_ANSWER_MS,
  done,
  inUtc,
  quoted,
  rowsOf,
  UNIQUE_VIOLATION,
  wasRefusedWith,
} from './client';
import type { DatabaseClient } from './client';
import {
  CATCH_UP_CLAIM_MS,
  isSubscriptionId,
  SUBSCRIPTIONS_PER_CALL,
  syncStateOfColumns,
} from './sync-states';
import type {
  NewSubscription,
  StoredSubscription,
  SyncState,
  SyncStateStore,
} from './sync-states';

/** `updated_at` is the moment of the write, by the engine's clock (6.7). */
const timeOfWrite = (): string => new Date().toISOString();

export function createSupabaseSyncStateStore(client: DatabaseClient): SyncStateStore {
  return {
    async create(accountId: string): Promise<void> {
      await done(
        client
          .from('sync_states')
          .upsert(
            { account_id: accountId, updated_at: timeOfWrite() },
            { onConflict: 'account_id', ignoreDuplicates: true },
          ),
      );
    },

    async get(accountId: string): Promise<SyncState | null> {
      const [row] = await rowsOf(
        client
          .from('sync_states')
          .select(
            'root_folder_id, folders_delta_link, initial_synced_at, catch_up_requested_at, catch_up_started_at, subscription_id, subscription_expires_at',
          )
          .eq('account_id', accountId),
      );
      if (row === undefined) {
        return null;
      }
      return syncStateOfColumns({
        ...row,
        initial_synced_at: inUtc(row.initial_synced_at),
        catch_up_requested_at: inUtc(row.catch_up_requested_at),
        catch_up_started_at: inUtc(row.catch_up_started_at),
        subscription_expires_at: inUtc(row.subscription_expires_at),
      });
    },

    async completeMailboxSetup(accountId: string, now: string): Promise<void> {
      await done(
        client
          .from('sync_states')
          .update({
            initial_synced_at: now,
            catch_up_requested_at: now,
            updated_at: timeOfWrite(),
          })
          .eq('account_id', accountId),
      );
    },

    async requestCatchUp(accountId: string, now: string): Promise<void> {
      await done(
        client
          .from('sync_states')
          .update({ catch_up_requested_at: now, updated_at: timeOfWrite() })
          .eq('account_id', accountId),
      );
    },

    async claimCatchUp(accountId: string, now: string): Promise<boolean> {
      const cutOff = new Date(Date.parse(now) - CATCH_UP_CLAIM_MS).toISOString();
      const claimed = await rowsOf(
        client
          .from('sync_states')
          .update({ catch_up_started_at: now, updated_at: timeOfWrite() })
          .eq('account_id', accountId)
          .or(`catch_up_started_at.is.null,catch_up_started_at.lt.${quoted(cutOff)}`)
          .select('account_id'),
      );
      return claimed.length > 0;
    },

    async releaseCatchUp(accountId: string, startedAt: string): Promise<void> {
      await done(
        client
          .from('sync_states')
          .update({ catch_up_started_at: null, updated_at: timeOfWrite() })
          .eq('account_id', accountId)
          .eq('catch_up_started_at', startedAt),
      );
    },

    async clearCatchUpRequest(accountId: string, requestedAt: string): Promise<void> {
      await done(
        client
          .from('sync_states')
          .update({ catch_up_requested_at: null, updated_at: timeOfWrite() })
          .eq('account_id', accountId)
          .eq('catch_up_requested_at', requestedAt),
      );
    },

    async findSubscriptions(subscriptionIds: string[]): Promise<StoredSubscription[]> {
      if (subscriptionIds.length > SUBSCRIPTIONS_PER_CALL) {
        throw new Error(`One call looks for at most ${SUBSCRIPTIONS_PER_CALL} subscriptions.`);
      }
      if (!subscriptionIds.every(isSubscriptionId)) {
        throw new Error('What was to be looked for has not the form of a subscription id.');
      }
      if (subscriptionIds.length === 0) {
        return [];
      }
      // A repetition would come after a second, when the time for the answer is up.
      const rows = await rowsOf(
        client
          .from('sync_states')
          .select('subscription_id, account_id, client_state_hash')
          .in('subscription_id', subscriptionIds)
          .retry(false),
        BEFORE_THE_ANSWER_MS,
      );
      return rows.flatMap((row) =>
        // The filter lets no row without an id through. The type of the column does not know that.
        row.subscription_id === null
          ? []
          : [
              {
                subscriptionId: row.subscription_id,
                accountId: row.account_id,
                clientStateHash: row.client_state_hash,
              },
            ],
      );
    },

    async storeSubscription(accountId: string, subscription: NewSubscription): Promise<boolean> {
      if (!isSubscriptionId(subscription.subscriptionId)) {
        throw new Error('What was to be stored has not the form of a subscription id.');
      }
      const replaced = subscription.replaces.filter(isSubscriptionId);
      const isFree =
        replaced.length === 0
          ? 'subscription_id.is.null'
          : `subscription_id.is.null,subscription_id.in.(${replaced.join(',')})`;
      const changes = {
        subscription_id: subscription.subscriptionId,
        subscription_expires_at: subscription.expiresAt,
        client_state_hash: subscription.clientStateHash,
        updated_at: timeOfWrite(),
      };
      try {
        const inSetup = await rowsOf(
          client
            .from('sync_states')
            .update(changes)
            .eq('account_id', accountId)
            .is('initial_synced_at', null)
            .or(isFree)
            .select('account_id'),
        );
        if (inSetup.length > 0) {
          return true;
        }
        const afterSetup = await rowsOf(
          client
            .from('sync_states')
            .update({ ...changes, catch_up_requested_at: subscription.now })
            .eq('account_id', accountId)
            .not('initial_synced_at', 'is', null)
            .or(isFree)
            .select('account_id'),
        );
        return afterSetup.length > 0;
      } catch (error) {
        if (wasRefusedWith(UNIQUE_VIOLATION, error)) {
          throw new Error('Another account holds this subscription already.');
        }
        throw error;
      }
    },

    async storeSubscriptionExpiry(
      accountId: string,
      subscriptionId: string,
      expiresAt: string,
    ): Promise<void> {
      await done(
        client
          .from('sync_states')
          .update({ subscription_expires_at: expiresAt, updated_at: timeOfWrite() })
          .eq('account_id', accountId)
          .eq('subscription_id', subscriptionId),
      );
    },

    async clearSubscription(accountId: string, subscriptionId: string): Promise<void> {
      await done(
        client
          .from('sync_states')
          .update({
            subscription_id: null,
            subscription_expires_at: null,
            client_state_hash: null,
            updated_at: timeOfWrite(),
          })
          .eq('account_id', accountId)
          .eq('subscription_id', subscriptionId),
      );
    },
  };
}
