/** The store of webhook deliveries on Supabase: the `webhook_deliveries` table (CONTRACT.md 6.6). */
import { BEFORE_THE_ANSWER_MS, done, rowsOf } from './client';
import type { DatabaseClient } from './client';
import type { WebhookDelivery, WebhookDeliveryStore } from './webhook-deliveries';

export function createSupabaseWebhookDeliveryStore(client: DatabaseClient): WebhookDeliveryStore {
  return {
    async note(deliveries: WebhookDelivery[]): Promise<void> {
      if (deliveries.length === 0) {
        return;
      }
      await done(
        client.from('webhook_deliveries').insert(
          deliveries.map(({ id, accountId, receivedAt }) => ({
            id,
            account_id: accountId,
            received_at: receivedAt,
          })),
        ),
        BEFORE_THE_ANSWER_MS,
      );
    },

    async remove(id: string): Promise<void> {
      await done(client.from('webhook_deliveries').delete().eq('id', id));
    },

    async hasOlderThan(accountId: string, before: string): Promise<boolean> {
      const rows = await rowsOf(
        client
          .from('webhook_deliveries')
          .select('id')
          .eq('account_id', accountId)
          .lt('received_at', before)
          .limit(1),
      );
      return rows.length > 0;
    },

    async removeOlderThan(accountId: string, before: string): Promise<void> {
      await done(
        client
          .from('webhook_deliveries')
          .delete()
          .eq('account_id', accountId)
          .lt('received_at', before),
      );
    },
  };
}
