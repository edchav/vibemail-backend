/**
 * The store of webhook deliveries in memory, for `npm test` (CONTRACT.md 7.2). The rows have the
 * shape of the table, and the rules are those of the version on Supabase.
 */
import type { WebhookDeliveryRow, WebhookDeliveryStore } from './webhook-deliveries';

export type InMemoryWebhookDeliveries = WebhookDeliveryStore & {
  /** A copy of every row, for a test that looks at what is stored. */
  rows(): WebhookDeliveryRow[];
};

export function createInMemoryWebhookDeliveries(): InMemoryWebhookDeliveries {
  const rows = new Map<string, WebhookDeliveryRow>();

  const isOlder = (row: WebhookDeliveryRow, accountId: string, before: string): boolean =>
    row.account_id === accountId && Date.parse(row.received_at) < Date.parse(before);

  return {
    async note(deliveries) {
      // One statement: a row that the table refuses takes the others with it.
      const ids = new Set(rows.keys());
      for (const { id } of deliveries) {
        if (ids.has(id)) {
          throw new Error('A webhook delivery with this id is noted already.');
        }
        ids.add(id);
      }
      for (const { id, accountId, receivedAt } of deliveries) {
        rows.set(id, { id, account_id: accountId, received_at: receivedAt });
      }
    },

    async remove(id) {
      rows.delete(id);
    },

    async hasOlderThan(accountId, before) {
      return [...rows.values()].some((row) => isOlder(row, accountId, before));
    },

    async removeOlderThan(accountId, before) {
      for (const row of [...rows.values()]) {
        if (isOlder(row, accountId, before)) {
          rows.delete(row.id);
        }
      }
    },

    rows() {
      return [...rows.values()].map((row) => ({ ...row }));
    },
  };
}
