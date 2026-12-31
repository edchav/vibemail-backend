/**
 * The store of webhook deliveries: the `webhook_deliveries` table (CONTRACT.md 6.6). The webhook
 * notes a delivery here before it answers Microsoft. Microsoft does not send an accepted
 * delivery again, so from then on the row is the only sign that there is work to finish (4.8,
 * D27). The work deletes its row when it is done. A row that stays belongs to work that was cut
 * off, and whatever runs a catch-up next finds it (5.10).
 *
 * Server code reaches the table only through this interface (7.2). The version on Supabase is in
 * `webhook-deliveries.supabase.ts` and the one in memory, for the tests, in
 * `webhook-deliveries.memory.ts`. Both pass the same tests
 * (`tests/helpers/webhook-delivery-store-suite.ts`).
 *
 * Every write is one statement (6.7). Every time is ISO 8601, and the caller gives it. Times are
 * compared as instants.
 */
import type { RowOf } from './rows';
import { CATCH_UP_CLAIM_MS } from './sync-states';

/** One row of `webhook_deliveries`. */
export type WebhookDeliveryRow = RowOf<'webhook_deliveries'>;

/** A delivery to note: one for every account with an item that passed (4.8, step 3). */
export interface WebhookDelivery {
  /** A UUID that the engine makes, so that it can delete exactly this row when the work is done. */
  id: string;
  accountId: string;
  receivedAt: string;
}

/**
 * A row that is older than this belongs to a delivery that was cut off: no function runs longer
 * (5.10). It is the same figure as the claim of a catch-up, and is raised with it.
 */
export const DELIVERY_CUT_OFF_MS = CATCH_UP_CLAIM_MS;

export interface WebhookDeliveryStore {
  /**
   * Notes the deliveries, all of them in one statement. The webhook calls it before it answers
   * Microsoft, which waits 3 seconds (4.8). It has to answer or fail well within that time: the
   * Supabase client has no time limit of its own (`abortSignal`).
   */
  note(deliveries: WebhookDelivery[]): Promise<void>;

  /** Deletes the row with this id. A row that is gone already is no failure. */
  remove(id: string): Promise<void>;

  /** Whether the account has a row that was received before `before`. */
  hasOlderThan(accountId: string, before: string): Promise<boolean>;

  /** Deletes the account's rows that were received before `before`. */
  removeOlderThan(accountId: string, before: string): Promise<void>;
}
