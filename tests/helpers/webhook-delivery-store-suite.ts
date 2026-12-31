/**
 * The tests that every version of the store of webhook deliveries must pass (CONTRACT.md 7.2).
 * They use the store interface alone. `npm test` runs them on the in-memory store, and on the
 * Supabase store with a faked database. `npm run test:db` runs them on the Supabase store with a
 * real one.
 *
 * A database may hand a time back in another spelling than it was given, so the store compares
 * times as instants, and so do these tests.
 */
import { randomUUID } from 'node:crypto';

import type { WebhookDelivery, WebhookDeliveryStore } from '../../src/db/webhook-deliveries';

export interface WebhookDeliveryStores {
  deliveries: WebhookDeliveryStore;
  /** The id of an account that has no rows yet. On a database, this creates its account. */
  newAccount(): Promise<string>;
}

const START = Date.parse('2026-12-21T10:00:00.000Z');

/** A moment, counted in milliseconds from the start of the test's clock. */
const at = (milliseconds: number): string => new Date(START + milliseconds).toISOString();

export function describeWebhookDeliveryStore(
  version: string,
  createStores: () => WebhookDeliveryStores | Promise<WebhookDeliveryStores>,
): void {
  describe(`the store of webhook deliveries, ${version}`, () => {
    let deliveries: WebhookDeliveryStore;
    let newAccount: () => Promise<string>;

    beforeEach(async () => {
      ({ deliveries, newAccount } = await createStores());
    });

    // Fresh ids every time, so a run on a shared database cannot meet rows of another run.
    const delivery = (accountId: string, receivedAt: string): WebhookDelivery => ({
      id: randomUUID(),
      accountId,
      receivedAt,
    });

    test('an account without a delivery has none that is old', async () => {
      expect(await deliveries.hasOlderThan(await newAccount(), at(0))).toBe(false);
    });

    test('a noted delivery is old once the moment asked about is later than its receipt', async () => {
      const accountId = await newAccount();

      await deliveries.note([delivery(accountId, at(1_000))]);

      expect(await deliveries.hasOlderThan(accountId, at(999))).toBe(false);
      // Received at that very moment is not before it.
      expect(await deliveries.hasOlderThan(accountId, at(1_000))).toBe(false);
      expect(await deliveries.hasOlderThan(accountId, at(1_001))).toBe(true);
    });

    test('compares the times as instants, however they are spelled', async () => {
      const accountId = await newAccount();

      await deliveries.note([delivery(accountId, '2026-12-21T12:00:00+02:00')]);

      expect(await deliveries.hasOlderThan(accountId, '2026-12-21T10:00:00.000Z')).toBe(false);
      expect(await deliveries.hasOlderThan(accountId, '2026-12-21T05:00:01-05:00')).toBe(true);
    });

    test('notes several deliveries at once, each for its account', async () => {
      const first = await newAccount();
      const second = await newAccount();
      const third = await newAccount();

      await deliveries.note([delivery(first, at(0)), delivery(second, at(0))]);

      expect(await deliveries.hasOlderThan(first, at(1))).toBe(true);
      expect(await deliveries.hasOlderThan(second, at(1))).toBe(true);
      expect(await deliveries.hasOlderThan(third, at(1))).toBe(false);
    });

    test('noting none is no failure', async () => {
      await expect(deliveries.note([])).resolves.toBeUndefined();
    });

    test('refuses a second row with the id of another', async () => {
      const accountId = await newAccount();
      const noted = delivery(accountId, at(0));
      await deliveries.note([noted]);

      await expect(deliveries.note([{ ...noted, receivedAt: at(5_000) }])).rejects.toThrow();
    });

    test('notes none of the rows when two of them have the same id', async () => {
      const accountId = await newAccount();
      const other = await newAccount();
      const noted = delivery(accountId, at(0));

      await expect(
        deliveries.note([noted, { ...noted, accountId: other, receivedAt: at(5_000) }]),
      ).rejects.toThrow();

      // One statement: it writes every row or none of them.
      expect(await deliveries.hasOlderThan(accountId, at(60_000))).toBe(false);
      expect(await deliveries.hasOlderThan(other, at(60_000))).toBe(false);
    });

    test('remove deletes exactly the row with that id', async () => {
      const accountId = await newAccount();
      const older = delivery(accountId, at(0));
      const newer = delivery(accountId, at(60_000));
      await deliveries.note([older, newer]);

      await deliveries.remove(older.id);

      expect(await deliveries.hasOlderThan(accountId, at(1))).toBe(false);
      expect(await deliveries.hasOlderThan(accountId, at(60_001))).toBe(true);
    });

    test('removing a row that is gone already is no failure', async () => {
      const accountId = await newAccount();
      const noted = delivery(accountId, at(0));
      await deliveries.note([noted]);
      await deliveries.remove(noted.id);

      await expect(deliveries.remove(noted.id)).resolves.toBeUndefined();
      await expect(deliveries.remove(randomUUID())).resolves.toBeUndefined();
    });

    test('removeOlderThan deletes the rows received before the moment, and no other', async () => {
      const accountId = await newAccount();
      await deliveries.note([
        delivery(accountId, at(0)),
        delivery(accountId, at(1_000)),
        delivery(accountId, at(2_000)),
        delivery(accountId, at(3_000)),
      ]);

      await deliveries.removeOlderThan(accountId, at(2_000));

      // The rows of 0 and 1,000 are gone. The one received at that very moment stays.
      expect(await deliveries.hasOlderThan(accountId, at(2_000))).toBe(false);
      expect(await deliveries.hasOlderThan(accountId, at(2_001))).toBe(true);
      await deliveries.removeOlderThan(accountId, at(2_001));
      expect(await deliveries.hasOlderThan(accountId, at(3_000))).toBe(false);
      expect(await deliveries.hasOlderThan(accountId, at(3_001))).toBe(true);
    });

    test('removeOlderThan with nothing to delete is no failure', async () => {
      await expect(
        deliveries.removeOlderThan(await newAccount(), at(0)),
      ).resolves.toBeUndefined();
    });

    test('one account sees and deletes nothing of another', async () => {
      const first = await newAccount();
      const second = await newAccount();
      await deliveries.note([delivery(first, at(0)), delivery(second, at(0))]);

      await deliveries.removeOlderThan(first, at(60_000));

      expect(await deliveries.hasOlderThan(first, at(60_000))).toBe(false);
      expect(await deliveries.hasOlderThan(second, at(60_000))).toBe(true);
    });
  });
}

export { at as deliveryTestTime };
