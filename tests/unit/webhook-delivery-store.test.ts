import { randomUUID } from 'node:crypto';

import { CATCH_UP_CLAIM_MS } from '../../src/db/sync-states';
import { DELIVERY_CUT_OFF_MS } from '../../src/db/webhook-deliveries';
import { createInMemoryWebhookDeliveries } from '../../src/db/webhook-deliveries.memory';
import {
  deliveryTestTime,
  describeWebhookDeliveryStore,
} from '../helpers/webhook-delivery-store-suite';

describeWebhookDeliveryStore('in memory', () => ({
  deliveries: createInMemoryWebhookDeliveries(),
  newAccount: async () => randomUUID(),
}));

describe('the in-memory store of webhook deliveries', () => {
  test('keeps a delivery with the three columns of CONTRACT.md 6.6', async () => {
    const deliveries = createInMemoryWebhookDeliveries();
    const id = randomUUID();
    const accountId = randomUUID();

    await deliveries.note([{ id, accountId, receivedAt: deliveryTestTime(0) }]);

    expect(deliveries.rows()).toEqual([
      { id, account_id: accountId, received_at: deliveryTestTime(0) },
    ]);
  });

  test('hands out copies: a change to one does not reach the store', async () => {
    const deliveries = createInMemoryWebhookDeliveries();
    const accountId = randomUUID();
    await deliveries.note([{ id: randomUUID(), accountId, receivedAt: deliveryTestTime(0) }]);

    deliveries.rows()[0].account_id = 'changed outside the store';

    expect(deliveries.rows()[0].account_id).toBe(accountId);
  });

  test('a refused insert writes none of its rows, as one statement does', async () => {
    const deliveries = createInMemoryWebhookDeliveries();
    const accountId = randomUUID();
    const noted = { id: randomUUID(), accountId, receivedAt: deliveryTestTime(0) };
    await deliveries.note([noted]);

    await expect(
      deliveries.note([{ id: randomUUID(), accountId, receivedAt: deliveryTestTime(1) }, noted]),
    ).rejects.toThrow();

    expect(deliveries.rows()).toHaveLength(1);
  });
});

describe('a delivery that was cut off (5.10)', () => {
  test('is one that is older than the claim of a catch-up lasts: 5 minutes', () => {
    expect(DELIVERY_CUT_OFF_MS).toBe(5 * 60 * 1000);
    expect(DELIVERY_CUT_OFF_MS).toBe(CATCH_UP_CLAIM_MS);
  });
});
