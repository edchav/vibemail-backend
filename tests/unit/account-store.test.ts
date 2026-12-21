import { randomUUID } from 'node:crypto';

import { createInMemoryAccountStore } from '../../src/db/accounts.memory';
import { describeAccountStore } from '../helpers/account-store-suite';

describeAccountStore('in memory', () => createInMemoryAccountStore());

describe('the in-memory account store', () => {
  const signIn = {
    accountId: randomUUID(),
    microsoftUserId: randomUUID(),
    email: 'someone@example.com',
    displayName: null,
    tokenCacheCiphertext: 'v1.sealed-at-sign-in',
    grantedScopes: 'Mail.ReadWrite Mail.Send',
  };

  test('keeps a row with the nine columns of CONTRACT.md 6.5', async () => {
    const store = createInMemoryAccountStore();

    const result = await store.saveSignIn(signIn);

    const updatedAt = result.status === 'saved' ? result.updatedAt : null;
    expect(store.rows()).toEqual([
      {
        id: signIn.accountId,
        microsoft_user_id: signIn.microsoftUserId,
        email: 'someone@example.com',
        display_name: null,
        status: 'active',
        token_cache_ciphertext: 'v1.sealed-at-sign-in',
        granted_scopes: 'Mail.ReadWrite Mail.Send',
        created_at: updatedAt,
        updated_at: updatedAt,
      },
    ]);
  });

  test('a later sign-in stores the new email and name, and keeps created_at', async () => {
    const store = createInMemoryAccountStore();
    await store.saveSignIn(signIn);
    const [before] = store.rows();

    await store.saveSignIn({ ...signIn, email: 'renamed@example.com', displayName: 'Some One' });

    const [after] = store.rows();
    expect(after).toMatchObject({
      id: signIn.accountId,
      email: 'renamed@example.com',
      display_name: 'Some One',
      created_at: before.created_at,
    });
    expect(after.updated_at).not.toBe(before.updated_at);
  });

  test('hands out copies: a change to one does not reach the store', async () => {
    const store = createInMemoryAccountStore();
    await store.saveSignIn(signIn);

    store.rows()[0].token_cache_ciphertext = 'changed outside the store';

    expect(store.rows()[0].token_cache_ciphertext).toBe('v1.sealed-at-sign-in');
  });
});
