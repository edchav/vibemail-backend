/**
 * The tests that every version of the account store must pass (CONTRACT.md 7.2). They use the
 * store interface alone. `npm test` runs them on the in-memory store, and on the Supabase store
 * with a faked database. `npm run test:db` runs them on the Supabase store with a real one.
 */
import { randomUUID } from 'node:crypto';

import type { AccountStore, SignIn } from '../../src/db/accounts';

const ISO_UTC = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d+)?Z$/;

export function describeAccountStore(
  version: string,
  createStore: () => AccountStore | Promise<AccountStore>,
): void {
  describe(`the account store, ${version}`, () => {
    let store: AccountStore;

    beforeEach(async () => {
      store = await createStore();
    });

    // Fresh ids every time, so a run on a shared database cannot meet rows of another run.
    const newSignIn = (changes: Partial<SignIn> = {}): SignIn => ({
      accountId: randomUUID(),
      microsoftUserId: randomUUID(),
      email: 'someone@example.com',
      displayName: 'Some One',
      tokenCacheCiphertext: 'v1.sealed-at-sign-in',
      grantedScopes: 'openid profile email Mail.Read Mail.ReadWrite Mail.Send',
      ...changes,
    });

    const signedIn = async (
      changes: Partial<SignIn> = {},
    ): Promise<{ signIn: SignIn; updatedAt: string }> => {
      const signIn = newSignIn(changes);
      const result = await store.saveSignIn(signIn);
      if (result.status !== 'saved') {
        throw new Error('The sign-in was not saved.');
      }
      return { signIn, updatedAt: result.updatedAt };
    };

    /** Does some work while the clock stands still, so all of its writes fall into one moment. */
    const inOneMoment = async <Result>(work: () => Promise<Result>): Promise<Result> => {
      const clock = jest.spyOn(Date, 'now').mockReturnValue(Date.now());
      try {
        return await work();
      } finally {
        clock.mockRestore();
      }
    };

    test('a first sign-in creates an active account with its sealed tokens and scopes', async () => {
      const { signIn, updatedAt } = await signedIn();

      expect(updatedAt).toMatch(ISO_UTC);
      expect(await store.getTokens(signIn.accountId)).toEqual({
        status: 'active',
        tokenCacheCiphertext: 'v1.sealed-at-sign-in',
        grantedScopes: 'openid profile email Mail.Read Mail.ReadWrite Mail.Send',
        updatedAt,
      });
    });

    test('a later sign-in under the same id replaces the tokens and the scopes', async () => {
      const { signIn } = await signedIn();

      const later = await store.saveSignIn({
        ...signIn,
        tokenCacheCiphertext: 'v1.sealed-later',
        grantedScopes: 'Mail.ReadWrite Mail.Send',
      });

      expect(later.status).toBe('saved');
      expect(await store.getTokens(signIn.accountId)).toMatchObject({
        status: 'active',
        tokenCacheCiphertext: 'v1.sealed-later',
        grantedScopes: 'Mail.ReadWrite Mail.Send',
      });
    });

    test('a sign-in makes an account active again', async () => {
      const { signIn, updatedAt } = await signedIn();
      await store.markReauthRequired(signIn.accountId, updatedAt);

      await store.saveSignIn({ ...signIn, tokenCacheCiphertext: 'v1.sealed-again' });

      expect(await store.getTokens(signIn.accountId)).toMatchObject({
        status: 'active',
        tokenCacheCiphertext: 'v1.sealed-again',
      });
    });

    test('a sign-in under another id is not stored, and reports the id the user has', async () => {
      const { signIn, updatedAt } = await signedIn();
      const otherId = randomUUID();

      const result = await store.saveSignIn({
        ...signIn,
        accountId: otherId,
        tokenCacheCiphertext: 'v1.sealed-for-the-other-id',
      });

      expect(result).toEqual({ status: 'other-account-id', accountId: signIn.accountId });
      expect(await store.getTokens(otherId)).toBeNull();
      expect(await store.getTokens(signIn.accountId)).toEqual({
        status: 'active',
        tokenCacheCiphertext: 'v1.sealed-at-sign-in',
        grantedScopes: signIn.grantedScopes,
        updatedAt,
      });
    });

    test('a sign-in under an id that another Microsoft user has is refused', async () => {
      const { signIn } = await signedIn();

      const attempt = store.saveSignIn(
        newSignIn({ accountId: signIn.accountId, tokenCacheCiphertext: 'v1.someone-else' }),
      );

      await expect(attempt).rejects.toThrow();
      expect(await store.getTokens(signIn.accountId)).toMatchObject({
        tokenCacheCiphertext: 'v1.sealed-at-sign-in',
      });
    });

    test('a sign-in is saved whose name holds what a database cannot store', async () => {
      // Postgres stores neither U+0000 nor half of a surrogate pair.
      const { signIn } = await signedIn({ displayName: 'Some\u0000 One \uD83D' });

      expect(await store.getTokens(signIn.accountId)).toMatchObject({
        status: 'active',
        tokenCacheCiphertext: 'v1.sealed-at-sign-in',
      });
    });

    test('an unknown account has no tokens', async () => {
      expect(await store.getTokens(randomUUID())).toBeNull();
    });

    test('updating the tokens stores the ciphertext and the scopes, and leaves the status', async () => {
      const { signIn } = await signedIn();

      const updatedAt = await store.updateAccountTokens(signIn.accountId, {
        tokenCacheCiphertext: 'v1.sealed-after-a-refresh',
        grantedScopes: 'Mail.Read Mail.ReadWrite Mail.Send',
      });

      expect(updatedAt).toMatch(ISO_UTC);
      expect(await store.getTokens(signIn.accountId)).toEqual({
        status: 'active',
        tokenCacheCiphertext: 'v1.sealed-after-a-refresh',
        grantedScopes: 'Mail.Read Mail.ReadWrite Mail.Send',
        updatedAt,
      });
    });

    test('updating the tokens of an account that needs a new sign-in leaves it in that state', async () => {
      const { signIn, updatedAt } = await signedIn();
      await store.markReauthRequired(signIn.accountId, updatedAt);

      await store.updateAccountTokens(signIn.accountId, {
        tokenCacheCiphertext: 'v1.sealed-by-a-refresh-that-came-late',
        grantedScopes: signIn.grantedScopes,
      });

      expect(await store.getTokens(signIn.accountId)).toMatchObject({
        status: 'reauth_required',
        tokenCacheCiphertext: 'v1.sealed-by-a-refresh-that-came-late',
      });
    });

    test('updating the tokens of an unknown account stores nothing', async () => {
      const unknown = randomUUID();

      const updatedAt = await store.updateAccountTokens(unknown, {
        tokenCacheCiphertext: 'v1.sealed-for-nobody',
        grantedScopes: 'Mail.Read',
      });

      expect(updatedAt).toBeNull();
      expect(await store.getTokens(unknown)).toBeNull();
    });

    test('every write gives the account a later updatedAt, also when all of them fall into one moment', async () => {
      const tokens = { tokenCacheCiphertext: 'v1.sealed', grantedScopes: 'Mail.Read' };

      const times = await inOneMoment(async () => {
        const { signIn, updatedAt: first } = await signedIn();
        const second = await store.updateAccountTokens(signIn.accountId, tokens);
        const third = await store.updateAccountTokens(signIn.accountId, tokens);
        const fourth = await store.saveSignIn(signIn);
        if (third === null || fourth.status !== 'saved') {
          throw new Error('A write was not stored.');
        }
        await store.markReauthRequired(signIn.accountId, fourth.updatedAt);
        const fifth = (await store.getTokens(signIn.accountId))?.updatedAt;
        return [first, second, third, fourth.updatedAt, fifth];
      });

      expect(times.every((time) => typeof time === 'string')).toBe(true);
      const instants = times.map((time) => Date.parse(String(time)));
      expect(instants).toEqual([...new Set(instants)].sort((one, other) => one - other));
    });

    test('marking an account for a new sign-in clears its tokens', async () => {
      const { signIn, updatedAt } = await signedIn();

      const marked = await store.markReauthRequired(signIn.accountId, updatedAt);

      expect(marked).toBe(true);
      const tokens = await store.getTokens(signIn.accountId);
      expect(tokens).toMatchObject({
        status: 'reauth_required',
        tokenCacheCiphertext: null,
        grantedScopes: signIn.grantedScopes,
      });
      expect(Date.parse(String(tokens?.updatedAt))).toBeGreaterThan(Date.parse(updatedAt));
    });

    test('an account that was written in the meantime is not marked', async () => {
      const { signIn, updatedAt: seen } = await signedIn();
      const written = await store.updateAccountTokens(signIn.accountId, {
        tokenCacheCiphertext: 'v1.sealed-by-someone-else',
        grantedScopes: signIn.grantedScopes,
      });

      const marked = await store.markReauthRequired(signIn.accountId, seen);

      expect(marked).toBe(false);
      expect(await store.getTokens(signIn.accountId)).toEqual({
        status: 'active',
        tokenCacheCiphertext: 'v1.sealed-by-someone-else',
        grantedScopes: signIn.grantedScopes,
        updatedAt: written,
      });
    });

    test('marking an unknown account changes nothing', async () => {
      const unknown = randomUUID();

      expect(await store.markReauthRequired(unknown, new Date().toISOString())).toBe(false);
      expect(await store.getTokens(unknown)).toBeNull();
    });

    // A shared database holds the accounts of other runs as well, so these look at their own.
    test('lists the id of every account, whatever its status', async () => {
      const active = await signedIn();
      const lapsed = await signedIn();
      await store.markReauthRequired(lapsed.signIn.accountId, lapsed.updatedAt);

      const ids = await store.listIds();

      const own = [active.signIn.accountId, lapsed.signIn.accountId];
      expect(ids.filter((id) => own.includes(id)).sort()).toEqual([...own].sort());
    });

    test('lists an account once, however often it has signed in or its tokens were stored', async () => {
      const { signIn } = await signedIn();
      await store.saveSignIn({ ...signIn, tokenCacheCiphertext: 'v1.sealed-later' });
      await store.updateAccountTokens(signIn.accountId, {
        tokenCacheCiphertext: 'v1.sealed-by-a-refresh',
        grantedScopes: signIn.grantedScopes,
      });

      const ids = await store.listIds();

      expect(ids.filter((id) => id === signIn.accountId)).toEqual([signIn.accountId]);
      // And no other account twice.
      expect(new Set(ids).size).toBe(ids.length);
    });

    test('lists the ids in ascending order, whatever the order in which the accounts signed in', async () => {
      // The last one to sign in has the lowest id: a list in the order of the sign-ins would
      // be the wrong way round.
      const descending: string[] = Array.from({ length: 5 }, () => randomUUID())
        .sort()
        .reverse();
      for (const accountId of descending) {
        await signedIn({ accountId });
      }

      const ids = await store.listIds();

      expect(ids.filter((id) => descending.includes(id))).toEqual([...descending].reverse());
      expect(ids).toEqual([...ids].sort());
    });

    test('listing the ids changes nothing of an account', async () => {
      const { signIn } = await signedIn();
      const before = await store.getTokens(signIn.accountId);

      await store.listIds();

      expect(await store.getTokens(signIn.accountId)).toEqual(before);
    });

    // Both accounts were stored at the same moment, so nothing but the id tells their rows apart.
    test.each<[string, (signIn: SignIn, updatedAt: string) => Promise<unknown>]>([
      [
        'a later sign-in',
        (signIn) => store.saveSignIn({ ...signIn, tokenCacheCiphertext: 'v1.sealed-later' }),
      ],
      [
        'a refresh',
        (signIn) =>
          store.updateAccountTokens(signIn.accountId, {
            tokenCacheCiphertext: 'v1.sealed-by-a-refresh',
            grantedScopes: 'Mail.Read',
          }),
      ],
      [
        'the end of a grant',
        (signIn, updatedAt) => store.markReauthRequired(signIn.accountId, updatedAt),
      ],
    ])('%s of one account leaves every other account as it was', async (_what, write) => {
      const [first, second] = await inOneMoment(async () => [await signedIn(), await signedIn()]);
      const stored = { ...(await store.getTokens(second.signIn.accountId)) };
      expect(stored.updatedAt).toBe(first.updatedAt);

      await write(first.signIn, first.updatedAt);

      expect(await store.getTokens(first.signIn.accountId)).not.toEqual(stored);
      expect(await store.getTokens(second.signIn.accountId)).toEqual(stored);
    });

    test('an account is found by its Microsoft user, whatever characters that id holds', async () => {
      const microsoftUserId = `a,b).or("c\\d",e.eq.f*%25+${randomUUID()}`;
      const { signIn } = await signedIn({ microsoftUserId });

      expect(await store.saveSignIn(newSignIn({ microsoftUserId }))).toEqual({
        status: 'other-account-id',
        accountId: signIn.accountId,
      });
    });
  });
}
