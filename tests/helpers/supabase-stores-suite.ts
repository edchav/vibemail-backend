/**
 * The tests of the stores on Supabase that `npm test` runs with a faked database, and
 * `npm run test:db` with a real one (CONTRACT.md 7.2): the three suites that every version of a store
 * must pass, with the accounts that their tests need, and the calls that meet in the database.
 */
import { randomUUID } from 'node:crypto';

import type { Stores } from '../../src/db';
import type { SignIn } from '../../src/db/accounts';
import { describeAccountStore } from './account-store-suite';
import {
  describeMirrorStores,
  storeTestFolder,
  storeTestMessage,
  storeTestTime as at,
} from './mirror-store-suite';
import { describeWebhookDeliveryStore } from './webhook-delivery-store-suite';

/** What a sign-in stores for the account with this id. Its Microsoft user has no other account. */
export const signInOf = (accountId: string, changes: Partial<SignIn> = {}): SignIn => ({
  accountId,
  microsoftUserId: `user-of-${accountId}`,
  email: 'someone@example.com',
  displayName: 'Some One',
  tokenCacheCiphertext: 'v1.sealed-at-sign-in',
  grantedScopes: 'Mail.ReadWrite Mail.Send',
  ...changes,
});

/** The id of a new account. Every other table refers to the row that it has now (6.1 to 6.6). */
export async function newAccountIn(stores: Stores): Promise<string> {
  const accountId = randomUUID();
  const saved = await stores.accounts.saveSignIn(signInOf(accountId));
  if (saved.status !== 'saved') {
    throw new Error('The account of the test was not stored.');
  }
  return accountId;
}

/**
 * Several pieces of work that write the same rows at the same moment, as two deliveries of the
 * webhook and a sign-in may. The stores in memory finish one call before the next begins, so this is
 * no part of the suites above. The faked database takes its requests one after another too. With it
 * the tests show that a store does not rest on what it read before. That the locks of the SQL
 * functions hold (6.8) is shown by the real one alone.
 */
function describeCallsThatMeet(version: string, createStores: () => Stores): void {
  describe(`calls that meet in the database, ${version}`, () => {
    const FOUR = [1, 2, 3, 4];
    const INBOX = storeTestFolder('inbox');
    let stores: Stores;

    beforeEach(() => {
      stores = createStores();
    });

    /** Does this with six new accounts: calls that are sent together do not always meet. */
    const sixTimes = async (
      meet: (accountId: string, time: number) => Promise<void>,
    ): Promise<void> => {
      for (let time = 1; time <= 6; time += 1) {
        const accountId = await newAccountIn(stores);
        await stores.syncStates.create(accountId);
        await meet(accountId, time);
      }
    };

    const storeTree = (
      accountId: string,
      [oldLink, newLink]: [string | null, string],
      folders: ReturnType<typeof storeTestFolder>[],
    ): Promise<boolean> =>
      stores.folders.storeTree(accountId, { oldLink, newLink, rootFolderId: 'root', folders });

    test('of several first sign-ins of one Microsoft user, one makes the account (6.5)', async () => {
      await sixTimes(async () => {
        const microsoftUserId = randomUUID();
        const ids = FOUR.map(() => randomUUID());

        const results = await Promise.all(
          ids.map((id) => stores.accounts.saveSignIn(signInOf(id, { microsoftUserId }))),
        );

        const made = ids.filter((_id, index) => results[index].status === 'saved');
        expect(made).toHaveLength(1);
        const others = results.filter((result) => result.status !== 'saved');
        expect(others).toEqual(others.map(() => ({ status: 'other-account-id', accountId: made[0] })));
      });
    });

    test('tokens that are stored while the account is marked for a new sign-in are kept (3.3)', async () => {
      await sixTimes(async (accountId, time) => {
        const seen = String((await stores.accounts.getTokens(accountId))?.updatedAt);
        const mark = (): Promise<boolean> => stores.accounts.markReauthRequired(accountId, seen);
        const refresh = (): Promise<string | null> =>
          stores.accounts.updateAccountTokens(accountId, {
            tokenCacheCiphertext: 'v1.sealed-by-a-refresh',
            grantedScopes: 'Mail.Read',
          });

        // Each of the two is sent first half of the time.
        const answers = await Promise.all(time % 2 === 0 ? [mark(), refresh()] : [refresh(), mark()]);

        expect(await stores.accounts.getTokens(accountId)).toMatchObject({
          status: answers.includes(true) ? 'reauth_required' : 'active',
          tokenCacheCiphertext: 'v1.sealed-by-a-refresh',
        });
      });
    });

    test('of several claims of a catch-up, one succeeds (5.10)', async () => {
      await sixTimes(async (accountId) => {
        const claims = await Promise.all(
          FOUR.map((number) => stores.syncStates.claimCatchUp(accountId, at(number))),
        );

        expect(claims.filter((isClaimed) => isClaimed)).toEqual([true]);
      });
    });

    test('of several new subscriptions, one is stored (5.4)', async () => {
      await sixTimes(async (accountId) => {
        const ids = FOUR.map(() => randomUUID());

        const stored = await Promise.all(
          ids.map((subscriptionId) =>
            stores.syncStates.storeSubscription(accountId, {
              subscriptionId,
              expiresAt: at(60_000),
              clientStateHash: 'ab'.repeat(32),
              replaces: [],
              now: at(0),
            }),
          ),
        );

        expect(stored.filter((isStored) => isStored)).toEqual([true]);
        const state = await stores.syncStates.get(accountId);
        expect(state?.subscriptionId).toBe(ids[stored.indexOf(true)]);
      });
    });

    test('of several trees that follow the same link, one is stored, and it is stored whole (6.8)', async () => {
      await sixTimes(async (accountId) => {
        const stored = await Promise.all(
          FOUR.map((number) =>
            storeTree(accountId, [null, `link-${number}`], [INBOX, storeTestFolder(`only-${number}`)]),
          ),
        );

        expect(stored.filter((isStored) => isStored)).toEqual([true]);
        const number = FOUR[stored.indexOf(true)];
        const state = await stores.syncStates.get(accountId);
        expect(state?.foldersDeltaLink).toBe(`link-${number}`);
        const folders = await stores.folders.list(accountId);
        expect(folders.map((folder) => folder.id)).toEqual(['inbox', `only-${number}`]);
      });
    });

    test('of several copies of a message, and a removal, the one that was requested last counts (5.12)', async () => {
      await sixTimes(async (accountId) => {
        await storeTree(accountId, [null, 'link'], [INBOX]);
        const copy = (number: number): Promise<void> =>
          stores.messages.upsert(accountId, [
            storeTestMessage('message', { subject: `copy ${number}`, fetchedAt: at(number) }),
          ]);

        await Promise.all([
          copy(2),
          copy(5),
          stores.messages.remove(accountId, 'message', at(4)),
          copy(1),
          copy(3),
        ]);

        expect((await stores.messages.get(accountId, 'message'))?.subject).toBe('copy 5');
      });
    });

    test('a folder that leaves the sync while messages are stored in it keeps none of them (6.8)', async () => {
      await sixTimes(async (accountId) => {
        await storeTree(accountId, [null, 'link-1'], [INBOX, storeTestFolder('leaving')]);
        const storeSome = (number: number): Promise<void> =>
          stores.messages.upsert(
            accountId,
            Array.from({ length: 50 }, (_, index) =>
              storeTestMessage(`message-${number}-${index}`, { parentFolderId: 'leaving' }),
            ),
          );

        const [, , isStored] = await Promise.all([
          storeSome(1),
          storeSome(2),
          storeTree(
            accountId,
            ['link-1', 'link-2'],
            [INBOX, storeTestFolder('leaving', { synced: false })],
          ),
          storeSome(3),
          storeSome(4),
        ]);

        expect(isStored).toBe(true);
        expect(await stores.messages.listFolder(accountId, 'leaving')).toEqual([]);
      });
    });

    // Every SQL function takes its locks in the same order, so two calls never wait for each other.
    // If they did, the database would end one of them with an error.
    test('calls that write the same folders and messages all succeed (6.8)', async () => {
      await sixTimes(async (accountId) => {
        const folders = ['a', 'b', 'c'].map((id) => storeTestFolder(id));
        await storeTree(accountId, [null, 'link-1'], folders);
        const mail = ['a', 'b'].flatMap((parentFolderId) =>
          FOUR.map((number) => storeTestMessage(`${parentFolderId}-${number}`, { parentFolderId })),
        );
        const inFolder = (id: string): typeof mail => mail.filter((one) => one.parentFolderId === id);
        await stores.messages.upsert(accountId, mail);

        const outcomes = await Promise.allSettled([
          stores.messages.upsert(accountId, mail),
          stores.messages.upsert(accountId, [...mail].reverse()),
          stores.messages.replaceFolder(accountId, 'b', { syncedFrom: at(0), messages: inFolder('b') }),
          storeTree(accountId, ['link-1', 'link-2'], folders.slice(0, 2)),
          stores.messages.replaceFolder(accountId, 'a', { syncedFrom: at(0), messages: inFolder('a') }),
          stores.messages.setRead(accountId, 'a-1', { isRead: true, requestedAt: at(1_000) }),
          stores.messages.remove(accountId, 'b-1', at(1_000)),
          stores.folders.remove(accountId, 'c'),
        ]);

        expect(outcomes.filter((outcome) => outcome.status === 'rejected')).toEqual([]);
      });
    });
  });
}

export function describeSupabaseStores(version: string, createStores: () => Stores): void {
  const withAccounts = (): Stores & { newAccount: () => Promise<string> } => {
    const stores = createStores();
    return { ...stores, newAccount: () => newAccountIn(stores) };
  };
  describeAccountStore(version, () => createStores().accounts);
  describeMirrorStores(version, withAccounts);
  describeWebhookDeliveryStore(version, withAccounts);
  describeCallsThatMeet(version, createStores);
}
