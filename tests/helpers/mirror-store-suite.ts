/**
 * The tests that every version of the mirror's stores must pass (CONTRACT.md 7.2): the sync
 * state, the folders and the messages of an account. They use the store interfaces alone.
 * `npm test` runs them on the in-memory stores, and on the Supabase stores with a faked
 * database. `npm run test:db` runs them on the Supabase stores with a real one.
 *
 * A database may hand a time back in another spelling than it was given, so times are compared
 * as instants and never as text.
 */
import { randomUUID } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';

import { FOLDERS_PER_PAGE } from '../../src/db/folders';
import type { FolderStore, FolderTree, TreeFolder } from '../../src/db/folders';
import { MESSAGES_PER_PAGE } from '../../src/db/messages';
import type { MessagePosition, MessageStore } from '../../src/db/messages';
import {
  isSubscriptionId,
  SUBSCRIPTION_ID_MAX_LENGTH,
  SUBSCRIPTIONS_PER_CALL,
} from '../../src/db/sync-states';
import type { NewSubscription, SyncStateStore } from '../../src/db/sync-states';
import type { Message, MessageSummary } from '../../src/types/message';

export interface MirrorStores {
  syncStates: SyncStateStore;
  folders: FolderStore;
  messages: MessageStore;
  /** The id of an account that has no rows yet. On a database, this creates its account. */
  newAccount(): Promise<string>;
}

/** A text with what Postgres does not store, U+0000 and half of a surrogate pair, and a whole pair. */
const ODD_TEXT = 'zero \u0000, a high half \uD83D, a low half \uDE00, whole \u{1F600}';
const ODD_TEXT_AS_STORED = 'zero \uFFFD, a high half \uFFFD, a low half \uFFFD, whole \u{1F600}';

const START = Date.parse('2026-12-21T10:00:00.000Z');
const MINUTE = 60_000;
const DAY = 24 * 60 * MINUTE;

/** A moment, counted in milliseconds from the start of the test's clock. */
const at = (milliseconds: number): string => new Date(START + milliseconds).toISOString();

const instant = (time: string | null | undefined): number | null =>
  time === null || time === undefined ? null : Date.parse(time);

const folder = (id: string, changes: Partial<TreeFolder> = {}): TreeFolder => ({
  id,
  parentFolderId: 'root',
  displayName: `Folder ${id}`,
  isHidden: false,
  wellKnownName: null,
  synced: true,
  ...changes,
});

const message = (id: string, changes: Partial<Message> = {}): Message => ({
  id,
  conversationId: `conversation-of-${id}`,
  internetMessageId: `<${id}@example.com>`,
  parentFolderId: 'inbox',
  subject: `Subject of ${id}`,
  bodyPreview: 'Hello',
  body: { contentType: 'html', content: '<p>Hello</p>' },
  from: { name: 'Sam Rivera', address: 'sam@example.com' },
  sender: { name: 'Sam Rivera', address: 'sam@example.com' },
  toRecipients: [{ name: 'Some One', address: 'someone@example.com' }],
  ccRecipients: [],
  bccRecipients: [],
  replyTo: [],
  receivedDateTime: '2026-12-20T08:00:00Z',
  sentDateTime: '2026-12-20T07:59:58Z',
  lastModifiedDateTime: '2026-12-20T08:00:01Z',
  isRead: false,
  hasAttachments: false,
  importance: 'normal',
  inferenceClassification: 'focused',
  flagStatus: 'notFlagged',
  categories: [],
  webLink: `https://outlook.live.com/owa/?ItemID=${id}`,
  fetchedAt: at(0),
  ...changes,
});

export function describeMirrorStores(
  version: string,
  createStores: () => MirrorStores | Promise<MirrorStores>,
): void {
  describe(`the stores of the mirror, ${version}`, () => {
    let stores: MirrorStores;

    beforeEach(async () => {
      stores = await createStores();
    });

    const tree = (folders: TreeFolder[], changes: Partial<FolderTree> = {}): FolderTree => ({
      oldLink: null,
      newLink: 'https://graph.microsoft.com/v1.0/me/mailFolders/delta?$deltatoken=first',
      rootFolderId: 'root',
      folders,
      ...changes,
    });

    /** A fresh account with a sync state and this folder tree. */
    const accountWith = async (folders: TreeFolder[]): Promise<string> => {
      const accountId = await stores.newAccount();
      await stores.syncStates.create(accountId);
      if (!(await stores.folders.storeTree(accountId, tree(folders)))) {
        throw new Error('The folder tree was not stored.');
      }
      return accountId;
    };

    const idsIn = async (accountId: string, folderId: string): Promise<string[]> =>
      (await stores.messages.listFolder(accountId, folderId)).map((held) => held.id);

    describe('the sync state', () => {
      test('an account has none until mailbox setup starts', async () => {
        expect(await stores.syncStates.get(await stores.newAccount())).toBeNull();
      });

      test('a new one is empty', async () => {
        const accountId = await stores.newAccount();

        await stores.syncStates.create(accountId);

        expect(await stores.syncStates.get(accountId)).toEqual({
          rootFolderId: null,
          foldersDeltaLink: null,
          initialSyncedAt: null,
          catchUpRequestedAt: null,
          catchUpStartedAt: null,
          subscriptionId: null,
          subscriptionExpiresAt: null,
        });
      });

      test('creating it again leaves it as it is', async () => {
        const accountId = await stores.newAccount();
        await stores.syncStates.create(accountId);
        await stores.syncStates.completeMailboxSetup(accountId, at(1_000));

        await stores.syncStates.create(accountId);

        const state = await stores.syncStates.get(accountId);
        expect(instant(state?.initialSyncedAt)).toBe(instant(at(1_000)));
        expect(instant(state?.catchUpRequestedAt)).toBe(instant(at(1_000)));
      });

      test('completing mailbox setup sets its time and requests a catch-up', async () => {
        const accountId = await stores.newAccount();
        await stores.syncStates.create(accountId);

        await stores.syncStates.completeMailboxSetup(accountId, at(5_000));

        const state = await stores.syncStates.get(accountId);
        expect(instant(state?.initialSyncedAt)).toBe(instant(at(5_000)));
        expect(instant(state?.catchUpRequestedAt)).toBe(instant(at(5_000)));
        expect(state?.catchUpStartedAt).toBeNull();
      });

      test('a request for a catch-up carries the time of the latest request', async () => {
        const accountId = await stores.newAccount();
        await stores.syncStates.create(accountId);

        await stores.syncStates.requestCatchUp(accountId, at(1_000));
        await stores.syncStates.requestCatchUp(accountId, at(2_000));

        const state = await stores.syncStates.get(accountId);
        expect(instant(state?.catchUpRequestedAt)).toBe(instant(at(2_000)));
        expect(state?.initialSyncedAt).toBeNull();
      });

      test('a catch-up is claimed by one caller only', async () => {
        const accountId = await stores.newAccount();
        await stores.syncStates.create(accountId);

        expect(await stores.syncStates.claimCatchUp(accountId, at(1_000))).toBe(true);
        expect(await stores.syncStates.claimCatchUp(accountId, at(2_000))).toBe(false);

        const state = await stores.syncStates.get(accountId);
        expect(instant(state?.catchUpStartedAt)).toBe(instant(at(1_000)));
      });

      test('a claim can be taken over once it is more than 5 minutes old', async () => {
        const accountId = await stores.newAccount();
        await stores.syncStates.create(accountId);
        await stores.syncStates.claimCatchUp(accountId, at(0));

        expect(await stores.syncStates.claimCatchUp(accountId, at(5 * MINUTE))).toBe(false);
        expect(await stores.syncStates.claimCatchUp(accountId, at(5 * MINUTE + 1))).toBe(true);

        const state = await stores.syncStates.get(accountId);
        expect(instant(state?.catchUpStartedAt)).toBe(instant(at(5 * MINUTE + 1)));
      });

      test('a released claim can be taken again at once', async () => {
        const accountId = await stores.newAccount();
        await stores.syncStates.create(accountId);
        await stores.syncStates.claimCatchUp(accountId, at(1_000));

        await stores.syncStates.releaseCatchUp(accountId, at(1_000));

        expect((await stores.syncStates.get(accountId))?.catchUpStartedAt).toBeNull();
        expect(await stores.syncStates.claimCatchUp(accountId, at(1_001))).toBe(true);
      });

      test('a catch-up that was taken over does not release the newer claim', async () => {
        const accountId = await stores.newAccount();
        await stores.syncStates.create(accountId);
        await stores.syncStates.claimCatchUp(accountId, at(0));
        await stores.syncStates.claimCatchUp(accountId, at(6 * MINUTE));

        await stores.syncStates.releaseCatchUp(accountId, at(0));

        const state = await stores.syncStates.get(accountId);
        expect(instant(state?.catchUpStartedAt)).toBe(instant(at(6 * MINUTE)));
      });

      test('the request of a catch-up is cleared while it is still the remembered one', async () => {
        const accountId = await stores.newAccount();
        await stores.syncStates.create(accountId);
        await stores.syncStates.requestCatchUp(accountId, at(1_000));

        await stores.syncStates.clearCatchUpRequest(accountId, at(1_000));

        expect((await stores.syncStates.get(accountId))?.catchUpRequestedAt).toBeNull();
      });

      test('a request made after the remembered one stays', async () => {
        const accountId = await stores.newAccount();
        await stores.syncStates.create(accountId);
        await stores.syncStates.requestCatchUp(accountId, at(1_000));
        await stores.syncStates.requestCatchUp(accountId, at(3_000));

        await stores.syncStates.clearCatchUpRequest(accountId, at(1_000));

        const state = await stores.syncStates.get(accountId);
        expect(instant(state?.catchUpRequestedAt)).toBe(instant(at(3_000)));
      });

      test('nothing is written for an account that has no sync state', async () => {
        const accountId = await stores.newAccount();

        await stores.syncStates.requestCatchUp(accountId, at(0));
        await stores.syncStates.completeMailboxSetup(accountId, at(0));
        const claimed = await stores.syncStates.claimCatchUp(accountId, at(0));

        expect(claimed).toBe(false);
        expect(await stores.syncStates.get(accountId)).toBeNull();
      });

      test('a write to one account leaves the sync state of another as it was', async () => {
        const first = await stores.newAccount();
        const second = await stores.newAccount();
        await stores.syncStates.create(first);
        await stores.syncStates.create(second);

        await stores.syncStates.completeMailboxSetup(first, at(1_000));
        await stores.syncStates.claimCatchUp(first, at(2_000));

        expect(await stores.syncStates.get(second)).toEqual({
          rootFolderId: null,
          foldersDeltaLink: null,
          initialSyncedAt: null,
          catchUpRequestedAt: null,
          catchUpStartedAt: null,
          subscriptionId: null,
          subscriptionExpiresAt: null,
        });
        expect(await stores.syncStates.claimCatchUp(second, at(2_000))).toBe(true);
      });
    });

    describe('the subscription of an account', () => {
      const HASH = 'ab'.repeat(32);
      const OTHER_HASH = 'cd'.repeat(32);

      // Fresh ids every time: the column is unique, and a database may hold rows of another run.
      const subscription = (changes: Partial<NewSubscription> = {}): NewSubscription => ({
        subscriptionId: randomUUID(),
        expiresAt: at(6 * DAY),
        clientStateHash: HASH,
        replaces: [],
        now: at(0),
        ...changes,
      });

      /** A fresh account with a sync state: still in mailbox setup, or past it with nothing requested. */
      const account = async (stage: 'in setup' | 'set up'): Promise<string> => {
        const accountId = await stores.newAccount();
        await stores.syncStates.create(accountId);
        if (stage === 'set up') {
          await stores.syncStates.completeMailboxSetup(accountId, at(0));
          await stores.syncStates.clearCatchUpRequest(accountId, at(0));
        }
        return accountId;
      };

      test('a stored one is read with its id and its expiry', async () => {
        const accountId = await account('in setup');
        const stored = subscription();

        expect(await stores.syncStates.storeSubscription(accountId, stored)).toBe(true);

        const state = await stores.syncStates.get(accountId);
        expect(state?.subscriptionId).toBe(stored.subscriptionId);
        expect(instant(state?.subscriptionExpiresAt)).toBe(instant(stored.expiresAt));
      });

      test('during mailbox setup, storing one requests no catch-up', async () => {
        const accountId = await account('in setup');

        await stores.syncStates.storeSubscription(accountId, subscription({ now: at(5_000) }));

        const state = await stores.syncStates.get(accountId);
        expect(state?.catchUpRequestedAt).toBeNull();
        expect(state?.initialSyncedAt).toBeNull();
      });

      test('after mailbox setup, storing one requests a catch-up in the same write', async () => {
        const accountId = await account('set up');

        await stores.syncStates.storeSubscription(accountId, subscription({ now: at(5_000) }));

        const state = await stores.syncStates.get(accountId);
        expect(instant(state?.catchUpRequestedAt)).toBe(instant(at(5_000)));
        expect(instant(state?.initialSyncedAt)).toBe(instant(at(0)));
      });

      // A catch-up that runs at that moment has remembered the earlier request, and clears it when
      // it ends. The new one is about changes that it may have passed already, so it has to stay (5.10).
      test('after mailbox setup, storing one puts its own request in place of an earlier one', async () => {
        const accountId = await account('set up');
        await stores.syncStates.requestCatchUp(accountId, at(1_000));

        await stores.syncStates.storeSubscription(accountId, subscription({ now: at(5_000) }));
        await stores.syncStates.clearCatchUpRequest(accountId, at(1_000));

        const state = await stores.syncStates.get(accountId);
        expect(instant(state?.catchUpRequestedAt)).toBe(instant(at(5_000)));
      });

      test('one is not stored over another that the caller does not name as gone', async () => {
        const accountId = await account('set up');
        const first = subscription();
        await stores.syncStates.storeSubscription(accountId, first);
        await stores.syncStates.clearCatchUpRequest(accountId, first.now);

        const stored = await stores.syncStates.storeSubscription(
          accountId,
          subscription({ replaces: [randomUUID()], clientStateHash: OTHER_HASH, now: at(9_000) }),
        );

        expect(stored).toBe(false);
        const state = await stores.syncStates.get(accountId);
        expect(state?.subscriptionId).toBe(first.subscriptionId);
        expect(instant(state?.subscriptionExpiresAt)).toBe(instant(first.expiresAt));
        // The write that was refused has requested nothing either.
        expect(state?.catchUpRequestedAt).toBeNull();
        expect(await stores.syncStates.findSubscriptions([first.subscriptionId])).toEqual([
          { subscriptionId: first.subscriptionId, accountId, clientStateHash: HASH },
        ]);
      });

      test('one is stored over another that the caller names as gone', async () => {
        const accountId = await account('in setup');
        const first = subscription();
        await stores.syncStates.storeSubscription(accountId, first);
        const second = subscription({
          replaces: [randomUUID(), first.subscriptionId],
          expiresAt: at(7 * DAY),
          clientStateHash: OTHER_HASH,
        });

        expect(await stores.syncStates.storeSubscription(accountId, second)).toBe(true);

        const state = await stores.syncStates.get(accountId);
        expect(state?.subscriptionId).toBe(second.subscriptionId);
        expect(instant(state?.subscriptionExpiresAt)).toBe(instant(second.expiresAt));
        expect(
          await stores.syncStates.findSubscriptions([first.subscriptionId, second.subscriptionId]),
        ).toEqual([
          { subscriptionId: second.subscriptionId, accountId, clientStateHash: OTHER_HASH },
        ]);
      });

      test.each(['in setup', 'set up'] as const)(
        'one is stored for an account that holds none, also when the caller names another as gone (%s)',
        async (stage) => {
          const accountId = await account(stage);
          const stored = subscription({ replaces: [randomUUID()] });

          expect(await stores.syncStates.storeSubscription(accountId, stored)).toBe(true);

          expect((await stores.syncStates.get(accountId))?.subscriptionId).toBe(
            stored.subscriptionId,
          );
        },
      );

      test('a subscription named as gone under an id that no subscription can have is passed over', async () => {
        // Graph lists the subscriptions that a creation replaces (5.4), and the engine passes
        // their ids on as they came. One that has not the form of an id stands for nothing: no
        // account can hold it. What it would mean in the filter of a query is never put to the
        // test.
        const odd = [
          'a,b),subscription_id.not.is.null,or(x.eq.1',
          '',
          'x'.repeat(SUBSCRIPTION_ID_MAX_LENGTH + 1),
        ];
        const without = await account('in setup');
        const withOne = await account('in setup');
        const held = subscription();
        await stores.syncStates.storeSubscription(withOne, held);

        // An account that holds none takes the new one, as with any other list.
        const fresh = subscription({ replaces: odd });
        expect(await stores.syncStates.storeSubscription(without, fresh)).toBe(true);
        expect((await stores.syncStates.get(without))?.subscriptionId).toBe(fresh.subscriptionId);

        // An account that holds another one keeps it.
        const refused = subscription({ replaces: odd, clientStateHash: OTHER_HASH });
        expect(await stores.syncStates.storeSubscription(withOne, refused)).toBe(false);
        expect((await stores.syncStates.get(withOne))?.subscriptionId).toBe(held.subscriptionId);

        // And the ids beside it in the list count as ever.
        const next = subscription({ replaces: [...odd, held.subscriptionId] });
        expect(await stores.syncStates.storeSubscription(withOne, next)).toBe(true);
        expect((await stores.syncStates.get(withOne))?.subscriptionId).toBe(next.subscriptionId);
      });

      test('each subscription is found with its account and the hash of its clientState', async () => {
        const first = await account('in setup');
        const second = await account('set up');
        const ofFirst = subscription();
        const ofSecond = subscription({ clientStateHash: OTHER_HASH });
        await stores.syncStates.storeSubscription(first, ofFirst);
        await stores.syncStates.storeSubscription(second, ofSecond);

        const found = await stores.syncStates.findSubscriptions([
          ofSecond.subscriptionId,
          randomUUID(),
          ofFirst.subscriptionId,
        ]);

        expect(found).toHaveLength(2);
        expect(found).toEqual(
          expect.arrayContaining([
            { subscriptionId: ofFirst.subscriptionId, accountId: first, clientStateHash: HASH },
            {
              subscriptionId: ofSecond.subscriptionId,
              accountId: second,
              clientStateHash: OTHER_HASH,
            },
          ]),
        );
      });

      test('a subscription that was not asked for is not among those found', async () => {
        const first = await account('in setup');
        const second = await account('set up');
        const ofFirst = subscription();
        const ofSecond = subscription({ clientStateHash: OTHER_HASH });
        await stores.syncStates.storeSubscription(first, ofFirst);
        await stores.syncStates.storeSubscription(second, ofSecond);

        expect(await stores.syncStates.findSubscriptions([ofSecond.subscriptionId])).toEqual([
          {
            subscriptionId: ofSecond.subscriptionId,
            accountId: second,
            clientStateHash: OTHER_HASH,
          },
        ]);
      });

      test('nothing is found for an id that no account holds, or for no ids', async () => {
        // An account without a subscription is no match for any id.
        await account('in setup');

        expect(await stores.syncStates.findSubscriptions([randomUUID(), 'null', 'x'])).toEqual([]);
        expect(await stores.syncStates.findSubscriptions([])).toEqual([]);
      });

      test('one call looks for at most 100 subscriptions', async () => {
        const accountId = await account('in setup');
        const stored = subscription();
        await stores.syncStates.storeSubscription(accountId, stored);
        const others = Array.from({ length: SUBSCRIPTIONS_PER_CALL - 1 }, () => randomUUID());

        expect(
          await stores.syncStates.findSubscriptions([...others, stored.subscriptionId]),
        ).toHaveLength(1);
        await expect(
          stores.syncStates.findSubscriptions([...others, stored.subscriptionId, randomUUID()]),
        ).rejects.toThrow();
      });

      test('an id is letters, digits and hyphens: any other is neither looked for nor stored', async () => {
        const accountId = await account('in setup');
        const held = subscription();
        await stores.syncStates.storeSubscription(accountId, held);
        // What such a character means to a database client, or to the address of a query, is
        // never put to the test: the id does not get that far.
        const odd = [
          'a,b',
          'a"b',
          'a\\b',
          '(a)',
          "a'b",
          'a%b',
          'a*b',
          'a b',
          'a:b',
          'a.b',
          'a_b',
          'a/b',
          'ä',
          '✓',
          'a\u0000b',
          'a\nb',
          `${held.subscriptionId} `,
          `${held.subscriptionId}","${held.subscriptionId}`,
        ];

        for (const id of odd) {
          expect(isSubscriptionId(id)).toBe(false);
          await expect(stores.syncStates.findSubscriptions([id])).rejects.toThrow();
          await expect(
            stores.syncStates.findSubscriptions([held.subscriptionId, id]),
          ).rejects.toThrow();
          await expect(
            stores.syncStates.storeSubscription(
              accountId,
              subscription({ subscriptionId: id, replaces: [held.subscriptionId] }),
            ),
          ).rejects.toThrow();
        }

        // What the account held is still there.
        expect((await stores.syncStates.get(accountId))?.subscriptionId).toBe(held.subscriptionId);
        // An id as Graph gives it, in either case of its letters, is an id.
        expect(isSubscriptionId(held.subscriptionId)).toBe(true);
        expect(isSubscriptionId(held.subscriptionId.toUpperCase())).toBe(true);
      });

      test('an id has at most 64 characters: a longer one is neither looked for nor stored', async () => {
        // One hundred ids of this length still fit into the address of one query (6.7).
        expect(SUBSCRIPTION_ID_MAX_LENGTH).toBe(64);
        const accountId = await account('in setup');
        const longest = subscription({ subscriptionId: 'x'.repeat(SUBSCRIPTION_ID_MAX_LENGTH) });
        const tooLong = `${longest.subscriptionId}x`;

        await expect(
          stores.syncStates.storeSubscription(accountId, subscription({ subscriptionId: tooLong })),
        ).rejects.toThrow();
        expect((await stores.syncStates.get(accountId))?.subscriptionId).toBeNull();
        await expect(stores.syncStates.findSubscriptions([tooLong])).rejects.toThrow();

        expect(await stores.syncStates.storeSubscription(accountId, longest)).toBe(true);
        // A full call of ids of the longest length.
        const others = Array.from({ length: SUBSCRIPTIONS_PER_CALL - 1 }, (_, at) =>
          String(at).padStart(SUBSCRIPTION_ID_MAX_LENGTH, 'y'),
        );
        expect(
          await stores.syncStates.findSubscriptions([...others, longest.subscriptionId]),
        ).toEqual([
          {
            subscriptionId: longest.subscriptionId,
            accountId,
            clientStateHash: longest.clientStateHash,
          },
        ]);
      });

      test('a subscription without an id is neither looked for nor stored', async () => {
        const accountId = await account('in setup');

        expect(isSubscriptionId('')).toBe(false);
        await expect(
          stores.syncStates.storeSubscription(accountId, subscription({ subscriptionId: '' })),
        ).rejects.toThrow();
        expect((await stores.syncStates.get(accountId))?.subscriptionId).toBeNull();
        await expect(stores.syncStates.findSubscriptions([''])).rejects.toThrow();
      });

      test('the expiry of a renewal is stored, and requests no catch-up', async () => {
        const accountId = await account('set up');
        const stored = subscription();
        await stores.syncStates.storeSubscription(accountId, stored);
        await stores.syncStates.clearCatchUpRequest(accountId, stored.now);

        await stores.syncStates.storeSubscriptionExpiry(
          accountId,
          stored.subscriptionId,
          at(9 * DAY),
        );

        const state = await stores.syncStates.get(accountId);
        expect(state?.subscriptionId).toBe(stored.subscriptionId);
        expect(instant(state?.subscriptionExpiresAt)).toBe(instant(at(9 * DAY)));
        expect(state?.catchUpRequestedAt).toBeNull();
        expect(await stores.syncStates.findSubscriptions([stored.subscriptionId])).toEqual([
          { subscriptionId: stored.subscriptionId, accountId, clientStateHash: HASH },
        ]);
      });

      test('the expiry of a subscription the account no longer holds is not stored', async () => {
        const accountId = await account('in setup');
        const stored = subscription();
        await stores.syncStates.storeSubscription(accountId, stored);

        await stores.syncStates.storeSubscriptionExpiry(accountId, randomUUID(), at(9 * DAY));

        const state = await stores.syncStates.get(accountId);
        expect(state?.subscriptionId).toBe(stored.subscriptionId);
        expect(instant(state?.subscriptionExpiresAt)).toBe(instant(stored.expiresAt));
      });

      test('clearing takes the subscription away, and nothing else', async () => {
        const accountId = await account('set up');
        const stored = subscription({ now: at(3_000) });
        await stores.syncStates.storeSubscription(accountId, stored);

        await stores.syncStates.clearSubscription(accountId, stored.subscriptionId);

        const state = await stores.syncStates.get(accountId);
        expect(state?.subscriptionId).toBeNull();
        expect(state?.subscriptionExpiresAt).toBeNull();
        expect(await stores.syncStates.findSubscriptions([stored.subscriptionId])).toEqual([]);
        expect(instant(state?.initialSyncedAt)).toBe(instant(at(0)));
        expect(instant(state?.catchUpRequestedAt)).toBe(instant(at(3_000)));
      });

      test('clearing a subscription the account no longer holds changes nothing', async () => {
        const accountId = await account('in setup');
        const stored = subscription();
        await stores.syncStates.storeSubscription(accountId, stored);

        await stores.syncStates.clearSubscription(accountId, randomUUID());

        const state = await stores.syncStates.get(accountId);
        expect(state?.subscriptionId).toBe(stored.subscriptionId);
        expect(instant(state?.subscriptionExpiresAt)).toBe(instant(stored.expiresAt));
      });

      test('after a clearing, a new one is stored without naming the old one', async () => {
        const accountId = await account('in setup');
        const first = subscription();
        await stores.syncStates.storeSubscription(accountId, first);
        await stores.syncStates.clearSubscription(accountId, first.subscriptionId);
        const second = subscription({ clientStateHash: OTHER_HASH });

        expect(await stores.syncStates.storeSubscription(accountId, second)).toBe(true);

        expect((await stores.syncStates.get(accountId))?.subscriptionId).toBe(
          second.subscriptionId,
        );
      });

      test('clearing or renewing under an id that no subscription can have changes nothing', async () => {
        const accountId = await account('in setup');
        const held = subscription();
        await stores.syncStates.storeSubscription(accountId, held);
        // An id as Graph might list it (5.4): it is compared as text, and is no part of a filter.
        const odd = 'a,b),subscription_id.not.is.null,or(x.eq.1';

        await stores.syncStates.clearSubscription(accountId, odd);
        await stores.syncStates.storeSubscriptionExpiry(accountId, odd, at(9 * DAY));

        const state = await stores.syncStates.get(accountId);
        expect(state?.subscriptionId).toBe(held.subscriptionId);
        expect(instant(state?.subscriptionExpiresAt)).toBe(instant(held.expiresAt));
      });

      test('nothing is written for an account that has no sync state', async () => {
        const accountId = await stores.newAccount();
        const stored = subscription();

        expect(await stores.syncStates.storeSubscription(accountId, stored)).toBe(false);
        await stores.syncStates.storeSubscriptionExpiry(accountId, stored.subscriptionId, at(DAY));
        await stores.syncStates.clearSubscription(accountId, stored.subscriptionId);

        expect(await stores.syncStates.get(accountId)).toBeNull();
        expect(await stores.syncStates.findSubscriptions([stored.subscriptionId])).toEqual([]);
      });

      test('one account neither renews nor clears the subscription of another', async () => {
        const first = await account('in setup');
        const second = await account('in setup');
        const ofFirst = subscription();
        await stores.syncStates.storeSubscription(first, ofFirst);

        await stores.syncStates.storeSubscriptionExpiry(second, ofFirst.subscriptionId, at(9 * DAY));
        await stores.syncStates.clearSubscription(second, ofFirst.subscriptionId);

        const state = await stores.syncStates.get(first);
        expect(state?.subscriptionId).toBe(ofFirst.subscriptionId);
        expect(instant(state?.subscriptionExpiresAt)).toBe(instant(ofFirst.expiresAt));
        expect((await stores.syncStates.get(second))?.subscriptionId).toBeNull();
      });

      test('no two accounts hold the same subscription', async () => {
        const first = await account('in setup');
        const second = await account('in setup');
        const shared = subscription();
        await stores.syncStates.storeSubscription(first, shared);

        await expect(stores.syncStates.storeSubscription(second, { ...shared })).rejects.toThrow(
          'Another account holds this subscription already.',
        );

        expect((await stores.syncStates.get(second))?.subscriptionId).toBeNull();
        expect(await stores.syncStates.findSubscriptions([shared.subscriptionId])).toEqual([
          { subscriptionId: shared.subscriptionId, accountId: first, clientStateHash: HASH },
        ]);
      });
    });

    describe('the folders', () => {
      test('an account has none at first', async () => {
        const accountId = await stores.newAccount();
        await stores.syncStates.create(accountId);

        expect(await stores.folders.list(accountId)).toEqual([]);
        expect(await stores.folders.get(accountId, 'inbox')).toBeNull();
      });

      test('a tree is stored whole, with the root and the link of its round', async () => {
        const accountId = await stores.newAccount();
        await stores.syncStates.create(accountId);

        const stored = await stores.folders.storeTree(
          accountId,
          tree([
            folder('inbox', { displayName: 'Inbox', wellKnownName: 'inbox' }),
            folder('drafts', { displayName: 'Drafts', wellKnownName: 'drafts', synced: false }),
            folder('below', { displayName: 'Receipts', parentFolderId: 'inbox' }),
            folder('hidden', { isHidden: true, synced: false }),
          ]),
        );

        expect(stored).toBe(true);
        // Ordered by id, the way JavaScript orders text (6.7).
        expect(await stores.folders.list(accountId)).toEqual([
          {
            id: 'below',
            parentFolderId: 'inbox',
            displayName: 'Receipts',
            isHidden: false,
            wellKnownName: null,
            synced: true,
            syncedFrom: null,
            deltaLink: null,
            initialSyncedAt: null,
            lastDeltaAt: null,
          },
          {
            id: 'drafts',
            parentFolderId: 'root',
            displayName: 'Drafts',
            isHidden: false,
            wellKnownName: 'drafts',
            synced: false,
            syncedFrom: null,
            deltaLink: null,
            initialSyncedAt: null,
            lastDeltaAt: null,
          },
          {
            id: 'hidden',
            parentFolderId: 'root',
            displayName: 'Folder hidden',
            isHidden: true,
            wellKnownName: null,
            synced: false,
            syncedFrom: null,
            deltaLink: null,
            initialSyncedAt: null,
            lastDeltaAt: null,
          },
          {
            id: 'inbox',
            parentFolderId: 'root',
            displayName: 'Inbox',
            isHidden: false,
            wellKnownName: 'inbox',
            synced: true,
            syncedFrom: null,
            deltaLink: null,
            initialSyncedAt: null,
            lastDeltaAt: null,
          },
        ]);
        expect(await stores.syncStates.get(accountId)).toMatchObject({
          rootFolderId: 'root',
          foldersDeltaLink:
            'https://graph.microsoft.com/v1.0/me/mailFolders/delta?$deltatoken=first',
        });
      });

      test('one folder is read by its id', async () => {
        const accountId = await accountWith([folder('inbox', { wellKnownName: 'inbox' })]);

        expect(await stores.folders.get(accountId, 'inbox')).toMatchObject({
          id: 'inbox',
          wellKnownName: 'inbox',
          synced: true,
        });
        expect(await stores.folders.get(accountId, 'INBOX')).toBeNull();
      });

      test('a folder whose name holds what a database cannot store is stored with U+FFFD there', async () => {
        const accountId = await accountWith([folder('odd', { displayName: ODD_TEXT }), folder('inbox')]);

        const held = await stores.folders.list(accountId);
        expect(held.map((one) => one.displayName)).toEqual(['Folder inbox', ODD_TEXT_AS_STORED]);
      });

      test('a tree from a round that another round has overtaken is not stored', async () => {
        const accountId = await accountWith([folder('inbox')]);

        // This round read the state before the first tree was stored.
        const stored = await stores.folders.storeTree(
          accountId,
          tree([folder('inbox', { displayName: 'Overtaken' }), folder('late')], {
            oldLink: null,
            newLink: 'link-of-the-overtaken-round',
            rootFolderId: 'another-root',
          }),
        );

        expect(stored).toBe(false);
        expect((await stores.folders.list(accountId)).map((held) => held.displayName)).toEqual([
          'Folder inbox',
        ]);
        expect(await stores.syncStates.get(accountId)).toMatchObject({
          rootFolderId: 'root',
          foldersDeltaLink:
            'https://graph.microsoft.com/v1.0/me/mailFolders/delta?$deltatoken=first',
        });
      });

      test('a tree is not stored for an account that has no sync state', async () => {
        const accountId = await stores.newAccount();

        expect(await stores.folders.storeTree(accountId, tree([folder('inbox')]))).toBe(false);
        expect(await stores.folders.list(accountId)).toEqual([]);
      });

      test('the next tree replaces the stored one', async () => {
        const accountId = await accountWith([folder('inbox'), folder('old'), folder('moved')]);
        await stores.messages.upsert(accountId, [message('in-old', { parentFolderId: 'old' })]);

        const stored = await stores.folders.storeTree(
          accountId,
          tree(
            [
              folder('inbox', { displayName: 'Renamed' }),
              folder('moved', { parentFolderId: 'inbox' }),
              folder('new'),
            ],
            {
              oldLink: 'https://graph.microsoft.com/v1.0/me/mailFolders/delta?$deltatoken=first',
              newLink: 'link-2',
              rootFolderId: 'root-2',
            },
          ),
        );

        expect(stored).toBe(true);
        const held = await stores.folders.list(accountId);
        expect(held.map((one) => [one.id, one.parentFolderId, one.displayName])).toEqual([
          ['inbox', 'root', 'Renamed'],
          ['moved', 'inbox', 'Folder moved'],
          ['new', 'root', 'Folder new'],
        ]);
        expect(await stores.messages.holds(accountId, 'in-old')).toBe(false);
        expect(await stores.syncStates.get(accountId)).toMatchObject({
          rootFolderId: 'root-2',
          foldersDeltaLink: 'link-2',
        });
      });

      test('a folder that stays synced keeps what its setup stored, and its messages', async () => {
        const accountId = await accountWith([folder('inbox')]);
        await stores.folders.beginSetup(accountId, 'inbox', { syncedFrom: '2026-12-01T00:00:00Z' });
        await stores.folders.completeSetup(accountId, 'inbox', {
          syncedFrom: '2026-12-01T00:00:00Z',
          deltaLink: 'delta-link-of-the-inbox',
          now: at(2_000),
        });
        await stores.folders.storeDeltaLink(accountId, 'inbox', {
          previousLink: 'delta-link-of-the-inbox',
          deltaLink: 'second-delta-link-of-the-inbox',
          now: at(3_000),
        });
        await stores.messages.upsert(accountId, [message('kept')]);

        await stores.folders.storeTree(
          accountId,
          tree([folder('inbox', { displayName: 'Renamed' })], {
            oldLink: 'https://graph.microsoft.com/v1.0/me/mailFolders/delta?$deltatoken=first',
            newLink: 'link-2',
          }),
        );

        const inbox = await stores.folders.get(accountId, 'inbox');
        expect(inbox).toMatchObject({
          displayName: 'Renamed',
          synced: true,
          deltaLink: 'second-delta-link-of-the-inbox',
        });
        expect(instant(inbox?.syncedFrom)).toBe(Date.parse('2026-12-01T00:00:00Z'));
        expect(instant(inbox?.initialSyncedAt)).toBe(instant(at(2_000)));
        expect(instant(inbox?.lastDeltaAt)).toBe(instant(at(3_000)));
        expect(await idsIn(accountId, 'inbox')).toEqual(['kept']);
      });

      test('a folder that is no longer synced loses its messages and what its setup stored', async () => {
        const accountId = await accountWith([folder('inbox'), folder('projects')]);
        await stores.folders.beginSetup(accountId, 'projects', { syncedFrom: '2026-12-01T00:00:00Z' });
        await stores.folders.completeSetup(accountId, 'projects', {
          syncedFrom: '2026-12-01T00:00:00Z',
          deltaLink: 'delta-link-of-projects',
          now: at(2_000),
        });
        await stores.folders.storeDeltaLink(accountId, 'projects', {
          previousLink: 'delta-link-of-projects',
          deltaLink: 'second-delta-link-of-projects',
          now: at(3_000),
        });
        await stores.messages.upsert(accountId, [
          message('in-projects', { parentFolderId: 'projects' }),
          message('in-inbox'),
        ]);

        await stores.folders.storeTree(
          accountId,
          tree([folder('inbox'), folder('projects', { parentFolderId: 'trash', synced: false })], {
            oldLink: 'https://graph.microsoft.com/v1.0/me/mailFolders/delta?$deltatoken=first',
            newLink: 'link-2',
          }),
        );

        expect(await stores.folders.get(accountId, 'projects')).toEqual({
          id: 'projects',
          parentFolderId: 'trash',
          displayName: 'Folder projects',
          isHidden: false,
          wellKnownName: null,
          synced: false,
          syncedFrom: null,
          deltaLink: null,
          initialSyncedAt: null,
          lastDeltaAt: null,
        });
        expect(await stores.messages.holds(accountId, 'in-projects')).toBe(false);
        expect(await stores.messages.holds(accountId, 'in-inbox')).toBe(true);
      });

      test('a setup gives a folder its window while the folder is not set up', async () => {
        const accountId = await accountWith([folder('inbox')]);

        const first = await stores.folders.beginSetup(accountId, 'inbox', { syncedFrom: '2026-12-01T00:00:00Z' });
        const second = await stores.folders.beginSetup(accountId, 'inbox', { syncedFrom: '2026-12-02T00:00:00Z' });

        expect([first, second]).toEqual([true, true]);
        const inbox = await stores.folders.get(accountId, 'inbox');
        expect(instant(inbox?.syncedFrom)).toBe(Date.parse('2026-12-02T00:00:00Z'));
        expect(inbox?.initialSyncedAt).toBeNull();
      });

      test('a folder that is set up keeps its window', async () => {
        const accountId = await accountWith([folder('inbox')]);
        const setup = { syncedFrom: '2026-12-01T00:00:00Z', now: at(1_000) };
        await stores.folders.beginSetup(accountId, 'inbox', setup);
        await stores.folders.completeSetup(accountId, 'inbox', {
          ...setup,
          deltaLink: 'delta-link',
        });

        const began = await stores.folders.beginSetup(accountId, 'inbox', { syncedFrom: '2026-12-09T00:00:00Z' });

        expect(began).toBe(false);
        const inbox = await stores.folders.get(accountId, 'inbox');
        expect(instant(inbox?.syncedFrom)).toBe(Date.parse('2026-12-01T00:00:00Z'));
      });

      test('no setup begins for a folder that is not synced, or that is unknown', async () => {
        const accountId = await accountWith([folder('drafts', { synced: false })]);
        const setup = { syncedFrom: '2026-12-01T00:00:00Z', now: at(1_000) };

        expect(await stores.folders.beginSetup(accountId, 'drafts', setup)).toBe(false);
        expect(await stores.folders.beginSetup(accountId, 'unknown', setup)).toBe(false);
        expect((await stores.folders.get(accountId, 'drafts'))?.syncedFrom).toBeNull();
      });

      test('a setup is completed with its delta link while the folder still has its window', async () => {
        const accountId = await accountWith([folder('inbox')]);
        await stores.folders.beginSetup(accountId, 'inbox', { syncedFrom: '2026-12-01T00:00:00Z' });

        const completed = await stores.folders.completeSetup(accountId, 'inbox', {
          // Another spelling of the same moment.
          syncedFrom: '2026-12-01T00:00:00.000Z',
          deltaLink: "https://graph.microsoft.com/v1.0/me/mailFolders('inbox')/messages/delta?$deltatoken=a_B-c%3d",
          now: at(2_000),
        });

        expect(completed).toBe(true);
        const inbox = await stores.folders.get(accountId, 'inbox');
        expect(inbox?.deltaLink).toBe(
          "https://graph.microsoft.com/v1.0/me/mailFolders('inbox')/messages/delta?$deltatoken=a_B-c%3d",
        );
        expect(instant(inbox?.initialSyncedAt)).toBe(instant(at(2_000)));
        expect(inbox?.lastDeltaAt).toBeNull();
      });

      test('a setup whose window another setup has replaced is not completed', async () => {
        const accountId = await accountWith([folder('inbox')]);
        await stores.folders.beginSetup(accountId, 'inbox', { syncedFrom: '2026-12-01T00:00:00Z' });
        await stores.folders.beginSetup(accountId, 'inbox', { syncedFrom: '2026-12-02T00:00:00Z' });

        const completed = await stores.folders.completeSetup(accountId, 'inbox', {
          syncedFrom: '2026-12-01T00:00:00Z',
          deltaLink: 'delta-link-of-the-first-setup',
          now: at(2_000),
        });

        expect(completed).toBe(false);
        expect(await stores.folders.get(accountId, 'inbox')).toMatchObject({
          deltaLink: null,
          initialSyncedAt: null,
        });
      });

      test('a setup is not completed for a folder that has stopped being synced', async () => {
        const accountId = await accountWith([folder('projects')]);
        await stores.folders.beginSetup(accountId, 'projects', { syncedFrom: '2026-12-01T00:00:00Z' });
        await stores.folders.storeTree(
          accountId,
          tree([folder('projects', { synced: false })], {
            oldLink: 'https://graph.microsoft.com/v1.0/me/mailFolders/delta?$deltatoken=first',
            newLink: 'link-2',
          }),
        );

        const completed = await stores.folders.completeSetup(accountId, 'projects', {
          syncedFrom: '2026-12-01T00:00:00Z',
          deltaLink: 'delta-link',
          now: at(2_000),
        });

        expect(completed).toBe(false);
        expect(await stores.folders.get(accountId, 'projects')).toMatchObject({
          deltaLink: null,
          initialSyncedAt: null,
        });
      });

      test('a setup is not completed for a folder that is not synced, although it has the window', async () => {
        const accountId = await accountWith([folder('projects', { synced: false })]);
        // The replacement of a folder's messages gives the folder its window, synced or not (6.8).
        await stores.messages.replaceFolder(accountId, 'projects', {
          syncedFrom: '2026-12-01T00:00:00Z',
          messages: [],
        });

        const completed = await stores.folders.completeSetup(accountId, 'projects', {
          syncedFrom: '2026-12-01T00:00:00Z',
          deltaLink: 'delta-link',
          now: at(2_000),
        });

        expect(completed).toBe(false);
        expect(await stores.folders.get(accountId, 'projects')).toMatchObject({
          deltaLink: null,
          initialSyncedAt: null,
        });
      });

      test('a delta round stores its link in place of the one it started from', async () => {
        const accountId = await accountWith([folder('inbox')]);
        const setup = { syncedFrom: '2026-12-01T00:00:00Z', now: at(1_000) };
        await stores.folders.beginSetup(accountId, 'inbox', setup);
        await stores.folders.completeSetup(accountId, 'inbox', { ...setup, deltaLink: 'link-a' });

        const stored = await stores.folders.storeDeltaLink(accountId, 'inbox', {
          previousLink: 'link-a',
          deltaLink: 'link-b',
          now: at(9_000),
        });

        expect(stored).toBe(true);
        const inbox = await stores.folders.get(accountId, 'inbox');
        expect(inbox?.deltaLink).toBe('link-b');
        expect(instant(inbox?.lastDeltaAt)).toBe(instant(at(9_000)));
        expect(instant(inbox?.initialSyncedAt)).toBe(instant(at(1_000)));
      });

      test('a delta round does not replace a link it did not start from', async () => {
        const accountId = await accountWith([folder('inbox')]);
        const setup = { syncedFrom: '2026-12-01T00:00:00Z', now: at(1_000) };
        await stores.folders.beginSetup(accountId, 'inbox', setup);
        await stores.folders.completeSetup(accountId, 'inbox', { ...setup, deltaLink: 'link-b' });

        const stored = await stores.folders.storeDeltaLink(accountId, 'inbox', {
          previousLink: 'link-a',
          deltaLink: 'link-c',
          now: at(9_000),
        });

        expect(stored).toBe(false);
        expect(await stores.folders.get(accountId, 'inbox')).toMatchObject({
          deltaLink: 'link-b',
          lastDeltaAt: null,
        });
      });

      test('a removed folder takes its messages with it', async () => {
        const accountId = await accountWith([folder('inbox'), folder('projects')]);
        await stores.messages.upsert(accountId, [
          message('in-projects', { parentFolderId: 'projects' }),
          message('in-inbox'),
        ]);

        await stores.folders.remove(accountId, 'projects');
        await stores.folders.remove(accountId, 'unknown');

        expect((await stores.folders.list(accountId)).map((held) => held.id)).toEqual(['inbox']);
        expect(await stores.messages.holds(accountId, 'in-projects')).toBe(false);
        expect(await stores.messages.holds(accountId, 'in-inbox')).toBe(true);
      });

      test('more than 1,000 folders, and more than 1,000 messages of a folder, are listed whole (6.7)', async () => {
        const many = Array.from(
          { length: 1_001 },
          (_, index) => `id-${String(index).padStart(4, '0')}`,
        );
        const accountId = await accountWith([folder('inbox'), ...many.map((id) => folder(id))]);
        for (let from = 0; from < many.length; from += 50) {
          await stores.messages.upsert(
            accountId,
            many.slice(from, from + 50).map((id) => message(id)),
          );
        }

        expect((await stores.folders.list(accountId)).map((held) => held.id)).toEqual([
          ...many,
          'inbox',
        ]);
        expect(await idsIn(accountId, 'inbox')).toEqual(many);
      });

      test('the folders of one account are not those of another', async () => {
        const first = await accountWith([folder('inbox', { displayName: 'First' })]);
        const second = await accountWith([folder('inbox', { displayName: 'Second' })]);
        const setup = { syncedFrom: '2026-12-01T00:00:00Z', now: at(1_000) };

        await stores.folders.beginSetup(first, 'inbox', setup);
        await stores.folders.completeSetup(first, 'inbox', { ...setup, deltaLink: 'link-a' });
        await stores.folders.storeTree(
          first,
          tree([folder('archive')], {
            oldLink: 'https://graph.microsoft.com/v1.0/me/mailFolders/delta?$deltatoken=first',
            newLink: 'link-2',
          }),
        );
        await stores.folders.remove(first, 'archive');

        expect(await stores.folders.list(first)).toEqual([]);
        expect(await stores.folders.list(second)).toEqual([
          {
            id: 'inbox',
            parentFolderId: 'root',
            displayName: 'Second',
            isHidden: false,
            wellKnownName: null,
            synced: true,
            syncedFrom: null,
            deltaLink: null,
            initialSyncedAt: null,
            lastDeltaAt: null,
          },
        ]);
      });
    });

    describe('the messages', () => {
      test('messages of a synced folder are stored', async () => {
        const accountId = await accountWith([folder('inbox'), folder('archive')]);

        await stores.messages.upsert(accountId, [
          message('b', { isRead: true, lastModifiedDateTime: '2026-12-20T09:00:00Z' }),
          message('a'),
          message('c', { parentFolderId: 'archive' }),
        ]);

        const inbox = await stores.messages.listFolder(accountId, 'inbox');
        expect(inbox.map((held) => [held.id, held.isRead])).toEqual([
          ['a', false],
          ['b', true],
        ]);
        expect(inbox.map((held) => instant(held.lastModifiedDateTime))).toEqual([
          Date.parse('2026-12-20T08:00:01Z'),
          Date.parse('2026-12-20T09:00:00Z'),
        ]);
        expect(await idsIn(accountId, 'archive')).toEqual(['c']);
        expect(await stores.messages.holds(accountId, 'a')).toBe(true);
        expect(await stores.messages.holds(accountId, 'unknown')).toBe(false);
      });

      // One such message would otherwise keep the other messages of its call from being stored, each
      // time the sync comes to it.
      test('a message that holds what a database cannot store is stored with U+FFFD there', async () => {
        const accountId = await accountWith([folder('inbox')]);
        const holding = (text: string): Partial<Message> => ({
          conversationId: text,
          internetMessageId: text,
          subject: text,
          bodyPreview: text,
          body: { contentType: 'text', content: text },
          from: { name: text, address: text },
          sender: { name: text, address: text },
          toRecipients: [{ name: text, address: text }],
          ccRecipients: [{ name: null, address: text }],
          bccRecipients: [{ name: text, address: text }],
          replyTo: [{ name: text, address: text }],
          categories: ['plain', text],
          webLink: text,
        });

        await stores.messages.upsert(accountId, [message('odd', holding(ODD_TEXT)), message('plain')]);

        expect(await stores.messages.get(accountId, 'odd')).toMatchObject(holding(ODD_TEXT_AS_STORED));
        expect(await stores.messages.holds(accountId, 'plain')).toBe(true);
      });

      test('a message is not stored when its folder is unknown or not synced', async () => {
        const accountId = await accountWith([folder('drafts', { synced: false })]);

        await stores.messages.upsert(accountId, [
          message('in-drafts', { parentFolderId: 'drafts' }),
          message('in-nowhere', { parentFolderId: 'unknown' }),
        ]);

        expect(await stores.messages.holds(accountId, 'in-drafts')).toBe(false);
        expect(await stores.messages.holds(accountId, 'in-nowhere')).toBe(false);
      });

      test('of two copies the later one stays, when it is written last', async () => {
        const accountId = await accountWith([folder('inbox')]);

        await stores.messages.upsert(accountId, [message('m', { fetchedAt: at(1_000) })]);
        await stores.messages.upsert(accountId, [
          message('m', { isRead: true, fetchedAt: at(2_000) }),
        ]);

        expect(await stores.messages.listFolder(accountId, 'inbox')).toMatchObject([
          { id: 'm', isRead: true },
        ]);
      });

      test('of two copies the later one stays, when it is written first', async () => {
        const accountId = await accountWith([folder('inbox')]);

        await stores.messages.upsert(accountId, [
          message('m', { isRead: true, fetchedAt: at(2_000) }),
        ]);
        await stores.messages.upsert(accountId, [message('m', { fetchedAt: at(1_000) })]);

        expect(await stores.messages.listFolder(accountId, 'inbox')).toMatchObject([
          { id: 'm', isRead: true },
        ]);
      });

      test('a copy that was requested at the same moment as the stored one is written', async () => {
        const accountId = await accountWith([folder('inbox')]);

        await stores.messages.upsert(accountId, [message('m', { fetchedAt: at(1_000) })]);
        await stores.messages.upsert(accountId, [
          message('m', { isRead: true, fetchedAt: at(1_000) }),
        ]);

        expect(await stores.messages.listFolder(accountId, 'inbox')).toMatchObject([
          { id: 'm', isRead: true },
        ]);
      });

      test('a message that has moved is kept once, in its new folder', async () => {
        const accountId = await accountWith([folder('inbox'), folder('archive')]);
        await stores.messages.upsert(accountId, [message('m', { fetchedAt: at(1_000) })]);

        await stores.messages.upsert(accountId, [
          message('m', { parentFolderId: 'archive', fetchedAt: at(2_000) }),
        ]);

        expect(await idsIn(accountId, 'inbox')).toEqual([]);
        expect(await idsIn(accountId, 'archive')).toEqual(['m']);
      });

      test('a copy whose folder is not synced removes the stored row', async () => {
        const accountId = await accountWith([folder('inbox'), folder('trash', { synced: false })]);
        await stores.messages.upsert(accountId, [message('m', { fetchedAt: at(1_000) })]);

        await stores.messages.upsert(accountId, [
          message('m', { parentFolderId: 'trash', fetchedAt: at(2_000) }),
        ]);

        expect(await stores.messages.holds(accountId, 'm')).toBe(false);
      });

      test('a copy whose folder is not synced leaves a row that was requested later', async () => {
        const accountId = await accountWith([folder('inbox'), folder('trash', { synced: false })]);
        await stores.messages.upsert(accountId, [message('m', { fetchedAt: at(2_000) })]);

        await stores.messages.upsert(accountId, [
          message('m', { parentFolderId: 'trash', fetchedAt: at(1_000) }),
        ]);

        expect(await idsIn(accountId, 'inbox')).toEqual(['m']);
      });

      // The copy says that the message is now in a folder that the store has no row for: the
      // folder was deleted while the copy was on its way (5.12).
      test('a copy whose folder has been deleted removes the stored row', async () => {
        const accountId = await accountWith([folder('inbox'), folder('projects')]);
        await stores.messages.upsert(accountId, [message('m', { fetchedAt: at(1_000) })]);
        await stores.folders.remove(accountId, 'projects');

        await stores.messages.upsert(accountId, [
          message('m', { parentFolderId: 'projects', fetchedAt: at(2_000) }),
        ]);

        expect(await stores.messages.holds(accountId, 'm')).toBe(false);
      });

      test('a copy whose folder has been deleted leaves a row that was requested later', async () => {
        const accountId = await accountWith([folder('inbox'), folder('projects')]);
        await stores.messages.upsert(accountId, [message('m', { fetchedAt: at(2_000) })]);
        await stores.folders.remove(accountId, 'projects');

        await stores.messages.upsert(accountId, [
          message('m', { parentFolderId: 'projects', fetchedAt: at(1_000) }),
        ]);

        expect(await idsIn(accountId, 'inbox')).toEqual(['m']);
      });

      test('a copy whose folder is not synced or has been deleted removes a row that was requested at the same moment', async () => {
        const accountId = await accountWith([
          folder('inbox'),
          folder('trash', { synced: false }),
          folder('projects'),
        ]);
        await stores.messages.upsert(accountId, [
          message('to-trash', { fetchedAt: at(1_000) }),
          message('to-projects', { fetchedAt: at(1_000) }),
        ]);
        await stores.folders.remove(accountId, 'projects');

        await stores.messages.upsert(accountId, [
          message('to-trash', { parentFolderId: 'trash', fetchedAt: at(1_000) }),
          message('to-projects', { parentFolderId: 'projects', fetchedAt: at(1_000) }),
        ]);

        expect(await stores.messages.holds(accountId, 'to-trash')).toBe(false);
        expect(await stores.messages.holds(accountId, 'to-projects')).toBe(false);
      });

      // The folder is looked for in the account of the call, and the row is removed there
      // alone (6.7): another account may have a folder and a message of the same ids.
      test('a copy whose folder has been deleted in one account leaves the other account as it was', async () => {
        const first = await accountWith([folder('inbox'), folder('projects')]);
        const second = await accountWith([folder('inbox'), folder('projects')]);
        await stores.messages.upsert(first, [message('shared-id', { fetchedAt: at(1_000) })]);
        await stores.messages.upsert(second, [message('shared-id', { fetchedAt: at(1_000) })]);
        await stores.folders.remove(first, 'projects');

        await stores.messages.upsert(first, [
          message('shared-id', { parentFolderId: 'projects', fetchedAt: at(2_000) }),
        ]);

        expect(await stores.messages.holds(first, 'shared-id')).toBe(false);
        expect(await idsIn(second, 'inbox')).toEqual(['shared-id']);
        expect(await idsIn(second, 'projects')).toEqual([]);
      });

      // Each message of a call is written under the rule on its own (6.8): one that has no
      // folder to go to does not take the others with it.
      test('a copy whose folder has been deleted does not keep the other messages of its call from being stored', async () => {
        const accountId = await accountWith([folder('inbox'), folder('projects')]);
        await stores.messages.upsert(accountId, [message('moved', { fetchedAt: at(1_000) })]);
        await stores.folders.remove(accountId, 'projects');

        await stores.messages.upsert(accountId, [
          message('before', { fetchedAt: at(2_000) }),
          message('moved', { parentFolderId: 'projects', fetchedAt: at(2_000) }),
          message('after', { fetchedAt: at(2_000) }),
        ]);

        expect(await idsIn(accountId, 'inbox')).toEqual(['after', 'before']);
      });

      test('a removal deletes a copy that was not requested later than it', async () => {
        const accountId = await accountWith([folder('inbox')]);
        await stores.messages.upsert(accountId, [
          message('earlier', { fetchedAt: at(1_000) }),
          message('same', { fetchedAt: at(2_000) }),
        ]);

        await stores.messages.remove(accountId, 'earlier', at(2_000));
        await stores.messages.remove(accountId, 'same', at(2_000));
        await stores.messages.remove(accountId, 'unknown', at(2_000));

        expect(await idsIn(accountId, 'inbox')).toEqual([]);
      });

      test('a removal that rests on an older answer does not delete a newer copy', async () => {
        const accountId = await accountWith([folder('inbox')]);
        await stores.messages.upsert(accountId, [message('m', { fetchedAt: at(2_000) })]);

        await stores.messages.remove(accountId, 'm', at(1_999));

        expect(await idsIn(accountId, 'inbox')).toEqual(['m']);
      });

      test('more than 50 messages are stored in one go', async () => {
        const accountId = await accountWith([folder('inbox')]);
        const many = Array.from({ length: 120 }, (_unused, index) =>
          message(`m-${String(index).padStart(3, '0')}`),
        );

        await stores.messages.upsert(accountId, many);

        expect(await idsIn(accountId, 'inbox')).toEqual(many.map((one) => one.id));
      });

      test('a change to a message after it was stored does not reach the store', async () => {
        const accountId = await accountWith([folder('inbox')]);
        const given = message('m');
        await stores.messages.upsert(accountId, [given]);

        given.isRead = true;
        given.parentFolderId = 'elsewhere';

        expect(await stores.messages.listFolder(accountId, 'inbox')).toMatchObject([
          { id: 'm', isRead: false },
        ]);
      });

      test("a folder's messages are replaced, and the folder gets its new window", async () => {
        const accountId = await accountWith([folder('inbox'), folder('archive')]);
        await stores.messages.upsert(accountId, [
          message('stays', { fetchedAt: at(1_000) }),
          message('goes', { fetchedAt: at(9_000) }),
          message('elsewhere', { parentFolderId: 'archive', fetchedAt: at(1_000) }),
        ]);

        await stores.messages.replaceFolder(accountId, 'inbox', {
          syncedFrom: '2026-12-10T00:00:00Z',
          messages: [
            message('stays', { isRead: true, fetchedAt: at(2_000) }),
            message('arrives', { fetchedAt: at(2_000) }),
          ],
        });

        expect(await stores.messages.listFolder(accountId, 'inbox')).toMatchObject([
          { id: 'arrives' },
          { id: 'stays', isRead: true },
        ]);
        expect(await idsIn(accountId, 'archive')).toEqual(['elsewhere']);
        const inbox = await stores.folders.get(accountId, 'inbox');
        expect(instant(inbox?.syncedFrom)).toBe(Date.parse('2026-12-10T00:00:00Z'));
      });

      test('a replacement does not put an older copy over a newer one', async () => {
        const accountId = await accountWith([folder('inbox')]);
        await stores.messages.upsert(accountId, [
          message('m', { isRead: true, fetchedAt: at(5_000) }),
        ]);

        await stores.messages.replaceFolder(accountId, 'inbox', {
          syncedFrom: '2026-12-10T00:00:00Z',
          messages: [message('m', { isRead: false, fetchedAt: at(2_000) })],
        });

        expect(await stores.messages.listFolder(accountId, 'inbox')).toMatchObject([
          { id: 'm', isRead: true },
        ]);
      });

      test('a replacement takes 50 messages', async () => {
        const accountId = await accountWith([folder('inbox')]);
        const fifty = Array.from({ length: 50 }, (_unused, index) =>
          message(`m-${String(index).padStart(2, '0')}`),
        );

        await stores.messages.replaceFolder(accountId, 'inbox', {
          syncedFrom: '2026-12-10T00:00:00Z',
          messages: fifty,
        });

        expect(await idsIn(accountId, 'inbox')).toEqual(fifty.map((one) => one.id));
      });

      test('a replacement takes at most 50 messages', async () => {
        const accountId = await accountWith([folder('inbox')]);
        await stores.messages.upsert(accountId, [message('kept')]);
        const tooMany = Array.from({ length: 51 }, (_unused, index) => message(`m-${index}`));

        const attempt = stores.messages.replaceFolder(accountId, 'inbox', {
          syncedFrom: '2026-12-10T00:00:00Z',
          messages: tooMany,
        });

        await expect(attempt).rejects.toThrow();
        expect(await idsIn(accountId, 'inbox')).toEqual(['kept']);
        // The window goes with the messages, in one transaction (6.8): it has not moved either.
        expect((await stores.folders.get(accountId, 'inbox'))?.syncedFrom).toBeNull();
      });

      test('the messages of one account are not those of another', async () => {
        const first = await accountWith([folder('inbox')]);
        const second = await accountWith([folder('inbox')]);
        await stores.messages.upsert(first, [message('shared-id', { isRead: true })]);
        await stores.messages.upsert(second, [message('shared-id'), message('only-second')]);

        await stores.messages.remove(first, 'shared-id', at(60_000));
        await stores.messages.replaceFolder(first, 'inbox', {
          syncedFrom: '2026-12-10T00:00:00Z',
          messages: [],
        });

        expect(await stores.messages.holds(first, 'shared-id')).toBe(false);
        expect(await stores.messages.holds(first, 'only-second')).toBe(false);
        expect(await stores.messages.listFolder(second, 'inbox')).toMatchObject([
          { id: 'only-second' },
          { id: 'shared-id', isRead: false },
        ]);
        expect((await stores.folders.get(second, 'inbox'))?.syncedFrom).toBeNull();
      });
    });

    describe('the reads behind the API', () => {
      const FIRST_MAIL = Date.parse('2026-12-20T08:00:00Z');

      /** A moment as Graph writes one, so many minutes after the first: a later one is newer. */
      const received = (minutes: number): string =>
        new Date(FIRST_MAIL + minutes * MINUTE).toISOString().replace('.000Z', 'Z');

      const mail = (id: string, minutes: number, changes: Partial<Message> = {}): Message =>
        message(id, { receivedDateTime: received(minutes), ...changes });

      /**
       * A message without everything that a message can be without (6.1, 6.3): each of the eight
       * fields that may be null is null, and so are the name of one recipient and the address of
       * another.
       */
      const bareMail = (id: string, minutes: number): Message =>
        mail(id, minutes, {
          conversationId: null,
          internetMessageId: null,
          subject: null,
          from: null,
          sender: null,
          sentDateTime: null,
          inferenceClassification: null,
          webLink: null,
          toRecipients: [
            { name: null, address: 'no-name@example.com' },
            { name: 'No Address', address: null },
          ],
        });

      /** The message as the list returns it: every field but the body (4.2). */
      const summaryOf = ({ body, ...summary }: Message): MessageSummary => {
        void body;
        return summary;
      };

      /** With its times as instants: a database may spell a moment in another way. */
      const withInstants = <T extends MessageSummary>(
        value: T,
      ): Omit<T, 'receivedDateTime' | 'sentDateTime' | 'lastModifiedDateTime' | 'fetchedAt'> &
        Record<
          'receivedDateTime' | 'sentDateTime' | 'lastModifiedDateTime' | 'fetchedAt',
          number | null
        > => ({
        ...value,
        receivedDateTime: instant(value.receivedDateTime),
        sentDateTime: instant(value.sentDateTime),
        lastModifiedDateTime: instant(value.lastModifiedDateTime),
        fetchedAt: instant(value.fetchedAt),
      });

      // More pages than any list of these tests has.
      const MOST_PAGES = 50;

      /** The ids on every page of the list, from the newest message on. */
      const pagesOf = async (
        accountId: string,
        limit: number,
        folderId: string | null = null,
      ): Promise<string[][]> => {
        const pages: string[][] = [];
        let after: MessagePosition | null = null;
        // A list whose position leads to nothing new has no end. The test then fails, and does
        // not hang: a store in memory answers without a wait, so no time limit would end it.
        while (pages.length < MOST_PAGES) {
          const page = await stores.messages.page(accountId, { folderId, after, limit });
          pages.push(page.messages.map((one) => one.id));
          const last = page.messages[page.messages.length - 1];
          if (!page.more || last === undefined) {
            return pages;
          }
          after = { receivedDateTime: last.receivedDateTime, id: last.id };
        }
        throw new Error(`The list has not ended after ${MOST_PAGES} pages.`);
      };

      describe('a page of the message list (4.2)', () => {
        test('holds the newest messages first, and says that more follow', async () => {
          const accountId = await accountWith([folder('inbox')]);
          await stores.messages.upsert(accountId, [mail('a', 1), mail('b', 3), mail('c', 2)]);

          const page = await stores.messages.page(accountId, {
            folderId: null,
            after: null,
            limit: 2,
          });

          expect(page.messages.map((one) => one.id)).toEqual(['b', 'c']);
          expect(page.more).toBe(true);
        });

        test('says that nothing follows the page that ends the list, even a full one', async () => {
          const accountId = await accountWith([folder('inbox')]);
          await stores.messages.upsert(accountId, [mail('a', 1), mail('b', 3), mail('c', 2)]);

          const page = await stores.messages.page(accountId, {
            folderId: null,
            after: null,
            limit: 3,
          });

          expect(page.messages.map((one) => one.id)).toEqual(['b', 'c', 'a']);
          expect(page.more).toBe(false);
        });

        test('is empty for an account without messages', async () => {
          const accountId = await accountWith([folder('inbox')]);

          expect(
            await stores.messages.page(accountId, { folderId: null, after: null, limit: 20 }),
          ).toEqual({ messages: [], more: false });
        });

        test('puts messages of one moment in the order of their ids, the higher id first', async () => {
          const accountId = await accountWith([folder('inbox')]);
          await stores.messages.upsert(accountId, [
            mail('m-1', 5),
            mail('m-3', 5),
            mail('older', 4),
            mail('m-2', 5),
          ]);

          expect(await pagesOf(accountId, 10)).toEqual([['m-3', 'm-2', 'm-1', 'older']]);
        });

        test('compares ids byte by byte, as the database does (6.7)', async () => {
          const accountId = await accountWith([folder('inbox')]);
          await stores.messages.upsert(accountId, [mail('B', 5), mail('a', 5), mail('C', 5)]);

          // A capital letter comes before every small one, so `a` is the highest of the three.
          expect(await pagesOf(accountId, 10)).toEqual([['a', 'C', 'B']]);
        });

        test('pages that follow one another hold every message exactly once', async () => {
          const accountId = await accountWith([folder('inbox')]);
          await stores.messages.upsert(accountId, [
            mail('g', 1),
            mail('f', 2),
            mail('e', 2),
            mail('d', 2),
            mail('c', 3),
            mail('b', 4),
            mail('a', 4),
          ]);

          // Two pages end between messages of one moment.
          expect(await pagesOf(accountId, 2)).toEqual([['b', 'a'], ['c', 'f'], ['e', 'd'], ['g']]);
          expect(await pagesOf(accountId, 3)).toEqual([['b', 'a', 'c'], ['f', 'e', 'd'], ['g']]);
        });

        test('a message that arrives between two pages is on neither, and none is repeated or left out (C-6)', async () => {
          const accountId = await accountWith([folder('inbox')]);
          await stores.messages.upsert(accountId, [
            mail('m1', 1),
            mail('m2', 2),
            mail('m3', 3),
            mail('m4', 4),
          ]);
          const first = await stores.messages.page(accountId, {
            folderId: null,
            after: null,
            limit: 2,
          });
          await stores.messages.upsert(accountId, [mail('m5', 5)]);

          const second = await stores.messages.page(accountId, {
            folderId: null,
            after: { receivedDateTime: received(3), id: 'm3' },
            limit: 2,
          });

          expect(first.messages.map((one) => one.id)).toEqual(['m4', 'm3']);
          expect(second.messages.map((one) => one.id)).toEqual(['m2', 'm1']);
          expect(second.more).toBe(false);
        });

        test('takes the position as a moment, however it is spelled', async () => {
          const accountId = await accountWith([folder('inbox')]);
          await stores.messages.upsert(accountId, [mail('m1', 1), mail('m2', 2), mail('m3', 3)]);

          const page = await stores.messages.page(accountId, {
            folderId: null,
            after: { receivedDateTime: received(3).replace('Z', '.000Z'), id: 'm3' },
            limit: 10,
          });

          expect(page.messages.map((one) => one.id)).toEqual(['m2', 'm1']);
        });

        // A moment has more than one spelling, and the order of two spellings as texts is not
        // the order of their moments: `…:00Z` comes after `…:00.500Z` as a text, and before it
        // as a moment. The next two tests name ids alone, so that they hold on a column of
        // moments as well, which spells them in its own way.
        test('a message of the very moment of the position follows it when its id is lower, however the position is spelled', async () => {
          const accountId = await accountWith([folder('inbox')]);
          await stores.messages.upsert(accountId, [
            mail('m1', 1),
            mail('m2', 2),
            mail('a3', 3),
            mail('m3', 3),
          ]);

          const page = await stores.messages.page(accountId, {
            folderId: null,
            after: { receivedDateTime: received(3).replace('Z', '.000Z'), id: 'm3' },
            limit: 10,
          });

          expect(page.messages.map((one) => one.id)).toEqual(['a3', 'm2', 'm1']);
        });

        test('orders the messages by their moments, and not by the spelling of them', async () => {
          const accountId = await accountWith([folder('inbox')]);
          await stores.messages.upsert(accountId, [
            mail('whole-second', 3),
            mail('half-later', 3, { receivedDateTime: received(3).replace('Z', '.500Z') }),
            mail('older', 2),
          ]);

          expect(await pagesOf(accountId, 10)).toEqual([['half-later', 'whole-second', 'older']]);
          expect(await pagesOf(accountId, 1)).toEqual([['half-later'], ['whole-second'], ['older']]);
        });

        test('holds the messages of one folder when a folder is named', async () => {
          // Folders can stand in one another, and each has its messages on its own.
          const accountId = await accountWith([
            folder('inbox'),
            folder('projects', { parentFolderId: 'inbox' }),
          ]);
          await stores.messages.upsert(accountId, [
            mail('in-1', 1),
            mail('p-1', 2, { parentFolderId: 'projects' }),
            mail('in-2', 3),
            mail('p-2', 4, { parentFolderId: 'projects' }),
            mail('p-3', 5, { parentFolderId: 'projects' }),
          ]);

          expect(await pagesOf(accountId, 2, 'projects')).toEqual([['p-3', 'p-2'], ['p-1']]);
          expect(await pagesOf(accountId, 10, 'inbox')).toEqual([['in-2', 'in-1']]);
          // A full page ends the list of its folder, whatever the other folders hold.
          expect(await pagesOf(accountId, 2, 'inbox')).toEqual([['in-2', 'in-1']]);
          expect(await pagesOf(accountId, 10, 'no-such-folder')).toEqual([[]]);
        });

        test('a message of the list has every field of the message but its body', async () => {
          const accountId = await accountWith([folder('inbox')]);
          const written = mail('whole', 1, {
            // Another person than the one in `from`: each of the two has its own column (6.1).
            sender: { name: 'An Assistant', address: 'assistant@example.com' },
            // One of the two is true: each has its own column too.
            isRead: false,
            hasAttachments: true,
            importance: 'high',
            inferenceClassification: 'other',
            flagStatus: 'flagged',
            categories: ['Red category', 'Blue category'],
            ccRecipients: [{ name: null, address: 'copy@example.com' }],
            bccRecipients: [{ name: 'Hidden One', address: 'hidden@example.com' }],
            replyTo: [{ name: 'Answers', address: 'answers@example.com' }],
          });
          await stores.messages.upsert(accountId, [written]);

          // The first page and one that follows, of every folder and of one.
          for (const folderId of [null, 'inbox']) {
            for (const after of [null, { receivedDateTime: received(2), id: 'newer' }]) {
              const page = await stores.messages.page(accountId, { folderId, after, limit: 20 });

              expect(page.messages.map(withInstants)).toEqual([withInstants(summaryOf(written))]);
              expect(page.messages[0]).not.toHaveProperty('body');
            }
          }
        });

        test('a message of the list has null for what the message does not have (6.3)', async () => {
          const accountId = await accountWith([folder('inbox')]);
          const written = bareMail('bare', 1);
          await stores.messages.upsert(accountId, [written]);

          const page = await stores.messages.page(accountId, {
            folderId: null,
            after: null,
            limit: 20,
          });

          expect(page.messages.map(withInstants)).toEqual([withInstants(summaryOf(written))]);
          // `withInstants` cannot tell a time that is null from one that is left out.
          expect(page.messages[0]?.sentDateTime).toBeNull();
        });

        test('never holds a message of another account', async () => {
          const first = await accountWith([folder('inbox')]);
          const second = await accountWith([folder('inbox')]);
          await stores.messages.upsert(first, [mail('only-first', 1)]);
          await stores.messages.upsert(second, [mail('only-second', 2), mail('shared-id', 3)]);
          await stores.messages.upsert(first, [mail('shared-id', 3, { subject: 'Of the first' })]);

          expect(await pagesOf(first, 10)).toEqual([['shared-id', 'only-first']]);
          const page = await stores.messages.page(first, {
            folderId: null,
            after: null,
            limit: 10,
          });
          expect(page.messages[0]?.subject).toBe('Of the first');
        });

        test.each([0, -1, 1.5, MESSAGES_PER_PAGE + 1, Number.NaN])(
          'refuses %p as the size of a page: it takes 1 to 50 messages',
          async (limit) => {
            const accountId = await accountWith([folder('inbox')]);

            await expect(
              stores.messages.page(accountId, { folderId: null, after: null, limit }),
            ).rejects.toThrow();
          },
        );
      });

      describe('one message (4.6)', () => {
        test('is returned with its body', async () => {
          const accountId = await accountWith([folder('inbox')]);
          const written = mail('whole', 1, {
            body: { contentType: 'text', content: 'Plain words.' },
            // Another person than the one in `from`: each of the two has its own column (6.1).
            sender: { name: 'An Assistant', address: 'assistant@example.com' },
            // Unlike isRead, which is false: each of the two has its own column too.
            hasAttachments: true,
            categories: ['Red category'],
          });
          await stores.messages.upsert(accountId, [written, mail('another', 2)]);

          const found = await stores.messages.get(accountId, 'whole');

          expect(found === null ? null : withInstants(found)).toEqual(withInstants(written));
        });

        test('has null for what it does not have (6.3)', async () => {
          const accountId = await accountWith([folder('inbox')]);
          const written = bareMail('bare', 1);
          await stores.messages.upsert(accountId, [written]);

          const found = await stores.messages.get(accountId, 'bare');

          expect(found === null ? null : withInstants(found)).toEqual(withInstants(written));
          // `withInstants` cannot tell a time that is null from one that is left out.
          expect(found?.sentDateTime).toBeNull();
        });

        // The cases above write their message once. A row that is already there is written
        // anew as a whole (6.8): every field but the id differs between the copies below, the
        // time of the request included, and what the last copy does not have is null again.
        test('a later copy replaces every field of the stored one, and a field that it does not have is null again', async () => {
          const accountId = await accountWith([folder('inbox'), folder('archive')]);
          const bare = bareMail('m', 1);
          const whole = mail('m', 2, {
            parentFolderId: 'archive',
            bodyPreview: 'Plain words.',
            body: { contentType: 'text', content: 'Plain words.' },
            sender: { name: 'An Assistant', address: 'assistant@example.com' },
            ccRecipients: [{ name: null, address: 'copy@example.com' }],
            bccRecipients: [{ name: 'Hidden One', address: 'hidden@example.com' }],
            replyTo: [{ name: 'Answers', address: 'answers@example.com' }],
            lastModifiedDateTime: '2026-12-20T09:00:00Z',
            isRead: true,
            hasAttachments: true,
            importance: 'high',
            inferenceClassification: 'other',
            flagStatus: 'flagged',
            categories: ['Red category'],
            fetchedAt: at(1_000),
          });
          const bareAgain = { ...bare, fetchedAt: at(2_000) };

          await stores.messages.upsert(accountId, [bare]);
          await stores.messages.upsert(accountId, [whole]);
          const afterTheWhole = await stores.messages.get(accountId, 'm');
          await stores.messages.upsert(accountId, [bareAgain]);
          const afterTheBare = await stores.messages.get(accountId, 'm');

          expect(afterTheWhole === null ? null : withInstants(afterTheWhole)).toEqual(withInstants(whole));
          expect(afterTheBare === null ? null : withInstants(afterTheBare)).toEqual(withInstants(bareAgain));
          expect(afterTheBare?.sentDateTime).toBeNull();
        });

        test('a replacement by no message empties the folder and sets its window', async () => {
          const accountId = await accountWith([folder('inbox')]);
          await stores.messages.upsert(accountId, [message('goes')]);

          await stores.messages.replaceFolder(accountId, 'inbox', {
            syncedFrom: '1970-01-01T00:00:00Z',
            messages: [],
          });

          expect(await idsIn(accountId, 'inbox')).toEqual([]);
          const inbox = await stores.folders.get(accountId, 'inbox');
          expect(instant(inbox?.syncedFrom)).toBe(Date.parse('1970-01-01T00:00:00Z'));
        });

        test('a replacement writes every field of a message that is there already, in whichever folder (6.8)', async () => {
          const accountId = await accountWith([folder('inbox'), folder('archive')]);
          await stores.messages.upsert(accountId, [
            bareMail('changed', 1),
            { ...bareMail('moved', 1), parentFolderId: 'archive' },
          ]);
          const changes: Partial<Message> = {
            bodyPreview: 'Plain words.',
            body: { contentType: 'text', content: 'Plain words.' },
            ccRecipients: [{ name: null, address: 'copy@example.com' }],
            bccRecipients: [{ name: 'Hidden One', address: 'hidden@example.com' }],
            replyTo: [{ name: 'Answers', address: 'answers@example.com' }],
            lastModifiedDateTime: '2026-12-20T09:00:00Z',
            isRead: true,
            hasAttachments: true,
            importance: 'high',
            inferenceClassification: 'other',
            flagStatus: 'flagged',
            categories: ['Red category'],
            fetchedAt: at(1_000),
          };
          const given = [mail('changed', 2, changes), mail('moved', 2, changes)];

          await stores.messages.replaceFolder(accountId, 'inbox', {
            syncedFrom: '2026-12-10T00:00:00Z',
            messages: given,
          });

          for (const one of given) {
            const held = await stores.messages.get(accountId, one.id);
            expect(held === null ? null : withInstants(held)).toEqual(withInstants(one));
          }
        });

        test('is null when the mirror does not hold it', async () => {
          const accountId = await accountWith([folder('inbox')]);
          await stores.messages.upsert(accountId, [mail('held', 1)]);

          expect(await stores.messages.get(accountId, 'not-held')).toBeNull();
        });

        test('is null for the message of another account', async () => {
          const first = await accountWith([folder('inbox')]);
          const second = await accountWith([folder('inbox')]);
          await stores.messages.upsert(second, [mail('only-second', 1)]);

          expect(await stores.messages.get(first, 'only-second')).toBeNull();
        });
      });

      describe('writing the read state of a message (4.4, 5.12)', () => {
        test('writes isRead as the copy of the moment of the request, and leaves the rest alone', async () => {
          const accountId = await accountWith([folder('inbox')]);
          const written = mail('m', 1, { isRead: false, fetchedAt: at(0) });
          await stores.messages.upsert(accountId, [written]);

          const stored = await stores.messages.setRead(accountId, 'm', {
            isRead: true,
            requestedAt: at(5_000),
          });

          const expected = withInstants({
            ...summaryOf(written),
            isRead: true,
            fetchedAt: at(5_000),
          });
          expect(stored === null ? null : withInstants(stored)).toEqual(expected);
          const held = await stores.messages.get(accountId, 'm');
          expect(held === null ? null : withInstants(held)).toEqual({
            ...expected,
            body: written.body,
          });
        });

        test('writes false as it writes true', async () => {
          const accountId = await accountWith([folder('inbox')]);
          await stores.messages.upsert(accountId, [mail('m', 1, { isRead: true })]);

          const stored = await stores.messages.setRead(accountId, 'm', {
            isRead: false,
            requestedAt: at(5_000),
          });

          expect(stored?.isRead).toBe(false);
          expect((await stores.messages.get(accountId, 'm'))?.isRead).toBe(false);
        });

        test('writes when the row was requested at the very moment of this request', async () => {
          const accountId = await accountWith([folder('inbox')]);
          await stores.messages.upsert(accountId, [mail('m', 1, { fetchedAt: at(5_000) })]);

          const stored = await stores.messages.setRead(accountId, 'm', {
            isRead: true,
            requestedAt: at(5_000),
          });

          expect(stored?.isRead).toBe(true);
        });

        test('leaves a row alone whose copy was requested later, and returns that row', async () => {
          const accountId = await accountWith([folder('inbox')]);
          await stores.messages.upsert(accountId, [
            mail('m', 1, { isRead: false, fetchedAt: at(10_000) }),
          ]);

          const stored = await stores.messages.setRead(accountId, 'm', {
            isRead: true,
            requestedAt: at(5_000),
          });

          expect(stored?.isRead).toBe(false);
          expect(instant(stored?.fetchedAt)).toBe(instant(at(10_000)));
          expect((await stores.messages.get(accountId, 'm'))?.isRead).toBe(false);
        });

        test('counts as a new copy: a whole copy that was requested before it does not replace the row', async () => {
          const accountId = await accountWith([folder('inbox')]);
          await stores.messages.upsert(accountId, [mail('m', 1, { fetchedAt: at(0) })]);
          await stores.messages.setRead(accountId, 'm', { isRead: true, requestedAt: at(5_000) });

          await stores.messages.upsert(accountId, [
            mail('m', 1, { isRead: false, subject: 'An older copy', fetchedAt: at(3_000) }),
          ]);
          const afterTheOlder = await stores.messages.get(accountId, 'm');
          await stores.messages.upsert(accountId, [
            mail('m', 1, { isRead: false, subject: 'A newer copy', fetchedAt: at(6_000) }),
          ]);
          const afterTheNewer = await stores.messages.get(accountId, 'm');

          expect(afterTheOlder).toMatchObject({ isRead: true, subject: 'Subject of m' });
          expect(afterTheNewer).toMatchObject({ isRead: false, subject: 'A newer copy' });
        });

        test('counts as a new copy also when the read state stays the same', async () => {
          const accountId = await accountWith([folder('inbox')]);
          await stores.messages.upsert(accountId, [mail('m', 1, { isRead: true, fetchedAt: at(0) })]);

          const stored = await stores.messages.setRead(accountId, 'm', {
            isRead: true,
            requestedAt: at(5_000),
          });
          // A copy that was requested before that arrives after it.
          await stores.messages.upsert(accountId, [
            mail('m', 1, { isRead: false, fetchedAt: at(3_000) }),
          ]);

          expect(instant(stored?.fetchedAt)).toBe(instant(at(5_000)));
          expect((await stores.messages.get(accountId, 'm'))?.isRead).toBe(true);
        });

        test('returns null for a message the mirror does not hold, and creates none', async () => {
          const accountId = await accountWith([folder('inbox')]);

          const stored = await stores.messages.setRead(accountId, 'not-held', {
            isRead: true,
            requestedAt: at(5_000),
          });

          expect(stored).toBeNull();
          expect(await stores.messages.holds(accountId, 'not-held')).toBe(false);
        });

        test('changes the message of one account only', async () => {
          const first = await accountWith([folder('inbox')]);
          const second = await accountWith([folder('inbox')]);
          await stores.messages.upsert(first, [mail('shared-id', 1)]);
          await stores.messages.upsert(second, [mail('shared-id', 1), mail('only-second', 2)]);

          await stores.messages.setRead(first, 'shared-id', { isRead: true, requestedAt: at(5_000) });
          const notHeld = await stores.messages.setRead(first, 'only-second', {
            isRead: true,
            requestedAt: at(5_000),
          });

          expect(notHeld).toBeNull();
          expect((await stores.messages.get(first, 'shared-id'))?.isRead).toBe(true);
          expect((await stores.messages.get(second, 'shared-id'))?.isRead).toBe(false);
          expect((await stores.messages.get(second, 'only-second'))?.isRead).toBe(false);
        });
      });

      // An id is opaque (3.1), and the place that a page starts after holds one. What such a
      // character means to a database client, or in the filter of a query, must not reach a list.
      test('a page of either list follows a place whose id holds any character', async () => {
        // In the order of their code units, one of each: the order of the folder list (4.7).
        const ids = ['a b', 'a"b', 'a%b', "a'b", 'a(b)', 'a*b', 'a+b', 'a,b', 'a.b', 'a/b', 'a:b', 'a\\b', 'a_b', '\u00e4'];
        const accountId = await accountWith([folder('inbox'), ...ids.map((id) => folder(id))]);
        await stores.messages.upsert(accountId, ids.map((id) => mail(id, 5)));

        expect(await pagesOf(accountId, 1)).toEqual([...ids].reverse().map((id) => [id]));
        for (const [index, id] of ids.slice(0, -2).entries()) {
          const page = await stores.folders.pageSynced(accountId, { afterId: id, limit: 1 });
          expect(page.folders.map((one) => one.id)).toEqual([ids[index + 1]]);
        }
      });

      describe('a page of the folder list (4.7)', () => {
        test('holds the synced folders in the order of their ids, and says that more follow', async () => {
          const accountId = await accountWith([
            folder('c'),
            folder('a'),
            folder('not-synced', { synced: false }),
            folder('b'),
          ]);

          const first = await stores.folders.pageSynced(accountId, { afterId: null, limit: 2 });
          const second = await stores.folders.pageSynced(accountId, { afterId: 'b', limit: 2 });

          expect(first.folders.map((one) => one.id)).toEqual(['a', 'b']);
          expect(first.more).toBe(true);
          expect(second.folders.map((one) => one.id)).toEqual(['c']);
          expect(second.more).toBe(false);
        });

        test('says that nothing follows the page that ends the list, even a full one', async () => {
          const accountId = await accountWith([folder('a'), folder('b')]);

          const page = await stores.folders.pageSynced(accountId, { afterId: null, limit: 2 });

          expect(page.folders.map((one) => one.id)).toEqual(['a', 'b']);
          expect(page.more).toBe(false);
        });

        test('is empty for an account that has no folders yet', async () => {
          const accountId = await stores.newAccount();

          expect(await stores.folders.pageSynced(accountId, { afterId: null, limit: 100 })).toEqual({
            folders: [],
            more: false,
          });
        });

        test('compares ids byte by byte, as the database does (6.7)', async () => {
          const accountId = await accountWith([folder('a'), folder('B'), folder('C')]);

          const page = await stores.folders.pageSynced(accountId, { afterId: 'B', limit: 10 });

          expect(page.folders.map((one) => one.id)).toEqual(['C', 'a']);
        });

        // A folder round stores a new tree between two pages (5.5). The place that a page ends
        // at is an id, and no rename changes an id (6.4).
        test('comes after its place also when folders were renamed, added and removed since the page before (C-6)', async () => {
          const accountId = await accountWith([
            folder('a'),
            folder('b'),
            folder('c'),
            folder('d'),
            folder('e'),
          ]);
          const first = await stores.folders.pageSynced(accountId, { afterId: null, limit: 2 });

          // By their new names `d` would come first and `a` last. `ab` is new, and its id comes
          // before the place. `b`, which the place names, is gone.
          const stored = await stores.folders.storeTree(
            accountId,
            tree(
              [
                folder('a', { displayName: 'Zulu' }),
                folder('ab'),
                folder('c'),
                folder('d', { displayName: 'Alpha' }),
                folder('e'),
              ],
              {
                oldLink: 'https://graph.microsoft.com/v1.0/me/mailFolders/delta?$deltatoken=first',
                newLink: 'link-2',
              },
            ),
          );
          const second = await stores.folders.pageSynced(accountId, { afterId: 'b', limit: 2 });
          const third = await stores.folders.pageSynced(accountId, { afterId: 'd', limit: 2 });

          expect(stored).toBe(true);
          expect(first.folders.map((one) => one.id)).toEqual(['a', 'b']);
          expect(second.folders.map((one) => [one.id, one.displayName])).toEqual([
            ['c', 'Folder c'],
            ['d', 'Alpha'],
          ]);
          expect(second.more).toBe(true);
          expect(third.folders.map((one) => one.id)).toEqual(['e']);
          expect(third.more).toBe(false);
        });

        test('holds each folder as the store has it', async () => {
          const accountId = await accountWith([
            folder('inbox', { displayName: 'Inbox', wellKnownName: 'inbox' }),
            folder('below', { parentFolderId: 'inbox' }),
          ]);
          await stores.folders.beginSetup(accountId, 'inbox', {
            syncedFrom: '2026-12-10T00:00:00Z',
          });

          const page = await stores.folders.pageSynced(accountId, { afterId: null, limit: 10 });

          expect(page.folders).toEqual([
            await stores.folders.get(accountId, 'below'),
            await stores.folders.get(accountId, 'inbox'),
          ]);
        });

        test('never holds a folder of another account', async () => {
          const first = await accountWith([folder('inbox')]);
          await accountWith([folder('inbox'), folder('only-second')]);

          const page = await stores.folders.pageSynced(first, { afterId: null, limit: 10 });

          expect(page.folders.map((one) => one.id)).toEqual(['inbox']);
        });

        test.each([0, -1, 1.5, FOLDERS_PER_PAGE + 1, Number.NaN])(
          'refuses %p as the size of a page: it takes 1 to 100 folders',
          async (limit) => {
            const accountId = await accountWith([folder('inbox')]);

            await expect(
              stores.folders.pageSynced(accountId, { afterId: null, limit }),
            ).rejects.toThrow();
          },
        );
      });
    });

    // The role that the engine uses at the database is not bound by Row Level Security, so nothing
    // but the filter of each statement keeps two accounts apart (6.7). A statement that has
    // forgotten the account shows it only when it finds a row of the other. So the two accounts of
    // the writes have the same ids, links and moments: only the account tells their rows apart.
    describe('two accounts, whose rows no method may mix (C-4, 6.7)', () => {
      const WINDOW = '2026-12-01T00:00:00Z';
      const NEXT_WINDOW = '2026-12-10T00:00:00Z';
      const [REQUESTED, CLAIMED] = [at(1_000), at(2_000)];
      const LATER = at(10 * MINUTE);

      /** An account whose Inbox is loaded, whose Archive is being loaded, and with a catch-up. */
      const alike = async (): Promise<string> => {
        const accountId = await accountWith([folder('inbox'), folder('archive')]);
        await stores.syncStates.completeMailboxSetup(accountId, REQUESTED);
        await stores.syncStates.claimCatchUp(accountId, CLAIMED);
        await stores.folders.beginSetup(accountId, 'archive', { syncedFrom: WINDOW });
        await stores.folders.beginSetup(accountId, 'inbox', { syncedFrom: WINDOW });
        await stores.folders.completeSetup(accountId, 'inbox', {
          syncedFrom: WINDOW,
          deltaLink: 'link-a',
          now: at(3_000),
        });
        await stores.messages.upsert(accountId, [
          message('in-inbox'),
          message('in-archive', { parentFolderId: 'archive' }),
        ]);
        return accountId;
      };

      /** What the stores hold of an account that was made so. */
      const held = async (accountId: string): Promise<unknown> => ({
        state: await stores.syncStates.get(accountId),
        folders: await stores.folders.list(accountId),
        messages: [
          await stores.messages.get(accountId, 'in-inbox'),
          await stores.messages.get(accountId, 'in-archive'),
        ],
      });

      test.each<[string, (accountId: string) => Promise<unknown>]>([
        [
          'syncStates.completeMailboxSetup',
          (id) => stores.syncStates.completeMailboxSetup(id, LATER),
        ],
        ['syncStates.requestCatchUp', (id) => stores.syncStates.requestCatchUp(id, LATER)],
        ['syncStates.claimCatchUp', (id) => stores.syncStates.claimCatchUp(id, LATER)],
        ['syncStates.releaseCatchUp', (id) => stores.syncStates.releaseCatchUp(id, CLAIMED)],
        [
          'syncStates.clearCatchUpRequest',
          (id) => stores.syncStates.clearCatchUpRequest(id, REQUESTED),
        ],
        [
          'syncStates.storeSubscription',
          (id) =>
            stores.syncStates.storeSubscription(id, {
              subscriptionId: randomUUID(),
              expiresAt: LATER,
              clientStateHash: 'ab'.repeat(32),
              replaces: [],
              now: LATER,
            }),
        ],
        [
          'folders.storeTree',
          (id) =>
            stores.folders.storeTree(
              id,
              tree([folder('inbox', { displayName: 'Another name' })], {
                oldLink: tree([]).newLink,
                newLink: 'link-of-the-next-round',
              }),
            ),
        ],
        [
          'folders.beginSetup',
          (id) => stores.folders.beginSetup(id, 'archive', { syncedFrom: NEXT_WINDOW }),
        ],
        [
          'folders.completeSetup',
          (id) =>
            stores.folders.completeSetup(id, 'archive', {
              syncedFrom: WINDOW,
              deltaLink: 'link-b',
              now: LATER,
            }),
        ],
        [
          'folders.storeDeltaLink',
          (id) =>
            stores.folders.storeDeltaLink(id, 'inbox', {
              previousLink: 'link-a',
              deltaLink: 'link-b',
              now: LATER,
            }),
        ],
        ['folders.remove', (id) => stores.folders.remove(id, 'archive')],
        [
          'messages.upsert',
          (id) =>
            stores.messages.upsert(id, [
              message('in-inbox', { subject: 'Another one', fetchedAt: LATER }),
            ]),
        ],
        [
          'messages.replaceFolder',
          (id) =>
            stores.messages.replaceFolder(id, 'inbox', { syncedFrom: NEXT_WINDOW, messages: [] }),
        ],
        ['messages.remove', (id) => stores.messages.remove(id, 'in-inbox', LATER)],
        [
          'messages.setRead',
          (id) =>
            stores.messages.setRead(id, 'in-inbox', { isRead: true, requestedAt: LATER }),
        ],
      ])('%s writes for the account that it is given, and leaves the other as it was', async (_method, write) => {
        const first = await alike();
        const second = await alike();
        const before = await held(second);

        await write(first);

        expect(await held(first)).not.toEqual(before);
        expect(await held(second)).toEqual(before);
      });

      test('no read for one of them finds what only the other holds', async () => {
        const mine = await accountWith([folder('a'), folder('c')]);
        const theirs = await accountWith([folder('a'), folder('b'), folder('d')]);
        await stores.messages.upsert(mine, [message('mine', { parentFolderId: 'a' })]);
        await stores.messages.upsert(theirs, [
          message('theirs', { parentFolderId: 'a' }),
          message('in-b', { parentFolderId: 'b' }),
        ]);

        expect((await stores.folders.list(mine)).map((one) => one.id)).toEqual(['a', 'c']);
        expect(await stores.folders.get(mine, 'b')).toBeNull();
        for (const [afterId, ids] of [[null, ['a', 'c']], ['a', ['c']]] as const) {
          const page = await stores.folders.pageSynced(mine, { afterId, limit: 10 });
          expect(page.folders.map((one) => one.id)).toEqual(ids);
        }
        expect(await stores.messages.holds(mine, 'theirs')).toBe(false);
        expect(await stores.messages.get(mine, 'theirs')).toBeNull();
        expect(await idsIn(mine, 'a')).toEqual(['mine']);
        for (const folderId of [null, 'a']) {
          for (const after of [null, { receivedDateTime: at(0), id: 'newer' }]) {
            const page = await stores.messages.page(mine, { folderId, after, limit: 10 });
            expect(page.messages.map((one) => one.id)).toEqual(['mine']);
          }
        }
      });
    });

    // The same inside one account: a statement that has forgotten the id of its folder or of its
    // message. The two of each pair have the same windows, links and moments.
    describe('the folders and the messages of one account, of which a method writes one', () => {
      const WINDOW = '2026-12-01T00:00:00Z';
      const NEXT_WINDOW = '2026-12-10T00:00:00Z';
      const LATER = at(10 * MINUTE);

      /** Two folders that are being loaded, and two that are loaded, with a message in each. */
      const inPairs = async (): Promise<string> => {
        const accountId = await accountWith(
          ['new-1', 'new-2', 'loaded-1', 'loaded-2'].map((id) => folder(id)),
        );
        for (const id of ['new-1', 'new-2', 'loaded-1', 'loaded-2']) {
          await stores.folders.beginSetup(accountId, id, { syncedFrom: WINDOW });
        }
        for (const number of [1, 2]) {
          await stores.folders.completeSetup(accountId, `loaded-${number}`, {
            syncedFrom: WINDOW,
            deltaLink: 'link-a',
            now: at(3_000),
          });
          await stores.messages.upsert(accountId, [
            message(`message-${number}`, { parentFolderId: `loaded-${number}` }),
          ]);
        }
        return accountId;
      };

      const held = async (accountId: string): Promise<Map<string, unknown>> => {
        const all = new Map<string, unknown>();
        for (const one of await stores.folders.list(accountId)) {
          all.set(one.id, one);
        }
        for (const id of ['message-1', 'message-2']) {
          all.set(id, await stores.messages.get(accountId, id));
        }
        return all;
      };

      test.each<[string, string[], (accountId: string) => Promise<unknown>]>([
        [
          'folders.beginSetup',
          ['new-1'],
          (id) => stores.folders.beginSetup(id, 'new-1', { syncedFrom: NEXT_WINDOW }),
        ],
        [
          'folders.completeSetup',
          ['new-1'],
          (id) =>
            stores.folders.completeSetup(id, 'new-1', {
              syncedFrom: WINDOW,
              deltaLink: 'link-b',
              now: LATER,
            }),
        ],
        [
          'folders.storeDeltaLink',
          ['loaded-1'],
          (id) =>
            stores.folders.storeDeltaLink(id, 'loaded-1', {
              previousLink: 'link-a',
              deltaLink: 'link-b',
              now: LATER,
            }),
        ],
        [
          'folders.remove',
          ['loaded-1', 'message-1'],
          (id) => stores.folders.remove(id, 'loaded-1'),
        ],
        [
          'messages.upsert',
          ['message-1'],
          (id) =>
            stores.messages.upsert(id, [
              message('message-1', { parentFolderId: 'loaded-1', subject: 'New', fetchedAt: LATER }),
            ]),
        ],
        [
          'messages.replaceFolder',
          ['loaded-1', 'message-1'],
          (id) =>
            stores.messages.replaceFolder(id, 'loaded-1', { syncedFrom: NEXT_WINDOW, messages: [] }),
        ],
        ['messages.remove', ['message-1'], (id) => stores.messages.remove(id, 'message-1', LATER)],
        [
          'messages.setRead',
          ['message-1'],
          (id) => stores.messages.setRead(id, 'message-1', { isRead: true, requestedAt: LATER }),
        ],
      ])('%s changes %j and nothing else', async (_method, expected, write) => {
        const accountId = await inPairs();
        const before = await held(accountId);

        await write(accountId);

        const after = await held(accountId);
        const changed = [...before.keys()].filter(
          (id) => !isDeepStrictEqual(before.get(id), after.get(id)),
        );
        expect(changed).toEqual(expected);
        expect(before.size).toBe(6);
      });
    });
  });
}

export { at as storeTestTime, message as storeTestMessage, folder as storeTestFolder };
export const newAccountId = (): string => randomUUID();
