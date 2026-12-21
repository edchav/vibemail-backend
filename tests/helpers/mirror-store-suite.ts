/**
 * The tests that every version of the mirror's stores must pass (CONTRACT.md 7.2): the sync
 * state, the folders and the messages of an account. They use the store interfaces alone.
 * `npm test` runs them on the in-memory stores, and `npm run test:db` will run them on the
 * Supabase stores.
 *
 * A database may hand a time back in another spelling than it was given, so times are compared
 * as instants and never as text.
 */
import { randomUUID } from 'node:crypto';

import type { FolderStore, FolderTree, TreeFolder } from '../../src/db/folders';
import type { MessageStore } from '../../src/db/messages';
import type { SyncStateStore } from '../../src/db/sync-states';
import type { Message } from '../../src/types/message';

export interface MirrorStores {
  syncStates: SyncStateStore;
  folders: FolderStore;
  messages: MessageStore;
  /** The id of an account that has no rows yet. On a database, this creates its account. */
  newAccount(): Promise<string>;
}

const START = Date.parse('2026-12-21T10:00:00.000Z');
const MINUTE = 60_000;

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
        });
        expect(await stores.syncStates.claimCatchUp(second, at(2_000))).toBe(true);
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
  });
}

export { at as storeTestTime, message as storeTestMessage, folder as storeTestFolder };
export const newAccountId = (): string => randomUUID();
