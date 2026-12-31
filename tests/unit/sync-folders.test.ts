import type { FolderStore, StoredFolder } from '../../src/db/folders';
import type { SyncStateRow } from '../../src/db/sync-states';
import { createSync } from '../../src/sync';
import { ProviderError } from '../../src/types/provider';
import { GRAPH_ORIGIN, ROOT_FOLDER_ID, graphError } from '../helpers/fake-graph';
import type { GraphRequest } from '../helpers/fake-graph';
import { storeTestMessage } from '../helpers/mirror-store-suite';
import { createSyncWorld, failureOf } from '../helpers/sync-world';
import type { SyncWorld } from '../helpers/sync-world';

// The folder round of CONTRACT.md 5.5, with Microsoft faked at the HTTP boundary (2.2) and the
// stores in memory. No test here uses a network or a database.

// The well-known names of 5.1, written out here so that a change to the engine's list shows.
const EXCLUDED = [
  'drafts',
  'sentitems',
  'deleteditems',
  'junkemail',
  'outbox',
  'conversationhistory',
  'syncissues',
  'conflicts',
  'localfailures',
  'serverfailures',
  'searchfolders',
  'recoverableitemsdeletions',
];
const NAMES = ['msgfolderroot', 'inbox', 'archive', ...EXCLUDED];

// The folders every fake mailbox starts with.
const STANDARD = [
  'inbox',
  'drafts',
  'sentitems',
  'deleteditems',
  'junkemail',
  'archive',
  'outbox',
  'conversationhistory',
];

const FOLDER_FIELDS = 'id,displayName,parentFolderId,isHidden';

/** The well-known names that these requests asked for. */
const lookups = (requests: GraphRequest[]): string[] =>
  requests
    .map((request) => /^\/v1\.0\/me\/mailFolders\/([^/]+)$/.exec(request.path)?.[1])
    .filter((name): name is string => name !== undefined && name !== 'delta');

const refused = { status: 403, body: graphError('ErrorAccessDenied') };

describe('the folder round (5.5)', () => {
  let world: SyncWorld;

  beforeEach(async () => {
    world = await createSyncWorld();
    // Mailbox setup creates this row before its folder round (5.3).
    await world.mirror.syncStates.create(world.accountId);
  });

  const round = (): Promise<void> => world.sync().runFolderRound();

  const stored = async (): Promise<Map<string, StoredFolder>> =>
    new Map(
      (await world.mirror.folders.list(world.accountId)).map((folder) => [folder.id, folder]),
    );

  const state = (): SyncStateRow => {
    const row = world.mirror.syncStates.rows().find((one) => one.account_id === world.accountId);
    if (row === undefined) {
      throw new Error('The account has no sync state.');
    }
    return row;
  };

  const mirrored = (): string[] => world.mirror.messages.rows().map((row) => row.id);

  /** Puts a message into the mirror, as a folder setup would have. */
  const mirror = (id: string, folderId: string): Promise<void> =>
    world.mirror.messages.upsert(world.accountId, [
      storeTestMessage(id, { parentFolderId: folderId }),
    ]);

  /** Marks the account as one that has completed mailbox setup, with no catch-up requested. */
  const completeMailboxSetup = async (): Promise<void> => {
    const at = new Date().toISOString();
    await world.mirror.syncStates.completeMailboxSetup(world.accountId, at);
    await world.mirror.syncStates.clearCatchUpRequest(world.accountId, at);
  };

  /** Marks a folder as set up, as a folder setup would have left it. */
  const setUp = async (folderId: string): Promise<void> => {
    const syncedFrom = '1970-01-01T00:00:00Z';
    const begun = await world.mirror.folders.beginSetup(world.accountId, folderId, { syncedFrom });
    const done = await world.mirror.folders.completeSetup(world.accountId, folderId, {
      syncedFrom,
      deltaLink: `https://graph.microsoft.com/v1.0/me/mailFolders('${folderId}')/messages/delta?$deltatoken=of-a-test`,
      now: '2026-12-21T09:00:00.000Z',
    });
    if (!begun || !done) {
      throw new Error(`The folder ${folderId} could not be marked as set up.`);
    }
  };

  describe('which folders are synced (5.1)', () => {
    it('treats as synced exactly the folders that the rule names (T2.1)', async () => {
      const { graph, mirror: stores, accountId } = world;
      graph.addFolder({ id: 'projects', displayName: 'Projects', parentFolderId: 'inbox-id' });
      graph.addFolder({ id: 'projects-2026', displayName: '2026', parentFolderId: 'projects' });
      graph.addFolder({ id: 'receipts', displayName: 'Receipts' });
      graph.addFolder({ id: 'old-mail', displayName: 'Old', parentFolderId: 'deleteditems-id' });
      graph.addFolder({ id: 'hidden', displayName: 'Hidden', isHidden: true });
      graph.addFolder({ id: 'below-hidden', displayName: 'Below', parentFolderId: 'hidden' });

      await round();

      const folders = await stores.folders.list(accountId);
      expect(folders.filter((folder) => folder.synced).map((folder) => folder.id)).toEqual([
        'archive-id',
        'inbox-id',
        'projects',
        'projects-2026',
        'receipts',
      ]);
      expect(folders.filter((folder) => !folder.synced).map((folder) => folder.id)).toEqual([
        'below-hidden',
        'conversationhistory-id',
        'deleteditems-id',
        'drafts-id',
        'hidden',
        'junkemail-id',
        'old-mail',
        'outbox-id',
        'sentitems-id',
      ]);
    });

    it.each(EXCLUDED)('syncs neither the folder named %s nor a folder below it', async (name) => {
      const { graph } = world;
      const id = `${name}-id`;
      if (!STANDARD.includes(name)) {
        graph.addFolder({ id, displayName: `The folder ${name}`, wellKnownName: name });
      }
      graph.addFolder({ id: 'below', displayName: 'Below', parentFolderId: id });
      graph.addFolder({ id: 'beside', displayName: 'Beside' });

      await round();

      const folders = await stored();
      expect(folders.get(id)).toMatchObject({ wellKnownName: name, synced: false });
      expect(folders.get('below')).toMatchObject({ wellKnownName: null, synced: false });
      expect(folders.get('beside')).toMatchObject({ wellKnownName: null, synced: true });
    });

    // After the first sign-in of a real mailbox, both were new folders in Outlook. Asking for
    // them by name most likely made them (D38).
    it.each(['clutter', 'scheduled'])('never asks for the folder named %s', async (name) => {
      const { graph } = world;
      await round();
      // The names are asked for again when a folder is new.
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      await round();

      const asked = lookups(graph.requests);
      expect(asked.filter((one) => one === 'archive')).toHaveLength(2);
      expect(asked).not.toContain(name);
    });

    it("syncs Clutter and Snoozed like the user's own folders, in a mailbox that has them", async () => {
      const { graph } = world;
      graph.addFolder({ id: 'clutter-id', displayName: 'Clutter', wellKnownName: 'clutter' });
      graph.addFolder({ id: 'snoozed-id', displayName: 'Snoozed', wellKnownName: 'scheduled' });

      await round();

      const folders = await stored();
      expect(folders.get('clutter-id')).toMatchObject({ wellKnownName: null, synced: true });
      expect(folders.get('snoozed-id')).toMatchObject({ wellKnownName: null, synced: true });
    });

    it('does not sync a folder whose parent it does not know, nor a folder below it', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'stray', displayName: 'Stray', parentFolderId: 'not-in-the-listing' });
      graph.addFolder({ id: 'below-stray', displayName: 'Below', parentFolderId: 'stray' });

      await round();

      const folders = await stored();
      expect(folders.get('stray')?.synced).toBe(false);
      expect(folders.get('below-stray')?.synced).toBe(false);
      expect(folders.get('inbox-id')?.synced).toBe(true);
    });

    it('does not sync folders whose parents lead in a circle', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'one', displayName: 'One', parentFolderId: 'two' });
      graph.addFolder({ id: 'two', displayName: 'Two', parentFolderId: 'one' });

      await round();

      const folders = await stored();
      expect(folders.get('one')?.synced).toBe(false);
      expect(folders.get('two')?.synced).toBe(false);
    });

    it('does not sync the root when a listing names it', async () => {
      const { graph } = world;
      await round();
      graph.answerNext(200, {
        value: [
          {
            id: ROOT_FOLDER_ID,
            displayName: 'Top of Information Store',
            parentFolderId: 'above-the-root',
            isHidden: false,
          },
        ],
        '@odata.deltaLink': `${GRAPH_ORIGIN}/v1.0/me/mailFolders/delta?$deltatoken=of-a-test`,
      });

      await round();

      const folders = await stored();
      expect(folders.get(ROOT_FOLDER_ID)?.synced ?? false).toBe(false);
      expect(folders.get('inbox-id')?.synced).toBe(true);
    });

    it('does not sync a folder that Graph lists without a parent', async () => {
      const { graph } = world;
      graph.answerNext(200, {
        value: [{ id: 'orphan', displayName: 'Orphan', isHidden: false }],
        '@odata.deltaLink': `${GRAPH_ORIGIN}/v1.0/me/mailFolders/delta?$deltatoken=of-a-test`,
      });

      await round();

      expect((await stored()).get('orphan')).toMatchObject({ parentFolderId: null, synced: false });
    });
  });

  describe('what it stores', () => {
    it('stores a folder as Graph describes it, under the columns of 6.4 (C-3)', async () => {
      const { graph, mirror: stores, accountId } = world;
      graph.addFolder({ id: 'projects', displayName: 'Projekte', parentFolderId: 'inbox-id' });
      graph.addFolder({ id: 'hidden', displayName: 'Hidden', isHidden: true });

      await round();

      const rows = new Map(stores.folders.rows().map((row) => [row.id, row]));
      expect(rows.get('projects')).toEqual({
        id: 'projects',
        account_id: accountId,
        parent_folder_id: 'inbox-id',
        display_name: 'Projekte',
        is_hidden: false,
        well_known_name: null,
        synced: true,
        synced_from: null,
        delta_link: null,
        initial_synced_at: null,
        last_delta_at: null,
        updated_at: expect.any(String),
      });
      expect(rows.get('inbox-id')).toMatchObject({
        parent_folder_id: ROOT_FOLDER_ID,
        display_name: 'Inbox',
        is_hidden: false,
        well_known_name: 'inbox',
        synced: true,
      });
      expect(rows.get('hidden')).toMatchObject({
        parent_folder_id: ROOT_FOLDER_ID,
        is_hidden: true,
        well_known_name: null,
        synced: false,
      });
    });

    it('stores the id of the root and the link of the round, whole and unchanged', async () => {
      await round();

      expect(state().root_folder_id).toBe(ROOT_FOLDER_ID);
      expect(state().folders_delta_link).toBe(world.graph.lastLink('delta', 'folders'));
    });

    it('asks for the changes without a link the first time, and for every name once', async () => {
      const { graph } = world;

      await round();

      const [first] = graph.requests;
      expect(first?.path).toBe('/v1.0/me/mailFolders/delta');
      expect(first?.query).toEqual({ $select: FOLDER_FIELDS });
      expect(lookups(graph.requests).sort()).toEqual([...NAMES].sort());
      expect(graph.requests).toHaveLength(1 + NAMES.length);
    });

    it('records which folder has which well-known name', async () => {
      await round();

      const named = [...(await stored()).values()].filter(
        (folder) => folder.wellKnownName !== null,
      );
      expect(Object.fromEntries(named.map((folder) => [folder.id, folder.wellKnownName]))).toEqual(
        Object.fromEntries(STANDARD.map((name) => [`${name}-id`, name])),
      );
    });

    it('reads every page of the listing', async () => {
      const { graph } = world;
      graph.maxPageSize = 3;
      for (const name of ['a', 'b', 'c', 'd', 'e']) {
        graph.addFolder({ id: `folder-${name}`, displayName: name.toUpperCase() });
      }

      await round();

      const pages = graph.links.filter((link) => link.kind === 'next' && link.of === 'folders');
      expect(pages.length).toBeGreaterThan(1);
      const sent = graph.requests.map((request) => request.url);
      for (const page of pages) {
        expect(sent).toContain(page.link);
      }
      expect((await stored()).size).toBe(STANDARD.length + 5);
      expect(state().folders_delta_link).toBe(graph.lastLink('delta', 'folders'));
    });
  });

  describe('a later round', () => {
    it('asks Graph with the stored link, and for nothing else when no folder is new', async () => {
      const { graph } = world;
      await round();
      const link = graph.lastLink('delta', 'folders');
      graph.changeFolder('archive-id', { displayName: 'Archiv' });
      const before = graph.requests.length;

      await round();

      expect(graph.requests.slice(before).map((request) => request.url)).toEqual([link]);
      expect((await stored()).get('archive-id')).toMatchObject({
        displayName: 'Archiv',
        wellKnownName: 'archive',
        synced: true,
      });
      expect(state().folders_delta_link).toBe(graph.lastLink('delta', 'folders'));
      expect(state().folders_delta_link).not.toBe(link);
      expect(state().root_folder_id).toBe(ROOT_FOLDER_ID);
    });

    it('resolves the well-known names again when a folder is new', async () => {
      const { graph } = world;
      await round();
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      const before = graph.requests.length;

      await round();

      expect(lookups(graph.requests.slice(before)).sort()).toEqual([...NAMES].sort());
      expect((await stored()).get('travel')).toMatchObject({
        parentFolderId: ROOT_FOLDER_ID,
        displayName: 'Travel',
        wellKnownName: null,
        synced: true,
      });
    });

    it('resolves the names when any folder of the listing is new, and not only the last one', async () => {
      const { graph } = world;
      await round();
      // Outlook makes a folder of its own, and after that a known folder changes.
      graph.addFolder({ id: 'conflicts-id', displayName: 'Conflicts', wellKnownName: 'conflicts' });
      graph.changeFolder('archive-id', { displayName: 'Archiv' });

      await round();

      expect((await stored()).get('conflicts-id')).toMatchObject({
        wellKnownName: 'conflicts',
        synced: false,
      });
    });

    it('takes the id of the root from the new answers as well', async () => {
      const { graph } = world;
      await round();
      expect(state().root_folder_id).toBe(ROOT_FOLDER_ID);
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      graph.intercept((request) =>
        request.path.endsWith('/mailFolders/msgfolderroot')
          ? { status: 200, body: { id: 'another-root' } }
          : undefined,
      );

      await round();

      expect(state().root_folder_id).toBe('another-root');
    });

    it('takes the name of every folder from the new answers', async () => {
      const { graph } = world;
      await round();
      // Outlook has made another folder the Archive.
      graph.addFolder({ id: 'new-archive', displayName: 'Archive', wellKnownName: 'archive' });

      await round();

      const folders = await stored();
      expect(folders.get('new-archive')?.wellKnownName).toBe('archive');
      expect(folders.get('archive-id')?.wellKnownName).toBeNull();
    });

    it('takes a folder that was moved under Deleted Items out of the sync, and its messages out of the mirror (T3.13)', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'receipts', displayName: 'Receipts' });
      graph.addFolder({ id: 'receipts-2026', displayName: '2026', parentFolderId: 'receipts' });
      await round();
      await mirror('in-receipts', 'receipts');
      await mirror('in-2026', 'receipts-2026');
      await mirror('in-inbox', 'inbox-id');
      expect(mirrored()).toEqual(['in-2026', 'in-inbox', 'in-receipts']);

      // This is what deleting a folder in Outlook does.
      graph.changeFolder('receipts', { parentFolderId: 'deleteditems-id' });
      await round();

      const folders = await stored();
      expect(folders.get('receipts')).toMatchObject({
        parentFolderId: 'deleteditems-id',
        synced: false,
      });
      // Graph reported no change for the folder below it. It is no longer synced all the same.
      expect(folders.get('receipts-2026')?.synced).toBe(false);
      expect(mirrored()).toEqual(['in-inbox']);
    });

    it('deletes a folder that Graph reports as removed, with its messages (T3.13)', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'receipts', displayName: 'Receipts' });
      graph.addFolder({ id: 'receipts-2026', displayName: '2026', parentFolderId: 'receipts' });
      await round();
      await mirror('in-receipts', 'receipts');
      await mirror('in-2026', 'receipts-2026');
      await mirror('in-inbox', 'inbox-id');

      graph.removeFolder('receipts');
      await round();

      const folders = await stored();
      expect(folders.has('receipts')).toBe(false);
      expect(folders.has('receipts-2026')).toBe(false);
      expect(folders.size).toBe(STANDARD.length);
      expect(mirrored()).toEqual(['in-inbox']);
    });

    it('takes a folder that has become hidden out of the sync, with the folders below it', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'receipts', displayName: 'Receipts' });
      graph.addFolder({ id: 'receipts-2026', displayName: '2026', parentFolderId: 'receipts' });
      await round();
      await mirror('in-2026', 'receipts-2026');

      graph.changeFolder('receipts', { isHidden: true });
      await round();

      const folders = await stored();
      expect(folders.get('receipts')).toMatchObject({ isHidden: true, synced: false });
      expect(folders.get('receipts-2026')?.synced).toBe(false);
      expect(mirrored()).toEqual([]);
    });

    it('syncs a folder again that is no longer hidden', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'receipts', displayName: 'Receipts', isHidden: true });
      await round();
      expect((await stored()).get('receipts')).toMatchObject({ isHidden: true, synced: false });

      graph.changeFolder('receipts', { isHidden: false });
      await round();

      expect((await stored()).get('receipts')).toMatchObject({ isHidden: false, synced: true });
    });

    it('syncs a folder again that was moved back out of Deleted Items', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'receipts', displayName: 'Receipts' });
      await round();
      graph.changeFolder('receipts', { parentFolderId: 'deleteditems-id' });
      await round();
      expect((await stored()).get('receipts')?.synced).toBe(false);

      graph.changeFolder('receipts', { parentFolderId: ROOT_FOLDER_ID });
      await round();

      expect((await stored()).get('receipts')).toMatchObject({
        parentFolderId: ROOT_FOLDER_ID,
        synced: true,
      });
    });
  });

  // Microsoft's rule for a delta listing: an item that has changed comes with its id and at least
  // the properties that changed. So an entry may leave out what stayed as it was.
  describe('a changed folder that Graph describes by what changed alone', () => {
    const NEW_LINK = `${GRAPH_ORIGIN}/v1.0/me/mailFolders/delta?$deltatoken=of-a-test`;

    /** The next answer of Graph: these entries, and the end of the listing. */
    const answerWith = (entries: Array<Record<string, unknown>>): void =>
      world.graph.answerNext(200, { value: entries, '@odata.deltaLink': NEW_LINK });

    it('keeps its place in the tree and its messages when only its new name comes', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'projects', displayName: 'Projects', parentFolderId: 'inbox-id' });
      await round();
      await setUp('projects');
      await mirror('in-projects', 'projects');

      answerWith([{ id: 'projects', displayName: 'Plans' }]);
      await round();

      const folder = (await stored()).get('projects');
      expect(folder).toMatchObject({
        parentFolderId: 'inbox-id',
        displayName: 'Plans',
        isHidden: false,
        synced: true,
      });
      expect(folder?.initialSyncedAt).not.toBeNull();
      expect(mirrored()).toEqual(['in-projects']);
      expect(state().folders_delta_link).toBe(NEW_LINK);
    });

    it('keeps its name when only its new place comes', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'projects', displayName: 'Projects', parentFolderId: 'inbox-id' });
      await round();
      await mirror('in-projects', 'projects');

      // This is what deleting a folder in Outlook does.
      answerWith([{ id: 'projects', parentFolderId: 'deleteditems-id' }]);
      await round();

      expect((await stored()).get('projects')).toMatchObject({
        parentFolderId: 'deleteditems-id',
        displayName: 'Projects',
        synced: false,
      });
      expect(mirrored()).toEqual([]);
    });

    it('keeps a hidden folder hidden when the entry does not say', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'hidden', displayName: 'Hidden', isHidden: true });
      await round();

      answerWith([{ id: 'hidden', displayName: 'Renamed' }]);
      await round();

      expect((await stored()).get('hidden')).toMatchObject({
        parentFolderId: ROOT_FOLDER_ID,
        displayName: 'Renamed',
        isHidden: true,
        synced: false,
      });
    });

    it('builds on the earlier entry when the listing names the folder twice', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'projects', displayName: 'Projects', parentFolderId: 'inbox-id' });
      await round();

      answerWith([
        { id: 'projects', displayName: 'Plans' },
        { id: 'projects', parentFolderId: 'archive-id' },
      ]);
      await round();

      expect((await stored()).get('projects')).toMatchObject({
        parentFolderId: 'archive-id',
        displayName: 'Plans',
        synced: true,
      });
    });

    it('takes out a folder that the listing names first and then marks as removed', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'projects', displayName: 'Projects' });
      await round();
      await mirror('in-projects', 'projects');

      answerWith([
        { id: 'projects', displayName: 'Plans' },
        { id: 'projects', '@removed': { reason: 'deleted' } },
      ]);
      await round();

      expect((await stored()).has('projects')).toBe(false);
      expect(mirrored()).toEqual([]);
    });

    it('keeps a folder that the listing marks as removed and then names again', async () => {
      await round();
      await mirror('in-archive', 'archive-id');

      answerWith([
        { id: 'archive-id', '@removed': { reason: 'changed' } },
        { id: 'archive-id', displayName: 'Archive', parentFolderId: ROOT_FOLDER_ID, isHidden: false },
      ]);
      await round();

      expect((await stored()).get('archive-id')).toMatchObject({
        wellKnownName: 'archive',
        synced: true,
      });
      expect(mirrored()).toEqual(['in-archive']);
    });

    it.each(['deleted', 'changed'])('takes out a folder that the listing marks as removed, whatever the reason: %s', async (reason) => {
      const { graph } = world;
      graph.addFolder({ id: 'projects', displayName: 'Projects' });
      await round();
      await mirror('in-projects', 'projects');

      answerWith([{ id: 'projects', '@removed': { reason } }]);
      await round();

      expect((await stored()).has('projects')).toBe(false);
      expect(mirrored()).toEqual([]);
    });

    it('takes a folder it does not know as not hidden when the entry does not say', async () => {
      await round();

      answerWith([{ id: 'travel', displayName: 'Travel', parentFolderId: ROOT_FOLDER_ID }]);
      await round();

      expect((await stored()).get('travel')).toMatchObject({ isHidden: false, synced: true });
    });

    it('fails, and stores nothing, when a folder it does not know comes without its name', async () => {
      const { mirror: stores } = world;
      await round();
      const folders = stores.folders.rows();
      const states = stores.syncStates.rows();

      answerWith([{ id: 'unknown', parentFolderId: 'inbox-id' }]);
      const failure = await failureOf(round());

      // The answer can be read. It is the stored tree that it does not fit.
      expect(failure).toBeInstanceOf(Error);
      expect(failure).not.toBeInstanceOf(ProviderError);
      expect(stores.folders.rows()).toEqual(folders);
      expect(stores.syncStates.rows()).toEqual(states);
    });
  });

  describe('a link that Graph no longer accepts', () => {
    it('lists every folder again, without a link', async () => {
      const { graph } = world;
      await round();
      const link = graph.lastLink('delta', 'folders');
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      graph.expireLinks();
      const before = graph.requests.length;

      await round();

      const [first, second] = graph.requests.slice(before);
      expect(first?.url).toBe(link);
      expect(second?.path).toBe('/v1.0/me/mailFolders/delta');
      expect(second?.query).toEqual({ $select: FOLDER_FIELDS });
      expect((await stored()).get('travel')?.synced).toBe(true);
      expect(state().folders_delta_link).toBe(graph.lastLink('delta', 'folders'));
      expect(state().folders_delta_link).not.toBe(link);
    });

    it('takes out a folder that the new listing does not contain, with its messages', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'receipts', displayName: 'Receipts' });
      await round();
      await mirror('in-receipts', 'receipts');
      await mirror('in-inbox', 'inbox-id');
      graph.removeFolder('receipts');
      graph.expireLinks();

      await round();

      const folders = await stored();
      expect(folders.has('receipts')).toBe(false);
      expect(folders.size).toBe(STANDARD.length);
      expect(mirrored()).toEqual(['in-inbox']);
    });

    it('counts none of the changes it read before Graph stopped accepting the link', async () => {
      const { graph } = world;
      graph.addFolder({ id: 'receipts', displayName: 'Receipts' });
      await round();
      // Two changes, on two pages. Before the second page is answered, the folder that the first
      // page named is deleted and Graph forgets its links.
      graph.maxPageSize = 1;
      graph.changeFolder('receipts', { displayName: 'Bills' });
      graph.changeFolder('archive-id', { displayName: 'Archiv' });
      let pages = 0;
      graph.intercept((request) => {
        if (request.path.endsWith('/mailFolders/delta')) {
          pages += 1;
          if (pages === 2) {
            graph.removeFolder('receipts');
            graph.expireLinks();
          }
        }
        return undefined;
      });

      await round();

      const folders = await stored();
      expect(folders.has('receipts')).toBe(false);
      expect(folders.get('archive-id')?.displayName).toBe('Archiv');
      expect(folders.size).toBe(STANDARD.length);
    });
  });

  describe('whole or nothing (T2.7)', () => {
    it('leaves the stored tree as it was when the listing is cut off, and the next round does its work', async () => {
      const { graph, mirror: stores } = world;
      graph.addFolder({ id: 'receipts', displayName: 'Receipts' });
      await round();
      const folders = stores.folders.rows();
      const states = stores.syncStates.rows();
      // Three changes, on two pages.
      graph.maxPageSize = 2;
      graph.changeFolder('archive-id', { displayName: 'Archiv' });
      graph.changeFolder('receipts', { parentFolderId: 'deleteditems-id' });
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      let pages = 0;
      const stop = graph.intercept((request) => {
        if (!request.path.endsWith('/mailFolders/delta')) {
          return undefined;
        }
        pages += 1;
        return pages === 2 ? refused : undefined;
      });

      const failure = await failureOf(round());

      expect(failure).toBeInstanceOf(ProviderError);
      expect(pages).toBe(2);
      expect(stores.folders.rows()).toEqual(folders);
      expect(stores.syncStates.rows()).toEqual(states);

      stop();
      await round();

      const now = await stored();
      expect(now.get('archive-id')?.displayName).toBe('Archiv');
      expect(now.get('receipts')?.synced).toBe(false);
      expect(now.get('travel')?.synced).toBe(true);
    });

    it('stores nothing when a well-known name cannot be resolved', async () => {
      const { graph, mirror: stores } = world;
      graph.intercept((request) =>
        request.path.endsWith('/mailFolders/archive') ? refused : undefined,
      );

      const failure = await failureOf(round());

      expect(failure).toBeInstanceOf(ProviderError);
      expect(stores.folders.rows()).toEqual([]);
      expect(state()).toMatchObject({ root_folder_id: null, folders_delta_link: null });
    });

    it('stores nothing when the mailbox has no root', async () => {
      const { graph, mirror: stores } = world;
      graph.intercept((request) =>
        request.path.endsWith('/mailFolders/msgfolderroot')
          ? { status: 404, body: graphError('ErrorItemNotFound') }
          : undefined,
      );

      const failure = await failureOf(round());

      expect(failure).toBeInstanceOf(Error);
      expect(failure).not.toBeInstanceOf(ProviderError);
      expect(stores.folders.rows()).toEqual([]);
      expect(state()).toMatchObject({ root_folder_id: null, folders_delta_link: null });
    });

    it('changes nothing when the folders that are stored cannot be read (step 1)', async () => {
      const { accountId, graph, mirror: stores } = world;
      graph.addFolder({ id: 'receipts', displayName: 'Receipts' });
      await round();
      await mirror('in-receipts', 'receipts');
      const folders = stores.folders.rows();
      const states = stores.syncStates.rows();
      const broken = new Error('The database is away.');
      const sync = createSync({
        accountId,
        mailbox: world.mailbox('background'),
        accounts: world.accounts,
        syncStates: stores.syncStates,
        folders: {
          ...stores.folders,
          list: async () => {
            throw broken;
          },
        },
        messages: stores.messages,
        deliveries: world.deliveries,
      });

      // Folders that cannot be read are not folders that are gone.
      expect(await failureOf(sync.runFolderRound())).toBe(broken);
      expect(stores.folders.rows()).toEqual(folders);
      expect(stores.syncStates.rows()).toEqual(states);
      expect(mirrored()).toEqual(['in-receipts']);
    });

    it('changes nothing when the mailbox cannot be reached through Graph', async () => {
      const { graph, mirror: stores } = world;
      graph.addFolder({ id: 'receipts', displayName: 'Receipts' });
      await round();
      await mirror('in-receipts', 'receipts');
      const folders = stores.folders.rows();
      const states = stores.syncStates.rows();
      graph.mailboxEnabled = false;

      const failure = await failureOf(round());

      expect(failure).toMatchObject({ code: 'MAILBOX_NOT_AVAILABLE' });
      expect(stores.folders.rows()).toEqual(folders);
      expect(stores.syncStates.rows()).toEqual(states);
      expect(mirrored()).toEqual(['in-receipts']);
    });

    it('starts again when another round has stored its tree first, and keeps the newer tree', async () => {
      const { graph } = world;
      // The first round has listed the folders, and is held while it resolves their names.
      const held = graph.holdFirst((request) => request.path.endsWith('/mailFolders/inbox'));
      const first = round();
      await held.arrived;
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      await round();
      const newer = graph.lastLink('delta', 'folders');
      expect(state().folders_delta_link).toBe(newer);

      held.release();
      await first;

      // It did not put its own tree, which lacks the new folder, over the newer one.
      expect((await stored()).get('travel')?.synced).toBe(true);
      // It read the changes again, from the link the newer round had stored.
      expect(graph.requests.map((request) => request.url)).toContain(newer);
      expect(state().folders_delta_link).toBe(graph.lastLink('delta', 'folders'));
      expect(state().folders_delta_link).not.toBe(newer);
    });

    it('starts again when another round stores its tree after it has read the link and before it reads the folders (step 1)', async () => {
      const { graph, mirror: stores, accountId } = world;
      await round();
      const older = graph.lastLink('delta', 'folders');
      // Step 1 takes two reads: the link with the root, and the folders. Just before the later
      // of the two, whichever it is, another round finds a new folder and stores its tree.
      const asked = new Set<'link' | 'folders'>();
      let newer: string | null = null;
      const beforeItReads = async (what: 'link' | 'folders'): Promise<void> => {
        asked.add(what);
        if (asked.size === 2 && newer === null) {
          graph.addFolder({ id: 'travel', displayName: 'Travel' });
          await round();
          newer = graph.lastLink('delta', 'folders');
        }
      };
      // Every tree that the round hands to the store: the link it goes with, and the answer.
      const handed: Array<{ oldLink: string | null; stored: boolean }> = [];
      const sync = createSync({
        accountId,
        mailbox: world.mailbox('background'),
        accounts: world.accounts,
        syncStates: {
          ...stores.syncStates,
          async get(account) {
            await beforeItReads('link');
            return stores.syncStates.get(account);
          },
        },
        folders: {
          ...stores.folders,
          async list(account) {
            await beforeItReads('folders');
            return stores.folders.list(account);
          },
          async storeTree(account, tree) {
            const wasStored = await stores.folders.storeTree(account, tree);
            handed.push({ oldLink: tree.oldLink, stored: wasStored });
            return wasStored;
          },
        },
        messages: stores.messages,
        deliveries: world.deliveries,
      });

      await sync.runFolderRound();

      // The other round stored its tree, under a link of its own.
      expect(newer).not.toBeNull();
      expect(newer).not.toBe(older);
      // The link was read first, so the first tree went to the store with the older link and
      // was refused (step 4). The round then started again, from the link of the other round.
      // Had the folders been read first, the older folders would have gone with the newer link,
      // and the store would have taken them.
      expect(handed).toEqual([
        { oldLink: older, stored: false },
        { oldLink: newer, stored: true },
      ]);
      // So the folder that the other round found is still in the tree.
      expect((await stored()).get('travel')).toMatchObject({ displayName: 'Travel', synced: true });
      expect(state().folders_delta_link).toBe(graph.lastLink('delta', 'folders'));
      expect(state().folders_delta_link).not.toBe(newer);
    });

    it('fails when another round gets in first for the third time', async () => {
      const { graph, mirror: stores, accountId } = world;
      let attempts = 0;
      const folders: FolderStore = {
        ...stores.folders,
        // Another round stores its tree just before this one does, every time.
        async storeTree(account, tree) {
          attempts += 1;
          await stores.folders.storeTree(account, {
            ...tree,
            newLink: `${tree.newLink}&round-of-another=${attempts}`,
          });
          return stores.folders.storeTree(account, tree);
        },
      };
      const sync = createSync({
        accountId,
        mailbox: world.mailbox('background'),
        accounts: world.accounts,
        syncStates: stores.syncStates,
        folders,
        messages: stores.messages,
        deliveries: world.deliveries,
      });

      const failure = await failureOf(sync.runFolderRound());

      expect(failure).toBeInstanceOf(Error);
      expect(failure).not.toBeInstanceOf(ProviderError);
      expect(attempts).toBe(3);
      // Each attempt started from the link of the round that had overtaken the one before.
      const listings = graph.requests.filter((request) =>
        request.path.endsWith('/mailFolders/delta'),
      );
      expect(listings).toHaveLength(3);
      expect(state().folders_delta_link).toMatch(/&round-of-another=3$/);
    });

    it('fails for an account that has no sync state, and asks Graph nothing', async () => {
      const other = await createSyncWorld();

      const failure = await failureOf(other.sync().runFolderRound());

      expect(failure).toBeInstanceOf(Error);
      expect(other.graph.requests).toEqual([]);
      expect(other.mirror.folders.rows()).toEqual([]);
    });
  });

  describe('folders that are still to load (step 5)', () => {
    const syncedFolders = async (): Promise<string[]> =>
      [...(await stored()).values()].filter((folder) => folder.synced).map((folder) => folder.id);

    it('requests a catch-up when a synced folder is not set up', async () => {
      const { graph } = world;
      await round();
      await completeMailboxSetup();
      for (const id of await syncedFolders()) {
        await setUp(id);
      }
      expect(state().catch_up_requested_at).toBeNull();
      graph.addFolder({ id: 'travel', displayName: 'Travel' });
      const before = Date.now();

      await round();

      const requested = state().catch_up_requested_at;
      expect(requested).not.toBeNull();
      expect(Date.parse(requested ?? '')).toBeGreaterThanOrEqual(before);
      expect(Date.parse(requested ?? '')).toBeLessThanOrEqual(Date.now());
    });

    it('requests a catch-up when the setup of a synced folder was cut off after it had its window', async () => {
      await round();
      await completeMailboxSetup();
      for (const id of await syncedFolders()) {
        if (id !== 'archive-id') {
          await setUp(id);
        }
      }
      // The setup of the Archive has stored its first messages and its window, and no more.
      const begun = await world.mirror.folders.beginSetup(world.accountId, 'archive-id', {
        syncedFrom: '1970-01-01T00:00:00Z',
      });
      expect(begun).toBe(true);
      expect(state().catch_up_requested_at).toBeNull();

      await round();

      expect(state().catch_up_requested_at).not.toBeNull();
    });

    it('requests a catch-up for a new folder while another catch-up is running', async () => {
      const { graph, mirror: stores, accountId } = world;
      await round();
      await completeMailboxSetup();
      for (const id of await syncedFolders()) {
        await setUp(id);
      }
      // A catch-up is running, and it has read the list of the folders already.
      expect(await stores.syncStates.claimCatchUp(accountId, new Date().toISOString())).toBe(true);
      graph.addFolder({ id: 'travel', displayName: 'Travel' });

      await round();

      expect(state().catch_up_requested_at).not.toBeNull();
    });

    it('requests none while the mailbox setup is not complete', async () => {
      await round();

      expect((await syncedFolders()).length).toBeGreaterThan(0);
      expect(state().catch_up_requested_at).toBeNull();
    });

    it('requests none when every synced folder is set up, and leaves them set up', async () => {
      const { graph } = world;
      await round();
      await completeMailboxSetup();
      for (const id of await syncedFolders()) {
        await setUp(id);
      }
      const inbox = (await stored()).get('inbox-id');
      graph.changeFolder('archive-id', { displayName: 'Archiv' });
      // A new folder, and not one to sync.
      graph.addFolder({ id: 'old-mail', displayName: 'Old', parentFolderId: 'deleteditems-id' });

      await round();

      expect(state().catch_up_requested_at).toBeNull();
      const folders = await stored();
      expect(folders.get('old-mail')?.synced).toBe(false);
      expect(folders.get('inbox-id')).toEqual(inbox);
      expect(folders.get('archive-id')).toMatchObject({
        displayName: 'Archiv',
        initialSyncedAt: '2026-12-21T09:00:00.000Z',
      });
    });
  });
});
