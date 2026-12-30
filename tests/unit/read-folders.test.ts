import type { TreeFolder } from '../../src/db/folders';
import { messageCursor } from '../../src/read/cursor';
import { addAccount, createApiWorld, fillMirror, signedIn, watched } from '../helpers/api-world';
import type { ApiWorld } from '../helpers/api-world';
import { graphError } from '../helpers/fake-graph';
import { storeTestFolder } from '../helpers/mirror-store-suite';
import { throughTheWaits } from '../helpers/sync-world';

// The folder list (CONTRACT.md 4.7): `GET /api/v1/folders`. It returns the account's synced
// folders as a flat list, which the UI builds its tree from. It reads the mirror and never
// calls Graph.

const FOLDERS = '/api/v1/folders';
const ARCHIVE_MESSAGES = '/v1.0/me/mailFolders/archive-id/messages';

interface ListedFolder {
  id: string;
  parentFolderId: string | null;
  displayName: string;
  wellKnownName: string | null;
  syncedAt: string | null;
}

interface ListBody {
  data: ListedFolder[];
  meta: { pageSize: number; nextCursor: string | null };
}

interface Failure {
  error: { code: string; message: string; details: Array<{ path: string; message: string }> };
}

const list = (world: ApiWorld, jwt: string, query = ''): Promise<Response> =>
  world.call(world.handlers.folders, 'GET', `${FOLDERS}${query}`, { jwt });

const listed = async (response: Response): Promise<ListBody> => {
  expect(response.status).toBe(200);
  return (await response.json()) as ListBody;
};

const failureOf = async (response: Response): Promise<Failure> => (await response.json()) as Failure;

/** More pages than any list of these tests has. */
const MOST_PAGES = 50;

/**
 * The ids on every page, read as the UI reads the list: until `nextCursor` is null. `between`
 * is what happens to the mirror after a page that another one follows.
 */
async function everyPage(
  world: ApiWorld,
  jwt: string,
  pageSize: number,
  between: (page: number, ids: string[]) => Promise<void> = async () => undefined,
): Promise<string[][]> {
  const pages: string[][] = [];
  let cursor: string | null = null;
  // A list whose cursor leads to nothing new has no end. The test then fails, and does not hang.
  while (pages.length < MOST_PAGES) {
    const params = new URLSearchParams({ pageSize: String(pageSize), ...(cursor === null ? {} : { cursor }) });
    const body: ListBody = await listed(await list(world, jwt, `?${params.toString()}`));
    const ids = body.data.map((folder) => folder.id);
    pages.push(ids);
    cursor = body.meta.nextCursor;
    if (cursor === null) {
      return pages;
    }
    await between(pages.length, ids);
  }
  throw new Error(`The list has not ended after ${MOST_PAGES} pages.`);
}

/**
 * Stores the account's folder tree anew, as the folder round does when Outlook has changed
 * (5.5). `change` is given the folders that the mirror holds, and gives back those of the new
 * tree.
 */
async function storeChangedTree(
  world: ApiWorld,
  accountId: string,
  change: (folders: TreeFolder[]) => TreeFolder[],
): Promise<void> {
  const state = await world.mirror.syncStates.get(accountId);
  const link = state?.foldersDeltaLink ?? null;
  const stored = await world.mirror.folders.storeTree(accountId, {
    oldLink: link,
    newLink: `${link ?? ''}&then=another-round`,
    rootFolderId: state?.rootFolderId ?? null,
    folders: change(await world.mirror.folders.list(accountId)),
  });
  if (!stored) {
    throw new Error('The folder tree was not stored.');
  }
}

// So long that any end that a cursor could have been given has come.
const A_CENTURY_MS = 100 * 365 * 24 * 60 * 60 * 1000;

const MOMENT = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d+)?Z$/;

describe('GET /api/v1/folders (4.7)', () => {
  test('returns the synced folders in the order of their ids, as the contract shapes them (6.3)', async () => {
    const { world, jwt } = await signedIn({}, ({ graph }) => {
      graph.addFolder({ id: 'projects', displayName: 'Projects' });
      graph.addFolder({ id: 'alpha', displayName: 'Alpha', parentFolderId: 'projects' });
      graph.addFolder({ id: 'in-the-inbox', displayName: 'Receipts', parentFolderId: 'inbox-id' });
    });

    const response = await list(world, jwt);

    expect(response.status).toBe(200);
    expect(response.headers.get('content-type')).toBe('application/json; charset=utf-8');
    const body = (await response.json()) as ListBody;
    expect(Object.keys(body).sort()).toEqual(['data', 'meta']);
    expect(body.meta).toEqual({ pageSize: 100, nextCursor: null });
    const moment = expect.stringMatching(MOMENT) as unknown as string;
    expect(body.data).toEqual([
      { id: 'alpha', parentFolderId: 'projects', displayName: 'Alpha', wellKnownName: null, syncedAt: moment },
      { id: 'archive-id', parentFolderId: null, displayName: 'Archive', wellKnownName: 'archive', syncedAt: moment },
      { id: 'in-the-inbox', parentFolderId: 'inbox-id', displayName: 'Receipts', wellKnownName: null, syncedAt: moment },
      { id: 'inbox-id', parentFolderId: null, displayName: 'Inbox', wellKnownName: 'inbox', syncedAt: moment },
      { id: 'projects', parentFolderId: null, displayName: 'Projects', wellKnownName: null, syncedAt: moment },
    ]);
  });

  test('never lists a folder that is not synced', async () => {
    const { world, jwt } = await signedIn({}, ({ graph }) => {
      graph.addFolder({ id: 'hidden', displayName: 'Hidden', isHidden: true });
      graph.addFolder({ id: 'under-hidden', displayName: 'Under a hidden one', parentFolderId: 'hidden' });
      graph.addFolder({ id: 'deleted', displayName: 'Deleted by the user', parentFolderId: 'deleteditems-id' });
    });
    // The mirror knows them all, and keeps them as folders that are not synced.
    expect(world.mirror.folders.rows().map((row) => row.id)).toEqual(
      expect.arrayContaining(['hidden', 'under-hidden', 'deleted', 'sentitems-id', 'drafts-id', 'junkemail-id']),
    );

    const { data } = await listed(await list(world, jwt));

    expect(data.map((folder) => folder.id)).toEqual(['archive-id', 'inbox-id']);
  });

  test('syncedAt is null while the first messages of a folder are still loading', async () => {
    const { world, jwt } = await signedIn({}, ({ graph }) => {
      // The Archive cannot be loaded, so its first load has not ended.
      graph.intercept((request) =>
        request.path === ARCHIVE_MESSAGES ? { status: 403, body: graphError('ErrorAccessDenied') } : undefined,
      );
    });

    const { data } = await listed(await list(world, jwt));

    const byId = new Map(data.map((folder) => [folder.id, folder]));
    expect(byId.get('archive-id')?.syncedAt).toBeNull();
    expect(byId.get('inbox-id')?.syncedAt).toMatch(MOMENT);
    // The moment is the one at which the load of the folder ended.
    expect(byId.get('inbox-id')?.syncedAt).toBe(
      world.mirror.folders.rows().find((row) => row.id === 'inbox-id')?.initial_synced_at,
    );
  });

  describe('pages', () => {
    const many = ({ graph }: ApiWorld): void => {
      for (const letter of ['b', 'd', 'a', 'c', 'e']) {
        graph.addFolder({ id: `folder-${letter}`, displayName: `Folder ${letter.toUpperCase()}` });
      }
    };
    const EVERY_ID = ['archive-id', 'folder-a', 'folder-b', 'folder-c', 'folder-d', 'folder-e', 'inbox-id'];

    test('a page holds 100 folders unless the request says otherwise', async () => {
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        for (let number = 1; number <= 103; number += 1) {
          graph.addFolder({ id: `folder-${String(number).padStart(3, '0')}`, displayName: `Folder ${number}` });
        }
      });

      const first = await listed(await list(world, jwt));

      expect(first.data).toHaveLength(100);
      expect(first.meta.pageSize).toBe(100);
      expect(first.meta.nextCursor).toMatch(/^[A-Za-z0-9_-]+$/);
      const second = await listed(await list(world, jwt, `?cursor=${first.meta.nextCursor ?? ''}`));
      // 103 folders of the user's, and the Inbox and the Archive.
      expect(second.data).toHaveLength(5);
      expect(second.meta).toEqual({ pageSize: 100, nextCursor: null });
    });

    test.each([1, 2, 3, 6])('following nextCursor with pageSize=%i returns every folder exactly once', async (pageSize) => {
      const { world, jwt } = await signedIn({}, many);

      const pages = await everyPage(world, jwt, pageSize);

      expect(pages.flat()).toEqual(EVERY_ID);
      expect(pages.slice(0, -1).every((page) => page.length === pageSize)).toBe(true);
    });

    test('a folder that is renamed between two pages stays in its place (4.7)', async () => {
      const { world, jwt, accountId } = await signedIn({}, many);
      // By its new name the first of the two, which the first page holds, would be the last
      // folder of the list, and the second, which a later page holds, would be the first.
      const renamed = new Map([
        ['folder-a', 'Zulu'],
        ['folder-e', 'Aardvark'],
      ]);

      const pages = await everyPage(world, jwt, 2, async (page) => {
        if (page === 1) {
          await storeChangedTree(world, accountId, (folders) =>
            folders.map((folder) => ({ ...folder, displayName: renamed.get(folder.id) ?? folder.displayName })),
          );
        }
      });

      expect(pages.flat()).toEqual(EVERY_ID);
      // The list has the new names: by name its order is no longer that of the ids.
      const { data } = await listed(await list(world, jwt));
      expect(data.map((folder) => folder.displayName)).toEqual([
        'Archive',
        'Zulu',
        'Folder B',
        'Folder C',
        'Folder D',
        'Aardvark',
        'Inbox',
      ]);
    });

    test('a folder that is added between two pages makes no other come twice (C-6)', async () => {
      const { world, jwt, accountId } = await signedIn({}, many);

      const pages = await everyPage(world, jwt, 2, async (page) => {
        // By its id the new folder comes before everything that the list holds.
        await storeChangedTree(world, accountId, (folders) => [
          ...folders,
          storeTestFolder(`added-after-page-${page}`, { parentFolderId: 'inbox-id' }),
        ]);
      });

      expect(pages.flat()).toEqual(EVERY_ID);
      // The folders were added: the list holds one for each page that another followed.
      const { data } = await listed(await list(world, jwt));
      expect(data.map((folder) => folder.id)).toEqual([
        'added-after-page-1',
        'added-after-page-2',
        'added-after-page-3',
        ...EVERY_ID,
      ]);
    });

    test.each<[string, (world: ApiWorld, accountId: string, id: string) => Promise<void>]>([
      ['is deleted', (world, accountId, id) => world.mirror.folders.remove(accountId, id)],
      [
        'is no longer synced',
        (world, accountId, id) =>
          storeChangedTree(world, accountId, (folders) =>
            folders.map((folder) => (folder.id === id ? { ...folder, synced: false } : folder)),
          ),
      ],
    ])('a folder that %s between two pages takes no other with it (C-6)', async (_how, leave) => {
      const { world, jwt, accountId } = await signedIn({}, many);

      const pages = await everyPage(world, jwt, 2, async (_page, ids) => {
        // The folder that the cursor stands for is gone when the next page is asked for.
        await leave(world, accountId, ids[ids.length - 1]);
      });

      expect(pages.flat()).toEqual(EVERY_ID);
      // The folders have left the list: the last one of each page that another followed.
      const { data } = await listed(await list(world, jwt));
      expect(data.map((folder) => folder.id)).toEqual(['archive-id', 'folder-b', 'folder-d', 'inbox-id']);
    });

    test('a cursor does not expire: a hundred years on it leads to the page that follows (3.1)', async () => {
      const { world, jwt, accountId } = await signedIn({}, many);
      const first = await listed(await list(world, jwt, '?pageSize=3'));

      jest.useFakeTimers();
      try {
        jest.advanceTimersByTime(A_CENTURY_MS);
        // The JWT of the sign-in ran out after a day (3.2), so the account has a new one.
        const second = await throughTheWaits(
          list(world, world.jwtFor(accountId), `?pageSize=3&cursor=${first.meta.nextCursor ?? ''}`).then(listed),
        );

        expect(first.data.map((folder) => folder.id)).toEqual(EVERY_ID.slice(0, 3));
        expect(second.data.map((folder) => folder.id)).toEqual(EVERY_ID.slice(3, 6));
      } finally {
        jest.useRealTimers();
      }
    });

    test('a folder names its parent also when the parent is on another page (4.7)', async () => {
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        graph.addFolder({ id: 'z-projects', displayName: 'Projects' });
        graph.addFolder({ id: 'a-alpha', displayName: 'Alpha', parentFolderId: 'z-projects' });
      });

      const first = await listed(await list(world, jwt, '?pageSize=2'));
      const second = await listed(await list(world, jwt, `?pageSize=2&cursor=${first.meta.nextCursor ?? ''}`));

      expect([first, second].map((page) => page.data.map((folder) => [folder.id, folder.parentFolderId]))).toEqual([
        [['a-alpha', 'z-projects'], ['archive-id', null]],
        [['inbox-id', null], ['z-projects', null]],
      ]);
    });

    // A folder can be deleted in Outlook while the UI reads the list. The cursor stays a place,
    // also when nothing is left behind it.
    test('a page is empty, and the last one, when every folder after its place has gone since', async () => {
      const { world, jwt, accountId } = await signedIn({}, ({ graph }) => {
        graph.addFolder({ id: 'projects', displayName: 'Projects' });
      });

      const pages = await everyPage(world, jwt, 2, () => world.mirror.folders.remove(accountId, 'projects'));

      expect(pages).toEqual([['archive-id', 'inbox-id'], []]);
    });

    test('nextCursor is null when nothing comes after the page, even a full one', async () => {
      const { world, jwt } = await signedIn({}, many);

      const body = await listed(await list(world, jwt, '?pageSize=7'));

      expect(body.data).toHaveLength(7);
      expect(body.meta).toEqual({ pageSize: 7, nextCursor: null });
    });

    test('pageSize=100 is the largest page that a request may ask for', async () => {
      const { world, jwt } = await signedIn({}, many);

      const body = await listed(await list(world, jwt, '?pageSize=100'));

      expect(body.data.map((folder) => folder.id)).toEqual(EVERY_ID);
      expect(body.meta).toEqual({ pageSize: 100, nextCursor: null });
    });
  });

  describe('400 VALIDATION_ERROR', () => {
    const INTEGER = 'must be an integer from 1 to 100';
    const cases: Array<[string, string, Array<{ path: string; message: string }>]> = [
      ['pageSize is 0', '?pageSize=0', [{ path: 'pageSize', message: INTEGER }]],
      ['pageSize is 101', '?pageSize=101', [{ path: 'pageSize', message: INTEGER }]],
      ['pageSize is negative', '?pageSize=-5', [{ path: 'pageSize', message: INTEGER }]],
      ['pageSize is a fraction', '?pageSize=2.5', [{ path: 'pageSize', message: INTEGER }]],
      ['pageSize is a word', '?pageSize=all', [{ path: 'pageSize', message: INTEGER }]],
      ['pageSize is empty', '?pageSize=', [{ path: 'pageSize', message: INTEGER }]],
      ['the cursor is empty', '?cursor=', [{ path: 'cursor', message: 'cannot be read' }]],
      ['the cursor is no cursor', '?cursor=not-a-cursor', [{ path: 'cursor', message: 'cannot be read' }]],
      [
        'the cursor is that of the message list',
        `?cursor=${messageCursor({ receivedDateTime: '2026-12-14T09:30:12Z', id: 'inbox-id' })}`,
        [{ path: 'cursor', message: 'cannot be read' }],
      ],
      [
        'both are wrong',
        '?cursor=x&pageSize=0',
        [
          { path: 'pageSize', message: INTEGER },
          { path: 'cursor', message: 'cannot be read' },
        ],
      ],
    ];

    test.each(cases)('when %s', async (_when, query, details) => {
      const { world, jwt } = await signedIn();

      const response = await list(world, jwt, query);

      expect(response.status).toBe(400);
      expect(await failureOf(response)).toEqual({
        error: { code: 'VALIDATION_ERROR', message: 'The request is not valid.', details },
      });
    });

    test('the request is checked before any other work, but after the JWT (3.1)', async () => {
      const asked: string[] = [];
      const { world, jwt } = await signedIn({ stores: watched(asked) });
      asked.length = 0;

      const response = await list(world, jwt, '?pageSize=0');

      expect(response.status).toBe(400);
      expect(asked).toEqual(['accounts.getTokens']);
    });
  });

  test('ignores query parameters it does not know (3.1)', async () => {
    const { world, jwt } = await signedIn();

    const body = await listed(await list(world, jwt, '?folderId=inbox-id&limit=1&pageSize=1'));

    expect(body.data.map((folder) => folder.id)).toEqual(['archive-id']);
  });

  describe('one account never sees the folders of another (C-4)', () => {
    test('the list of each account holds its own folders alone', async () => {
      const { world, jwt } = await signedIn();
      const other = await addAccount(world);
      await fillMirror(world, other, [
        storeTestFolder('their-folder'),
        storeTestFolder('their-child', { parentFolderId: 'their-folder' }),
      ]);

      const mine = await listed(await list(world, jwt));
      const theirs = await listed(await list(world, world.jwtFor(other)));

      expect(mine.data.map((folder) => folder.id)).toEqual(['archive-id', 'inbox-id']);
      expect(theirs.data).toEqual([
        { id: 'their-child', parentFolderId: 'their-folder', displayName: 'Folder their-child', wellKnownName: null, syncedAt: null },
        { id: 'their-folder', parentFolderId: null, displayName: 'Folder their-folder', wellKnownName: null, syncedAt: null },
      ]);
    });

    test('a cursor of one account marks a place and grants nothing (3.1)', async () => {
      const { world, jwt } = await signedIn();
      const other = await addAccount(world);
      await fillMirror(world, other, [storeTestFolder('a-first'), storeTestFolder('z-last')]);
      const { meta } = await listed(await list(world, jwt, '?pageSize=1'));

      const body = await listed(await list(world, world.jwtFor(other), `?cursor=${meta.nextCursor ?? ''}`));

      // What comes after `archive-id` in their own list.
      expect(body.data.map((folder) => folder.id)).toEqual(['z-last']);
    });
  });

  test('names the Inbox and the Archive, and no other folder (6.3)', async () => {
    const world = createApiWorld();
    const accountId = await addAccount(world);
    // A mirror as no sync leaves it: a synced folder under a name that the API does not have.
    await fillMirror(world, accountId, [
      storeTestFolder('a', { wellKnownName: 'inbox' }),
      storeTestFolder('b', { wellKnownName: 'archive' }),
      storeTestFolder('c', { wellKnownName: 'conversationhistory' }),
    ]);

    const { data } = await listed(await list(world, world.jwtFor(accountId)));

    expect(data.map((folder) => [folder.id, folder.wellKnownName])).toEqual([
      ['a', 'inbox'],
      ['b', 'archive'],
      ['c', null],
    ]);
  });

  test('gives the Inbox and the Archive the names they have in the language of the mailbox (4.7)', async () => {
    const world = createApiWorld();
    const accountId = await addAccount(world);
    await fillMirror(world, accountId, [
      storeTestFolder('a', { wellKnownName: 'inbox', displayName: 'Posteingang' }),
      storeTestFolder('b', { wellKnownName: 'archive', displayName: 'Archiv' }),
    ]);

    const { data } = await listed(await list(world, world.jwtFor(accountId)));

    expect(data.map((folder) => folder.displayName)).toEqual(['Posteingang', 'Archiv']);
  });

  test('an account whose mailbox is not set up has no folders yet', async () => {
    const world = createApiWorld();
    const accountId = await addAccount(world);

    const body = await listed(await list(world, world.jwtFor(accountId)));

    expect(body).toEqual({ data: [], meta: { pageSize: 100, nextCursor: null } });
  });

  test('reads the mirror and never calls Graph', async () => {
    const asked: string[] = [];
    const { world, jwt } = await signedIn({ stores: watched(asked) });
    const before = world.graph.requests.length;
    const tokenRequests = world.microsoft.requests.length;
    asked.length = 0;

    await list(world, jwt);

    expect(world.graph.requests).toHaveLength(before);
    expect(world.microsoft.requests).toHaveLength(tokenRequests);
    expect([...asked].sort()).toEqual(['accounts.getTokens', 'folders.pageSynced', 'syncStates.get']);
  });

  test('without a JWT the answer is 401 UNAUTHENTICATED', async () => {
    const { world } = await signedIn();

    const response = await world.call(world.handlers.folders, 'GET', FOLDERS);

    expect(response.status).toBe(401);
    expect((await failureOf(response)).error.code).toBe('UNAUTHENTICATED');
  });

  // The list needs two readings: the page, and the root of the tree, by which it tells a top-level
  // folder. Without the second a top-level folder would name a parent that no list holds.
  test('a store that cannot name the root of the tree is answered 500 INTERNAL_ERROR as well', async () => {
    let fails = false;
    const { world, jwt } = await signedIn({
      stores: (stores) => ({
        ...stores,
        syncStates: {
          ...stores.syncStates,
          get: async (accountId) => {
            if (fails) {
              throw new Error('The sync state could not be read.');
            }
            return stores.syncStates.get(accountId);
          },
        },
      }),
    });
    fails = true;

    const response = await list(world, jwt);

    expect(response.status).toBe(500);
    expect((await failureOf(response)).error.code).toBe('INTERNAL_ERROR');
    expect(world.logged).toEqual([
      {
        level: 'error',
        event: 'request-failed',
        fields: { failure: 'Error', message: 'The sync state could not be read.' },
      },
    ]);
  });

  // Both readings go to one database, so when it cannot be reached both fail. A failure that
  // nobody waits for ends the process, and with it every request that the instance is answering.
  // Jest fails the test for it.
  test('when both of its readings fail the answer is 500 INTERNAL_ERROR, and no failure is left over', async () => {
    let fails = false;
    const read = async <T>(reading: () => Promise<T>): Promise<T> => {
      if (fails) {
        throw new Error('The database could not be reached.');
      }
      return reading();
    };
    const { world, jwt } = await signedIn({
      stores: (stores) => ({
        ...stores,
        syncStates: { ...stores.syncStates, get: (id) => read(() => stores.syncStates.get(id)) },
        folders: { ...stores.folders, pageSynced: (id, page) => read(() => stores.folders.pageSynced(id, page)) },
      }),
    });
    fails = true;

    const response = await list(world, jwt);
    // Node reports a failure that nobody waits for once the work at hand is done.
    await new Promise<void>((resolve) => {
      setImmediate(resolve);
    });

    expect(response.status).toBe(500);
    expect((await failureOf(response)).error.code).toBe('INTERNAL_ERROR');
  });

  test('a store that fails is answered 500 INTERNAL_ERROR, and the log says why', async () => {
    const { world, jwt } = await signedIn({
      stores: (stores) => ({
        ...stores,
        folders: {
          ...stores.folders,
          pageSynced: async () => {
            throw new Error('The store could not be read.');
          },
        },
      }),
    });

    const response = await list(world, jwt);

    expect(response.status).toBe(500);
    expect(await failureOf(response)).toEqual({
      error: { code: 'INTERNAL_ERROR', message: 'The engine could not handle the request.', details: [] },
    });
    expect(world.logged).toEqual([
      { level: 'error', event: 'request-failed', fields: { failure: 'Error', message: 'The store could not be read.' } },
    ]);
  });
});
