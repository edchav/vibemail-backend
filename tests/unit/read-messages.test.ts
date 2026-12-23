import { ApiError } from '../../src/middleware/error';
import { folderCursor } from '../../src/read/cursor';
import { isMessagePath, messageIdOf } from '../../src/read/request';
import type { Message, MessageSummary } from '../../src/types/message';
import { addAccount, createApiWorld, fillMirror, jsonOf, signedIn, watched } from '../helpers/api-world';
import type { ApiWorld } from '../helpers/api-world';
import { graphError } from '../helpers/fake-graph';
import { storeTestFolder, storeTestMessage } from '../helpers/mirror-store-suite';
import { addMail, receivedAt } from '../helpers/sync-world';

// The two endpoints that read messages (CONTRACT.md 4.2 and 4.6): the list, which leaves the
// bodies out, and one message with its body. Both read the mirror and never call Graph. The
// tests call the handlers as their function files export them (8.5), with a JWT of an account
// that has signed in.

const MESSAGES = '/api/v1/messages';
const ARCHIVE_MESSAGES = '/v1.0/me/mailFolders/archive-id/messages';

const SUMMARY_KEYS = [
  'bccRecipients',
  'bodyPreview',
  'categories',
  'ccRecipients',
  'conversationId',
  'fetchedAt',
  'flagStatus',
  'from',
  'hasAttachments',
  'id',
  'importance',
  'inferenceClassification',
  'internetMessageId',
  'isRead',
  'lastModifiedDateTime',
  'parentFolderId',
  'receivedDateTime',
  'replyTo',
  'sender',
  'sentDateTime',
  'subject',
  'toRecipients',
  'webLink',
];

interface ListBody {
  data: MessageSummary[];
  meta: { pageSize: number; nextCursor: string | null };
}

interface Failure {
  error: { code: string; message: string; details: Array<{ path: string; message: string }> };
}

const list = (world: ApiWorld, jwt: string, query = ''): Promise<Response> =>
  world.call(world.handlers.messages, 'GET', `${MESSAGES}${query}`, { jwt });

const one = (world: ApiWorld, jwt: string, id: string): Promise<Response> =>
  world.call(world.handlers.message, 'GET', `${MESSAGES}/${encodeURIComponent(id)}`, { jwt });

const listed = async (response: Response): Promise<ListBody> => {
  expect(response.status).toBe(200);
  return (await response.json()) as ListBody;
};

const failureOf = async (response: Response): Promise<Failure> => (await response.json()) as Failure;

/** More pages than any list of these tests has. */
const MOST_PAGES = 50;

/** The ids on every page of the list, read as the UI reads it: until `nextCursor` is null. */
async function everyPage(
  world: ApiWorld,
  jwt: string,
  query: Record<string, string> = {},
  between: (page: number, ids: string[]) => Promise<void> = async () => undefined,
): Promise<string[][]> {
  const pages: string[][] = [];
  let cursor: string | null = null;
  // A list whose cursor leads to nothing new has no end. The test then fails, and does not hang.
  while (pages.length < MOST_PAGES) {
    const params = new URLSearchParams({ ...query, ...(cursor === null ? {} : { cursor }) });
    const body: ListBody = await listed(await list(world, jwt, `?${params.toString()}`));
    const ids = body.data.map((message) => message.id);
    pages.push(ids);
    cursor = body.meta.nextCursor;
    if (cursor === null) {
      return pages;
    }
    await between(pages.length, ids);
  }
  throw new Error(`The list has not ended after ${MOST_PAGES} pages.`);
}

/** The ids of `addMail` in the order of the list: the newest first, and then by id downwards. */
const newestFirst = (...folders: string[][]): string[] =>
  folders
    .flat()
    .sort((left, right) => {
      const [first, second] = [left.slice(-4), right.slice(-4)];
      if (first !== second) {
        return first < second ? 1 : -1;
      }
      return left < right ? 1 : -1;
    });

describe('GET /api/v1/messages (4.2)', () => {
  test('returns the messages of the mirror, the newest first', async () => {
    const { world, jwt } = await signedIn({}, ({ graph }) => {
      addMail(graph, 'inbox-id', 3);
      addMail(graph, 'archive-id', 2);
    });

    const response = await list(world, jwt);

    expect(response.status).toBe(200);
    expect(response.headers.get('content-type')).toBe('application/json; charset=utf-8');
    const body = (await response.json()) as ListBody;
    // The same moment in two folders: the higher id comes first.
    expect(body.data.map((message) => message.id)).toEqual([
      'inbox-id-mail-0003',
      'inbox-id-mail-0002',
      'archive-id-mail-0002',
      'inbox-id-mail-0001',
      'archive-id-mail-0001',
    ]);
    expect(body.meta).toEqual({ pageSize: 20, nextCursor: null });
    expect(Object.keys(body).sort()).toEqual(['data', 'meta']);
  });

  test('gives every field of a message but its body (6.3)', async () => {
    const { world, jwt } = await signedIn({}, ({ graph }) => {
      addMail(graph, 'inbox-id', 2);
    });

    const { data } = await listed(await list(world, jwt));

    for (const message of data) {
      expect(Object.keys(message).sort()).toEqual(SUMMARY_KEYS);
    }
    expect(JSON.stringify(data)).not.toContain('The body of inbox-id-mail-0001</p>');
  });

  test('gives a message as the contract shapes it (6.3)', async () => {
    const { world, jwt } = await signedIn({}, ({ graph }) => {
      graph.addMessage('inbox-id', {
        id: 'the-lunch',
        conversationId: 'the-conversation',
        internetMessageId: '<CAB12345@mail.example.com>',
        subject: 'Lunch on Friday?',
        bodyPreview: 'Are you free at 12:30?',
        from: { emailAddress: { name: 'Sam Rivera', address: 'sam@example.com' } },
        sender: { emailAddress: { name: 'An Assistant', address: 'assistant@example.com' } },
        toRecipients: [{ emailAddress: { name: 'Alex Kim', address: 'alex@example.com' } }],
        ccRecipients: [{ emailAddress: { name: 'Kim Lee', address: 'kim@example.com' } }],
        replyTo: [{ emailAddress: { name: 'Sam Rivera', address: 'sam@example.org' } }],
        receivedDateTime: '2026-12-14T09:30:12Z',
        sentDateTime: '2026-12-14T09:30:05Z',
        lastModifiedDateTime: '2026-12-14T09:30:13Z',
        isRead: true,
        hasAttachments: true,
        importance: 'high',
        inferenceClassification: 'other',
        flag: { flagStatus: 'flagged' },
        categories: ['Friends'],
        webLink: 'https://outlook.live.com/owa/?ItemID=the-lunch',
      });
    });

    const { data } = await listed(await list(world, jwt));

    expect(data).toEqual([
      {
        id: 'the-lunch',
        conversationId: 'the-conversation',
        internetMessageId: '<CAB12345@mail.example.com>',
        parentFolderId: 'inbox-id',
        subject: 'Lunch on Friday?',
        bodyPreview: 'Are you free at 12:30?',
        from: { name: 'Sam Rivera', address: 'sam@example.com' },
        sender: { name: 'An Assistant', address: 'assistant@example.com' },
        toRecipients: [{ name: 'Alex Kim', address: 'alex@example.com' }],
        ccRecipients: [{ name: 'Kim Lee', address: 'kim@example.com' }],
        bccRecipients: [],
        replyTo: [{ name: 'Sam Rivera', address: 'sam@example.org' }],
        receivedDateTime: '2026-12-14T09:30:12Z',
        sentDateTime: '2026-12-14T09:30:05Z',
        lastModifiedDateTime: '2026-12-14T09:30:13Z',
        isRead: true,
        hasAttachments: true,
        importance: 'high',
        inferenceClassification: 'other',
        flagStatus: 'flagged',
        categories: ['Friends'],
        webLink: 'https://outlook.live.com/owa/?ItemID=the-lunch',
        fetchedAt: expect.stringMatching(/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d+)?Z$/) as unknown as string,
      },
    ]);
  });

  test('an account without mail gets an empty list', async () => {
    const { world, jwt } = await signedIn();

    const body = await listed(await list(world, jwt));

    expect(body).toEqual({ data: [], meta: { pageSize: 20, nextCursor: null } });
  });

  describe('pages', () => {
    test('a page holds 20 messages unless the request says otherwise', async () => {
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        addMail(graph, 'inbox-id', 25);
      });

      const first = await listed(await list(world, jwt));

      expect(first.data).toHaveLength(20);
      expect(first.meta.pageSize).toBe(20);
      expect(first.meta.nextCursor).toEqual(expect.any(String));
      const second = await listed(
        await list(world, jwt, `?cursor=${encodeURIComponent(first.meta.nextCursor ?? '')}`),
      );
      expect(second.data).toHaveLength(5);
      expect(second.meta).toEqual({ pageSize: 20, nextCursor: null });
    });

    test.each([1, 7, 50])('pageSize=%i gives pages of that size', async (pageSize) => {
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        addMail(graph, 'inbox-id', 50);
        addMail(graph, 'archive-id', 5);
      });

      const body = await listed(await list(world, jwt, `?pageSize=${pageSize}`));

      expect(body.data).toHaveLength(pageSize);
      expect(body.meta.pageSize).toBe(pageSize);
      expect(body.meta.nextCursor).toEqual(expect.any(String));
    });

    test('nextCursor is null when nothing comes after the page, even a full one', async () => {
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        addMail(graph, 'inbox-id', 3);
      });

      const body = await listed(await list(world, jwt, '?pageSize=3'));

      expect(body.data).toHaveLength(3);
      expect(body.meta).toEqual({ pageSize: 3, nextCursor: null });
    });

    test('a cursor is text that a query can carry as it is', async () => {
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        addMail(graph, 'inbox-id', 3);
      });

      const { meta } = await listed(await list(world, jwt, '?pageSize=1'));

      expect(meta.nextCursor).toMatch(/^[A-Za-z0-9_-]+$/);
    });

    test('following nextCursor returns every message exactly once (C-6)', async () => {
      let inbox: string[] = [];
      let archive: string[] = [];
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        inbox = addMail(graph, 'inbox-id', 45);
        archive = addMail(graph, 'archive-id', 30);
      });

      const pages = await everyPage(world, jwt, { pageSize: '20' });

      expect(pages.map((page) => page.length)).toEqual([20, 20, 20, 15]);
      expect(pages.flat()).toEqual(newestFirst(inbox, archive));
    });

    test('a message that arrives between two pages is not repeated, and pushes none out (C-6)', async () => {
      let inbox: string[] = [];
      const { world, jwt, accountId } = await signedIn({}, ({ graph }) => {
        inbox = addMail(graph, 'inbox-id', 12);
      });

      const pages = await everyPage(world, jwt, { pageSize: '5' }, async (page) => {
        // Newer than everything the list holds.
        await world.mirror.messages.upsert(accountId, [
          storeTestMessage(`arrived-after-page-${page}`, {
            parentFolderId: 'inbox-id',
            receivedDateTime: receivedAt(100 + page),
          }),
        ]);
      });

      expect(pages.flat()).toEqual(newestFirst(inbox));
    });

    test('a message that leaves between two pages takes no other with it (C-6)', async () => {
      let inbox: string[] = [];
      const { world, jwt, accountId } = await signedIn({}, ({ graph }) => {
        inbox = addMail(graph, 'inbox-id', 12);
      });

      const pages = await everyPage(world, jwt, { pageSize: '5' }, async (_page, ids) => {
        // The message that the cursor stands for is gone when the next page is asked for.
        await world.mirror.messages.remove(accountId, ids[ids.length - 1], new Date(Date.now() + 60_000).toISOString());
      });

      expect(pages.flat()).toEqual(newestFirst(inbox));
    });
  });

  describe('folderId', () => {
    test('gives the messages of that folder alone, page after page', async () => {
      let archive: string[] = [];
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        addMail(graph, 'inbox-id', 9);
        archive = addMail(graph, 'archive-id', 7);
      });

      const pages = await everyPage(world, jwt, { folderId: 'archive-id', pageSize: '3' });

      expect(pages.map((page) => page.length)).toEqual([3, 3, 1]);
      expect(pages.flat()).toEqual(newestFirst(archive));
    });

    test('is percent-encoded in the query, and may hold any character (3.1)', async () => {
      const id = 'a folder/with+odd=chars & more';
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        graph.addFolder({ id, displayName: 'Odd' });
        graph.addMessage(id, { id: 'in-the-odd-folder' });
        addMail(graph, 'inbox-id', 2);
      });

      const body = await listed(await list(world, jwt, `?folderId=${encodeURIComponent(id)}`));

      expect(body.data.map((message) => message.id)).toEqual(['in-the-odd-folder']);
    });

    test('a folder that is still loading gives what the mirror holds so far, which may be nothing', async () => {
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        addMail(graph, 'archive-id', 4);
        // The Archive cannot be loaded, so it stays a folder whose first load has not ended.
        graph.intercept((request) =>
          request.path === ARCHIVE_MESSAGES ? { status: 403, body: graphError('ErrorAccessDenied') } : undefined,
        );
      });
      expect(world.mirror.folders.rows().find((row) => row.id === 'archive-id')?.initial_synced_at).toBeNull();

      const body = await listed(await list(world, jwt, '?folderId=archive-id'));

      expect(body).toEqual({ data: [], meta: { pageSize: 20, nextCursor: null } });
    });
  });

  describe('400 VALIDATION_ERROR', () => {
    const INTEGER = 'must be an integer from 1 to 50';
    const cases: Array<[string, string, Array<{ path: string; message: string }>]> = [
      ['pageSize is 0', '?pageSize=0', [{ path: 'pageSize', message: INTEGER }]],
      ['pageSize is 51', '?pageSize=51', [{ path: 'pageSize', message: INTEGER }]],
      ['pageSize is negative', '?pageSize=-1', [{ path: 'pageSize', message: INTEGER }]],
      ['pageSize is a fraction', '?pageSize=1.5', [{ path: 'pageSize', message: INTEGER }]],
      ['pageSize is a word', '?pageSize=ten', [{ path: 'pageSize', message: INTEGER }]],
      ['pageSize is empty', '?pageSize=', [{ path: 'pageSize', message: INTEGER }]],
      ['pageSize has a space', '?pageSize=%205', [{ path: 'pageSize', message: INTEGER }]],
      ['pageSize has an exponent', '?pageSize=1e1', [{ path: 'pageSize', message: INTEGER }]],
      ['pageSize has a sign', '?pageSize=%2B5', [{ path: 'pageSize', message: INTEGER }]],
      ['pageSize is too long to be a number in range', `?pageSize=${'1'.repeat(40)}`, [{ path: 'pageSize', message: INTEGER }]],
      ['the cursor is empty', '?cursor=', [{ path: 'cursor', message: 'cannot be read' }]],
      ['the cursor is no cursor', '?cursor=not-a-cursor', [{ path: 'cursor', message: 'cannot be read' }]],
      [
        'the cursor is that of the folder list',
        `?cursor=${folderCursor('inbox-id')}`,
        [{ path: 'cursor', message: 'cannot be read' }],
      ],
      ['folderId is empty', '?folderId=', [{ path: 'folderId', message: 'must not be empty' }]],
    ];

    test.each(cases)('when %s', async (_when, query, details) => {
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        addMail(graph, 'inbox-id', 2);
      });

      const response = await list(world, jwt, query);

      expect(response.status).toBe(400);
      expect(await failureOf(response)).toEqual({
        error: { code: 'VALIDATION_ERROR', message: 'The request is not valid.', details },
      });
    });

    test('names every problem, in the order of the contract\'s table', async () => {
      const { world, jwt } = await signedIn();

      const response = await list(world, jwt, '?cursor=x&pageSize=0&folderId=');

      expect((await failureOf(response)).error.details).toEqual([
        { path: 'folderId', message: 'must not be empty' },
        { path: 'pageSize', message: 'must be an integer from 1 to 50' },
        { path: 'cursor', message: 'cannot be read' },
      ]);
    });

    test('the request is checked before any other work, but after the JWT (3.1)', async () => {
      const asked: string[] = [];
      const { world, jwt } = await signedIn({ stores: watched(asked) });
      asked.length = 0;

      const response = await list(world, jwt, '?pageSize=0&folderId=inbox-id');

      expect(response.status).toBe(400);
      expect(asked).toEqual(['accounts.getTokens']);
    });
  });

  test('ignores query parameters it does not know (3.1)', async () => {
    const { world, jwt } = await signedIn({}, ({ graph }) => {
      addMail(graph, 'inbox-id', 3);
    });

    const body = await listed(await list(world, jwt, '?limit=1&page=2&sort=subject&pageSize=2'));

    expect(body.data).toHaveLength(2);
  });

  describe('404 FOLDER_NOT_FOUND', () => {
    const NOT_FOUND = {
      error: { code: 'FOLDER_NOT_FOUND', message: 'The account has no synced folder with this id.', details: [] },
    };

    test.each([
      ['a folder that does not exist', 'no-such-folder'],
      ['a folder that is not synced', 'sentitems-id'],
      ['the root of the mailbox', 'root-folder-id'],
      ['an id that differs in its letter case', 'INBOX-ID'],
    ])('for %s', async (_what, folderId) => {
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        addMail(graph, 'inbox-id', 2);
      });

      const response = await list(world, jwt, `?folderId=${encodeURIComponent(folderId)}`);

      expect(response.status).toBe(404);
      expect(await failureOf(response)).toEqual(NOT_FOUND);
    });

    test('for a folder of another account (C-4)', async () => {
      const { world, jwt } = await signedIn();
      const other = await addAccount(world);
      await fillMirror(world, other, [storeTestFolder('their-folder')], [
        storeTestMessage('their-mail', { parentFolderId: 'their-folder' }),
      ]);

      const response = await list(world, jwt, '?folderId=their-folder');

      expect(response.status).toBe(404);
      expect(await failureOf(response)).toEqual(NOT_FOUND);
    });

    test('for an id longer than any id, without asking the store for it', async () => {
      const asked: string[] = [];
      const { world, jwt } = await signedIn({ stores: watched(asked) });
      asked.length = 0;

      const response = await list(world, jwt, `?folderId=${'A'.repeat(1_025)}`);

      expect(response.status).toBe(404);
      expect(await failureOf(response)).toEqual(NOT_FOUND);
      expect(asked).toEqual(['accounts.getTokens']);
    });

    // Text that no database holds: a store that was asked for it could only fail (6.7).
    test.each(['%00', 'inbox%00-id'])('for the id %p, which holds a NUL, without asking the store for it', async (folderId) => {
      const asked: string[] = [];
      const { world, jwt } = await signedIn({ stores: watched(asked) });
      asked.length = 0;

      const response = await list(world, jwt, `?folderId=${folderId}`);

      expect(response.status).toBe(404);
      expect(await failureOf(response)).toEqual(NOT_FOUND);
      expect(asked).toEqual(['accounts.getTokens']);
    });
  });

  describe('one account never reads the mail of another (C-4)', () => {
    test('the list of each account holds its own messages alone', async () => {
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        addMail(graph, 'inbox-id', 2);
      });
      const other = await addAccount(world);
      await fillMirror(world, other, [storeTestFolder('inbox-id', { wellKnownName: 'inbox' })], [
        storeTestMessage('their-mail', { parentFolderId: 'inbox-id', receivedDateTime: receivedAt(500) }),
      ]);

      const mine = await listed(await list(world, jwt));
      const theirs = await listed(await list(world, world.jwtFor(other)));
      const theirInbox = await listed(await list(world, world.jwtFor(other), '?folderId=inbox-id'));

      expect(mine.data.map((message) => message.id)).toEqual(['inbox-id-mail-0002', 'inbox-id-mail-0001']);
      expect(theirs.data.map((message) => message.id)).toEqual(['their-mail']);
      expect(theirInbox.data.map((message) => message.id)).toEqual(['their-mail']);
    });

    test('a cursor of one account marks a place and grants nothing (3.1)', async () => {
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        addMail(graph, 'inbox-id', 3);
      });
      const other = await addAccount(world);
      await fillMirror(world, other, [storeTestFolder('inbox-id')], [
        storeTestMessage('their-old-mail', { parentFolderId: 'inbox-id', receivedDateTime: receivedAt(0) }),
      ]);
      const { meta } = await listed(await list(world, jwt, '?pageSize=1'));

      const body = await listed(
        await list(world, world.jwtFor(other), `?cursor=${encodeURIComponent(meta.nextCursor ?? '')}`),
      );

      // What comes after that place in their own list, and nothing of the first account's.
      expect(body.data.map((message) => message.id)).toEqual(['their-old-mail']);
    });
  });

  test('reads the mirror and never calls Graph', async () => {
    const { world, jwt } = await signedIn({}, ({ graph }) => {
      addMail(graph, 'inbox-id', 30);
    });
    const before = world.graph.requests.length;
    const tokenRequests = world.microsoft.requests.length;

    await everyPage(world, jwt, { pageSize: '7' });
    await list(world, jwt, '?folderId=inbox-id');

    expect(world.graph.requests).toHaveLength(before);
    expect(world.microsoft.requests).toHaveLength(tokenRequests);
  });

  test('asks the store for the page, and for nothing else of the mirror', async () => {
    const asked: string[] = [];
    const { world, jwt } = await signedIn({ stores: watched(asked) }, ({ graph }) => {
      addMail(graph, 'inbox-id', 3);
    });
    asked.length = 0;

    await list(world, jwt, '?folderId=inbox-id');

    expect(asked).toEqual(['accounts.getTokens', 'folders.get', 'messages.page']);
  });

  test('without a JWT the answer is 401 UNAUTHENTICATED', async () => {
    const { world } = await signedIn();

    const response = await world.call(world.handlers.messages, 'GET', MESSAGES);

    expect(response.status).toBe(401);
    expect((await failureOf(response)).error.code).toBe('UNAUTHENTICATED');
  });

  test('a store that fails is answered 500 INTERNAL_ERROR, and the log says why', async () => {
    const { world, jwt } = await signedIn({
      stores: (stores) => ({
        ...stores,
        messages: {
          ...stores.messages,
          page: async () => {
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

describe('GET /api/v1/messages/{id} (4.6)', () => {
  test('returns the message with its body', async () => {
    const { world, jwt } = await signedIn({}, ({ graph }) => {
      graph.addMessage('inbox-id', {
        id: 'the-lunch',
        subject: 'Lunch on Friday?',
        bodyPreview: 'Are you free at 12:30?',
        body: { contentType: 'html', content: '<html><body><p>Are you free at 12:30?</p></body></html>' },
      });
    });

    const response = await one(world, jwt, 'the-lunch');

    expect(response.status).toBe(200);
    expect(response.headers.get('content-type')).toBe('application/json; charset=utf-8');
    const body = (await response.json()) as { data: Message; meta: Record<string, unknown> };
    expect(Object.keys(body).sort()).toEqual(['data', 'meta']);
    expect(body.meta).toEqual({});
    expect(Object.keys(body.data).sort()).toEqual([...SUMMARY_KEYS, 'body'].sort());
    expect(body.data).toMatchObject({
      id: 'the-lunch',
      subject: 'Lunch on Friday?',
      bodyPreview: 'Are you free at 12:30?',
      body: { contentType: 'html', content: '<html><body><p>Are you free at 12:30?</p></body></html>' },
      isRead: false,
    });
  });

  test('gives the same fields as the list, and the body on top', async () => {
    const { world, jwt } = await signedIn({}, ({ graph }) => {
      addMail(graph, 'archive-id', 1);
    });
    const [summary] = (await listed(await list(world, jwt))).data;

    const { data } = (await jsonOf(await one(world, jwt, summary.id))) as unknown as { data: Message };

    const { body, ...rest } = data;
    expect(rest).toEqual(summary);
    expect(body.contentType).toBe('html');
  });

  test('the id is percent-encoded in the path, and may hold any character (3.1)', async () => {
    const id = 'AQMk/AD+Aw=AT M0&?#%é📬';
    const { world, jwt } = await signedIn({}, ({ graph }) => {
      graph.addMessage('inbox-id', { id });
    });

    const response = await one(world, jwt, id);

    expect(response.status).toBe(200);
    expect(((await response.json()) as { data: Message }).data.id).toBe(id);
  });

  test('ignores a query (3.1)', async () => {
    const { world, jwt } = await signedIn({}, ({ graph }) => {
      graph.addMessage('inbox-id', { id: 'the-lunch' });
    });

    const response = await world.call(world.handlers.message, 'GET', `${MESSAGES}/the-lunch?fields=subject&id=another`, { jwt });

    expect(response.status).toBe(200);
    expect(((await response.json()) as { data: Message }).data.id).toBe('the-lunch');
  });

  describe('404 MESSAGE_NOT_FOUND', () => {
    const NOT_FOUND = {
      error: { code: 'MESSAGE_NOT_FOUND', message: 'The account has no message with this id.', details: [] },
    };

    test.each([
      ['an id that the mirror does not hold', `${MESSAGES}/no-such-message`],
      ['an id that differs in its letter case', `${MESSAGES}/THE-LUNCH`],
      ['the path of the function itself (8.5)', `${MESSAGES}/item`],
      ['an id that cannot be decoded', `${MESSAGES}/%E0%A4%A`],
      ['an id that is a lone percent sign', `${MESSAGES}/%`],
    ])('for %s', async (_what, path) => {
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        graph.addMessage('inbox-id', { id: 'the-lunch' });
      });

      const response = await world.call(world.handlers.message, 'GET', path, { jwt });

      expect(response.status).toBe(404);
      expect(await failureOf(response)).toEqual(NOT_FOUND);
    });

    test('for a message of another account, which its owner still reads (C-4)', async () => {
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        graph.addMessage('inbox-id', { id: 'my-mail' });
      });
      const other = await addAccount(world);
      await fillMirror(world, other, [storeTestFolder('their-folder')], [
        storeTestMessage('their-mail', { parentFolderId: 'their-folder' }),
      ]);

      const asMe = await one(world, jwt, 'their-mail');
      const asThem = await one(world, world.jwtFor(other), 'their-mail');
      const mineAsThem = await one(world, world.jwtFor(other), 'my-mail');

      expect(asMe.status).toBe(404);
      expect(await failureOf(asMe)).toEqual(NOT_FOUND);
      expect(asThem.status).toBe(200);
      expect(mineAsThem.status).toBe(404);
    });

    test('two accounts that hold a message under the same id each get their own (C-4)', async () => {
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        graph.addMessage('inbox-id', { id: 'the-same-id', subject: 'Mine' });
      });
      const other = await addAccount(world);
      await fillMirror(world, other, [storeTestFolder('inbox-id')], [
        storeTestMessage('the-same-id', { parentFolderId: 'inbox-id', subject: 'Theirs' }),
      ]);

      const mine = (await jsonOf(await one(world, jwt, 'the-same-id'))) as unknown as { data: Message };
      const theirs = (await jsonOf(await one(world, world.jwtFor(other), 'the-same-id'))) as unknown as { data: Message };

      expect(mine.data.subject).toBe('Mine');
      expect(theirs.data.subject).toBe('Theirs');
    });

    test('for an id longer than any id, without asking the store for it', async () => {
      const asked: string[] = [];
      const { world, jwt } = await signedIn({ stores: watched(asked) });
      asked.length = 0;

      const response = await one(world, jwt, 'A'.repeat(1_025));

      expect(response.status).toBe(404);
      expect(await failureOf(response)).toEqual(NOT_FOUND);
      expect(asked).toEqual(['accounts.getTokens']);
    });

    // Text that no database holds: a store that was asked for it could only fail (6.7).
    test.each(['%00', 'the%00lunch'])('for the id %p, which holds a NUL, without asking the store for it', async (id) => {
      const asked: string[] = [];
      const { world, jwt } = await signedIn({ stores: watched(asked) }, ({ graph }) => {
        graph.addMessage('inbox-id', { id: 'the-lunch' });
      });
      asked.length = 0;

      const response = await world.call(world.handlers.message, 'GET', `${MESSAGES}/${id}`, { jwt });

      expect(response.status).toBe(404);
      expect(await failureOf(response)).toEqual(NOT_FOUND);
      expect(asked).toEqual(['accounts.getTokens']);
    });
  });

  describe('404 NOT_FOUND for a path that is not that of a message', () => {
    test.each([
      ['a path with a segment more', `${MESSAGES}/the-lunch/attachments`],
      ['a path that ends in a slash', `${MESSAGES}/the-lunch/`],
      ['the list with a slash', `${MESSAGES}/`],
      ['another version of the API', '/api/v2/messages/the-lunch'],
      ['another resource', '/api/v1/folders/the-lunch'],
    ])('%s', async (_what, path) => {
      const { world, jwt } = await signedIn({}, ({ graph }) => {
        graph.addMessage('inbox-id', { id: 'the-lunch' });
      });

      const response = await world.call(world.handlers.message, 'GET', path, { jwt });

      expect(response.status).toBe(404);
      expect(await failureOf(response)).toEqual({
        error: { code: 'NOT_FOUND', message: 'No such route.', details: [] },
      });
    });
  });

  test('reads the mirror and never calls Graph', async () => {
    const asked: string[] = [];
    const { world, jwt } = await signedIn({ stores: watched(asked) }, ({ graph }) => {
      graph.addMessage('inbox-id', { id: 'the-lunch' });
    });
    const before = world.graph.requests.length;
    const tokenRequests = world.microsoft.requests.length;
    asked.length = 0;

    await one(world, jwt, 'the-lunch');
    await one(world, jwt, 'no-such-message');

    expect(world.graph.requests).toHaveLength(before);
    expect(world.microsoft.requests).toHaveLength(tokenRequests);
    expect(asked).toEqual(['accounts.getTokens', 'messages.get', 'accounts.getTokens', 'messages.get']);
  });

  test('a store that fails is answered 500 INTERNAL_ERROR', async () => {
    const { world, jwt } = await signedIn({
      stores: (stores) => ({
        ...stores,
        messages: {
          ...stores.messages,
          get: async () => {
            throw new Error('The store could not be read.');
          },
        },
      }),
    });

    const response = await one(world, jwt, 'the-lunch');

    expect(response.status).toBe(500);
    expect((await failureOf(response)).error.code).toBe('INTERNAL_ERROR');
  });
});

// The path of one message, as the function for it reads it (8.5). Over HTTP the path is checked
// before the method, the JWT and the body (`api-http.test.ts`). Here the two helpers are asked
// themselves.
describe('the id that a path names (3.1, 8.5)', () => {
  const NOT_A_MESSAGE = [
    MESSAGES,
    `${MESSAGES}/`,
    `${MESSAGES}/the-lunch/`,
    `${MESSAGES}/the-lunch/attachments`,
    `${MESSAGES}//the-lunch`,
    `${MESSAGES}s/the-lunch`,
    '/api/v1/Messages/the-lunch',
    '/api/v2/messages/the-lunch',
    '/x/api/v1/messages/the-lunch',
    '/api/v1/folders/the-lunch',
    '/',
  ];

  test.each(NOT_A_MESSAGE)('%s is not the path of a message: no route', (path) => {
    expect(isMessagePath(path)).toBe(false);
    let thrown: unknown;
    try {
      messageIdOf(new Request(`https://engine.example.com${path}?id=the-lunch`));
    } catch (error) {
      thrown = error;
    }
    expect(thrown).toBeInstanceOf(ApiError);
    expect(thrown).toMatchObject({ code: 'NOT_FOUND', message: 'No such route.' });
  });

  test.each([
    [`${MESSAGES}/the-lunch`, 'the-lunch'],
    [`${MESSAGES}/AQMkAD-with_a%3Dsign%20and%20a%20space`, 'AQMkAD-with_a=sign and a space'],
    // A slash that is percent-encoded is part of the id, and not of the path.
    [`${MESSAGES}/a%2Fb`, 'a/b'],
    // The names of the two function files are ids like any other (3.1).
    [`${MESSAGES}/index`, 'index'],
    [`${MESSAGES}/item`, 'item'],
    [`${MESSAGES}/index.ts`, 'index.ts'],
  ])('%s is the path of the message %p', (path, id) => {
    expect(isMessagePath(path)).toBe(true);
    // The id is that of the path, whatever the query says.
    expect(messageIdOf(new Request(`https://engine.example.com${path}?id=another`))).toBe(id);
  });

  test.each([
    ['that cannot be decoded', `${MESSAGES}/%E0%A4%A`],
    ['that is half of a surrogate pair', `${MESSAGES}/%ED%A0%BD`],
    ['that is longer than any id', `${MESSAGES}/${'A'.repeat(1_025)}`],
    ['that holds a NUL', `${MESSAGES}/the%00lunch`],
  ])('a path with an id %s is the path of a message that no mirror holds', (_what, path) => {
    expect(isMessagePath(path)).toBe(true);
    let thrown: unknown;
    try {
      messageIdOf(new Request(`https://engine.example.com${path}`));
    } catch (error) {
      thrown = error;
    }
    expect(thrown).toBeInstanceOf(ApiError);
    expect(thrown).toMatchObject({ code: 'MESSAGE_NOT_FOUND' });
  });
});

describe('before anybody has signed in', () => {
  test('the list answers 401, and reads nothing of the mirror', async () => {
    const asked: string[] = [];
    const world = createApiWorld({ stores: watched(asked) });

    const response = await world.call(world.handlers.messages, 'GET', MESSAGES, {
      jwt: world.jwtFor('00000000-0000-4000-8000-000000000001'),
    });

    expect(response.status).toBe(401);
    expect(asked).toEqual(['accounts.getTokens']);
  });
});
