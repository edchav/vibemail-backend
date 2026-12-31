import type { TokenLayer } from '../../src/providers/graph/auth';
import * as mailboxModule from '../../src/providers/graph/mailbox';
import type { GraphMailbox, GraphMailboxOptions } from '../../src/providers/graph/mailbox';
import { ProviderError } from '../../src/types/provider';
import type {
  Mailbox,
  MailboxOptions,
  ProviderErrorCode,
  WellKnownFolderName,
} from '../../src/types/provider';
import { GRAPH_ERROR_TEXT, ROOT_FOLDER_ID, graphError } from '../helpers/fake-graph';
import { refusal } from '../helpers/fake-microsoft';
import { createGraphWorld } from '../helpers/graph-world';
import type { GraphWorld } from '../helpers/graph-world';
import { throughTheWaits } from '../helpers/sync-world';

// Microsoft is faked at the HTTP boundary (CONTRACT.md 2.2): the engine's own code, the real MSAL
// and the real Graph client run, and only `fetch` is replaced. No test here uses a network.

// A test that runs out of its time never reaches its `finally`, and would leave its faked clock
// to the tests after it.
afterEach(() => {
  jest.useRealTimers();
});

// FIELDS of CONTRACT.md 3.4, written out here so that a change to the engine's list shows.
const FIELDS =
  'id,conversationId,internetMessageId,parentFolderId,subject,bodyPreview,body,from,sender,' +
  'toRecipients,ccRecipients,bccRecipients,replyTo,receivedDateTime,sentDateTime,' +
  'lastModifiedDateTime,isRead,hasAttachments,importance,inferenceClassification,flag,' +
  'categories,webLink';

const IDS = 'IdType="ImmutableId"';
const IDS_AND_HTML = 'IdType="ImmutableId", outlook.body-content-type="html"';
const IDS_AND_PAGES_OF_50 = 'IdType="ImmutableId", odata.maxpagesize=50';

const ISO_UTC = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/;

const last = <T>(items: T[]): T => {
  const item = items[items.length - 1];
  if (item === undefined) {
    throw new Error('Nothing has arrived.');
  }
  return item;
};

async function failureOf(work: Promise<unknown>): Promise<unknown> {
  try {
    await work;
  } catch (error) {
    return error;
  }
  throw new Error('Expected a failure, and there was none.');
}

/** A failure at Graph, in the engine's own words: never Graph's text, never a token. */
function expectProviderError(error: unknown, code: ProviderErrorCode): ProviderError {
  expect(error).toBeInstanceOf(ProviderError);
  const failure = error as ProviderError;
  expect(failure.code).toBe(code);
  expect(failure.message).not.toContain(GRAPH_ERROR_TEXT);
  expect(failure.message).not.toMatch(/access-token|refresh-token/);
  return failure;
}

const tick = (): Promise<void> =>
  new Promise((resolve) => {
    setImmediate(resolve);
  });


type Call = (mailbox: GraphMailbox) => Promise<unknown>;

// One call of each of the five methods that read. The four that keep the subscription have
// their tests in graph-watches.test.ts, the one that sends has its own in graph-send.test.ts,
// and the one that sets a read state has its own in graph-mark-read.test.ts.
const CALLS: Array<[string, Call]> = [
  ['findWellKnownFolder', (mailbox) => mailbox.findWellKnownFolder('inbox')],
  ['listFolderChanges', (mailbox) => mailbox.listFolderChanges({ cursor: null })],
  ['listMessages', (mailbox) => mailbox.listMessages({ folderId: 'inbox-id', limit: 50 })],
  [
    'listMessageChanges',
    (mailbox) =>
      mailbox.listMessageChanges({ folderId: 'inbox-id', since: '2026-12-01T00:00:00Z' }),
  ],
  ['getMessage', (mailbox) => mailbox.getMessage('message-1')],
];

// The listings that go on from a cursor and can find their folder gone. CALLS has none of them:
// every listing there starts without a cursor. Each entry gets its cursor from Graph first, and
// returns the call that hands it back.
const CALLS_BY_CURSOR: Array<[string, (world: GraphWorld) => Promise<Call>]> = [
  [
    'a listing of changes by the stored cursor',
    async (world) => {
      const first = await world
        .mailbox('background')
        .listMessageChanges({ folderId: 'inbox-id', since: '2026-12-01T00:00:00Z' });
      if (first.status !== 'complete') {
        throw new Error('Expected a listing that has ended.');
      }
      return (mailbox) =>
        mailbox.listMessageChanges({ folderId: 'inbox-id', cursor: first.syncCursor });
    },
  ],
  [
    'a next page of changes',
    async (world) => {
      world.graph.maxPageSize = 1;
      world.graph.addMessage('inbox-id');
      world.graph.addMessage('inbox-id');
      const first = await world
        .mailbox('background')
        .listMessageChanges({ folderId: 'inbox-id', since: '2026-12-01T00:00:00Z' });
      if (first.status !== 'more') {
        throw new Error('Expected a listing that goes on.');
      }
      return (mailbox) =>
        mailbox.listMessageChanges({ folderId: 'inbox-id', cursor: first.nextCursor });
    },
  ],
  [
    'a next page of messages',
    async (world) => {
      world.graph.addMessage('inbox-id');
      world.graph.addMessage('inbox-id');
      const first = await world
        .mailbox('background')
        .listMessages({ folderId: 'inbox-id', limit: 1 });
      if (first.status !== 'page' || first.nextCursor === null) {
        throw new Error('Expected a page with a cursor.');
      }
      const cursor = first.nextCursor;
      return (mailbox) => mailbox.listMessages({ folderId: 'inbox-id', limit: 1, cursor });
    },
  ],
];

const STANDARD_FOLDERS = [
  ['inbox-id', 'Inbox'],
  ['drafts-id', 'Drafts'],
  ['sentitems-id', 'Sent Items'],
  ['deleteditems-id', 'Deleted Items'],
  ['junkemail-id', 'Junk Email'],
  ['archive-id', 'Archive'],
  ['outbox-id', 'Outbox'],
  ['conversationhistory-id', 'Conversation History'],
].map(([id, displayName]) => ({
  id,
  removed: false,
  parentFolderId: ROOT_FOLDER_ID,
  displayName,
  isHidden: false,
}));

describe('createGraphMailbox', () => {
  test('sends nothing until a method is called', async () => {
    const world = await createGraphWorld();
    const sentToMicrosoft = world.microsoft.requests.length;

    world.mailbox('interactive');
    world.mailbox('background');
    await tick();

    expect(world.graph.requests).toHaveLength(0);
    expect(world.microsoft.requests).toHaveLength(sentToMicrosoft);
  });

  test.each(CALLS)(
    '%s carries the access token of the account and asks for immutable ids (3.4)',
    async (_method, call) => {
      const world = await createGraphWorld();
      world.graph.addMessage('inbox-id', { id: 'message-1' });

      await call(world.mailbox('interactive'));

      const request = last(world.graph.requests);
      expect(request.method).toBe('GET');
      expect(request.headers.authorization).toBe(
        `Bearer ${world.microsoft.issued[0].accessToken}`,
      );
      expect(request.headers.prefer).toContain(IDS);
      expect(request.headers.prefer).not.toContain('allow-unsafe-html');
    },
  );
});

describe('findWellKnownFolder', () => {
  test('asks for the folder by its name, and for its id alone', async () => {
    const world = await createGraphWorld();

    const id = await world.mailbox('interactive').findWellKnownFolder('archive');

    expect(id).toBe('archive-id');
    expect(world.graph.requests).toHaveLength(1);
    const [request] = world.graph.requests;
    expect(request.path).toBe('/v1.0/me/mailFolders/archive');
    expect(request.query).toEqual({ $select: 'id' });
    expect(request.headers.prefer).toBe(IDS);
  });

  test('finds the root of the folder tree', async () => {
    const world = await createGraphWorld();

    expect(await world.mailbox('interactive').findWellKnownFolder('msgfolderroot')).toBe(
      ROOT_FOLDER_ID,
    );
  });

  test('a name the mailbox has no folder for is null', async () => {
    const world = await createGraphWorld();

    expect(await world.mailbox('interactive').findWellKnownFolder('syncissues')).toBeNull();
    expect(world.graph.requests).toHaveLength(1);
  });

  test('an answer without an id cannot be used', async () => {
    const world = await createGraphWorld();
    world.graph.answerNext(200, { displayName: 'Inbox' });

    const error = await failureOf(world.mailbox('interactive').findWellKnownFolder('inbox'));

    expectProviderError(error, 'PROVIDER_UNAVAILABLE');
  });
});

describe('listFolderChanges', () => {
  test('without a cursor it lists every folder, with the four properties of a folder round', async () => {
    const world = await createGraphWorld();

    const result = await world.mailbox('interactive').listFolderChanges({ cursor: null });

    expect(result).toEqual({
      status: 'complete',
      changes: STANDARD_FOLDERS,
      syncCursor: world.graph.lastLink('delta', 'folders'),
    });
    const [request] = world.graph.requests;
    expect(request.path).toBe('/v1.0/me/mailFolders/delta');
    expect(request.query).toEqual({ $select: 'id,displayName,parentFolderId,isHidden' });
    expect(request.headers.prefer).toBe(IDS_AND_PAGES_OF_50);
  });

  test('a listing that goes on brings the cursor for its next page', async () => {
    const world = await createGraphWorld();
    world.graph.maxPageSize = 3;

    const result = await world.mailbox('interactive').listFolderChanges({ cursor: null });

    expect(result).toEqual({
      status: 'more',
      changes: STANDARD_FOLDERS.slice(0, 3),
      nextCursor: world.graph.lastLink('next', 'folders'),
    });
  });

  test('a cursor is requested as Graph gave it, character for character', async () => {
    const world = await createGraphWorld();
    world.graph.maxPageSize = 3;
    const mailbox = world.mailbox('interactive');
    const first = await mailbox.listFolderChanges({ cursor: null });
    if (first.status !== 'more') {
      throw new Error('Expected a listing that goes on.');
    }

    const second = await mailbox.listFolderChanges({ cursor: first.nextCursor });

    const request = last(world.graph.requests);
    expect(request.url).toBe(first.nextCursor);
    expect(request.headers.authorization).toBe(`Bearer ${world.microsoft.issued[0].accessToken}`);
    expect(request.headers.prefer).toBe(IDS_AND_PAGES_OF_50);
    expect(second).toMatchObject({ status: 'more', changes: STANDARD_FOLDERS.slice(3, 6) });
  });

  test('the stored cursor brings what has changed since: new, changed and gone', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('interactive');
    const gone = world.graph.addFolder({ displayName: 'Old projects' });
    const first = await mailbox.listFolderChanges({ cursor: null });
    if (first.status !== 'complete') {
      throw new Error('Expected a listing that has ended.');
    }
    const added = world.graph.addFolder({
      displayName: 'Receipts',
      parentFolderId: 'inbox-id',
      isHidden: true,
    });
    world.graph.changeFolder('archive-id', { displayName: 'Old mail' });
    world.graph.removeFolder(gone);

    const second = await mailbox.listFolderChanges({ cursor: first.syncCursor });

    expect(last(world.graph.requests).url).toBe(first.syncCursor);
    expect(second).toEqual({
      status: 'complete',
      changes: [
        {
          id: added,
          removed: false,
          parentFolderId: 'inbox-id',
          displayName: 'Receipts',
          isHidden: true,
        },
        {
          id: 'archive-id',
          removed: false,
          parentFolderId: ROOT_FOLDER_ID,
          displayName: 'Old mail',
          isHidden: false,
        },
        { id: gone, removed: true },
      ],
      syncCursor: world.graph.lastLink('delta', 'folders'),
    });
  });

  // Microsoft's rule for a delta listing: an item that has changed comes with its id and at least
  // the properties that changed. The others may be missing.
  test('what Graph leaves out of a changed folder is reported as not said', async () => {
    const world = await createGraphWorld();
    world.graph.answerNext(200, {
      value: [
        { id: 'renamed-id', displayName: 'New name' },
        { id: 'moved-id', parentFolderId: 'inbox-id' },
        { id: 'hidden-id', isHidden: true },
        { id: 'shown-id', isHidden: false },
      ],
      '@odata.deltaLink': 'https://graph.microsoft.com/v1.0/me/mailFolders/delta?$deltatoken=t',
    });

    const result = await world.mailbox('interactive').listFolderChanges({ cursor: null });

    expect(result).toMatchObject({
      changes: [
        { id: 'renamed-id', removed: false, parentFolderId: null, displayName: 'New name', isHidden: null },
        { id: 'moved-id', removed: false, parentFolderId: 'inbox-id', displayName: null, isHidden: null },
        { id: 'hidden-id', removed: false, parentFolderId: null, displayName: null, isHidden: true },
        { id: 'shown-id', removed: false, parentFolderId: null, displayName: null, isHidden: false },
      ],
    });
  });

  test.each([
    ['410 Gone', 410, 'SyncStateNotFound'],
    ['410 Gone under another code', 410, 'ResyncRequired'],
    ['the code syncStateNotFound under another status', 400, 'syncStateNotFound'],
    // Background work would try a 503 again. The code says that this one is final.
    ['the code syncStateNotFound under 503', 503, 'syncStateNotFound'],
  ])('a cursor that Graph answers with %s has expired', async (_label, status, code) => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('background');
    const first = await mailbox.listFolderChanges({ cursor: null });
    if (first.status !== 'complete') {
      throw new Error('Expected a listing that has ended.');
    }
    world.graph.answerNext(status, graphError(code));

    const second = await mailbox.listFolderChanges({ cursor: first.syncCursor });

    expect(second).toEqual({ status: 'cursor-expired' });
    expect(world.graph.requests).toHaveLength(2);
  });

  test('a cursor that Graph has forgotten has expired', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('interactive');
    const first = await mailbox.listFolderChanges({ cursor: null });
    if (first.status !== 'complete') {
      throw new Error('Expected a listing that has ended.');
    }
    world.graph.expireLinks();

    expect(await mailbox.listFolderChanges({ cursor: first.syncCursor })).toEqual({
      status: 'cursor-expired',
    });
  });

  test('without a cursor there is none to expire: 410 is a failure', async () => {
    const world = await createGraphWorld();
    world.graph.answerNext(410, graphError('SyncStateNotFound'));

    const error = await failureOf(
      world.mailbox('interactive').listFolderChanges({ cursor: null }),
    );

    expectProviderError(error, 'PROVIDER_UNAVAILABLE');
  });

  test.each([
    ['another host that begins like Graph', 'https://graph.microsoft.com.example.net/v1.0/me/mailFolders/delta?$deltatoken=t'],
    ['Graph without TLS', 'http://graph.microsoft.com/v1.0/me/mailFolders/delta?$deltatoken=t'],
    ['an address that only mentions Graph', 'https://example.net/?next=https://graph.microsoft.com/v1.0/me'],
    ['a path without a host', '/v1.0/me/mailFolders/delta?$deltatoken=t'],
    ['an empty text', ''],
  ])('a cursor that is %s is refused, and the token goes nowhere', async (_label, cursor) => {
    const world = await createGraphWorld();
    const sentToMicrosoft = world.microsoft.requests.length;

    const error = await failureOf(world.mailbox('background').listFolderChanges({ cursor }));

    expect(error).toBeInstanceOf(Error);
    expect(error).not.toBeInstanceOf(ProviderError);
    expect(world.graph.requests).toHaveLength(0);
    expect(world.microsoft.requests).toHaveLength(sentToMicrosoft);
  });

  test.each([
    ['no list of entries', { '@odata.deltaLink': 'https://graph.microsoft.com/v1.0/me/mailFolders/delta?$deltatoken=t' }],
    ['neither a next link nor a delta link', { value: [] }],
    ['a link to another host', { value: [], '@odata.deltaLink': 'https://example.net/v1.0/me/mailFolders/delta?$deltatoken=t' }],
    ['a next link to another host', { value: [], '@odata.nextLink': 'https://example.net/v1.0/me/mailFolders/delta?$skiptoken=t' }],
    ['an entry without an id', { value: [{ displayName: 'Nameless' }], '@odata.deltaLink': 'https://graph.microsoft.com/v1.0/me/mailFolders/delta?$deltatoken=t' }],
    ['an entry with an empty id', { value: [{ id: '', displayName: 'Nameless' }], '@odata.deltaLink': 'https://graph.microsoft.com/v1.0/me/mailFolders/delta?$deltatoken=t' }],
    ['text that is not JSON', '<html>Something else</html>'],
  ])('an answer with %s cannot be used', async (_label, body) => {
    const world = await createGraphWorld();
    world.graph.answerNext(200, body);

    const error = await failureOf(world.mailbox('background').listFolderChanges({ cursor: null }));

    expectProviderError(error, 'PROVIDER_UNAVAILABLE');
    // An answer that cannot be read is not asked for again.
    expect(world.graph.requests).toHaveLength(1);
  });
});

describe('listMessages', () => {
  test('asks for the newest messages of a folder, with every field of the contract and the body as HTML', async () => {
    const world = await createGraphWorld();

    const result = await world
      .mailbox('interactive')
      .listMessages({ folderId: 'inbox-id', limit: 50 });

    expect(result).toEqual({ status: 'page', messages: [], nextCursor: null });
    const [request] = world.graph.requests;
    expect(request.path).toBe('/v1.0/me/mailFolders/inbox-id/messages');
    expect(request.query).toEqual({
      $top: '50',
      $orderby: 'receivedDateTime desc',
      $select: FIELDS,
    });
    expect(request.headers.prefer).toBe(IDS_AND_HTML);
  });

  test('returns the messages newest first, and a cursor while the folder holds more', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('interactive');
    const days = ['05', '01', '04', '02', '03'];
    for (const day of days) {
      world.graph.addMessage('inbox-id', { id: `of-day-${day}`, receivedDateTime: `2026-12-${day}T08:00:00Z` });
    }
    world.graph.addMessage('archive-id', { receivedDateTime: '2026-12-09T08:00:00Z' });

    const first = await mailbox.listMessages({ folderId: 'inbox-id', limit: 3 });
    if (first.status !== 'page' || first.nextCursor === null) {
      throw new Error('Expected a page with a cursor.');
    }
    const cursor = first.nextCursor;
    const second = await mailbox.listMessages({ folderId: 'inbox-id', limit: 3, cursor });

    expect(first.messages.map((message) => message.id)).toEqual([
      'of-day-05',
      'of-day-04',
      'of-day-03',
    ]);
    expect(cursor).toBe(world.graph.lastLink('next', 'inbox-id'));
    expect(last(world.graph.requests).url).toBe(cursor);
    expect(last(world.graph.requests).headers.prefer).toBe(IDS_AND_HTML);
    expect(second).toMatchObject({ status: 'page', nextCursor: null });
    expect(second.status === 'page' ? second.messages.map((message) => message.id) : []).toEqual([
      'of-day-02',
      'of-day-01',
    ]);
  });

  test('a folder that Graph no longer has is reported as gone', async () => {
    const world = await createGraphWorld();

    const result = await world
      .mailbox('background')
      .listMessages({ folderId: 'no-such-folder', limit: 50 });

    expect(result).toEqual({ status: 'folder-gone' });
    expect(world.graph.requests).toHaveLength(1);
  });

  test("a folder's id is percent-encoded in the path (3.1)", async () => {
    const world = await createGraphWorld();
    const id = world.graph.addFolder({ id: 'AQMk/Folder+One=', displayName: 'Odd id' });
    world.graph.addMessage(id, { id: 'in-the-odd-folder' });

    const result = await world.mailbox('interactive').listMessages({ folderId: id, limit: 50 });

    expect(last(world.graph.requests).path).toBe(
      '/v1.0/me/mailFolders/AQMk%2FFolder%2BOne%3D/messages',
    );
    expect(result).toMatchObject({ status: 'page', messages: [{ id: 'in-the-odd-folder' }] });
  });

  test('a cursor that is not an address at Graph is refused, and the token goes nowhere', async () => {
    const world = await createGraphWorld();
    const sentToMicrosoft = world.microsoft.requests.length;

    const error = await failureOf(
      world.mailbox('interactive').listMessages({
        folderId: 'inbox-id',
        limit: 50,
        cursor: 'https://example.net/v1.0/me/mailFolders/inbox-id/messages?%24top=50&%24skiptoken=t',
      }),
    );

    expect(error).toBeInstanceOf(Error);
    expect(error).not.toBeInstanceOf(ProviderError);
    expect(world.graph.requests).toHaveLength(0);
    expect(world.microsoft.requests).toHaveLength(sentToMicrosoft);
  });

  test.each([
    ['no list of messages', {}],
    ['a next link to another host', { value: [], '@odata.nextLink': 'https://example.net/next' }],
    ['a message without an id', { value: [{ parentFolderId: 'inbox-id' }] }],
  ])('an answer with %s cannot be used', async (_label, body) => {
    const world = await createGraphWorld();
    world.graph.answerNext(200, body);

    const error = await failureOf(
      world.mailbox('interactive').listMessages({ folderId: 'inbox-id', limit: 50 }),
    );

    expectProviderError(error, 'PROVIDER_UNAVAILABLE');
  });

  test('fetchedAt of every listed message is the moment the request was sent, and not the moment the answer came (5.12)', async () => {
    const world = await createGraphWorld();
    world.graph.addMessage('inbox-id');
    world.graph.addMessage('inbox-id');
    const mailbox = world.mailbox('interactive');
    const letGraphAnswer = world.graph.holdNext();
    const arrived = world.graph.nextRequest();
    jest.useFakeTimers();
    try {
      const listing = mailbox.listMessages({ folderId: 'inbox-id', limit: 50 });
      await arrived;
      const sent = Date.now();
      // Graph takes three seconds over its answer.
      await jest.advanceTimersByTimeAsync(3_000);
      letGraphAnswer();
      const result = await listing;

      const fetchedAt =
        result.status === 'page'
          ? result.messages.map((message) => Date.parse(message.fetchedAt))
          : [];
      expect(fetchedAt).toEqual([sent, sent]);
    } finally {
      jest.useRealTimers();
    }
  });

  // The request that produced the copy is the one that Graph answered with it (5.12). A copy
  // that carried the moment of an earlier try would pass for older than it is.
  test('fetchedAt of a listing that was tried twice is the moment the second request was sent (5.12)', async () => {
    const world = await createGraphWorld();
    world.graph.addMessage('inbox-id');
    const mailbox = world.mailbox('background');
    world.graph.answerNext(503, graphError('ServiceUnavailable'));
    const firstTry = world.graph.nextRequest();
    jest.useFakeTimers();
    try {
      const listing = mailbox.listMessages({ folderId: 'inbox-id', limit: 50 });
      await firstTry;
      const secondTry = world.graph.nextRequest();
      // Background work waits a second before it tries again (3.4).
      await jest.advanceTimersByTimeAsync(1_000);
      await secondTry;
      const sent = Date.now();
      const result = await listing;

      const fetchedAt =
        result.status === 'page'
          ? result.messages.map((message) => Date.parse(message.fetchedAt))
          : [];
      expect(fetchedAt).toEqual([sent]);
      expect(world.graph.requests).toHaveLength(2);
    } finally {
      jest.useRealTimers();
    }
  });
});

describe('a message from Graph (C-3)', () => {
  test('becomes the message of the contract, field by field', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('archive-id', {
      conversationId: 'AAQkAGI2-conversation=',
      internetMessageId: '<CAF1234@mail.example.com>',
      subject: 'Quarterly numbers',
      bodyPreview: 'Here are the numbers',
      body: { contentType: 'html', content: '<html><body><b>Here</b> are the numbers</body></html>' },
      from: { emailAddress: { name: 'Sam Rivera', address: 'sam@example.com' } },
      sender: { emailAddress: { name: 'Office of Sam', address: 'office@example.com' } },
      toRecipients: [
        { emailAddress: { name: 'Some One', address: 'someone@outlook.com' } },
        { emailAddress: { address: 'second@example.com' } },
      ],
      ccRecipients: [{ emailAddress: { name: 'Copy', address: 'copy@example.com' } }],
      bccRecipients: [{ emailAddress: { name: 'Hidden', address: 'hidden@example.com' } }],
      replyTo: [{ emailAddress: { name: 'Replies', address: 'replies@example.com' } }],
      receivedDateTime: '2026-12-19T14:30:00Z',
      sentDateTime: '2026-12-19T14:29:57Z',
      lastModifiedDateTime: '2026-12-19T15:00:00Z',
      isRead: true,
      hasAttachments: true,
      importance: 'high',
      inferenceClassification: 'other',
      flag: { flagStatus: 'flagged', startDateTime: { dateTime: '2026-12-20T00:00:00', timeZone: 'UTC' } },
      categories: ['Red category', 'Travel'],
      webLink: 'https://outlook.live.com/owa/?ItemID=quarterly',
    });

    const result = await world.mailbox('interactive').getMessage(id);

    expect(result).toStrictEqual({
      status: 'found',
      message: {
        id,
        conversationId: 'AAQkAGI2-conversation=',
        internetMessageId: '<CAF1234@mail.example.com>',
        parentFolderId: 'archive-id',
        subject: 'Quarterly numbers',
        bodyPreview: 'Here are the numbers',
        body: { contentType: 'html', content: '<html><body><b>Here</b> are the numbers</body></html>' },
        from: { name: 'Sam Rivera', address: 'sam@example.com' },
        sender: { name: 'Office of Sam', address: 'office@example.com' },
        toRecipients: [
          { name: 'Some One', address: 'someone@outlook.com' },
          { name: null, address: 'second@example.com' },
        ],
        ccRecipients: [{ name: 'Copy', address: 'copy@example.com' }],
        bccRecipients: [{ name: 'Hidden', address: 'hidden@example.com' }],
        replyTo: [{ name: 'Replies', address: 'replies@example.com' }],
        receivedDateTime: '2026-12-19T14:30:00Z',
        sentDateTime: '2026-12-19T14:29:57Z',
        lastModifiedDateTime: '2026-12-19T15:00:00Z',
        isRead: true,
        hasAttachments: true,
        importance: 'high',
        inferenceClassification: 'other',
        flagStatus: 'flagged',
        categories: ['Red category', 'Travel'],
        webLink: 'https://outlook.live.com/owa/?ItemID=quarterly',
        fetchedAt: expect.stringMatching(ISO_UTC),
      },
    });
  });

  // The mirror is the copy that the user gets, so what was written stays as it was written. The
  // limits of 4.3 are those of a message that is sent, and not of one that comes.
  test('keeps every text, name, address and link as Graph sent it', async () => {
    const world = await createGraphWorld();
    const content = `\r\n  <p>${'x'.repeat(1_100_000)}</p>\r\n`;
    const people = [
      { name: 'someone@outlook.com', address: 'someone@outlook.com' },
      ...Array.from({ length: 600 }, (_, at) => ({ name: `Person ${at}`, address: `person-${at}@example.com` })),
    ];
    const sent = {
      subject: `  Re: two  spaces ${'s'.repeat(300)} `,
      // The 255 characters that a preview can have (6.1), the last two of them white space.
      bodyPreview: `${'p'.repeat(253)} \n`,
      categories: ['Travel', 'Red category', 'Blue category'],
      webLink: 'https://outlook.live.com/owa/?ItemID=AQMk%2BOne%3D&exvsurl=1&viewmodel=ReadMessageItem',
    };
    const id = world.graph.addMessage('inbox-id', {
      ...sent,
      body: { contentType: 'html', content },
      from: { emailAddress: { name: ' Sam Rivera ', address: 'Sam.Rivera@Example.com' } },
      toRecipients: people.map((emailAddress) => ({ emailAddress })),
    });

    const result = await world.mailbox('interactive').getMessage(id);

    if (result.status !== 'found') {
      throw new Error('Expected the message.');
    }
    expect(result.message).toMatchObject({
      ...sent,
      from: { name: ' Sam Rivera ', address: 'Sam.Rivera@Example.com' },
      toRecipients: people,
    });
    // Compared like this because a failure would print 1 MB otherwise.
    expect(result.message.body.content === content).toBe(true);
  });

  test('with the least that Graph can send, it gets the values of an empty message', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id', {
      conversationId: undefined,
      internetMessageId: undefined,
      subject: undefined,
      bodyPreview: undefined,
      body: undefined,
      from: undefined,
      sender: undefined,
      toRecipients: undefined,
      ccRecipients: undefined,
      bccRecipients: undefined,
      replyTo: undefined,
      sentDateTime: undefined,
      isRead: undefined,
      hasAttachments: undefined,
      importance: undefined,
      inferenceClassification: undefined,
      flag: undefined,
      categories: undefined,
      webLink: undefined,
    });

    const result = await world.mailbox('interactive').getMessage(id);

    expect(result).toStrictEqual({
      status: 'found',
      message: {
        id,
        conversationId: null,
        internetMessageId: null,
        parentFolderId: 'inbox-id',
        subject: null,
        bodyPreview: '',
        body: { contentType: 'text', content: '' },
        from: null,
        sender: null,
        toRecipients: [],
        ccRecipients: [],
        bccRecipients: [],
        replyTo: [],
        receivedDateTime: '2026-12-20T08:00:00Z',
        sentDateTime: null,
        lastModifiedDateTime: '2026-12-20T08:00:01Z',
        isRead: false,
        hasAttachments: false,
        importance: 'normal',
        inferenceClassification: null,
        flagStatus: 'notFlagged',
        categories: [],
        webLink: null,
        fetchedAt: expect.stringMatching(ISO_UTC),
      },
    });
  });

  test('what Graph sends as null stays null', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id', {
      conversationId: null,
      internetMessageId: null,
      subject: null,
      from: null,
      sender: null,
      sentDateTime: null,
      inferenceClassification: null,
      webLink: null,
      toRecipients: [{ emailAddress: { name: null, address: null } }, { emailAddress: null }],
    });

    const result = await world.mailbox('interactive').getMessage(id);

    expect(result).toMatchObject({
      message: {
        conversationId: null,
        internetMessageId: null,
        subject: null,
        from: null,
        sender: null,
        sentDateTime: null,
        inferenceClassification: null,
        webLink: null,
        toRecipients: [
          { name: null, address: null },
          { name: null, address: null },
        ],
      },
    });
  });

  // Graph names the type of an entry that is more than a message, and an invitation to a meeting is
  // one. Outlook shows it in the Inbox as any other mail, and a listing upserts every message (5.6).
  test('an invitation to a meeting is a message like any other, in a listing and on its own', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('interactive');
    const id = world.graph.addMessage('inbox-id', { '@odata.type': '#microsoft.graph.eventMessageRequest' });

    expect(await mailbox.listMessages({ folderId: 'inbox-id', limit: 50 })).toMatchObject({
      status: 'page',
      messages: [{ id }],
    });
    expect(await mailbox.getMessage(id)).toMatchObject({ status: 'found', message: { id } });
  });

  test('a body whose content is null gets an empty one: neither the row nor the API has a null there (6.1, 6.3)', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id', { body: { contentType: 'html', content: null } });

    expect(await world.mailbox('interactive').getMessage(id)).toMatchObject({
      status: 'found',
      message: { id, body: { contentType: 'html', content: '' } },
    });
  });

  test('a value the contract does not know becomes the plain one', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id', {
      importance: 'urgent',
      inferenceClassification: 'unknownFutureValue',
      flag: { flagStatus: 'somethingNew' },
      categories: ['Kept', 7, null],
    });

    const result = await world.mailbox('interactive').getMessage(id);

    expect(result).toMatchObject({
      message: {
        importance: 'normal',
        inferenceClassification: null,
        flagStatus: 'notFlagged',
        categories: ['Kept'],
      },
    });
  });

  test.each([
    ['low', 'low'],
    ['normal', 'normal'],
    ['high', 'high'],
  ])('importance %s is kept', async (given, expected) => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id', { importance: given });

    expect(await world.mailbox('interactive').getMessage(id)).toMatchObject({
      message: { importance: expected },
    });
  });

  test.each(['notFlagged', 'complete', 'flagged'])('the flag status %s is kept', async (status) => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id', { flag: { flagStatus: status } });

    expect(await world.mailbox('interactive').getMessage(id)).toMatchObject({
      message: { flagStatus: status },
    });
  });

  test.each(['focused', 'other'])(
    'the inference classification %s is kept',
    async (classification) => {
      const world = await createGraphWorld();
      const id = world.graph.addMessage('inbox-id', { inferenceClassification: classification });

      expect(await world.mailbox('interactive').getMessage(id)).toMatchObject({
        message: { inferenceClassification: classification },
      });
    },
  );

  // Where another test of this file looks at the two values, they are both true or both false,
  // so it would not notice if one of them were filled from the other.
  test.each<[string, boolean, boolean]>([
    ['read and has no attachments', true, false],
    ['unread and has attachments', false, true],
  ])('a message that is %s is reported as such', async (_label, isRead, hasAttachments) => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id', { isRead, hasAttachments });

    expect(await world.mailbox('interactive').getMessage(id)).toMatchObject({
      message: { isRead, hasAttachments },
    });
  });

  // A list that is there and holds nothing. The test of the least that Graph can send only
  // leaves the lists out.
  test.each(['toRecipients', 'ccRecipients', 'bccRecipients', 'replyTo', 'categories'] as const)(
    'a message whose %s Graph sends as an empty list keeps it as one',
    async (list) => {
      const world = await createGraphWorld();
      const id = world.graph.addMessage('inbox-id', { [list]: [] });

      const result = await world.mailbox('interactive').getMessage(id);

      if (result.status !== 'found') {
        throw new Error('Expected the message.');
      }
      expect(result.message[list]).toStrictEqual([]);
    },
  );

  test('a body that Graph sends as text is kept as text', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id', {
      body: { contentType: 'text', content: 'Plain words' },
    });

    expect(await world.mailbox('interactive').getMessage(id)).toMatchObject({
      message: { body: { contentType: 'text', content: 'Plain words' } },
    });
  });

  test('the kind of a body is read whatever its case', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id', {
      body: { contentType: 'HTML', content: '<p>Loud</p>' },
    });

    expect(await world.mailbox('interactive').getMessage(id)).toMatchObject({
      message: { body: { contentType: 'html', content: '<p>Loud</p>' } },
    });
  });

  test('a time that Graph writes with an offset becomes the same moment in UTC', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id', {
      receivedDateTime: '2026-12-19T15:30:00+01:00',
      sentDateTime: '2026-12-19T09:29:57-05:00',
      lastModifiedDateTime: '2026-12-19T16:00:00.5+01:00',
    });

    expect(await world.mailbox('interactive').getMessage(id)).toMatchObject({
      message: {
        receivedDateTime: '2026-12-19T14:30:00.000Z',
        sentDateTime: '2026-12-19T14:29:57.000Z',
        lastModifiedDateTime: '2026-12-19T15:00:00.500Z',
      },
    });
  });

  test.each(['receivedDateTime', 'lastModifiedDateTime'])(
    'a message whose %s cannot be read as a time cannot be used',
    async (property) => {
      const world = await createGraphWorld();
      const id = world.graph.addMessage('inbox-id', { [property]: 'the other day' });

      const error = await failureOf(world.mailbox('interactive').getMessage(id));

      expectProviderError(error, 'PROVIDER_UNAVAILABLE');
    },
  );

  test('a time of sending that cannot be read is left open', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id', { sentDateTime: 'the other day' });

    expect(await world.mailbox('interactive').getMessage(id)).toMatchObject({
      message: { sentDateTime: null },
    });
  });

  test.each(['parentFolderId', 'receivedDateTime', 'lastModifiedDateTime'])(
    'a message without %s cannot be used',
    async (property) => {
      const world = await createGraphWorld();
      const id = world.graph.addMessage('inbox-id', { [property]: undefined });

      const error = await failureOf(world.mailbox('interactive').getMessage(id));

      expectProviderError(error, 'PROVIDER_UNAVAILABLE');
    },
  );

  test('a message whose folder id is empty cannot be used', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id', { parentFolderId: '' });

    const error = await failureOf(world.mailbox('interactive').getMessage(id));

    expectProviderError(error, 'PROVIDER_UNAVAILABLE');
  });

  test('a listing brings the same message as a single request', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('interactive');
    const id = world.graph.addMessage('inbox-id', {
      isRead: true,
      flag: { flagStatus: 'complete' },
      categories: ['Travel'],
    });

    const listed = await mailbox.listMessages({ folderId: 'inbox-id', limit: 50 });
    const single = await mailbox.getMessage(id);

    if (listed.status !== 'page' || single.status !== 'found') {
      throw new Error('Expected the message both times.');
    }
    expect(listed.messages).toHaveLength(1);
    expect({ ...listed.messages[0], fetchedAt: '' }).toStrictEqual({
      ...single.message,
      fetchedAt: '',
    });
    expect(listed.messages[0].fetchedAt).toMatch(ISO_UTC);
  });
});

describe('listMessageChanges', () => {
  test('a new baseline asks for three properties of the messages received since the start', async () => {
    const world = await createGraphWorld();
    world.graph.addMessage('inbox-id', { id: 'before', receivedDateTime: '2026-12-09T23:59:59Z' });
    world.graph.addMessage('inbox-id', {
      id: 'at-the-start',
      receivedDateTime: '2026-12-10T00:00:00Z',
      isRead: true,
      lastModifiedDateTime: '2026-12-11T09:00:00Z',
    });
    world.graph.addMessage('inbox-id', { id: 'after', receivedDateTime: '2026-12-12T00:00:00Z' });
    world.graph.addMessage('archive-id', { id: 'elsewhere', receivedDateTime: '2026-12-12T00:00:00Z' });

    const result = await world
      .mailbox('interactive')
      .listMessageChanges({ folderId: 'inbox-id', since: '2026-12-10T00:00:00Z' });

    expect(result).toEqual({
      status: 'complete',
      changes: [
        { id: 'after', removed: false, isRead: false, lastModifiedDateTime: '2026-12-20T08:00:01Z' },
        { id: 'at-the-start', removed: false, isRead: true, lastModifiedDateTime: '2026-12-11T09:00:00Z' },
      ],
      syncCursor: world.graph.lastLink('delta', 'inbox-id'),
    });
    const [request] = world.graph.requests;
    expect(request.path).toBe('/v1.0/me/mailFolders/inbox-id/messages/delta');
    expect(request.query).toEqual({
      $select: 'id,isRead,lastModifiedDateTime',
      $filter: 'receivedDateTime ge 2026-12-10T00:00:00Z',
    });
    expect(request.headers.prefer).toBe(IDS_AND_PAGES_OF_50);
  });

  test.each(['2026-12-10 00:00', '2026-12-10T00:00:00+00:00', '2026-12-10', ''])(
    'a start written as "%s" is refused before anything is sent',
    async (since) => {
      const world = await createGraphWorld();

      const error = await failureOf(
        world.mailbox('interactive').listMessageChanges({ folderId: 'inbox-id', since }),
      );

      expect(error).toBeInstanceOf(Error);
      expect(error).not.toBeInstanceOf(ProviderError);
      expect(world.graph.requests).toHaveLength(0);
    },
  );

  test('a cursor brings what has changed since: read, moved away, deleted and new', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('interactive');
    const read = world.graph.addMessage('inbox-id');
    const moved = world.graph.addMessage('inbox-id');
    const deleted = world.graph.addMessage('inbox-id');
    const first = await mailbox.listMessageChanges({
      folderId: 'inbox-id',
      since: '2026-12-01T00:00:00Z',
    });
    if (first.status !== 'complete') {
      throw new Error('Expected a listing that has ended.');
    }
    world.graph.changeMessage(read, { isRead: true });
    world.graph.moveMessage(moved, 'archive-id');
    world.graph.removeMessage(deleted);
    const arrived = world.graph.addMessage('inbox-id');

    const second = await mailbox.listMessageChanges({
      folderId: 'inbox-id',
      cursor: first.syncCursor,
    });

    expect(last(world.graph.requests).url).toBe(first.syncCursor);
    expect(last(world.graph.requests).headers.prefer).toBe(IDS_AND_PAGES_OF_50);
    expect(second).toEqual({
      status: 'complete',
      changes: [
        {
          id: read,
          removed: false,
          isRead: true,
          lastModifiedDateTime: world.graph.message(read).lastModifiedDateTime,
        },
        { id: moved, removed: true },
        { id: deleted, removed: true },
        { id: arrived, removed: false, isRead: false, lastModifiedDateTime: '2026-12-20T08:00:01Z' },
      ],
      syncCursor: world.graph.lastLink('delta', 'inbox-id'),
    });
  });

  test('a listing that goes on brings the cursor for its next page, and the last page the one to store', async () => {
    const world = await createGraphWorld();
    world.graph.maxPageSize = 2;
    const mailbox = world.mailbox('interactive');
    for (const day of ['03', '02', '01']) {
      world.graph.addMessage('inbox-id', { id: `of-day-${day}`, receivedDateTime: `2026-12-${day}T08:00:00Z` });
    }

    const first = await mailbox.listMessageChanges({
      folderId: 'inbox-id',
      since: '2026-12-01T00:00:00Z',
    });
    if (first.status !== 'more') {
      throw new Error('Expected a listing that goes on.');
    }
    const second = await mailbox.listMessageChanges({
      folderId: 'inbox-id',
      cursor: first.nextCursor,
    });

    expect(first.changes.map((change) => change.id)).toEqual(['of-day-03', 'of-day-02']);
    expect(last(world.graph.requests).url).toBe(first.nextCursor);
    expect(second).toMatchObject({
      status: 'complete',
      changes: [{ id: 'of-day-01' }],
      syncCursor: world.graph.lastLink('delta', 'inbox-id'),
    });
  });

  test('an entry that says nothing of the message leaves both values open', async () => {
    const world = await createGraphWorld();
    world.graph.answerNext(200, {
      value: [{ id: 'only-an-id' }],
      '@odata.deltaLink':
        "https://graph.microsoft.com/v1.0/me/mailFolders('inbox-id')/messages/delta?$deltatoken=t",
    });

    const result = await world
      .mailbox('interactive')
      .listMessageChanges({ folderId: 'inbox-id', since: '2026-12-01T00:00:00Z' });

    expect(result).toMatchObject({
      changes: [{ id: 'only-an-id', removed: false, isRead: null, lastModifiedDateTime: null }],
    });
  });

  test('an entry whose time cannot be read leaves it open', async () => {
    const world = await createGraphWorld();
    world.graph.answerNext(200, {
      value: [{ id: 'odd-time', isRead: true, lastModifiedDateTime: 'the other day' }],
      '@odata.deltaLink':
        "https://graph.microsoft.com/v1.0/me/mailFolders('inbox-id')/messages/delta?$deltatoken=t",
    });

    const result = await world
      .mailbox('interactive')
      .listMessageChanges({ folderId: 'inbox-id', since: '2026-12-01T00:00:00Z' });

    expect(result).toMatchObject({
      changes: [{ id: 'odd-time', removed: false, isRead: true, lastModifiedDateTime: null }],
    });
  });

  test('a folder that Graph no longer has is reported as gone, with a start and with a cursor', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('background');
    const folder = world.graph.addFolder({ displayName: 'Short-lived' });
    const first = await mailbox.listMessageChanges({
      folderId: folder,
      since: '2026-12-01T00:00:00Z',
    });
    if (first.status !== 'complete') {
      throw new Error('Expected a listing that has ended.');
    }
    world.graph.removeFolder(folder);

    expect(
      await mailbox.listMessageChanges({ folderId: folder, since: '2026-12-01T00:00:00Z' }),
    ).toEqual({ status: 'folder-gone' });
    expect(await mailbox.listMessageChanges({ folderId: folder, cursor: first.syncCursor })).toEqual(
      { status: 'folder-gone' },
    );
  });

  test("a folder's id is percent-encoded in the path (3.1)", async () => {
    const world = await createGraphWorld();
    const id = world.graph.addFolder({ id: 'AQMk/Folder+One=', displayName: 'Odd id' });
    world.graph.addMessage(id, { id: 'in-the-odd-folder' });

    const result = await world
      .mailbox('interactive')
      .listMessageChanges({ folderId: id, since: '1970-01-01T00:00:00Z' });

    expect(last(world.graph.requests).path).toBe(
      '/v1.0/me/mailFolders/AQMk%2FFolder%2BOne%3D/messages/delta',
    );
    expect(result).toMatchObject({ status: 'complete', changes: [{ id: 'in-the-odd-folder' }] });
  });

  test.each([
    ['410 Gone', 410, 'SyncStateNotFound'],
    ['410 Gone under another code', 410, 'ResyncRequired'],
    ['the code SYNCSTATENOTFOUND under another status', 400, 'SYNCSTATENOTFOUND'],
    // Background work would try a 503 again. The code says that this one is final.
    ['the code SyncStateNotFound under 503', 503, 'SyncStateNotFound'],
    // Without this code a 404 says that the folder is gone.
    ['the code SyncStateNotFound under 404', 404, 'SyncStateNotFound'],
  ])('a cursor that Graph answers with %s has expired (T3.14)', async (_label, status, code) => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('background');
    const first = await mailbox.listMessageChanges({
      folderId: 'inbox-id',
      since: '2026-12-01T00:00:00Z',
    });
    if (first.status !== 'complete') {
      throw new Error('Expected a listing that has ended.');
    }
    world.graph.answerNext(status, graphError(code));

    const second = await mailbox.listMessageChanges({
      folderId: 'inbox-id',
      cursor: first.syncCursor,
    });

    expect(second).toEqual({ status: 'cursor-expired' });
    expect(world.graph.requests).toHaveLength(2);
  });

  test('a 404 whose body breaks off is a request that failed: it does not say that the folder is gone', async () => {
    const world = await createGraphWorld();
    // Graph cannot reach the mailbox. The code that says so is in the body, which does not arrive.
    world.graph.mailboxEnabled = false;
    world.graph.breakNext();

    const error = await failureOf(
      world
        .mailbox('interactive')
        .listMessageChanges({ folderId: 'inbox-id', since: '2026-12-01T00:00:00Z' }),
    );

    expect(error).toBeInstanceOf(ProviderError);
  });

  test('with a start there is no cursor to expire: 410 is a failure', async () => {
    const world = await createGraphWorld();
    world.graph.answerNext(410, graphError('SyncStateNotFound'));

    const error = await failureOf(
      world
        .mailbox('interactive')
        .listMessageChanges({ folderId: 'inbox-id', since: '2026-12-01T00:00:00Z' }),
    );

    expectProviderError(error, 'PROVIDER_UNAVAILABLE');
  });

  test('a cursor that is not an address at Graph is refused, and the token goes nowhere', async () => {
    const world = await createGraphWorld();
    const sentToMicrosoft = world.microsoft.requests.length;

    const error = await failureOf(
      world.mailbox('interactive').listMessageChanges({
        folderId: 'inbox-id',
        cursor: "https://example.net/v1.0/me/mailFolders('inbox-id')/messages/delta?$deltatoken=t",
      }),
    );

    expect(error).not.toBeInstanceOf(ProviderError);
    expect(world.graph.requests).toHaveLength(0);
    expect(world.microsoft.requests).toHaveLength(sentToMicrosoft);
  });
});

describe('getMessage', () => {
  test('asks for the message by its id, with every field of the contract and the body as HTML', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');

    const result = await world.mailbox('interactive').getMessage(id);

    expect(result).toMatchObject({ status: 'found', message: { id, parentFolderId: 'inbox-id' } });
    expect(world.graph.requests).toHaveLength(1);
    const [request] = world.graph.requests;
    expect(request.path).toBe(`/v1.0/me/messages/${id}`);
    expect(request.query).toEqual({ $select: FIELDS });
    expect(request.headers.prefer).toBe(IDS_AND_HTML);
  });

  test("a message's id is percent-encoded in the path (3.1)", async () => {
    const world = await createGraphWorld();
    world.graph.addMessage('inbox-id', { id: 'AQMk/Message+One=' });

    const result = await world.mailbox('interactive').getMessage('AQMk/Message+One=');

    expect(last(world.graph.requests).path).toBe('/v1.0/me/messages/AQMk%2FMessage%2BOne%3D');
    expect(result).toMatchObject({ status: 'found', message: { id: 'AQMk/Message+One=' } });
  });

  test('a message that Graph no longer has is gone, and the answer says when it was asked', async () => {
    const world = await createGraphWorld();
    const before = Date.now();

    const result = await world.mailbox('background').getMessage('no-such-message');

    const after = Date.now();
    expect(result).toEqual({ status: 'gone', requestedAt: expect.stringMatching(ISO_UTC) });
    const requestedAt = result.status === 'gone' ? Date.parse(result.requestedAt) : Number.NaN;
    expect(requestedAt).toBeGreaterThanOrEqual(before);
    expect(requestedAt).toBeLessThanOrEqual(after);
    expect(world.graph.requests).toHaveLength(1);
  });

  test('fetchedAt is the moment the request was sent, and not the moment the answer came', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    const mailbox = world.mailbox('interactive');
    // The token is fetched now, so that the next call goes to Graph at once.
    await mailbox.findWellKnownFolder('inbox');
    const letGraphAnswer = world.graph.holdNext();
    const arrived = world.graph.nextRequest();
    const before = Date.now();

    const reading = mailbox.getMessage(id);
    await arrived;
    const sent = Date.now();
    await new Promise((resolve) => {
      setTimeout(resolve, 25);
    });
    letGraphAnswer();
    const result = await reading;

    const fetchedAt = result.status === 'found' ? Date.parse(result.message.fetchedAt) : Number.NaN;
    expect(fetchedAt).toBeGreaterThanOrEqual(before);
    expect(fetchedAt).toBeLessThanOrEqual(sent);
  });

  // A unit of work has four requests in flight at most (3.4), so a fifth waits for its turn.
  // The moment it was asked for is not the moment it was sent.
  test('fetchedAt of a message whose request had to wait for its turn is the moment that request went out (5.12)', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    const mailbox = world.mailbox('interactive');
    // The token is fetched now, so that the calls below go to Graph at once.
    await mailbox.findWellKnownFolder('msgfolderroot');
    const ahead: WellKnownFolderName[] = ['inbox', 'archive', 'drafts', 'sentitems'];
    const letGraphAnswer = world.graph.holdAll();
    jest.useFakeTimers();
    try {
      const asked = Date.now();
      const others = Promise.all(ahead.map((name) => mailbox.findWellKnownFolder(name)));
      const reading = mailbox.getMessage(id);
      // Graph takes three seconds over the four, and the request for the message waits.
      await jest.advanceTimersByTimeAsync(3_000);
      expect(world.graph.inFlight()).toBe(4);
      expect(world.graph.requests).toHaveLength(5);
      const itsTurn = world.graph.nextRequest();
      letGraphAnswer();
      await itsTurn;
      const sent = Date.now();
      await others;
      const result = await reading;

      expect(sent - asked).toBe(3_000);
      const fetchedAt = result.status === 'found' ? Date.parse(result.message.fetchedAt) : Number.NaN;
      expect(fetchedAt).toBe(sent);
    } finally {
      jest.useRealTimers();
    }
  });

  // A token that is about to run out is renewed before the request is sent (3.3), and Microsoft
  // takes its time over that. The request went out when the new token was there.
  test('fetchedAt of a message whose request had to wait for a new token is the moment that request went out (5.12)', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    const mailbox = world.mailbox('interactive');
    jest.useFakeTimers();
    try {
      // The access token of the sign-in is good for an hour, and MSAL asks for a new one when
      // less than 5 minutes of that are left (3.3).
      jest.setSystemTime(Date.now() + 56 * 60_000);
      const tokenRequests = world.microsoft.requests.length;
      const letMicrosoftAnswer = world.microsoft.holdNext();
      const atMicrosoft = world.microsoft.nextRequest();
      const asked = Date.now();

      const reading = mailbox.getMessage(id);
      await atMicrosoft;
      // Microsoft takes three seconds over the new token, and Graph has not been asked yet.
      await jest.advanceTimersByTimeAsync(3_000);
      expect(world.graph.requests).toEqual([]);
      const atGraph = world.graph.nextRequest();
      letMicrosoftAnswer();
      await atGraph;
      const sent = Date.now();
      const result = await reading;

      expect(world.microsoft.requests).toHaveLength(tokenRequests + 1);
      expect(sent - asked).toBe(3_000);
      const fetchedAt = result.status === 'found' ? Date.parse(result.message.fetchedAt) : Number.NaN;
      expect(fetchedAt).toBe(sent);
    } finally {
      jest.useRealTimers();
    }
  });
});

describe('an answer from Graph that is not a success (3.4)', () => {
  describe.each(CALLS)('%s', (_method, call) => {
    test.each<[number, string, ProviderErrorCode]>([
      [400, 'ErrorInvalidRequest', 'PROVIDER_REJECTED'],
      [403, 'ErrorAccessDenied', 'PROVIDER_FORBIDDEN'],
      [413, 'RequestEntityTooLarge', 'PAYLOAD_TOO_LARGE'],
      [429, 'ApplicationThrottled', 'RATE_LIMITED'],
      [500, 'InternalServerError', 'PROVIDER_UNAVAILABLE'],
      [503, 'ServiceUnavailable', 'PROVIDER_UNAVAILABLE'],
      [409, 'ErrorIrresolvableConflict', 'PROVIDER_UNAVAILABLE'],
      [402, 'PaymentRequired', 'PROVIDER_UNAVAILABLE'],
    ])('%i %s fails with %s', async (status, graphCode, code) => {
      const world = await createGraphWorld();
      world.graph.answerNext(status, graphError(graphCode));

      const error = await failureOf(call(world.mailbox('interactive')));

      const failure = expectProviderError(error, code);
      // Graph's code and its id for the request are kept for the log (3.7).
      expect(failure.providerCode).toBe(graphCode);
      expect(failure.providerRequestId).toMatch(/^00000000-0000-4000-8000-\d{12}$/);
      expect(world.graph.requests).toHaveLength(1);
    });

    test.each(['MailboxNotEnabledForRESTAPI', 'MailboxNotSupportedForRESTAPI', 'mailboxnotenabledforrestapi'])(
      '404 %s means the mailbox cannot be reached, and never that something is gone',
      async (graphCode) => {
        const world = await createGraphWorld();
        world.graph.answerNext(404, graphError(graphCode));

        const error = await failureOf(call(world.mailbox('interactive')));

        expect(expectProviderError(error, 'MAILBOX_NOT_AVAILABLE').providerCode).toBe(graphCode);
      },
    );

    test('an answer that is not JSON fails without a code of Graph', async () => {
      const world = await createGraphWorld();
      world.graph.answerNext(502, '<html>Bad gateway</html>');

      const error = await failureOf(call(world.mailbox('interactive')));

      const failure = expectProviderError(error, 'PROVIDER_UNAVAILABLE');
      expect(failure.providerCode).toBeNull();
      expect(failure.providerRequestId).toBeNull();
    });

    test('a request that cannot be sent fails with PROVIDER_UNAVAILABLE', async () => {
      const world = await createGraphWorld();
      world.graph.failNext(new TypeError('fetch failed'));

      const error = await failureOf(call(world.mailbox('interactive')));

      expectProviderError(error, 'PROVIDER_UNAVAILABLE');
      expect(world.graph.requests).toHaveLength(1);
    });
  });

  // A delta round asks by the cursor that its folder has stored, and a listing that goes on by
  // the cursor of its last page. A mailbox code says there what it says to a first request:
  // the request has failed, and nothing about the folder (3.4).
  describe.each(['MailboxNotEnabledForRESTAPI', 'MailboxNotSupportedForRESTAPI'])(
    '404 %s in answer to a cursor (5.10)',
    (graphCode) => {
      test.each(CALLS_BY_CURSOR)(
        '%s fails, and the folder is not reported as gone',
        async (_listing, arrange) => {
          const world = await createGraphWorld();
          const call = await arrange(world);
          world.graph.answerNext(404, graphError(graphCode));

          const error = await failureOf(call(world.mailbox('background')));

          expect(expectProviderError(error, 'MAILBOX_NOT_AVAILABLE').providerCode).toBe(graphCode);
        },
      );
    },
  );

  // An error is read by its status and its `error.code`, and never by the text of its message (3.4).
  test('a 404 whose words name a mailbox code, and whose code is another, says that the message is gone', async () => {
    const world = await createGraphWorld();
    world.graph.answerNext(404, {
      error: { code: 'ErrorItemNotFound', message: 'MailboxNotEnabledForRESTAPI is what another error says.' },
    });

    expect(await world.mailbox('interactive').getMessage('message-1')).toMatchObject({ status: 'gone' });
  });

  test('a 429 brings the Retry-After of Graph, copied as it came', async () => {
    const world = await createGraphWorld();
    world.graph.answerNext(429, graphError('ApplicationThrottled'), { 'retry-after': '30' });

    const error = await failureOf(world.mailbox('interactive').getMessage('message-1'));

    expect(expectProviderError(error, 'RATE_LIMITED').retryAfter).toBe('30');
  });

  test('a 429 without a Retry-After brings none', async () => {
    const world = await createGraphWorld();
    world.graph.answerNext(429, graphError('ApplicationThrottled'));

    const error = await failureOf(world.mailbox('interactive').getMessage('message-1'));

    expect(expectProviderError(error, 'RATE_LIMITED').retryAfter).toBeNull();
  });

  test('a 404 for the folder tree is a failure: there is nothing that could be gone', async () => {
    const world = await createGraphWorld();
    world.graph.answerNext(404, graphError('ErrorItemNotFound'));

    const error = await failureOf(
      world.mailbox('interactive').listFolderChanges({ cursor: null }),
    );

    expectProviderError(error, 'PROVIDER_UNAVAILABLE');
  });

  test('a mailbox that Graph cannot reach fails every call the same way', async () => {
    const world = await createGraphWorld();
    world.graph.mailboxEnabled = false;
    const mailbox = world.mailbox('background');

    for (const [, call] of CALLS) {
      expectProviderError(await failureOf(call(mailbox)), 'MAILBOX_NOT_AVAILABLE');
    }
    // Not tried again: the answer would be the same.
    expect(world.graph.requests).toHaveLength(CALLS.length);
  });
});

describe('a request that gets no answer (3.4)', () => {
  test('is given up after 10 seconds', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('interactive');
    world.graph.hangNext();
    const arrived = world.graph.nextRequest();
    jest.useFakeTimers();
    try {
      let outcome: unknown = 'nothing yet';
      const waiting = failureOf(mailbox.getMessage('message-1')).then((error) => {
        outcome = error;
      });
      await arrived;

      await jest.advanceTimersByTimeAsync(9_999);
      expect(outcome).toBe('nothing yet');
      await jest.advanceTimersByTimeAsync(1);
      await waiting;

      expectProviderError(outcome, 'PROVIDER_TIMEOUT');
      expect(world.graph.requests).toHaveLength(1);
    } finally {
      jest.useRealTimers();
    }
  });

  test('is given up after 10 seconds as well when only the end of the answer is missing', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('interactive');
    world.graph.stallNext();
    const arrived = world.graph.nextRequest();
    jest.useFakeTimers();
    try {
      let outcome: unknown = 'nothing yet';
      const waiting = failureOf(mailbox.listFolderChanges({ cursor: null })).then((error) => {
        outcome = error;
      });
      await arrived;

      await jest.advanceTimersByTimeAsync(9_999);
      expect(outcome).toBe('nothing yet');
      await jest.advanceTimersByTimeAsync(1);
      await waiting;

      expectProviderError(outcome, 'PROVIDER_TIMEOUT');
    } finally {
      jest.useRealTimers();
    }
  });

  test('the 10 seconds are for the whole answer: its body gets what its head has left of them', async () => {
    const world = await createGraphWorld();
    // The head of the answer takes 6 seconds, and its body never ends.
    const slow: typeof fetch = async (input, init) => {
      await new Promise((resolve) => {
        setTimeout(resolve, 6_000);
      });
      return world.graph.fetch(input, init);
    };
    const mailbox = mailboxModule.createGraphMailbox({
      tokens: world.auth.tokens(world.accountId),
      fetch: slow,
      mode: 'interactive',
      webhookUrl: 'https://engine.example.com/webhook/graph',
    });
    world.graph.stallNext();
    jest.useFakeTimers();
    try {
      let outcome: unknown = 'nothing yet';
      const waiting = failureOf(mailbox.findWellKnownFolder('inbox')).then((error) => {
        outcome = error;
      });

      await jest.advanceTimersByTimeAsync(9_999);
      expect(outcome).toBe('nothing yet');
      await jest.advanceTimersByTimeAsync(1);

      expectProviderError(outcome, 'PROVIDER_TIMEOUT');
      await waiting;
    } finally {
      jest.useRealTimers();
    }
  });

  test('the 10 seconds end with the answer: nothing is left running', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('interactive');
    jest.useFakeTimers();
    try {
      await mailbox.findWellKnownFolder('inbox');

      expect(jest.getTimerCount()).toBe(0);
    } finally {
      jest.useRealTimers();
    }
  });
});

describe('a call from the UI (3.4)', () => {
  test.each<[string, (world: GraphWorld) => void, ProviderErrorCode]>([
    ['429', (world) => world.graph.answerNext(429, graphError('ApplicationThrottled'), { 'retry-after': '1' }), 'RATE_LIMITED'],
    ['503', (world) => world.graph.answerNext(503, graphError('ServiceUnavailable')), 'PROVIDER_UNAVAILABLE'],
    ['504', (world) => world.graph.answerNext(504, graphError('GatewayTimeout')), 'PROVIDER_UNAVAILABLE'],
    ['a network error', (world) => world.graph.failNext(new TypeError('fetch failed')), 'PROVIDER_UNAVAILABLE'],
  ])('is sent once and not again after %s', async (_label, arrange, code) => {
    const world = await createGraphWorld();
    arrange(world);
    jest.useFakeTimers();
    try {
      const error = await failureOf(world.mailbox('interactive').getMessage('message-1'));

      expectProviderError(error, code);
      expect(world.graph.requests).toHaveLength(1);
      expect(jest.getTimerCount()).toBe(0);
    } finally {
      jest.useRealTimers();
    }
  });

  test('is sent once and not again after a timeout', async () => {
    const world = await createGraphWorld();
    world.graph.hangNext();
    jest.useFakeTimers();
    try {
      const error = await throughTheWaits(
        failureOf(world.mailbox('interactive').getMessage('message-1')),
      );

      expectProviderError(error, 'PROVIDER_TIMEOUT');
      expect(world.graph.requests).toHaveLength(1);
    } finally {
      jest.useRealTimers();
    }
  });
});

describe('background work (3.4)', () => {
  test('tries a call a second time after 1 second, and a third time after 2 more', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('background');
    world.graph.answerNext(503, graphError('ServiceUnavailable'));
    world.graph.answerNext(500, graphError('InternalServerError'));
    const arrived = world.graph.nextRequest();
    jest.useFakeTimers();
    try {
      const found = mailbox.findWellKnownFolder('inbox');
      await arrived;

      await jest.advanceTimersByTimeAsync(999);
      expect(world.graph.requests).toHaveLength(1);
      await jest.advanceTimersByTimeAsync(1);
      expect(world.graph.requests).toHaveLength(2);
      await jest.advanceTimersByTimeAsync(1_999);
      expect(world.graph.requests).toHaveLength(2);
      await jest.advanceTimersByTimeAsync(1);

      expect(await found).toBe('inbox-id');
      expect(world.graph.requests).toHaveLength(3);
      expect(jest.getTimerCount()).toBe(0);
    } finally {
      jest.useRealTimers();
    }
  });

  test.each<[string, (world: GraphWorld) => void, ProviderErrorCode]>([
    ['429', (world) => world.graph.answerNext(429, graphError('ApplicationThrottled')), 'RATE_LIMITED'],
    // The wait that Graph names is obeyed up to the third try, and no further.
    ['a 429 that names a wait', (world) => world.graph.answerNext(429, graphError('ApplicationThrottled'), { 'retry-after': '30' }), 'RATE_LIMITED'],
    ['503', (world) => world.graph.answerNext(503, graphError('ServiceUnavailable')), 'PROVIDER_UNAVAILABLE'],
    ['a network error', (world) => world.graph.failNext(new TypeError('fetch failed')), 'PROVIDER_UNAVAILABLE'],
    ['a timeout', (world) => world.graph.hangNext(), 'PROVIDER_TIMEOUT'],
  ])('gives a call up after the third try that ends in %s', async (_label, arrange, code) => {
    const world = await createGraphWorld();
    arrange(world);
    arrange(world);
    arrange(world);
    jest.useFakeTimers();
    try {
      const error = await throughTheWaits(
        failureOf(world.mailbox('background').getMessage('message-1')),
      );

      expectProviderError(error, code);
      expect(world.graph.requests).toHaveLength(3);
    } finally {
      jest.useRealTimers();
    }
  });

  test.each<[string, (world: GraphWorld) => void]>([
    ['a network error', (world) => world.graph.failNext(new TypeError('fetch failed'))],
    ['a timeout', (world) => world.graph.hangNext()],
    ['429', (world) => world.graph.answerNext(429, graphError('ApplicationThrottled'))],
    // Every 5xx, and not only those that Graph documents for itself: a gateway sends others.
    ['502', (world) => world.graph.answerNext(502, '<html>Bad gateway</html>')],
    ['504', (world) => world.graph.answerNext(504, graphError('GatewayTimeout'))],
    ['509', (world) => world.graph.answerNext(509, graphError('BandwidthLimitExceeded'))],
  ])('goes on when a try that ended in %s is followed by an answer', async (_label, arrange) => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    arrange(world);
    jest.useFakeTimers();
    try {
      const result = await throughTheWaits(world.mailbox('background').getMessage(id));

      expect(result).toMatchObject({ status: 'found', message: { id } });
      expect(world.graph.requests).toHaveLength(2);
    } finally {
      jest.useRealTimers();
    }
  });

  test.each<[number, string, ProviderErrorCode]>([
    [400, 'ErrorInvalidRequest', 'PROVIDER_REJECTED'],
    [403, 'ErrorAccessDenied', 'PROVIDER_FORBIDDEN'],
    [413, 'RequestEntityTooLarge', 'PAYLOAD_TOO_LARGE'],
    [409, 'ErrorIrresolvableConflict', 'PROVIDER_UNAVAILABLE'],
  ])('does not try again after %i %s', async (status, graphCode, code) => {
    const world = await createGraphWorld();
    world.graph.answerNext(status, graphError(graphCode));
    jest.useFakeTimers();
    try {
      const error = await failureOf(world.mailbox('background').getMessage('message-1'));

      expectProviderError(error, code);
      expect(world.graph.requests).toHaveLength(1);
      expect(jest.getTimerCount()).toBe(0);
    } finally {
      jest.useRealTimers();
    }
  });

  // A method that goes without the tries fails its whole step at one 503 of Graph: the sign-in,
  // when it is the listing of the folders.
  test.each<[string, (world: GraphWorld) => Promise<Call>]>([
    ...CALLS.map(([method, call]): [string, (world: GraphWorld) => Promise<Call>] => [
      method,
      () => Promise.resolve(call),
    ]),
    ...CALLS_BY_CURSOR,
    [
      'a listing of the folders by the stored link',
      async (world) => {
        const first = await world.mailbox('background').listFolderChanges({ cursor: null });
        if (first.status !== 'complete') {
          throw new Error('Expected a listing that has ended.');
        }
        return (mailbox) => mailbox.listFolderChanges({ cursor: first.syncCursor });
      },
    ],
  ])('tries %s up to three times', async (_label, prepare) => {
    const world = await createGraphWorld();
    const call = await prepare(world);
    const before = world.graph.requests.length;
    for (let tries = 0; tries < 3; tries += 1) {
      world.graph.answerNext(503, graphError('ServiceUnavailable'));
    }
    jest.useFakeTimers();
    try {
      const error = await throughTheWaits(failureOf(call(world.mailbox('background'))));

      expectProviderError(error, 'PROVIDER_UNAVAILABLE');
      expect(world.graph.requests).toHaveLength(before + 3);
    } finally {
      jest.useRealTimers();
    }
  });

  test.each<[string, (world: GraphWorld) => void]>([
    ['503', (world) => world.microsoft.answerNext(503, '<html>Service unavailable</html>')],
    ['a network error', (world) => world.microsoft.failNext(new TypeError('fetch failed'))],
  ])('tries again when the token request that comes before the call ends in %s', async (_label, arrange) => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('background');
    arrange(world);
    jest.useFakeTimers();
    try {
      // The access token of the sign-in has run out, so the call has to ask for a new one first.
      jest.setSystemTime(Date.now() + 2 * 60 * 60_000);

      expect(await throughTheWaits(mailbox.findWellKnownFolder('inbox'))).toBe('inbox-id');

      expect(world.graph.requests).toHaveLength(1);
      expect(world.accounts.rows()[0].status).toBe('active');
    } finally {
      jest.useRealTimers();
    }
  });

  test('every call of a unit of work has three tries of its own', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('background');
    jest.useFakeTimers();
    try {
      for (let calls = 1; calls <= 3; calls += 1) {
        world.graph.answerNext(503, graphError('ServiceUnavailable'));
        world.graph.answerNext(503, graphError('ServiceUnavailable'));

        expect(await throughTheWaits(mailbox.findWellKnownFolder('inbox'))).toBe('inbox-id');
        expect(world.graph.requests).toHaveLength(3 * calls);
      }
    } finally {
      jest.useRealTimers();
    }
  });

  test('waits as long as Retry-After says, in seconds', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('background');
    world.graph.answerNext(429, graphError('ApplicationThrottled'), { 'retry-after': '7' });
    const arrived = world.graph.nextRequest();
    jest.useFakeTimers();
    try {
      const found = mailbox.findWellKnownFolder('inbox');
      await arrived;

      await jest.advanceTimersByTimeAsync(6_999);
      expect(world.graph.requests).toHaveLength(1);
      await jest.advanceTimersByTimeAsync(1);

      expect(await found).toBe('inbox-id');
      expect(world.graph.requests).toHaveLength(2);
    } finally {
      jest.useRealTimers();
    }
  });

  test('waits as long as Retry-After says after a 503 as well', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('background');
    world.graph.answerNext(503, graphError('ServiceUnavailable'), { 'retry-after': '3' });
    const arrived = world.graph.nextRequest();
    jest.useFakeTimers();
    try {
      const found = mailbox.findWellKnownFolder('inbox');
      await arrived;

      await jest.advanceTimersByTimeAsync(2_999);
      expect(world.graph.requests).toHaveLength(1);
      await jest.advanceTimersByTimeAsync(1);

      expect(await found).toBe('inbox-id');
    } finally {
      jest.useRealTimers();
    }
  });

  test('waits until the moment Retry-After names, when it is a date', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('background');
    const arrived = world.graph.nextRequest();
    jest.useFakeTimers();
    try {
      // A date has whole seconds, so the wait is between 4 and 5 seconds.
      const date = new Date(Date.now() + 5_000).toUTCString();
      world.graph.answerNext(429, graphError('ApplicationThrottled'), { 'retry-after': date });
      const found = mailbox.findWellKnownFolder('inbox');
      await arrived;

      await jest.advanceTimersByTimeAsync(4_000);
      expect(world.graph.requests).toHaveLength(1);
      await jest.advanceTimersByTimeAsync(1_000);

      expect(await found).toBe('inbox-id');
    } finally {
      jest.useRealTimers();
    }
  });

  test.each(['0', 'Mon, 01 Jan 2024 00:00:00 GMT'])(
    'tries again at once when Retry-After is "%s"',
    async (retryAfter) => {
      const world = await createGraphWorld();
      world.graph.answerNext(429, graphError('ApplicationThrottled'), { 'retry-after': retryAfter });
      jest.useFakeTimers();
      try {
        const found = world.mailbox('background').findWellKnownFolder('inbox');
        await jest.advanceTimersByTimeAsync(0);

        expect(await found).toBe('inbox-id');
        expect(world.graph.requests).toHaveLength(2);
      } finally {
        jest.useRealTimers();
      }
    },
  );

  test('waits 1 second when Retry-After cannot be read', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('background');
    world.graph.answerNext(429, graphError('ApplicationThrottled'), { 'retry-after': 'soon' });
    const arrived = world.graph.nextRequest();
    jest.useFakeTimers();
    try {
      const found = mailbox.findWellKnownFolder('inbox');
      await arrived;

      await jest.advanceTimersByTimeAsync(999);
      expect(world.graph.requests).toHaveLength(1);
      await jest.advanceTimersByTimeAsync(1);

      expect(await found).toBe('inbox-id');
    } finally {
      jest.useRealTimers();
    }
  });

  // The wait before the third try goes by the second answer. How long the engine waits by itself after
  // a wait that Graph has named, 1 second or 2, the contract does not say (3.4).
  test.each<[string, Record<string, string>, number, Record<string, string>, number, number]>([
    ['only the second answer names a time', {}, 1_000, { 'retry-after': '7' }, 6_999, 7_000],
    ['only the first answer names a time', { 'retry-after': '7' }, 7_000, {}, 999, 2_000],
  ])(
    'waits before the third try as the second answer says: %s',
    async (_label, first, firstWait, second, atLeast, atMost) => {
      const world = await createGraphWorld();
      const mailbox = world.mailbox('background');
      world.graph.answerNext(429, graphError('ApplicationThrottled'), first);
      world.graph.answerNext(429, graphError('ApplicationThrottled'), second);
      const arrived = world.graph.nextRequest();
      jest.useFakeTimers();
      try {
        const found = mailbox.findWellKnownFolder('inbox');
        await arrived;
        await jest.advanceTimersByTimeAsync(firstWait);
        expect(world.graph.requests).toHaveLength(2);

        await jest.advanceTimersByTimeAsync(atLeast);
        expect(world.graph.requests).toHaveLength(2);
        await jest.advanceTimersByTimeAsync(atMost - atLeast);

        expect(world.graph.requests).toHaveLength(3);
        expect(await found).toBe('inbox-id');
      } finally {
        jest.useRealTimers();
      }
    },
  );

  test('waits a whole minute when Retry-After says so', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('background');
    world.graph.answerNext(429, graphError('ApplicationThrottled'), { 'retry-after': '60' });
    const arrived = world.graph.nextRequest();
    jest.useFakeTimers();
    try {
      const found = mailbox.findWellKnownFolder('inbox');
      await arrived;

      await jest.advanceTimersByTimeAsync(59_999);
      expect(world.graph.requests).toHaveLength(1);
      await jest.advanceTimersByTimeAsync(1);

      expect(await found).toBe('inbox-id');
    } finally {
      jest.useRealTimers();
    }
  });

  test('does not wait longer than a minute: the call fails at once, with the Retry-After of Graph', async () => {
    const world = await createGraphWorld();
    world.graph.answerNext(429, graphError('ApplicationThrottled'), { 'retry-after': '61' });
    jest.useFakeTimers();
    try {
      const error = await failureOf(world.mailbox('background').getMessage('message-1'));

      expect(expectProviderError(error, 'RATE_LIMITED').retryAfter).toBe('61');
      expect(world.graph.requests).toHaveLength(1);
      expect(jest.getTimerCount()).toBe(0);
    } finally {
      jest.useRealTimers();
    }
  });

  test('tries again when Microsoft refuses the token request for another reason than an ended grant', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('background');
    world.graph.refuseTokensIssuedSoFar();
    world.microsoft.answerNext(401, { error: 'invalid_client', error_description: 'A made-up refusal.' });
    jest.useFakeTimers();
    try {
      expect(await throughTheWaits(mailbox.findWellKnownFolder('inbox'))).toBe('inbox-id');
    } finally {
      jest.useRealTimers();
    }
  });

  test('tries again when the token request fails, as it does for the call to Graph', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('background');
    world.graph.refuseTokensIssuedSoFar();
    // Graph refuses the token, and the refresh that follows fails once.
    world.microsoft.failNext(new TypeError('fetch failed'));
    jest.useFakeTimers();
    try {
      const found = await throughTheWaits(mailbox.findWellKnownFolder('inbox'));

      expect(found).toBe('inbox-id');
      expect(world.graph.requests.map((request) => request.headers.authorization)).toEqual([
        `Bearer ${world.microsoft.issued[0].accessToken}`,
        `Bearer ${world.microsoft.issued[1].accessToken}`,
      ]);
    } finally {
      jest.useRealTimers();
    }
  });
});

describe('a token that Graph refuses (3.3)', () => {
  test.each<MailboxOptions['mode']>(['interactive', 'background'])(
    'is renewed once, and the call is repeated once (%s)',
    async (mode) => {
      const world = await createGraphWorld();
      const id = world.graph.addMessage('inbox-id');
      const sentToMicrosoft = world.microsoft.requests.length;
      world.graph.refuseTokensIssuedSoFar();

      const result = await world.mailbox(mode).getMessage(id);

      expect(result).toMatchObject({ status: 'found', message: { id } });
      const [atSignIn, renewed] = world.microsoft.issued;
      expect(world.graph.requests.map((request) => request.headers.authorization)).toEqual([
        `Bearer ${atSignIn.accessToken}`,
        `Bearer ${renewed.accessToken}`,
      ]);
      const sent = world.microsoft.requests.slice(sentToMicrosoft);
      expect(sent.map((request) => request.form.grant_type)).toEqual(['refresh_token']);
      expect(sent[0].form.refresh_token).toBe(atSignIn.refreshToken);
    },
  );

  test.each<MailboxOptions['mode']>(['interactive', 'background'])(
    'a second refusal ends the sign-in: the account needs a new one (%s)',
    async (mode) => {
      const world = await createGraphWorld();
      world.graph.refusesEveryToken = true;

      const error = await failureOf(world.mailbox(mode).getMessage('message-1'));

      expectProviderError(error, 'REAUTH_REQUIRED');
      expect(world.graph.requests).toHaveLength(2);
      const [row] = world.accounts.rows();
      expect(row.status).toBe('reauth_required');
      expect(row.token_cache_ciphertext).toBeNull();
    },
  );

  test('a refresh that Microsoft refuses ends the sign-in as well', async () => {
    const world = await createGraphWorld();
    world.graph.refuseTokensIssuedSoFar();
    world.microsoft.revokeGrant();

    const error = await failureOf(world.mailbox('background').getMessage('message-1'));

    expectProviderError(error, 'REAUTH_REQUIRED');
    expect(world.graph.requests).toHaveLength(1);
    expect(world.accounts.rows()[0].status).toBe('reauth_required');
  });

  test('a refresh that fails for another reason leaves the account as it is', async () => {
    const world = await createGraphWorld();
    world.graph.refuseTokensIssuedSoFar();
    world.microsoft.answerNext(500, refusal('server_error', 90033, 'A transient error.'));

    const error = await failureOf(world.mailbox('interactive').getMessage('message-1'));

    expectProviderError(error, 'PROVIDER_UNAVAILABLE');
    expect(world.graph.requests).toHaveLength(1);
    expect(world.accounts.rows()[0].status).toBe('active');
  });

  test('the repeat after a refusal is not one of the three tries', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    world.graph.refuseTokensIssuedSoFar();
    world.graph.answerNext(401, graphError('InvalidAuthenticationToken'));
    world.graph.answerNext(503, graphError('ServiceUnavailable'));
    world.graph.answerNext(503, graphError('ServiceUnavailable'));
    jest.useFakeTimers();
    try {
      const result = await throughTheWaits(world.mailbox('background').getMessage(id));

      expect(result).toMatchObject({ status: 'found' });
      // Refused, then three tries with the renewed token.
      expect(world.graph.requests).toHaveLength(4);
    } finally {
      jest.useRealTimers();
    }
  });

  test('a refusal in a later try, after the token was renewed, ends the sign-in', async () => {
    const world = await createGraphWorld();
    world.graph.answerNext(401, graphError('InvalidAuthenticationToken'));
    world.graph.answerNext(503, graphError('ServiceUnavailable'));
    world.graph.answerNext(401, graphError('InvalidAuthenticationToken'));
    jest.useFakeTimers();
    try {
      const error = await throughTheWaits(
        failureOf(world.mailbox('background').getMessage('message-1')),
      );

      expectProviderError(error, 'REAUTH_REQUIRED');
      expect(world.graph.requests).toHaveLength(3);
      expect(world.accounts.rows()[0].status).toBe('reauth_required');
    } finally {
      jest.useRealTimers();
    }
  });

  // Without its query the repeat would take ten messages for the newest 50 of a folder, and a
  // baseline of every message for the one of the folder's window.
  test.each(CALLS)('what is asked for again is the same request (%s)', async (_label, call) => {
    const world = await createGraphWorld();
    world.graph.addMessage('inbox-id', { id: 'message-1' });
    world.graph.answerNext(401, graphError('InvalidAuthenticationToken'));
    world.graph.answerNext(503, graphError('ServiceUnavailable'));
    jest.useFakeTimers();
    try {
      await throughTheWaits(call(world.mailbox('background')));

      const asked = world.graph.requests.map(({ method, url, headers }) => ({
        method,
        url,
        prefer: headers.prefer,
      }));
      expect(asked).toHaveLength(3);
      expect(asked.slice(1)).toEqual([asked[0], asked[0]]);
    } finally {
      jest.useRealTimers();
    }
  });

  test('the token is renewed once, also when the request that carries the new one gets no answer', async () => {
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    const sentToMicrosoft = world.microsoft.requests.length;
    world.graph.answerNext(401, graphError('InvalidAuthenticationToken'));
    world.graph.failNext(new TypeError('fetch failed'));
    jest.useFakeTimers();
    try {
      const result = await throughTheWaits(world.mailbox('background').getMessage(id));

      expect(result).toMatchObject({ status: 'found', message: { id } });
      expect(world.graph.requests).toHaveLength(3);
      const sent = world.microsoft.requests.slice(sentToMicrosoft);
      expect(sent.map((request) => request.form.grant_type)).toEqual(['refresh_token']);
    } finally {
      jest.useRealTimers();
    }
  });

  test('every call of a unit of work gets its own repeat', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('interactive');
    world.graph.refuseTokensIssuedSoFar();
    await mailbox.findWellKnownFolder('inbox');
    world.graph.refuseTokensIssuedSoFar();

    expect(await mailbox.findWellKnownFolder('archive')).toBe('archive-id');
    expect(world.accounts.rows()[0].status).toBe('active');
  });
});

describe('the requests of one unit of work (3.4)', () => {
  const NAMES: WellKnownFolderName[] = [
    'inbox',
    'archive',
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
  ];

  test('are never more than four in flight', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('background');
    // The token is fetched now, so that the calls below go to Graph at once.
    await mailbox.findWellKnownFolder('msgfolderroot');
    const letGraphAnswer = world.graph.holdAll();

    const all = Promise.all(NAMES.map((name) => mailbox.findWellKnownFolder(name)));
    for (let turn = 0; turn < 20; turn += 1) {
      await tick();
    }
    const inFlightWhileHeld = world.graph.inFlight();
    letGraphAnswer();
    const found = await all;

    expect(inFlightWhileHeld).toBe(4);
    expect(world.graph.mostInFlight).toBe(4);
    expect(world.graph.requests).toHaveLength(NAMES.length + 1);
    expect(found.slice(0, 2)).toEqual(['inbox-id', 'archive-id']);
  });

  test('a request that gets no answer gives its place back', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('interactive');
    for (let failures = 0; failures < 4; failures += 1) {
      world.graph.failNext(new TypeError('fetch failed'));
      expectProviderError(
        await failureOf(mailbox.findWellKnownFolder('inbox')),
        'PROVIDER_UNAVAILABLE',
      );
    }

    const fifth = mailbox.findWellKnownFolder('inbox');
    for (let turn = 0; turn < 20; turn += 1) {
      await tick();
    }

    // Asked of the requests first: a call that waits for ever would only run out of its time.
    expect(world.graph.requests).toHaveLength(5);
    expect(await fifth).toBe('inbox-id');
  });

  test('each have 10 seconds from the moment they are sent, however long they waited for their turn', async () => {
    const world = await createGraphWorld();
    // Graph takes 6 seconds for every answer. Like the real fetch, a request that is given up fails.
    const slow: typeof fetch = (input, init) =>
      new Promise((resolve, reject) => {
        const signal = init?.signal;
        signal?.addEventListener('abort', () => reject(signal.reason));
        setTimeout(() => {
          world.graph.fetch(input, init).then(resolve, reject);
        }, 6_000);
      });
    const mailbox = mailboxModule.createGraphMailbox({
      tokens: world.auth.tokens(world.accountId),
      fetch: slow,
      mode: 'interactive',
      webhookUrl: 'https://engine.example.com/webhook/graph',
    });
    jest.useFakeTimers();
    try {
      const found = await throughTheWaits(
        Promise.all(NAMES.slice(0, 8).map((name) => mailbox.findWellKnownFolder(name))),
      );

      expect(found.slice(0, 2)).toEqual(['inbox-id', 'archive-id']);
      expect(world.graph.requests).toHaveLength(8);
    } finally {
      jest.useRealTimers();
    }
  });

  test('are never more than four in flight when Graph refuses the token of them all', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('background');
    // The token is fetched now, so that the calls below go to Graph at once.
    await mailbox.findWellKnownFolder('msgfolderroot');
    world.graph.refuseTokensIssuedSoFar();

    // Each of the first four ends while others wait, and is sent once more with a new token.
    const found = await Promise.all(NAMES.map((name) => mailbox.findWellKnownFolder(name)));

    expect(found.slice(0, 2)).toEqual(['inbox-id', 'archive-id']);
    expect(world.graph.mostInFlight).toBeLessThanOrEqual(4);
  });

  test('a call that fails gives its place to the next', async () => {
    const world = await createGraphWorld();
    const mailbox = world.mailbox('interactive');
    for (let failures = 0; failures < 6; failures += 1) {
      world.graph.answerNext(403, graphError('ErrorAccessDenied'));
    }

    const outcomes = await Promise.all(
      NAMES.map((name) =>
        mailbox.findWellKnownFolder(name).then(
          () => 'found',
          () => 'failed',
        ),
      ),
    );

    expect(outcomes.filter((outcome) => outcome === 'failed')).toHaveLength(6);
    expect(world.graph.requests).toHaveLength(NAMES.length);
    expect(world.graph.inFlight()).toBe(0);
  });
});

describe('what the module gives away', () => {
  test('one function, and nothing of the Graph client', () => {
    expect(Object.keys(mailboxModule)).toEqual(['createGraphMailbox']);
  });
});

// The shapes this file exports, pinned at compile time. None of them mentions a type of the
// Graph client: they are made of the engine's own types. A change to one of them means changing
// this list on purpose.
type Equal<A, B> =
  (<T>() => T extends A ? 1 : 2) extends (<T>() => T extends B ? 1 : 2) ? true : false;
type Assert<Proof extends true> = Proof;

export type TheMailboxReadsSendsAndKeepsTheSubscription = Assert<
  Equal<
    keyof GraphMailbox,
    | 'findWellKnownFolder'
    | 'listFolderChanges'
    | 'listMessages'
    | 'listMessageChanges'
    | 'getMessage'
    | 'sendMessage'
    | 'markRead'
    | 'createWatch'
    | 'renewWatch'
    | 'listWatches'
    | 'stopWatch'
  >
>;
export type EveryMethodIsTheProviderInterfaces = [
  Assert<Equal<GraphMailbox['findWellKnownFolder'], Mailbox['findWellKnownFolder']>>,
  Assert<Equal<GraphMailbox['listFolderChanges'], Mailbox['listFolderChanges']>>,
  Assert<Equal<GraphMailbox['listMessages'], Mailbox['listMessages']>>,
  Assert<Equal<GraphMailbox['listMessageChanges'], Mailbox['listMessageChanges']>>,
  Assert<Equal<GraphMailbox['getMessage'], Mailbox['getMessage']>>,
  Assert<Equal<GraphMailbox['sendMessage'], Mailbox['sendMessage']>>,
  Assert<Equal<GraphMailbox['markRead'], Mailbox['markRead']>>,
  Assert<Equal<GraphMailbox['createWatch'], Mailbox['createWatch']>>,
  Assert<Equal<GraphMailbox['renewWatch'], Mailbox['renewWatch']>>,
  Assert<Equal<GraphMailbox['listWatches'], Mailbox['listWatches']>>,
  Assert<Equal<GraphMailbox['stopWatch'], Mailbox['stopWatch']>>,
];
export type OptionsAreTokensFetchModeAndTheWebhooksAddress = Assert<
  Equal<
    GraphMailboxOptions,
    {
      tokens: TokenLayer;
      fetch: typeof fetch;
      mode: 'interactive' | 'background';
      webhookUrl: string;
    }
  >
>;
