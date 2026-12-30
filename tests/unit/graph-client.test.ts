import { Client } from '@microsoft/microsoft-graph-client';
import type { Middleware } from '@microsoft/microsoft-graph-client';

import type { GraphMailbox } from '../../src/providers/graph/mailbox';
import type { OutgoingMessage } from '../../src/types/provider';
import { graphError } from '../helpers/fake-graph';
import { createGraphWorld } from '../helpers/graph-world';
import type { GraphWorld } from '../helpers/graph-world';
import { engineFiles, textOf } from '../helpers/repository';
import { throughTheWaits } from '../helpers/sync-world';

// Graph is called with `@microsoft/microsoft-graph-client` (CONTRACT.md 3.4). Microsoft is faked
// at the HTTP boundary (2.2), and there a request of the client looks like any other. The
// client's own retry middleware is switched off (3.4): the engine gives the client one
// middleware of its own in place of the client's chain, and with that chain goes the handler
// that names the package in a header. A provider that sent the same requests with `fetch` alone
// would pass every other test of the mailbox.
//
// So these tests listen inside the client. The real client runs. Where the package builds a
// client, the first middleware that the engine hands it is wrapped, and so every request that
// the client sends through its chain is noted on its way. What reached the faked Graph is then
// compared with those notes, request for request. The last test counts the calls of `fetch` in
// the engine's text, where a second way to Graph would most likely show.

/** A request as these tests compare one: its method and its whole address. */
const told = (method: string, url: string): string => `${method} ${url}`;

/**
 * Listens inside the Graph client until the test ends. The list that is returned fills with
 * every request that a client sends through its chain of middleware, in order. Call it before
 * the mailbox is made: a client that exists by then is not heard.
 */
function requestsOfTheClient(): string[] {
  const sent: string[] = [];
  const noting = (first: Middleware): Middleware => ({
    execute: async (context) => {
      const { request } = context;
      sent.push(
        told(context.options?.method ?? 'GET', request instanceof Request ? request.url : String(request)),
      );
      await first.execute(context);
    },
    setNext: (next) => first.setNext?.(next),
  });
  // The package builds every client here: `Client.init` calls this function as well.
  const build = Client.initWithMiddleware.bind(Client);
  jest.spyOn(Client, 'initWithMiddleware').mockImplementation((options) => {
    const [first, ...rest] = [options.middleware ?? []].flat();
    if (first === undefined) {
      // The chain of the package, which is made inside it: there is nothing to wrap.
      throw new Error('A client was built without a middleware of the engine: it cannot be heard here.');
    }
    return build({ ...options, middleware: [noting(first), ...rest] });
  });
  return sent;
}

/** Every request that reached the faked Graph, in order. */
const reached = (world: GraphWorld): string[] =>
  world.graph.requests.map((request) => told(request.method, request.url));

// The message of the example in 4.3.
const LUNCH: OutgoingMessage = {
  subject: 'Lunch on Friday?',
  body: { contentType: 'text', content: 'Are you free at 12:30?' },
  toRecipients: [{ address: 'sam@example.com', name: 'Sam Rivera' }],
  ccRecipients: [],
  bccRecipients: [],
};

// A clientState as the engine makes one: 64 hexadecimal characters (5.4).
const SECRET = 'c0ffee00'.repeat(8);

const SUBSCRIPTIONS = 'https://graph.microsoft.com/v1.0/subscriptions';

type Call = (mailbox: GraphMailbox, world: GraphWorld) => Promise<unknown>;

// One call of each method of the mailbox that asks Graph: the eleven operations to which 7.6
// gives a request to Graph. The type names the methods of the mailbox, so a method that is
// added there has to get its call here. That is held by the type check of the tests
// (`npx tsc --noEmit -p tsconfig.test.json`) and not by Jest.
const CALLS: Record<keyof GraphMailbox, Call> = {
  findWellKnownFolder: (mailbox) => mailbox.findWellKnownFolder('inbox'),
  listFolderChanges: (mailbox) => mailbox.listFolderChanges({ cursor: null }),
  listMessages: (mailbox) => mailbox.listMessages({ folderId: 'inbox-id', limit: 50 }),
  listMessageChanges: (mailbox) =>
    mailbox.listMessageChanges({ folderId: 'inbox-id', since: '2026-12-01T00:00:00Z' }),
  getMessage: (mailbox, world) => mailbox.getMessage(world.graph.addMessage('inbox-id')),
  sendMessage: (mailbox) => mailbox.sendMessage(LUNCH),
  markRead: (mailbox, world) => mailbox.markRead(world.graph.addMessage('inbox-id'), true),
  createWatch: (mailbox) => mailbox.createWatch({ secret: SECRET }),
  renewWatch: (mailbox, world) => mailbox.renewWatch(world.graph.addSubscription()),
  listWatches: (mailbox) => mailbox.listWatches(),
  stopWatch: (mailbox, world) => mailbox.stopWatch(world.graph.addSubscription()),
};

/** Follows a link that Graph gave, after the request that brought it. Returns the link. */
type Follow = (mailbox: GraphMailbox, world: GraphWorld) => Promise<string>;

// A link of Graph is a whole address, and nothing of it has to be built: `fetch` could take it
// as it is. It is the client that requests it all the same.
const LINKS: Array<[string, Follow]> = [
  [
    'the next page of the folder changes',
    async (mailbox, world) => {
      world.graph.maxPageSize = 3;
      const first = await mailbox.listFolderChanges({ cursor: null });
      if (first.status !== 'more') {
        throw new Error('Expected a listing that goes on.');
      }
      await mailbox.listFolderChanges({ cursor: first.nextCursor });
      return first.nextCursor;
    },
  ],
  [
    'the stored link of the folder changes',
    async (mailbox) => {
      const first = await mailbox.listFolderChanges({ cursor: null });
      if (first.status !== 'complete') {
        throw new Error('Expected a listing that has ended.');
      }
      await mailbox.listFolderChanges({ cursor: first.syncCursor });
      return first.syncCursor;
    },
  ],
  [
    'the next page of the messages of a folder',
    async (mailbox, world) => {
      world.graph.addMessage('inbox-id');
      world.graph.addMessage('inbox-id');
      const first = await mailbox.listMessages({ folderId: 'inbox-id', limit: 1 });
      if (first.status !== 'page' || first.nextCursor === null) {
        throw new Error('Expected a page with a cursor.');
      }
      await mailbox.listMessages({ folderId: 'inbox-id', limit: 1, cursor: first.nextCursor });
      return first.nextCursor;
    },
  ],
  [
    'the next page of the message changes of a folder',
    async (mailbox, world) => {
      world.graph.maxPageSize = 1;
      world.graph.addMessage('inbox-id');
      world.graph.addMessage('inbox-id');
      const first = await mailbox.listMessageChanges({
        folderId: 'inbox-id',
        since: '2026-12-01T00:00:00Z',
      });
      if (first.status !== 'more') {
        throw new Error('Expected a listing that goes on.');
      }
      await mailbox.listMessageChanges({ folderId: 'inbox-id', cursor: first.nextCursor });
      return first.nextCursor;
    },
  ],
  [
    'the stored link of the message changes of a folder',
    async (mailbox) => {
      const first = await mailbox.listMessageChanges({
        folderId: 'inbox-id',
        since: '2026-12-01T00:00:00Z',
      });
      if (first.status !== 'complete') {
        throw new Error('Expected a listing that has ended.');
      }
      await mailbox.listMessageChanges({ folderId: 'inbox-id', cursor: first.syncCursor });
      return first.syncCursor;
    },
  ],
  [
    'the next page of the subscriptions',
    async (mailbox, world) => {
      const link = `${SUBSCRIPTIONS}?$skiptoken=Lz~1_tZ-wj.5%3d`;
      const entry = (id: string): Record<string, unknown> => ({
        id,
        expirationDateTime: '2026-12-27T10:00:00Z',
      });
      world.graph.intercept((request) =>
        request.url === link
          ? { status: 200, body: { value: [entry('second')] } }
          : { status: 200, body: { value: [entry('first')], '@odata.nextLink': link } },
      );
      await mailbox.listWatches();
      return link;
    },
  ],
];

describe('Graph is called with @microsoft/microsoft-graph-client (3.4)', () => {
  test.each(Object.entries(CALLS))('%s sends its request with the client', async (_method, call) => {
    const sentByTheClient = requestsOfTheClient();
    const world = await createGraphWorld();

    await call(world.mailbox('interactive'), world);

    expect(reached(world)).not.toEqual([]);
    expect(sentByTheClient).toEqual(reached(world));
  });

  test.each(LINKS)('%s is requested with the client as well', async (_link, follow) => {
    const sentByTheClient = requestsOfTheClient();
    const world = await createGraphWorld();

    const link = await follow(world.mailbox('interactive'), world);

    // The link was asked last, as Graph gave it.
    expect(reached(world).slice(-1)).toEqual([told('GET', link)]);
    expect(sentByTheClient).toEqual(reached(world));
  });

  // The engine sends a request again in two cases (3.4), and each try is a request of its own.
  test('a request that is sent again after a 401 goes through the client both times', async () => {
    const sentByTheClient = requestsOfTheClient();
    const world = await createGraphWorld();
    const id = world.graph.addMessage('inbox-id');
    world.graph.refuseTokensIssuedSoFar();

    await world.mailbox('interactive').getMessage(id);

    expect(reached(world)).toHaveLength(2);
    expect(sentByTheClient).toEqual(reached(world));
  });

  test('a request that background work tries again goes through the client both times', async () => {
    const sentByTheClient = requestsOfTheClient();
    const world = await createGraphWorld();
    world.graph.answerNext(503, graphError('ServiceUnavailable'));
    jest.useFakeTimers();
    try {
      await throughTheWaits(world.mailbox('background').listWatches());
    } finally {
      jest.useRealTimers();
    }

    expect(reached(world)).toHaveLength(2);
    expect(sentByTheClient).toEqual(reached(world));
  });
});

// The tests above cannot walk every path there will ever be. A request leaves the engine through
// a call of `fetch`, so one that went around the client would need a call of its own, and a
// further line that calls `fetch` by its name fails the test below.
describe('the calls of fetch in the engine (3.4)', () => {
  /**
   * How many lines of a file call `fetch`. A line that is all comment is not read. The search
   * reads the text: it does not see a call under another name, as through a variable that holds
   * `fetch`, nor a request that is sent with another function of Node or by a package, and it
   * would take a method that is declared under the name `fetch` for a call.
   */
  const callsOfFetchIn = (file: string): number =>
    textOf(file)
      .split('\n')
      .filter((line) => !/^\s*(?:\/\/|\/?\*)/.test(line) && /\bfetch\s*\(/.test(line)).length;

  test('are one in the token layer and one in the mailbox, and no other', () => {
    const calling = engineFiles()
      .map((file): [string, number] => [file, callsOfFetchIn(file)])
      .filter(([, calls]) => calls > 0);

    // Add a call here only after looking at where its request goes. One that can go to Graph
    // belongs inside the client.
    expect(Object.fromEntries(calling)).toEqual({
      // The network client that the engine gives MSAL (3.3): MSAL sends its requests with it.
      'src/providers/graph/auth.ts': 1,
      // The middleware that the engine gives the Graph client. The tests above show that it is
      // this call and no other: every request they saw reach Graph had gone through the client.
      'src/providers/graph/mailbox.ts': 1,
    });
  });
});
