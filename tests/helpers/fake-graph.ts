/**
 * Microsoft Graph for one personal mailbox, faked at the HTTP boundary (CONTRACT.md 2.2). `fetch`
 * answers the engine's mail requests the way Graph does, and hands every other request to the
 * fake Microsoft. The other methods are the user at work in Outlook, and Graph on a bad day.
 * Nothing here uses a network.
 *
 * What it copies from Graph, because the engine relies on it:
 * - an id has another form when the request does not ask for immutable ids (3.4);
 * - an answer holds the properties that `$select` names, and no others;
 * - a listing of changes is cut into pages, and its last page brings the link for the next round;
 * - a listing of changes names a message once for every change, so it can name one twice;
 * - after the first listing, changes are reported whatever the filter of that listing was;
 * - a subscription is created only after the webhook's address has passed the validation
 *   handshake, once for each of the two properties that hold it (4.8, 5.4);
 * - a second subscription for the same change types and resource is refused with 409 (5.4);
 * - a subscription that has run out no longer exists;
 * - a notification names the message by the form of id its subscription was created with (3.4);
 * - a message is taken for delivery with `202` and an empty answer, so no id comes back (4.3);
 * - a message that names no recipient is refused with 400;
 * - a change of a message's read state is answered with the whole message as it is now, gives
 *   the message a new time of change, and shows in the next listing of changes (4.4).
 *
 * Where it is stricter than Graph, to make a mistake show: a body comes as HTML only when the
 * request asks for HTML, a message is taken only at `/me/sendMail` as the contract spells it,
 * and of a message nothing but its read state can be changed.
 */
import { randomUUID } from 'node:crypto';

import { PERSONAL_TENANT_ID } from './fake-microsoft';
import type { FakeMicrosoft } from './fake-microsoft';

export const GRAPH_ORIGIN = 'https://graph.microsoft.com';
const BASE = `${GRAPH_ORIGIN}/v1.0`;

/** The folder that every top-level folder has as its parent. It is in no listing itself. */
export const ROOT_FOLDER_ID = 'root-folder-id';

/**
 * No test asks Graph this often. Code that does is going round in circles, and because the fake
 * answers in the same turn, no timer would ever run: no time limit could end its test. Past this
 * many requests the fake fails every request, which ends the circle and fails the test by name.
 */
export const MOST_REQUESTS = 2_000;

/** Graph's own wording in an error. The engine must not repeat it (3.1). */
export const GRAPH_ERROR_TEXT = 'These are the words of Microsoft Graph about what went wrong.';

/** The body of an error, as Graph sends it. */
export const graphError = (code: string): Record<string, unknown> => ({
  error: {
    code,
    message: GRAPH_ERROR_TEXT,
    innerError: {
      date: '2026-12-21T10:00:00',
      'request-id': '00000000-0000-4000-8000-0000000000aa',
      'client-request-id': '00000000-0000-4000-8000-0000000000bb',
    },
  },
});

type Json = Record<string, unknown>;

export interface GraphRequest {
  method: string;
  /** The address as the engine sent it, whole. */
  url: string;
  /** The path as it was sent: an id in it is still percent-encoded. */
  path: string;
  /** The query, decoded. */
  query: Record<string, string>;
  /** Names in lower case. */
  headers: Record<string, string>;
  /** The body, read as JSON. `undefined` when the request has none. */
  body: unknown;
}

/** A subscription as Graph holds it (5.4). */
export interface FakeSubscription {
  id: string;
  changeType: string;
  resource: string;
  notificationUrl: string;
  lifecycleNotificationUrl: string | null;
  /** What the engine sent. Graph repeats it in every notification, and in no listing. */
  clientState: string | null;
  expirationDateTime: string;
  /** Whether the request that created it asked for immutable ids (3.4). */
  immutableIds: boolean;
}

export interface FakeFolder {
  id: string;
  displayName: string;
  parentFolderId: string;
  isHidden: boolean;
}

/** A message that Graph took for delivery (4.3). */
export interface SentMail {
  /** The message as the engine sent it, in Graph's JSON. */
  message: Json;
  /** Whether Outlook keeps a copy in Sent Items. Graph does, unless the request says no. */
  savedToSentItems: boolean;
}

/** What an interceptor answers with. `undefined` lets the request through. */
export type Interception =
  | { status: number; body: unknown; headers?: Record<string, string> }
  | Error
  | undefined;

export interface FakeGraph {
  /** Give this to the code under test in place of the real `fetch`. */
  fetch: typeof fetch;
  /** Every request to Graph that arrived, in order. */
  requests: GraphRequest[];
  /** Every link Graph has handed out, in order. `of` is `folders` or the id of a folder. */
  links: Array<{ kind: 'next' | 'delta'; of: string; link: string }>;
  /** The most requests that were waiting for their answer at one moment. */
  mostInFlight: number;
  /** Every message Graph has taken for delivery, in order (4.3). */
  sent: SentMail[];

  // --- The user, in Outlook --------------------------------------------------------------------

  /** Returns the id of the new folder. Without a parent it is a top-level folder. */
  addFolder(folder: {
    id?: string;
    displayName: string;
    parentFolderId?: string;
    isHidden?: boolean;
    wellKnownName?: string;
  }): string;
  changeFolder(
    id: string,
    changes: { displayName?: string; parentFolderId?: string; isHidden?: boolean },
  ): void;
  /** Deletes the folder for good, with every folder and message below it. */
  removeFolder(id: string): void;
  /**
   * Returns the id of the new message. `message` replaces properties of a usual message, in
   * Graph's JSON. A property set to `undefined` is left out.
   */
  addMessage(folderId: string, message?: Json): string;
  changeMessage(id: string, changes: Json): void;
  moveMessage(id: string, folderId: string): void;
  /** Deletes the message for good. */
  removeMessage(id: string): void;
  /** The message as Graph holds it now. */
  message(id: string): Json;

  // --- Graph and the webhook -------------------------------------------------------------------

  /**
   * The engine's webhook, when the test has one. Graph then checks the address with the
   * validation handshake before it creates a subscription (4.8). With `null`, Graph takes
   * the address as checked.
   */
  webhook: ((request: Request) => Promise<Response>) | null;
  /** Every address Graph has sent a validation handshake to, in order. */
  handshakes: string[];
  /** The subscriptions Graph holds now. */
  subscriptions(): FakeSubscription[];
  /** A subscription that an earlier run of the app left behind. Returns its id. */
  addSubscription(subscription?: Partial<Omit<FakeSubscription, 'id'>>): string;
  /** Graph removes the subscription by itself. */
  removeSubscription(id: string): void;
  /**
   * An item of a change notification as Graph sends it (4.8). Without an id of a subscription
   * it is for the only one that Graph holds.
   */
  notification(messageId: string, changeType?: string, subscriptionId?: string): Json;
  /** An item of a lifecycle notification as Graph sends it (4.8). */
  lifecycleEvent(event: string, subscriptionId?: string): Json;

  // --- Graph on a bad day ----------------------------------------------------------------------

  /** No page of changes holds more entries than this, whatever the request allows. */
  maxPageSize: number | null;
  /** False: the mailbox cannot be reached through Graph at all. */
  mailboxEnabled: boolean;
  /** Graph accepts no access token at all. */
  refusesEveryToken: boolean;
  /** Graph refuses every access token issued so far, and accepts the ones issued later. */
  refuseTokensIssuedSoFar(): void;
  /** Graph forgets every link it has handed out so far. */
  expireLinks(): void;
  /** The next request gets this answer. A string is sent as it is, anything else as JSON. */
  answerNext(status: number, body: unknown, headers?: Record<string, string>): void;
  /** The next request fails before any answer, as when the network is down. */
  failNext(error: Error): void;
  /** The next request gets no answer at all. */
  hangNext(): void;
  /** The next request gets the start of an answer, and the rest of it never comes. */
  stallNext(): void;
  /**
   * The next request is answered in the usual way, and the connection is lost before the end of
   * the answer: its status has arrived, and its body cannot be read.
   */
  breakNext(): void;
  /**
   * The next request waits until the returned function is called. It is answered then, by what
   * is queued at that moment or else in the usual way.
   */
  holdNext(): () => void;
  /** Every request from now on waits until the returned function is called. */
  holdAll(): () => void;
  /**
   * The first request that matches waits until `release` is called. `arrived` resolves when
   * that request is there.
   */
  holdFirst(matches: (request: GraphRequest) => boolean): {
    arrived: Promise<void>;
    release: () => void;
  };
  /**
   * Looks at every request before Graph answers it, after the queued answers. Returns a
   * function that takes the interceptor away again.
   */
  intercept(handler: (request: GraphRequest) => Interception | Promise<Interception>): () => void;

  // --- For the test to look at -----------------------------------------------------------------

  /** Resolves when the next request has arrived. */
  nextRequest(): Promise<void>;
  /** How many requests are waiting for their answer now. */
  inFlight(): number;
  /** The link Graph handed out last for the folder tree (`folders`) or for one folder. */
  lastLink(kind: 'next' | 'delta', of: string): string;
}

type Queued =
  | { kind: 'response'; status: number; body: unknown; headers: Record<string, string> }
  | { kind: 'failure'; error: Error }
  | { kind: 'silence' }
  | { kind: 'stall' }
  | { kind: 'break' }
  | { kind: 'hold'; released: Promise<void> };

type Entry = { id: string; removed: true } | { id: string; removed: false; json: Json };

type Listing =
  | { kind: 'folders'; select: string[] | null }
  | { kind: 'messages'; folderId: string; select: string[] | null };

type TokenState =
  | { type: 'next'; listing: Listing; rest: Entry[]; position: number }
  | { type: 'delta'; listing: Listing; position: number }
  | { type: 'list'; folderId: string; rest: string[]; select: string[] | null; top: number };

interface Change {
  at: number;
  id: string;
}

/** What the headers of one request ask for. */
interface View {
  immutableIds: boolean;
  htmlBodies: boolean;
  pageSize: number | null;
}

type Route =
  | { kind: 'folder-changes' }
  | { kind: 'folder'; id: string }
  | { kind: 'messages'; folderId: string }
  | { kind: 'message-changes'; folderId: string }
  | { kind: 'message'; id: string };

const route = (pathname: string): Route | null => {
  const parts = pathname
    .split('/')
    .filter((part) => part !== '')
    .map((part) => decodeURIComponent(part));
  if (parts[0] !== 'v1.0' || parts[1] !== 'me') {
    return null;
  }
  const rest = parts.slice(2);
  // Graph's own links spell a folder as mailFolders('id').
  const quoted = /^mailFolders\('(.+)'\)$/.exec(rest[0] ?? '');
  const segments = quoted === null ? rest : ['mailFolders', quoted[1], ...rest.slice(1)];
  if (segments[0] === 'messages' && segments.length === 2) {
    return { kind: 'message', id: segments[1] };
  }
  if (segments[0] !== 'mailFolders') {
    return null;
  }
  if (segments.length === 2) {
    return segments[1] === 'delta'
      ? { kind: 'folder-changes' }
      : { kind: 'folder', id: segments[1] };
  }
  if (segments.length === 3 && segments[2] === 'messages') {
    return { kind: 'messages', folderId: segments[1] };
  }
  if (segments.length === 4 && segments[2] === 'messages' && segments[3] === 'delta') {
    return { kind: 'message-changes', folderId: segments[1] };
  }
  return null;
};

/** `''` for `/v1.0/subscriptions`, the id for `/v1.0/subscriptions/{id}`, and null otherwise. */
const subscriptionIn = (pathname: string): string | null => {
  const parts = pathname
    .split('/')
    .filter((part) => part !== '')
    .map((part) => decodeURIComponent(part));
  if (parts[0] !== 'v1.0' || parts[1] !== 'subscriptions' || parts.length > 3) {
    return null;
  }
  return parts[2] ?? '';
};

const isJson = (value: unknown): value is Json =>
  typeof value === 'object' && value !== null && !Array.isArray(value);

// Outlook messages without resource data: a subscription lasts 10,080 minutes at most (5.4).
const LONGEST_SUBSCRIPTION_MS = 10_080 * 60_000;

/** A time as Graph writes it in a subscription: seven digits after the second. */
const graphTime = (time: number): string => new Date(time).toISOString().replace('Z', '0000Z');

const pick = (json: Json, select: string[] | null): Json => {
  if (select === null) {
    return json;
  }
  const kept: Json = {};
  for (const key of Object.keys(json)) {
    if (key.startsWith('@') || key === 'id' || select.includes(key)) {
      kept[key] = json[key];
    }
  }
  return kept;
};

const selectOf = (request: GraphRequest): string[] | null =>
  request.query.$select === undefined ? null : request.query.$select.split(',');

// The standard folders of a personal mailbox, by the names of CONTRACT.md 5.1.
const STANDARD_FOLDERS: Array<[string, string]> = [
  ['inbox', 'Inbox'],
  ['drafts', 'Drafts'],
  ['sentitems', 'Sent Items'],
  ['deleteditems', 'Deleted Items'],
  ['junkemail', 'Junk Email'],
  ['archive', 'Archive'],
  ['outbox', 'Outbox'],
  ['conversationhistory', 'Conversation History'],
];

// Folders that have a well-known name and are not below the root of the mail folders.
const FOLDERS_OUTSIDE_THE_TREE: Record<string, string> = {
  recoverableitemsdeletions: 'recoverable-items-id',
  searchfolders: 'search-folders-id',
};

export function createFakeGraph(microsoft: FakeMicrosoft): FakeGraph {
  const folders = new Map<string, FakeFolder>();
  const wellKnown = new Map<string, string>();
  const messages = new Map<string, Json>();
  const folderLog: Change[] = [];
  const messageLog = new Map<string, Change[]>();
  const tokens = new Map<string, TokenState>();
  const expired = new Set<string>();
  const refusedTokens = new Set<string>();
  const queued: Queued[] = [];
  const waiting: Array<() => void> = [];
  const interceptors: Array<(request: GraphRequest) => Interception | Promise<Interception>> = [];
  const subscriptions = new Map<string, FakeSubscription>();
  let sequence = 0;
  let folderCount = 0;
  let messageCount = 0;
  let tokenCount = 0;
  let answerCount = 0;
  let inFlight = 0;
  let holdingAll: Promise<void> | null = null;

  const json = (status: number, body: unknown, headers: Record<string, string> = {}): Response => {
    answerCount += 1;
    const id = `00000000-0000-4000-8000-${String(answerCount).padStart(12, '0')}`;
    return typeof body === 'string'
      ? new Response(body, { status, headers: { 'content-type': 'text/html', ...headers } })
      : new Response(JSON.stringify(body), {
          status,
          headers: { 'content-type': 'application/json', 'request-id': id, ...headers },
        });
  };

  const notFound = (): Response => json(404, graphError('ErrorItemNotFound'));
  const badRequest = (): Response => json(400, graphError('BadRequest'));

  const touchFolder = (id: string): void => {
    sequence += 1;
    folderLog.push({ at: sequence, id });
  };

  const touchMessage = (folderId: string, id: string): void => {
    sequence += 1;
    const log = messageLog.get(folderId) ?? [];
    log.push({ at: sequence, id });
    messageLog.set(folderId, log);
  };

  // Later than every time a test gives a message, and later with every change.
  const timeOfChange = (): string =>
    new Date(Date.parse('2026-12-21T00:00:00Z') + sequence * 1000)
      .toISOString()
      .replace('.000Z', 'Z');

  const storedMessage = (id: string): Json => {
    const stored = messages.get(id);
    if (stored === undefined) {
      throw new Error(`The fake mailbox holds no message ${id}.`);
    }
    return stored;
  };

  const storedFolder = (id: string): FakeFolder => {
    const stored = folders.get(id);
    if (stored === undefined) {
      throw new Error(`The fake mailbox holds no folder ${id}.`);
    }
    return stored;
  };

  const newToken = (state: TokenState): string => {
    tokenCount += 1;
    // With characters that a careless client would change on the way.
    const text = `Lz~${tokenCount}_tZ-wj.5=`;
    tokens.set(text, state);
    return text.replace('=', '%3d');
  };

  const viewOf = (request: GraphRequest): View => {
    const prefer = request.headers.prefer ?? '';
    const size = /odata\.maxpagesize=(\d+)/.exec(prefer);
    return {
      immutableIds: prefer.includes('IdType="ImmutableId"'),
      htmlBodies: prefer.includes('outlook.body-content-type="html"'),
      pageSize: size === null ? null : Number(size[1]),
    };
  };

  const render = (entry: Entry, select: string[] | null, view: View): Json => {
    const shown = (id: string): string => (view.immutableIds ? id : `MUTABLE-${id}`);
    if (entry.removed) {
      return { id: shown(entry.id), '@removed': { reason: 'deleted' } };
    }
    const full: Json = { ...entry.json, id: shown(entry.id) };
    if (typeof full.parentFolderId === 'string') {
      full.parentFolderId = shown(full.parentFolderId);
    }
    if (!view.htmlBodies && full.body !== undefined) {
      full.body = { contentType: 'text', content: 'The body as plain text.' };
    }
    return pick(full, select);
  };

  const folderEntry = (id: string): Entry => {
    const folder = folders.get(id);
    if (folder === undefined) {
      return { id, removed: true };
    }
    const children = [...folders.values()].filter((other) => other.parentFolderId === id);
    const held = [...messages.values()].filter((message) => message.parentFolderId === id);
    return {
      id,
      removed: false,
      json: {
        '@odata.type': '#microsoft.graph.mailFolder',
        id,
        displayName: folder.displayName,
        parentFolderId: folder.parentFolderId,
        childFolderCount: children.length,
        unreadItemCount: held.filter((message) => message.isRead === false).length,
        totalItemCount: held.length,
        sizeInBytes: 0,
        isHidden: folder.isHidden,
      },
    };
  };

  const messageEntry = (folderId: string, id: string): Entry => {
    const message = messages.get(id);
    if (message === undefined || message.parentFolderId !== folderId) {
      return { id, removed: true };
    }
    return { id, removed: false, json: { '@odata.type': '#microsoft.graph.message', ...message } };
  };

  const newestFirst = (first: Json, second: Json): number => {
    const difference =
      Date.parse(String(second.receivedDateTime)) - Date.parse(String(first.receivedDateTime));
    return difference !== 0 ? difference : String(first.id) < String(second.id) ? -1 : 1;
  };

  const changesPage = (
    listing: Listing,
    entries: Entry[],
    position: number,
    view: View,
  ): Response => {
    const size = Math.min(view.pageSize ?? 10, graph.maxPageSize ?? Number.POSITIVE_INFINITY);
    const shown = entries.slice(0, size);
    const rest = entries.slice(size);
    const of = listing.kind === 'folders' ? 'folders' : listing.folderId;
    const address =
      listing.kind === 'folders'
        ? `${BASE}/me/mailFolders/delta`
        : `${BASE}/me/mailFolders('${listing.folderId}')/messages/delta`;
    const body: Json = {
      '@odata.context': `${BASE}/$metadata#Collection(${listing.kind})`,
      value: shown.map((entry) => render(entry, listing.select, view)),
    };
    if (rest.length > 0) {
      const link = `${address}?$skiptoken=${newToken({ type: 'next', listing, rest, position })}`;
      body['@odata.nextLink'] = link;
      graph.links.push({ kind: 'next', of, link });
    } else {
      const link = `${address}?$deltatoken=${newToken({ type: 'delta', listing, position })}`;
      body['@odata.deltaLink'] = link;
      graph.links.push({ kind: 'delta', of, link });
    }
    return json(200, body);
  };

  /** A request that continues a listing, or starts the next round. Null when it does neither. */
  const continued = (
    request: GraphRequest,
    view: View,
    sameListing: (listing: Listing) => boolean,
    since: (position: number) => Entry[],
  ): Response | null => {
    const given = request.query.$skiptoken ?? request.query.$deltatoken;
    if (given === undefined) {
      return null;
    }
    const state = tokens.get(given);
    if (
      state === undefined ||
      expired.has(given) ||
      state.type === 'list' ||
      !sameListing(state.listing)
    ) {
      return json(410, graphError('SyncStateNotFound'));
    }
    return state.type === 'next'
      ? changesPage(state.listing, state.rest, state.position, view)
      : changesPage(state.listing, since(state.position), sequence, view);
  };

  const folderChanges = (request: GraphRequest, view: View): Response =>
    continued(
      request,
      view,
      (listing) => listing.kind === 'folders',
      (position) =>
        folderLog.filter((change) => change.at > position).map((change) => folderEntry(change.id)),
    ) ??
    changesPage(
      { kind: 'folders', select: selectOf(request) },
      [...folders.keys()].map((id) => folderEntry(id)),
      sequence,
      view,
    );

  const messageChanges = (folderId: string, request: GraphRequest, view: View): Response => {
    if (!folders.has(folderId)) {
      return notFound();
    }
    const next = continued(
      request,
      view,
      (listing) => listing.kind === 'messages' && listing.folderId === folderId,
      (position) =>
        (messageLog.get(folderId) ?? [])
          .filter((change) => change.at > position)
          .map((change) => messageEntry(folderId, change.id)),
    );
    if (next !== null) {
      return next;
    }
    let since = Number.NEGATIVE_INFINITY;
    if (request.query.$filter !== undefined) {
      const filter = /^receivedDateTime ge (\S+)$/.exec(request.query.$filter);
      since = filter === null ? Number.NaN : Date.parse(filter[1]);
      if (Number.isNaN(since)) {
        return badRequest();
      }
    }
    const listed = [...messages.values()]
      .filter((message) => message.parentFolderId === folderId)
      .filter((message) => Date.parse(String(message.receivedDateTime)) >= since)
      .sort(newestFirst)
      .map((message) => messageEntry(folderId, String(message.id)));
    return changesPage(
      { kind: 'messages', folderId, select: selectOf(request) },
      listed,
      sequence,
      view,
    );
  };

  const listMessages = (folderId: string, request: GraphRequest, view: View): Response => {
    if (!folders.has(folderId)) {
      return notFound();
    }
    let ids: string[];
    let top: number;
    let select: string[] | null;
    if (request.query.$skiptoken !== undefined) {
      const state = tokens.get(request.query.$skiptoken);
      if (state === undefined || state.type !== 'list' || state.folderId !== folderId) {
        return badRequest();
      }
      ({ rest: ids, top, select } = state);
    } else {
      top = Number(request.query.$top ?? '10');
      select = selectOf(request);
      const held = [...messages.values()].filter((message) => message.parentFolderId === folderId);
      // Without an order, Graph promises none. Here that shows as the oldest first.
      held.sort(newestFirst);
      if (request.query.$orderby === undefined) {
        held.reverse();
      } else if (request.query.$orderby !== 'receivedDateTime desc') {
        return badRequest();
      }
      ids = held.map((message) => String(message.id));
    }
    const shown = ids.slice(0, top).filter((id) => messages.has(id));
    const rest = ids.slice(top);
    const body: Json = {
      '@odata.context': `${BASE}/$metadata#users('me')/mailFolders('${folderId}')/messages`,
      value: shown.map((id) =>
        render({ id, removed: false, json: storedMessage(id) }, select, view),
      ),
    };
    if (rest.length > 0) {
      const token = newToken({ type: 'list', folderId, rest, select, top });
      // Graph writes the dollar signs of such a link in their encoded form.
      const link = `${BASE}/me/mailFolders/${folderId}/messages?%24top=${top}&%24skiptoken=${token}`;
      body['@odata.nextLink'] = link;
      graph.links.push({ kind: 'next', of: folderId, link });
    }
    return json(200, body);
  };

  /** The subscriptions that have not run out. Graph removes the others by itself. */
  const heldSubscriptions = (): FakeSubscription[] => {
    for (const [id, subscription] of subscriptions) {
      if (Date.parse(subscription.expirationDateTime) <= Date.now()) {
        subscriptions.delete(id);
      }
    }
    return [...subscriptions.values()];
  };

  const subscriptionJson = (subscription: FakeSubscription, withClientState: boolean): Json => ({
    id: subscription.id,
    resource: subscription.resource,
    applicationId: '11111111-2222-4333-8444-555555555555',
    changeType: subscription.changeType,
    clientState: withClientState ? subscription.clientState : null,
    notificationUrl: subscription.notificationUrl,
    lifecycleNotificationUrl: subscription.lifecycleNotificationUrl,
    expirationDateTime: subscription.expirationDateTime,
    creatorId: microsoft.user.oid,
    latestSupportedTlsVersion: 'v1_2',
    includeResourceData: null,
    notificationQueryOptions: null,
  });

  /** The new expiry a request asks for, when Graph accepts it. */
  const expiryIn = (body: unknown): number | null => {
    const asked = isJson(body) ? body.expirationDateTime : undefined;
    const time = typeof asked === 'string' ? Date.parse(asked) : Number.NaN;
    const ahead = time - Date.now();
    return Number.isNaN(time) || ahead <= 0 || ahead > LONGEST_SUBSCRIPTION_MS ? null : time;
  };

  /** The validation handshake of 4.8, as Graph sends it and as Graph judges the answer. */
  const passesValidation = async (address: string): Promise<boolean> => {
    graph.handshakes.push(address);
    if (graph.webhook === null) {
      return true;
    }
    const count = String(graph.handshakes.length).padStart(12, '0');
    const token = `Validation: Testing client application reachability for subscription Request-Id: 00000000-0000-4000-9000-${count}`;
    const url = new URL(address);
    // Spaces travel as plus signs, as Graph sends them.
    url.searchParams.set('validationToken', token);
    try {
      const response = await graph.webhook(
        new Request(url, {
          method: 'POST',
          headers: { 'content-type': 'text/plain; charset=utf-8' },
        }),
      );
      const type = response.headers.get('content-type') ?? '';
      return (
        response.status === 200 && /^text\/plain\b/i.test(type) && (await response.text()) === token
      );
    } catch {
      return false;
    }
  };

  const createSubscription = async (request: GraphRequest): Promise<Response> => {
    const body = request.body;
    const expiry = expiryIn(body);
    if (
      !isJson(body) ||
      expiry === null ||
      typeof body.changeType !== 'string' ||
      typeof body.resource !== 'string' ||
      typeof body.notificationUrl !== 'string' ||
      !body.notificationUrl.startsWith('https://')
    ) {
      return badRequest();
    }
    const { changeType, resource, notificationUrl } = body;
    const exists = (): boolean =>
      heldSubscriptions().some(
        (held) => held.changeType === changeType && held.resource === resource,
      );
    if (exists()) {
      return json(409, graphError('ExtensionError'));
    }
    const lifecycleNotificationUrl =
      typeof body.lifecycleNotificationUrl === 'string' ? body.lifecycleNotificationUrl : null;
    for (const address of [notificationUrl, lifecycleNotificationUrl]) {
      if (address !== null && !(await passesValidation(address))) {
        return json(400, graphError('ValidationError'));
      }
    }
    // Another request may have created one while the address was being checked.
    if (exists()) {
      return json(409, graphError('ExtensionError'));
    }
    const subscription: FakeSubscription = {
      // Random, as Graph's are: two mailboxes never get the same id.
      id: randomUUID(),
      changeType,
      resource,
      notificationUrl,
      lifecycleNotificationUrl,
      clientState: typeof body.clientState === 'string' ? body.clientState : null,
      expirationDateTime: graphTime(expiry),
      immutableIds: viewOf(request).immutableIds,
    };
    subscriptions.set(subscription.id, subscription);
    return json(201, {
      '@odata.context': `${BASE}/$metadata#subscriptions/$entity`,
      ...subscriptionJson(subscription, true),
    });
  };

  const answerForSubscriptions = async (request: GraphRequest, id: string): Promise<Response> => {
    const held = heldSubscriptions();
    const sendsJson = (request.headers['content-type'] ?? '').startsWith('application/json');
    if (id === '') {
      if (request.method === 'GET') {
        return json(200, {
          '@odata.context': `${BASE}/$metadata#subscriptions`,
          value: held.map((subscription) => subscriptionJson(subscription, false)),
        });
      }
      return request.method === 'POST' && sendsJson ? createSubscription(request) : badRequest();
    }
    const subscription = subscriptions.get(id);
    if (subscription === undefined) {
      return json(404, graphError('ResourceNotFound'));
    }
    if (request.method === 'DELETE') {
      subscriptions.delete(id);
      return json(204, undefined);
    }
    const expiry = expiryIn(request.body);
    if (request.method !== 'PATCH' || !sendsJson || expiry === null) {
      return badRequest();
    }
    subscription.expirationDateTime = graphTime(expiry);
    return json(200, {
      '@odata.context': `${BASE}/$metadata#subscriptions/$entity`,
      ...subscriptionJson(subscription, false),
    });
  };

  /** The subscription a notification is for. */
  const subscriptionFor = (id: string | undefined): FakeSubscription => {
    const held = heldSubscriptions();
    const found = id === undefined ? (held.length === 1 ? held[0] : undefined) : subscriptions.get(id);
    if (found === undefined) {
      throw new Error(
        id === undefined
          ? `Graph holds ${held.length} subscriptions, so say which one the notification is for.`
          : `Graph holds no subscription ${id}.`,
      );
    }
    return found;
  };

  // In a notification Graph gives the expiry with an offset, not with a Z.
  const expiryInNotification = (subscription: FakeSubscription): string =>
    subscription.expirationDateTime.replace('Z', '+00:00');

  /** `POST /me/sendMail`: Graph takes the message for delivery and answers with nothing (4.3). */
  const sendMail = (request: GraphRequest): Response => {
    const sendsJson = (request.headers['content-type'] ?? '').startsWith('application/json');
    const { body } = request;
    if (request.method !== 'POST' || !sendsJson || !isJson(body) || !isJson(body.message)) {
      return badRequest();
    }
    const { message } = body;
    const recipients = ['toRecipients', 'ccRecipients', 'bccRecipients'].flatMap((list) => {
      const named: unknown = message[list];
      return Array.isArray(named) ? (named as unknown[]) : [];
    });
    const hasAddress = (recipient: unknown): boolean =>
      isJson(recipient) &&
      isJson(recipient.emailAddress) &&
      typeof recipient.emailAddress.address === 'string' &&
      recipient.emailAddress.address !== '';
    // A message for nobody is refused, and so is one that names somebody without an address.
    if (recipients.length === 0 || !recipients.every(hasAddress)) {
      return json(400, graphError('ErrorInvalidRecipients'));
    }
    graph.sent.push({ message, savedToSentItems: body.saveToSentItems !== false });
    return json(202, undefined);
  };

  /** `PATCH /me/messages/{id}`: Graph changes the message and answers with it (4.4). */
  const updateMessage = (id: string, request: GraphRequest, view: View): Response => {
    const stored = messages.get(id);
    if (stored === undefined) {
      return notFound();
    }
    const sendsJson = (request.headers['content-type'] ?? '').startsWith('application/json');
    const { body } = request;
    if (
      !sendsJson ||
      !isJson(body) ||
      Object.keys(body).length !== 1 ||
      typeof body.isRead !== 'boolean'
    ) {
      return badRequest();
    }
    touchMessage(String(stored.parentFolderId), id);
    Object.assign(stored, { isRead: body.isRead, lastModifiedDateTime: timeOfChange() });
    return json(200, {
      '@odata.context': `${BASE}/$metadata#users('me')/messages/$entity`,
      ...render({ id, removed: false, json: stored }, selectOf(request), view),
    });
  };

  const answer = (request: GraphRequest): Response | Promise<Response> => {
    const token = /^Bearer (.+)$/.exec(request.headers.authorization ?? '')?.[1];
    const issued = microsoft.issued.some((tokens) => tokens.accessToken === token);
    if (token === undefined || !issued || refusedTokens.has(token) || graph.refusesEveryToken) {
      return json(401, graphError('InvalidAuthenticationToken'));
    }
    if (!graph.mailboxEnabled) {
      return json(404, graphError('MailboxNotEnabledForRESTAPI'));
    }
    const subscriptionId = subscriptionIn(request.path);
    if (subscriptionId !== null) {
      return answerForSubscriptions(request, subscriptionId);
    }
    if (request.path === '/v1.0/me/sendMail') {
      return sendMail(request);
    }
    const target = route(request.path);
    if (target !== null && target.kind === 'message' && request.method === 'PATCH') {
      return updateMessage(target.id, request, viewOf(request));
    }
    if (target === null || request.method !== 'GET') {
      return badRequest();
    }
    const view = viewOf(request);
    switch (target.kind) {
      case 'folder-changes':
        return folderChanges(request, view);
      case 'messages':
        return listMessages(target.folderId, request, view);
      case 'message-changes':
        return messageChanges(target.folderId, request, view);
      case 'message': {
        const stored = messages.get(target.id);
        return stored === undefined
          ? notFound()
          : json(200, {
              '@odata.context': `${BASE}/$metadata#users('me')/messages/$entity`,
              ...render({ id: target.id, removed: false, json: stored }, selectOf(request), view),
            });
      }
      case 'folder': {
        const name = target.id.toLowerCase();
        const id =
          name === 'msgfolderroot'
            ? ROOT_FOLDER_ID
            : (wellKnown.get(name) ??
              FOLDERS_OUTSIDE_THE_TREE[name] ??
              (folders.has(target.id) ? target.id : undefined));
        if (id === undefined) {
          return notFound();
        }
        const folder = folders.get(id);
        const full: Json =
          folder === undefined
            ? { id, displayName: 'A folder outside the tree', isHidden: false }
            : { ...folder };
        return json(200, {
          '@odata.context': `${BASE}/$metadata#users('me')/mailFolders/$entity`,
          ...render({ id, removed: false, json: full }, selectOf(request), view),
        });
      }
    }
  };

  const graph: FakeGraph = {
    requests: [],
    links: [],
    mostInFlight: 0,
    sent: [],
    maxPageSize: null,
    mailboxEnabled: true,
    refusesEveryToken: false,
    webhook: null,
    handshakes: [],

    async fetch(input, init) {
      const text = input instanceof Request ? input.url : String(input);
      const address = new URL(text);
      if (address.origin !== GRAPH_ORIGIN) {
        return microsoft.fetch(input, init);
      }
      const headers: Record<string, string> = {};
      new Headers(init?.headers).forEach((value, name) => {
        headers[name] = value;
      });
      const request: GraphRequest = {
        method: init?.method ?? 'GET',
        url: text,
        path: address.pathname,
        query: Object.fromEntries(address.searchParams),
        headers,
        body: typeof init?.body === 'string' ? (JSON.parse(init.body) as unknown) : undefined,
      };
      graph.requests.push(request);
      if (graph.requests.length > MOST_REQUESTS) {
        throw new Error(
          `The faked Graph was asked more than ${MOST_REQUESTS} times: the code under test does not come to an end.`,
        );
      }
      waiting.splice(0).forEach((resolve) => resolve());
      inFlight += 1;
      graph.mostInFlight = Math.max(graph.mostInFlight, inFlight);
      try {
        if (holdingAll !== null) {
          await holdingAll;
        }
        let next = queued.shift();
        while (next?.kind === 'hold') {
          await next.released;
          next = queued.shift();
        }
        if (next?.kind === 'failure') {
          throw next.error;
        }
        if (next?.kind === 'silence') {
          // Like the real fetch: no answer until the caller gives up.
          return await new Promise<Response>((_resolve, reject) => {
            const signal = init?.signal;
            signal?.addEventListener('abort', () => reject(signal.reason));
          });
        }
        if (next?.kind === 'stall') {
          // Like the real fetch: the body ends when the caller gives up, and not before.
          const signal = init?.signal;
          const body = new ReadableStream<Uint8Array>({
            start(controller) {
              signal?.addEventListener('abort', () => controller.error(signal.reason));
            },
          });
          return new Response(body, {
            status: 200,
            headers: { 'content-type': 'application/json' },
          });
        }
        if (next?.kind === 'break') {
          // Like the real fetch: Graph has done its part and the status is there, but to read
          // the body fails.
          const usual = await answer(request);
          const body = new ReadableStream<Uint8Array>({
            start(controller) {
              controller.error(new TypeError('terminated'));
            },
          });
          return new Response(body, { status: usual.status, headers: usual.headers });
        }
        if (next?.kind === 'response') {
          return json(next.status, next.body, next.headers);
        }
        for (const handler of [...interceptors]) {
          const taken = await handler(request);
          if (taken instanceof Error) {
            throw taken;
          }
          if (taken !== undefined) {
            return json(taken.status, taken.body, taken.headers);
          }
        }
        return await answer(request);
      } finally {
        inFlight -= 1;
      }
    },

    addFolder({ id, displayName, parentFolderId = ROOT_FOLDER_ID, isHidden = false, wellKnownName }) {
      folderCount += 1;
      const folderId = id ?? `folder-${folderCount}`;
      if (folders.has(folderId)) {
        throw new Error(`The fake mailbox has a folder ${folderId} already.`);
      }
      folders.set(folderId, { id: folderId, displayName, parentFolderId, isHidden });
      if (wellKnownName !== undefined) {
        wellKnown.set(wellKnownName, folderId);
      }
      touchFolder(folderId);
      return folderId;
    },

    changeFolder(id, changes) {
      Object.assign(storedFolder(id), changes);
      touchFolder(id);
    },

    removeFolder(id) {
      storedFolder(id);
      const doomed = [id];
      for (const current of doomed) {
        for (const folder of folders.values()) {
          if (folder.parentFolderId === current) {
            doomed.push(folder.id);
          }
        }
      }
      for (const folderId of doomed) {
        folders.delete(folderId);
        for (const [name, known] of wellKnown) {
          if (known === folderId) {
            wellKnown.delete(name);
          }
        }
        for (const message of [...messages.values()]) {
          if (message.parentFolderId === folderId) {
            messages.delete(String(message.id));
          }
        }
        touchFolder(folderId);
      }
    },

    addMessage(folderId, message = {}) {
      storedFolder(folderId);
      messageCount += 1;
      const id = typeof message.id === 'string' ? message.id : `message-${messageCount}`;
      if (messages.has(id)) {
        throw new Error(`The fake mailbox has a message ${id} already.`);
      }
      messages.set(id, {
        '@odata.etag': `W/"${id}"`,
        createdDateTime: '2026-12-20T08:00:00Z',
        lastModifiedDateTime: '2026-12-20T08:00:01Z',
        changeKey: `change-key-of-${id}`,
        categories: [],
        receivedDateTime: '2026-12-20T08:00:00Z',
        sentDateTime: '2026-12-20T07:59:58Z',
        hasAttachments: false,
        internetMessageId: `<${id}@mail.example.com>`,
        subject: `Subject of ${id}`,
        bodyPreview: `The body of ${id}`,
        importance: 'normal',
        parentFolderId: folderId,
        conversationId: `conversation-of-${id}`,
        isRead: false,
        isDraft: false,
        webLink: `https://outlook.live.com/owa/?ItemID=${id}`,
        inferenceClassification: 'focused',
        body: { contentType: 'html', content: `<html><body><p>The body of ${id}</p></body></html>` },
        sender: { emailAddress: { name: 'Sam Rivera', address: 'sam@example.com' } },
        from: { emailAddress: { name: 'Sam Rivera', address: 'sam@example.com' } },
        toRecipients: [{ emailAddress: { name: 'Some One', address: 'someone@outlook.com' } }],
        ccRecipients: [],
        bccRecipients: [],
        replyTo: [],
        flag: { flagStatus: 'notFlagged' },
        ...message,
        id,
      });
      touchMessage(folderId, id);
      return id;
    },

    changeMessage(id, changes) {
      const stored = storedMessage(id);
      touchMessage(String(stored.parentFolderId), id);
      Object.assign(stored, { lastModifiedDateTime: timeOfChange() }, changes);
    },

    moveMessage(id, folderId) {
      const stored = storedMessage(id);
      storedFolder(folderId);
      touchMessage(String(stored.parentFolderId), id);
      touchMessage(folderId, id);
      stored.parentFolderId = folderId;
      stored.lastModifiedDateTime = timeOfChange();
    },

    removeMessage(id) {
      touchMessage(String(storedMessage(id).parentFolderId), id);
      messages.delete(id);
    },

    message(id) {
      return { ...storedMessage(id) };
    },

    subscriptions() {
      return heldSubscriptions().map((subscription) => ({ ...subscription }));
    },

    addSubscription(subscription = {}) {
      const id = randomUUID();
      subscriptions.set(id, {
        changeType: 'created,updated,deleted',
        resource: 'me/messages',
        notificationUrl: 'https://an-earlier-address.example/webhook/graph',
        lifecycleNotificationUrl: 'https://an-earlier-address.example/webhook/graph',
        clientState: 'the-client-state-of-an-earlier-run',
        expirationDateTime: graphTime(Date.now() + 24 * 60 * 60_000),
        immutableIds: true,
        ...subscription,
        id,
      });
      return id;
    },

    removeSubscription(id) {
      subscriptionFor(id);
      subscriptions.delete(id);
    },

    notification(messageId, changeType = 'updated', subscriptionId) {
      const subscription = subscriptionFor(subscriptionId);
      const id = subscription.immutableIds ? messageId : `MUTABLE-${messageId}`;
      const path = `Users/${microsoft.user.oid}/Messages/${id}`;
      return {
        subscriptionId: subscription.id,
        subscriptionExpirationDateTime: expiryInNotification(subscription),
        changeType,
        resource: path,
        resourceData: {
          '@odata.type': '#Microsoft.Graph.Message',
          '@odata.id': path,
          '@odata.etag': `W/"${messageId}"`,
          id,
        },
        clientState: subscription.clientState,
        tenantId: PERSONAL_TENANT_ID,
      };
    },

    lifecycleEvent(event, subscriptionId) {
      const subscription = subscriptionFor(subscriptionId);
      return {
        subscriptionId: subscription.id,
        subscriptionExpirationDateTime: expiryInNotification(subscription),
        tenantId: PERSONAL_TENANT_ID,
        clientState: subscription.clientState,
        lifecycleEvent: event,
      };
    },

    refuseTokensIssuedSoFar() {
      for (const issued of microsoft.issued) {
        refusedTokens.add(issued.accessToken);
      }
    },

    expireLinks() {
      for (const token of tokens.keys()) {
        expired.add(token);
      }
    },

    answerNext(status, body, headers = {}) {
      queued.push({ kind: 'response', status, body, headers });
    },

    failNext(error) {
      queued.push({ kind: 'failure', error });
    },

    hangNext() {
      queued.push({ kind: 'silence' });
    },

    stallNext() {
      queued.push({ kind: 'stall' });
    },

    breakNext() {
      queued.push({ kind: 'break' });
    },

    holdNext() {
      let release = (): void => undefined;
      const released = new Promise<void>((resolve) => {
        release = resolve;
      });
      queued.push({ kind: 'hold', released });
      return release;
    },

    holdAll() {
      let release = (): void => undefined;
      holdingAll = new Promise<void>((resolve) => {
        release = resolve;
      });
      return () => {
        holdingAll = null;
        release();
      };
    },

    holdFirst(matches) {
      let release = (): void => undefined;
      const released = new Promise<void>((resolve) => {
        release = resolve;
      });
      let hasArrived = (): void => undefined;
      const arrived = new Promise<void>((resolve) => {
        hasArrived = resolve;
      });
      let held = false;
      interceptors.push(async (request) => {
        if (!held && matches(request)) {
          held = true;
          hasArrived();
          await released;
        }
        return undefined;
      });
      return { arrived, release };
    },

    intercept(handler) {
      interceptors.push(handler);
      return () => {
        const at = interceptors.indexOf(handler);
        if (at !== -1) {
          interceptors.splice(at, 1);
        }
      };
    },

    nextRequest() {
      return new Promise<void>((resolve) => {
        waiting.push(resolve);
      });
    },

    inFlight() {
      return inFlight;
    },

    lastLink(kind, of) {
      const found = [...graph.links]
        .reverse()
        .find((candidate) => candidate.kind === kind && candidate.of === of);
      if (found === undefined) {
        throw new Error(`Graph has handed out no such link for ${of}.`);
      }
      return found.link;
    },
  };

  for (const [name, displayName] of STANDARD_FOLDERS) {
    graph.addFolder({ id: `${name}-id`, displayName, wellKnownName: name });
  }

  return graph;
}
