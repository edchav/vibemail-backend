import { existsSync, readFileSync } from 'node:fs';
import { STATUS_CODES } from 'node:http';
import { join } from 'node:path';
import { runInNewContext } from 'node:vm';

import type { Stores } from '../../src/handlers';
import {
  CALLBACK_PATH,
  claimsOf,
  createApiWorld,
  ENGINE_ORIGIN,
  fragmentOf,
  signedIn,
  TEST_FRONTEND_URL,
} from '../helpers/api-world';
import type { ApiWorld, ApiWorldOptions } from '../helpers/api-world';
import { graphError } from '../helpers/fake-graph';
import { AUTHORIZE_ENDPOINT } from '../helpers/fake-microsoft';
import { FUNCTION_FILES, functionAt } from '../helpers/http-server';
import { ROOT } from '../helpers/repository';
import { addMail, throughTheWaits } from '../helpers/sync-world';

// The Postman collection of the API (`docs/vibemail-api.postman_collection.json`), held against
// the engine. The collection has a folder for each endpoint of CONTRACT.md section 4, with one
// or more happy paths and one request for each error code that the section gives the endpoint.
// A request that is wrong misleads whoever sends it, and a file of requests goes stale without
// a sound. So three things are held here:
//
// 1. The form. The file is a collection in Postman's format v2.1, and every request has the
//    method, the address, the headers and the body that section 4 gives its endpoint.
// 2. The inventory. The folders and their requests are the ones listed below, by name.
// 3. The answers. Every request is sent to the engine as the file has it, and gets the status
//    and the code that its name says. What a request alone cannot cause, at Microsoft or inside
//    the engine, is arranged first.
//
// Of what the descriptions say in words, only a part is held, and only where a test names it:
// the status and the code of an expected response, the block of JSON after it, the sizes of a
// page, four limits of a message, how long a JWT and a sign-in attempt last, the names of
// folders, requests, variables and paths, and a few sentences that a test below quotes. No test
// reads the rest, nor the same fact in another place. It was read against section 4 and the
// engine when it was written, and a change to the contract, the engine or a description asks
// for that reading again.
//
// The file is read as Postman reads it, by a reader for the part of the format that it uses:
// variables, the parts of an address, headers, a raw body, a script that runs before a request,
// and the cookies that a client keeps between two requests. Whether the Postman app reads the
// file the same way is not shown here: it is not run.
//
// The answers are those of the handlers. A request reaches its handler by the table of the
// function files of 8.5, and seven of those files are not written yet: they wait for
// `@vercel/functions` and for the stub check. So no engine that runs serves these endpoints yet.
// The collection says so, and a test below holds it to that for as long as it is so.
//
// The file is kept by hand, and the tests allow it only the keys that it has, so that what a
// request sends stays plain to read. An export from the Postman app would not pass them as it
// comes: it adds keys of its own, such as `info._postman_id` and a `response` list in every
// request. (No export was made to see this.)
//
// The inventory is written from section 4 by hand, and so are the two examples of 4.8. No test
// reads CONTRACT.md: the contract is the owner's to change, in a commit of its own, and the
// tests have to pass at every commit (7.4).

const FILE = 'docs/vibemail-api.postman_collection.json';

// --- The file, as far as it uses the format ---------------------------------------------------

interface Pair {
  key: string;
  value: string;
  description?: string;
}

interface Url {
  raw: string;
  host: string[];
  path: string[];
  query?: Pair[];
  /** The values of the parts of the path that start with a colon. */
  variable?: Pair[];
}

interface Script {
  listen: string;
  script: { type: string; exec: string[] };
}

interface Item {
  name: string;
  event?: Script[];
  protocolProfileBehavior?: { followRedirects: boolean };
  request: {
    method: string;
    header: Pair[];
    body?: { mode: string; raw: string; options: { raw: { language: string } } };
    url: Url;
    description: string;
  };
}

interface Folder {
  name: string;
  description: string;
  item: Item[];
}

interface Collection {
  info: { name: string; description: string; schema: string };
  variable: Array<{ key: string; value: string; type: string; description: string }>;
  item: Folder[];
}

const fileText = (): string => readFileSync(join(ROOT, FILE), 'utf8');

let read: Collection | undefined;

function collection(): Collection {
  read ??= JSON.parse(fileText()) as Collection;
  return read;
}

function folderNamed(name: string): Folder {
  const folder = collection().item.find((candidate) => candidate.name === name);
  if (folder === undefined) {
    throw new Error(`The collection has no folder "${name}".`);
  }
  return folder;
}

function requestNamed(folder: string, name: string): Item {
  const item = folderNamed(folder).item.find((candidate) => candidate.name === name);
  if (item === undefined) {
    throw new Error(`The folder "${folder}" has no request "${name}".`);
  }
  return item;
}

/** The names between two pairs of braces in a text. */
const namedIn = (text: string): string[] =>
  [...text.matchAll(/\{\{([^{}]*)\}\}/g)].map((found) => found[1]);

/** The text with its variables filled in. A name that is no variable is an error of the file. */
function resolve(text: string, variables: ReadonlyMap<string, string>): string {
  return text.replace(/\{\{([^{}]*)\}\}/g, (_whole, name: string) => {
    const value = variables.get(name);
    if (value === undefined) {
      throw new Error(`A request uses {{${name}}}, which is no variable.`);
    }
    return value;
  });
}

/** The address as its parts give it. The file also holds it as one text, which has to agree. */
function rawOf(url: Url): string {
  const query = (url.query ?? []).map(({ key, value }) => `${key}=${value}`).join('&');
  return `${url.host.join('.')}/${url.path.join('/')}${query === '' ? '' : `?${query}`}`;
}

/** The address that a client sends the request to, with every variable filled in. */
function addressOf(url: Url, variables: ReadonlyMap<string, string>): string {
  const part = (segment: string): string => {
    if (!segment.startsWith(':')) {
      return segment;
    }
    const named = (url.variable ?? []).find(({ key }) => key === segment.slice(1));
    if (named === undefined) {
      throw new Error(`The path names ${segment}, and the request gives it no value.`);
    }
    return named.value;
  };
  return resolve(rawOf({ ...url, path: url.path.map(part) }), variables);
}

// The one script of the file, line for line. A script of the file is run here, and `node:vm` is
// no boundary against a script that means harm. So no script but this one is run.
const OVERSIZED_SCRIPT = [
  '// The content of the message: 1,048,576 characters, which is the limit for the whole body.',
  "pm.variables.set('oversizedContent', 'x'.repeat(1048576));",
];

/** What the scripts that run before a request set, as Postman's `pm.variables.set` does. */
function setByScripts(item: Item): Map<string, string> {
  const set = new Map<string, string>();
  const pm = {
    variables: {
      set: (name: string, value: unknown): void => {
        set.set(name, String(value));
      },
    },
  };
  for (const event of item.event ?? []) {
    if (JSON.stringify(event.script.exec) !== JSON.stringify(OVERSIZED_SCRIPT)) {
      throw new Error(`The request "${item.name}" has a script that the tests do not know. It is not run.`);
    }
    runInNewContext(OVERSIZED_SCRIPT.join('\n'), { pm });
  }
  return set;
}

/** Every text of a request that a client fills variables into. */
const filledTexts = ({ request }: Item): string[] => [
  request.url.raw,
  ...request.url.host,
  ...request.url.path,
  ...(request.url.query ?? []).map(({ value }) => value),
  ...(request.url.variable ?? []).map(({ value }) => value),
  ...request.header.map(({ value }) => value),
  ...(request.body === undefined ? [] : [request.body.raw]),
];

/**
 * The JSON that a description shows as the expected answer: the block that follows the line
 * "Expected response". `undefined` when it shows none. Any other block is not an answer.
 */
function shownAnswer(description: string): unknown {
  const blocks = [...description.matchAll(/Expected response: [^\n]*\n```json\n([\s\S]*?)\n```/g)];
  if (blocks.length > 1) {
    throw new Error('A description shows more than one answer.');
  }
  return blocks.length === 0 ? undefined : (JSON.parse(blocks[0][1]) as unknown);
}

/** A description without its code: what it says in words. */
const proseOf = (description: string): string =>
  description.replace(/```[\s\S]*?```/g, '').replace(/`[^`]*`/g, '');

/** What a description puts between double quotes: the names of folders, requests and headings. */
const quotedIn = (description: string): string[] =>
  [...proseOf(description).matchAll(/"([^"]*)"/g)].map((found) => found[1]);

// The values that a header of the file may have. A header is compared with any other value
// taken out of it, so that the comparison prints no token that somebody pasted in as the value.
const HEADER_VALUES = ['Bearer {{jwt}}', 'Bearer {{cronSecret}}', 'application/json'];
const unprinted = (header: Pair): Pair => ({
  ...header,
  value: HEADER_VALUES.includes(header.value) ? header.value : '(another value)',
});

/**
 * What a request sends. Its parts are named one by one: `expectForm` refuses a request that has
 * any other, and prints the name of that part alone. So no failure prints a token that somebody
 * saved in the Authorization tab of the app.
 */
const sentOf = ({ request, event, protocolProfileBehavior }: Item): unknown => {
  const { method, url, header, body } = request;
  return { method, url, header: header.map(unprinted), body, event, protocolProfileBehavior };
};

// --- A client that sends the requests of the file ---------------------------------------------

/** The cookies that a client keeps between two requests, as Postman's cookie jar does. */
interface Jar {
  /** Takes the cookies that an answer sets. One that is set to expire at once is let go. */
  take(setCookies: string[]): void;
  /** The `Cookie` header for a request to this path. Null when no cookie belongs there. */
  for(pathname: string): string | null;
}

function newJar(): Jar {
  // A cookie is one name under one path. The same name under another path is another cookie,
  // so only an answer that names the path of a cookie ends it.
  const held = new Map<string, { name: string; value: string; path: string }>();
  return {
    take(setCookies) {
      for (const line of setCookies) {
        const [pair, ...attributes] = line.split(';').map((part) => part.trim());
        const at = pair.indexOf('=');
        const name = pair.slice(0, at);
        const attribute = (wanted: string): string | undefined =>
          attributes
            .find((given) => given.toLowerCase().startsWith(`${wanted}=`))
            ?.slice(wanted.length + 1);
        const path = attribute('path') ?? '/';
        if (attribute('max-age') === '0') {
          held.delete(`${name};${path}`);
        } else {
          held.set(`${name};${path}`, { name, value: pair.slice(at + 1), path });
        }
      }
    },
    for(pathname) {
      const pairs = [...held.values()]
        .filter(({ path }) => pathname === path || pathname.startsWith(path.endsWith('/') ? path : `${path}/`))
        .map(({ name, value }) => `${name}=${value}`);
      return pairs.length === 0 ? null : pairs.join('; ');
    },
  };
}

/** What a request is sent from: an engine, and what a user of the collection has set. */
interface Stage {
  world: ApiWorld;
  /** The variables of the collection, with the values that the user has given them. */
  variables: Map<string, string>;
  jar: Jar;
  /** Set `now` to make every operation of every store fail. */
  storeIsAway: { now: boolean };
  /** The account that is signed in. Null on a stage where nobody is. */
  accountId: string | null;
  /** The ids of the messages in the Inbox, the oldest first. */
  mails: string[];
}

interface Answer {
  status: number;
  headers: Headers;
  text: string;
}

const jsonOf = (answer: Answer): unknown => JSON.parse(answer.text) as unknown;

/** Puts a store in the place of each store that fails every operation while `away.now` is set. */
function breakable(stores: Stores, away: { now: boolean }): Stores {
  const guard = <T extends object>(store: T): T =>
    new Proxy(store, {
      get(target, property, receiver) {
        const value: unknown = Reflect.get(target, property, receiver);
        if (typeof value !== 'function') {
          return value;
        }
        const operation = value as (...given: unknown[]) => unknown;
        return (...given: unknown[]): unknown =>
          away.now ? Promise.reject(new Error('The database is away.')) : operation.apply(target, given);
      },
    });
  return {
    accounts: guard(stores.accounts),
    syncStates: guard(stores.syncStates),
    folders: guard(stores.folders),
    messages: guard(stores.messages),
    deliveries: guard(stores.deliveries),
  };
}

const INBOX = 'inbox-id';
/** More than a page of the message list holds, so that the first page has a next one. */
const MAILS_IN_THE_INBOX = 25;

/**
 * A stage for the requests of an endpoint. For one that takes a JWT, and for the cron endpoint,
 * the faked Microsoft's user has signed in, and the variables hold what a user would have copied
 * into them: the JWT, the id of the Inbox, the id of its newest message, an address to send to,
 * and the engine's `CRON_SECRET`. Every other variable has its value of `VARIABLES`, to which a
 * test below holds the file. So no request sends a value that somebody saved into a variable of
 * the file by mistake, and no failure prints it.
 */
async function stageFor(endpoint: Pick<Endpoint, 'auth'>, options: ApiWorldOptions = {}): Promise<Stage> {
  const storeIsAway = { now: false };
  const given: ApiWorldOptions = { ...options, stores: (stores) => breakable(stores, storeIsAway) };
  const variables = new Map(VARIABLES);
  const jar = newJar();
  if (endpoint.auth === 'none') {
    return { world: createApiWorld(given), variables, jar, storeIsAway, accountId: null, mails: [] };
  }
  let mails: string[] = [];
  const { world, jwt, accountId } = await signedIn(given, ({ graph }) => {
    mails = addMail(graph, INBOX, MAILS_IN_THE_INBOX);
    addMail(graph, 'archive-id', 1);
  });
  variables.set('jwt', jwt);
  variables.set('folderId', INBOX);
  variables.set('messageId', mails[mails.length - 1]);
  variables.set('recipientAddress', 'sam@example.com');
  variables.set('cronSecret', world.env.CRON_SECRET ?? '');
  return { world, variables, jar, storeIsAway, accountId, mails };
}

/**
 * Sends a request of the file to the engine: to the handler that the platform gives its path
 * to, by the table of the function files of 8.5 and the rewrites of `vercel.json`, whether the
 * file of the function is written yet or not. No redirect is followed.
 */
async function send(stage: Stage, item: Item): Promise<Answer> {
  const variables = new Map([...stage.variables, ...setByScripts(item)]);
  const address = addressOf(item.request.url, variables);
  const { pathname } = new URL(address);
  const headers = new Headers(
    item.request.header.map(({ key, value }): [string, string] => [key, resolve(value, variables)]),
  );
  const cookie = stage.jar.for(pathname);
  if (cookie !== null) {
    headers.set('Cookie', cookie);
  }
  const name = functionAt(pathname);
  if (name === null) {
    throw new Error(`The platform gives ${pathname} to no function of the engine.`);
  }
  const response = await stage.world.handlers[name](
    new Request(address, {
      method: item.request.method,
      headers,
      body: item.request.body === undefined ? undefined : resolve(item.request.body.raw, variables),
    }),
  );
  stage.jar.take(response.headers.getSetCookie());
  return { status: response.status, headers: response.headers, text: await response.text() };
}

/** Sends the request while the engine waits its 10 seconds for the provider (3.4). */
async function sendThroughTheWait(stage: Stage, item: Item): Promise<Answer> {
  jest.useFakeTimers();
  try {
    return await throughTheWaits(send(stage, item));
  } finally {
    jest.useRealTimers();
  }
}

// --- What has to be so at the engine for the answers that a request alone cannot cause --------

interface Condition {
  /** How the engine is set up. */
  options?: ApiWorldOptions;
  /** What is made so before the request is sent. */
  arrange?: (stage: Stage) => void | Promise<void>;
  /** The request is sent under a faked clock. */
  waits?: true;
}

const CONDITIONS = {
  // A variable of 8.1 is missing: every endpoint then answers `500 INTERNAL_ERROR`.
  'a variable is missing': { options: { env: { ENCRYPTION_KEY: undefined } } },
  'the store is away': {
    arrange: (stage) => {
      stage.storeIsAway.now = true;
    },
  },
  'the account needs a new sign-in': {
    arrange: async ({ world, accountId }) => {
      const tokens = await world.accounts.getTokens(accountId ?? '');
      expect(await world.accounts.markReauthRequired(accountId ?? '', tokens?.updatedAt ?? '')).toBe(true);
    },
  },
  'Graph answers 400': {
    arrange: ({ world }) => world.graph.answerNext(400, graphError('ErrorInvalidRecipients')),
  },
  'Graph answers 403': {
    arrange: ({ world }) => world.graph.answerNext(403, graphError('ErrorAccessDenied')),
  },
  'Graph answers 429': {
    arrange: ({ world }) =>
      world.graph.answerNext(429, graphError('ApplicationThrottled'), { 'retry-after': '30' }),
  },
  'Graph fails': {
    arrange: ({ world }) => world.graph.answerNext(503, graphError('ServiceUnavailable')),
  },
  'Graph does not answer': { arrange: ({ world }) => world.graph.hangNext(), waits: true },
  'the mailbox cannot be used': {
    arrange: ({ world }) => {
      world.graph.mailboxEnabled = false;
    },
  },
  'Microsoft grants too few scopes': {
    arrange: ({ world }) => {
      world.microsoft.scope = 'openid profile email Mail.Read Mail.ReadWrite';
    },
  },
  'the account is not on the allowlist': {
    options: { env: { ALLOWED_EMAILS: 'somebody-else@example.com' } },
  },
  'the mailbox cannot be prepared': {
    arrange: ({ world }) => {
      world.graph.intercept((asked) =>
        asked.path === '/v1.0/me/mailFolders/delta'
          ? { status: 403, body: graphError('ErrorAccessDenied') }
          : undefined,
      );
    },
  },
} satisfies Record<string, Condition>;

type ConditionName = keyof typeof CONDITIONS;

// --- The inventory (section 4) -----------------------------------------------------------------

// Every code that a JSON response can carry, with its status (3.5).
const STATUS_OF = {
  VALIDATION_ERROR: 400,
  PROVIDER_REJECTED: 400,
  UNAUTHENTICATED: 401,
  REAUTH_REQUIRED: 401,
  PROVIDER_FORBIDDEN: 403,
  MAILBOX_NOT_AVAILABLE: 403,
  MESSAGE_NOT_FOUND: 404,
  FOLDER_NOT_FOUND: 404,
  NOT_FOUND: 404,
  PAYLOAD_TOO_LARGE: 413,
  RATE_LIMITED: 429,
  INTERNAL_ERROR: 500,
  PROVIDER_UNAVAILABLE: 502,
  PROVIDER_TIMEOUT: 504,
} as const;

/** One request of the collection, and the answer that the contract gives it. */
interface Row {
  name: string;
  status: number;
  /** The code of the answer: in the error envelope, or in the fragment after a sign-in (4.1). */
  code: string | null;
  /** What has to be so at the engine, when the request alone cannot cause its answer. */
  condition?: ConditionName;
  /**
   * The happy path that a request with a condition is the same as: only the engine's state
   * tells the two apart. Without a name it is the first request of the folder.
   */
  sameAs?: string;
  /** The request has no body, though its endpoint takes one. */
  bodiless?: true;
  /** What comes first: what a user does with other requests, or what is so in Outlook. */
  before?: (stage: Stage) => void | Promise<void>;
  /** What else the answer has to show. */
  shows?: (answer: Answer, stage: Stage, item: Item) => void | Promise<void>;
}

type More = Omit<Row, 'name' | 'status' | 'code'>;

const HAPPY = 'Happy path';

const succeeds = (what: string, status: number, more: More = {}): Row => ({
  name: `${HAPPY} — ${what}`,
  status,
  code: null,
  ...more,
});

/** A request that is answered with an error envelope (3.1). */
const fails = (code: keyof typeof STATUS_OF, how: string, more: More = {}): Row => ({
  name: `${code} — ${how}`,
  status: STATUS_OF[code],
  code,
  ...more,
});

/** A sign-in that fails: the browser is sent to the UI with the code in the fragment (4.1). */
const sendsBack = (code: string, how: string, more: More = {}): Row => ({
  name: `${code} — ${how}`,
  status: 302,
  code,
  ...more,
});

interface Endpoint {
  /** The name of the folder: the heading of the endpoint's section. */
  folder: string;
  method: string;
  /** The path of the endpoint. `{id}` stands for the id of a message. */
  path: string;
  /** What a request is authenticated by in a header (section 4). */
  auth: 'jwt' | 'cronSecret' | 'none';
  /** The parameters of the query that the contract names. */
  query: string[];
  /** Whether a request carries a JSON body. */
  body: boolean;
  /** Whether the endpoint answers with a redirect, which a client has to leave unfollowed. */
  redirects: boolean;
  /** For a list: how many items a page holds when the request names no size, and at most. */
  pages?: { unasked: number; largest: number };
  rows: Row[];
}

const NO_AUTHORIZATION = 'no Authorization header';
const NEW_SIGN_IN = 'the account needs a new sign-in';
const NO_STORE = 'the store cannot be reached';
const BROKEN_VARIABLE = 'a variable of the engine is missing or malformed';

const FIRST_PAGE = `${HAPPY} — the newest messages of every synced folder`;
const START_SIGN_IN = `${HAPPY} — redirect to Microsoft`;
const SIGN_IN = `${HAPPY} — the code and the state of a browser sign-in`;
const CHANGE_NOTIFICATION = `${HAPPY} — change notification`;
const LIFECYCLE_EVENT = `${HAPPY} — lifecycle event`;

const LOGIN_FOLDER = '4.5 Start sign-in';
const CALLBACK_FOLDER = '4.1 OAuth callback';
const LIST_FOLDER = '4.2 Message list';
const SEND_FOLDER = '4.3 Message send';
const WEBHOOK_FOLDER = "4.8 Microsoft's notifications";
const CRON_FOLDER = '4.9 The cron endpoint';
const OTHER_FOLDER = 'Any other path or method';

interface Page {
  data: Array<Record<string, unknown>>;
  meta: { pageSize: number; nextCursor: string | null };
}

interface One {
  data: Record<string, unknown>;
  meta: Record<string, unknown>;
}

/**
 * The start of a sign-in, as a user of the collection makes it: the request that starts it is
 * sent from the client, which keeps the cookie, and the user signs in with a browser at the
 * address of the answer. The code and the state that Microsoft sends back go into the two
 * variables. An engine that is broken starts no sign-in, and the variables stay as they are.
 */
async function startSignIn(stage: Stage): Promise<void> {
  const started = await send(stage, requestNamed(LOGIN_FOLDER, START_SIGN_IN));
  if (started.status !== 302) {
    return;
  }
  const { code, state } = stage.world.microsoft.authorize(started.headers.get('location') ?? '');
  stage.variables.set('authCode', code);
  stage.variables.set('oauthState', state ?? '');
}

/** The newest message of the Inbox, with the read state turned the other way in Outlook first. */
const marks =
  (isRead: boolean): Pick<Row, 'before' | 'shows'> => ({
    before: ({ world, variables }) => {
      world.graph.changeMessage(variables.get('messageId') ?? '', { isRead: !isRead });
    },
    shows: (answer, { world, variables }) => {
      const id = variables.get('messageId') ?? '';
      const { data, meta } = jsonOf(answer) as One;
      expect(data).toMatchObject({ id, isRead });
      // A `MessageSummary`: the message without its body (4.4).
      expect(Object.keys(data)).not.toContain('body');
      expect(meta).toEqual({});
      expect(world.graph.message(id).isRead).toBe(isRead);
    },
  });

/** A delivery from somebody who does not know a subscription: accepted, and its item dropped. */
const isAcceptedAndDropped: Row['shows'] = (answer, { world }) => {
  expect(answer.text).toBe('');
  expect(world.logged).toEqual([{ level: 'warn', event: 'webhook-items-dropped', fields: { dropped: 1 } }]);
};

// The folders in the order of the file: the order in which a user of the collection needs them.
// The requests of a folder are in the order of the endpoint's table of typed errors.
const ENDPOINTS: Endpoint[] = [
  {
    folder: LOGIN_FOLDER,
    method: 'GET',
    path: '/api/v1/auth/microsoft/login',
    auth: 'none',
    query: [],
    body: false,
    redirects: true,
    rows: [
      succeeds('redirect to Microsoft', 302, {
        shows: (answer, { jar }, item) => {
          expect(answer.headers.get('location')?.startsWith(`${AUTHORIZE_ENDPOINT}?`)).toBe(true);
          expect(answer.headers.get('cache-control')).toBe('no-store');
          expect(item.request.description).toContain('`Cache-Control` is `no-store`');
          // How long the attempt lasts, as the cookie has it and as the folder says it.
          expect(answer.headers.get('set-cookie')).toMatch(/; Max-Age=600(;|$)/);
          expect(folderNamed(LOGIN_FOLDER).description).toContain('for 10 minutes');
          // The client holds the cookie of the attempt now, for the callback.
          expect(jar.for(CALLBACK_PATH)?.startsWith('vm_oauth=')).toBe(true);
        },
      }),
      fails('INTERNAL_ERROR', BROKEN_VARIABLE, { condition: 'a variable is missing' }),
    ],
  },
  {
    folder: CALLBACK_FOLDER,
    method: 'GET',
    path: '/api/v1/auth/microsoft/callback',
    auth: 'none',
    query: ['code', 'state', 'error', 'error_description'],
    body: false,
    redirects: true,
    rows: [
      succeeds('the code and the state of a browser sign-in', 302, {
        before: startSignIn,
        shows: (answer, { world }, item) => {
          const location = answer.headers.get('location') ?? '';
          expect(location.startsWith(`${TEST_FRONTEND_URL}#token=`)).toBe(true);
          expect(item.request.description).toContain('`Location` is the address of the UI with `#token=<jwt>`');
          // The JWT names the account that the sign-in stored.
          const [account] = world.accounts.rows();
          const claims = claimsOf(location.slice(location.indexOf('=') + 1));
          expect(claims.sub).toBe(account.id);
          // How long it is good for, as the token has it and as its variable says it.
          expect(Number(claims.exp) - Number(claims.iat)).toBe(24 * 60 * 60);
          expect(collection().variable.find(({ key }) => key === 'jwt')?.description).toContain('good for 24 hours');
        },
      }),
      // Alone: no sign-in has been started, so no cookie is sent and no state can be right.
      sendsBack('OAUTH_STATE_INVALID', 'a state that no sign-in attempt has'),
      sendsBack('OAUTH_ACCESS_DENIED', 'the user declined', { before: startSignIn }),
      sendsBack('OAUTH_PROVIDER_ERROR', 'another error from Microsoft', {
        before: startSignIn,
        // A call with neither `code` nor `error` gets the same answer (step 2 of 4.1), and would
        // show nothing of Microsoft's. So the request names an error, and one that is no refusal.
        shows: (_answer, _stage, item) => {
          const error = item.request.url.query?.find(({ key }) => key === 'error')?.value ?? '';
          expect(error).toMatch(/^[a-z_]+$/);
          expect(error).not.toBe('access_denied');
        },
      }),
      sendsBack('OAUTH_CODE_EXCHANGE_FAILED', 'a code that Microsoft did not issue', { before: startSignIn }),
      sendsBack('OAUTH_INSUFFICIENT_SCOPE', 'Mail.ReadWrite or Mail.Send was not granted', {
        before: startSignIn,
        condition: 'Microsoft grants too few scopes',
      }),
      sendsBack('ACCOUNT_NOT_ALLOWED', 'the account is not on the allowlist', {
        before: startSignIn,
        condition: 'the account is not on the allowlist',
      }),
      sendsBack('MAILBOX_NOT_AVAILABLE', 'the account has no mailbox that Graph can use', {
        before: startSignIn,
        condition: 'the mailbox cannot be used',
      }),
      sendsBack('SYNC_SETUP_FAILED', 'the mailbox could not be prepared', {
        before: startSignIn,
        condition: 'the mailbox cannot be prepared',
      }),
      fails('INTERNAL_ERROR', BROKEN_VARIABLE, { before: startSignIn, condition: 'a variable is missing' }),
    ],
  },
  {
    folder: '4.7 Folder list',
    method: 'GET',
    path: '/api/v1/folders',
    auth: 'jwt',
    query: ['pageSize', 'cursor'],
    body: false,
    redirects: false,
    pages: { unasked: 100, largest: 100 },
    rows: [
      succeeds('every synced folder', 200, {
        shows: (answer) => {
          const { data, meta } = jsonOf(answer) as Page;
          expect(data.map((folder) => folder.id)).toEqual(['archive-id', INBOX]);
          expect(Object.keys(data[0]).sort()).toEqual([
            'displayName',
            'id',
            'parentFolderId',
            'syncedAt',
            'wellKnownName',
          ]);
          expect(meta).toEqual({ pageSize: 100, nextCursor: null });
        },
      }),
      fails('VALIDATION_ERROR', 'a pageSize out of range and a cursor that cannot be read'),
      fails('UNAUTHENTICATED', NO_AUTHORIZATION),
      fails('REAUTH_REQUIRED', NEW_SIGN_IN, { condition: 'the account needs a new sign-in' }),
      fails('INTERNAL_ERROR', NO_STORE, { condition: 'the store is away' }),
    ],
  },
  {
    folder: LIST_FOLDER,
    method: 'GET',
    path: '/api/v1/messages',
    auth: 'jwt',
    query: ['folderId', 'pageSize', 'cursor'],
    body: false,
    redirects: false,
    pages: { unasked: 20, largest: 50 },
    rows: [
      succeeds('the newest messages of every synced folder', 200, {
        shows: (answer, { mails }) => {
          const { data, meta } = jsonOf(answer) as Page;
          expect(data.map((message) => message.id)).toEqual([...mails].reverse().slice(0, 20));
          // A `MessageSummary`: the message without its body (4.2).
          expect(Object.keys(data[0])).not.toContain('body');
          expect(meta.pageSize).toBe(20);
          expect(typeof meta.nextCursor).toBe('string');
        },
      }),
      succeeds('the next page (cursor)', 200, {
        // The cursor is the one that the first page gave, copied into the variable.
        before: async (stage) => {
          const first = jsonOf(await send(stage, requestNamed(LIST_FOLDER, FIRST_PAGE))) as Page;
          stage.variables.set('nextCursor', first.meta.nextCursor ?? '');
        },
        shows: (answer, { mails }) => {
          const { data, meta } = jsonOf(answer) as Page;
          // What the first page left: five of the Inbox, and the one message of Archive.
          expect(data.map((message) => message.id)).toEqual([
            ...[...mails].reverse().slice(20),
            'archive-id-mail-0001',
          ]);
          expect(meta).toEqual({ pageSize: 20, nextCursor: null });
        },
      }),
      succeeds('one folder (folderId, pageSize)', 200, {
        shows: (answer, { mails }) => {
          const { data, meta } = jsonOf(answer) as Page;
          expect(data.map((message) => message.id)).toEqual([...mails].reverse());
          expect(data.every((message) => message.parentFolderId === INBOX)).toBe(true);
          expect(meta).toEqual({ pageSize: 50, nextCursor: null });
        },
      }),
      fails('VALIDATION_ERROR', 'an empty folderId, a pageSize out of range and a cursor that cannot be read'),
      fails('UNAUTHENTICATED', NO_AUTHORIZATION),
      fails('REAUTH_REQUIRED', NEW_SIGN_IN, { condition: 'the account needs a new sign-in' }),
      fails('FOLDER_NOT_FOUND', 'an id that is no synced folder of the account'),
      fails('INTERNAL_ERROR', NO_STORE, { condition: 'the store is away' }),
    ],
  },
  {
    folder: '4.6 Get one message',
    method: 'GET',
    path: '/api/v1/messages/{id}',
    auth: 'jwt',
    query: [],
    body: false,
    redirects: false,
    rows: [
      succeeds('one message with its body', 200, {
        shows: (answer, { variables }) => {
          const { data, meta } = jsonOf(answer) as One;
          expect(data.id).toBe(variables.get('messageId'));
          expect(Object.keys(data.body as object).sort()).toEqual(['content', 'contentType']);
          expect(meta).toEqual({});
        },
      }),
      fails('UNAUTHENTICATED', NO_AUTHORIZATION),
      fails('REAUTH_REQUIRED', NEW_SIGN_IN, { condition: 'the account needs a new sign-in' }),
      fails('MESSAGE_NOT_FOUND', 'an id that the mirror does not hold'),
      fails('INTERNAL_ERROR', NO_STORE, { condition: 'the store is away' }),
    ],
  },
  {
    folder: '4.4 Mark as read',
    method: 'PATCH',
    path: '/api/v1/messages/{id}',
    auth: 'jwt',
    query: [],
    body: true,
    redirects: false,
    rows: [
      succeeds('mark as read', 200, marks(true)),
      succeeds('mark as unread', 200, marks(false)),
      fails('VALIDATION_ERROR', 'isRead is no boolean, and a property that the contract does not have'),
      fails('PROVIDER_REJECTED', 'Graph answered 400', { condition: 'Graph answers 400' }),
      fails('UNAUTHENTICATED', NO_AUTHORIZATION),
      fails('REAUTH_REQUIRED', NEW_SIGN_IN, { condition: 'the account needs a new sign-in' }),
      fails('PROVIDER_FORBIDDEN', 'Graph answered 403', { condition: 'Graph answers 403' }),
      fails('MAILBOX_NOT_AVAILABLE', 'Graph reports the mailbox as unusable', {
        condition: 'the mailbox cannot be used',
      }),
      fails('MESSAGE_NOT_FOUND', 'an id that the mirror does not hold'),
      fails('RATE_LIMITED', 'Graph answered 429', { condition: 'Graph answers 429' }),
      fails('PROVIDER_UNAVAILABLE', 'Graph failed or could not be reached', { condition: 'Graph fails' }),
      fails('PROVIDER_TIMEOUT', 'Graph did not answer in 10 seconds', { condition: 'Graph does not answer' }),
      fails('INTERNAL_ERROR', NO_STORE, { condition: 'the store is away' }),
    ],
  },
  {
    folder: SEND_FOLDER,
    method: 'POST',
    path: '/api/v1/messages',
    auth: 'jwt',
    query: [],
    body: true,
    redirects: false,
    rows: [
      succeeds('send a new message', 202, {
        shows: (_answer, { world }, item) => {
          // One message went out, with a copy in Sent Items: the example of 4.3, to the address
          // of the variable and to nobody else.
          expect(world.graph.sent).toEqual([
            {
              message: {
                subject: 'Lunch on Friday?',
                body: { contentType: 'text', content: 'Are you free at 12:30?' },
                toRecipients: [{ emailAddress: { address: 'sam@example.com', name: 'Sam Rivera' } }],
                ccRecipients: [],
                bccRecipients: [],
              },
              savedToSentItems: true,
            },
          ]);
          // The one success whose whole answer a description shows. `expectAnswer` holds what
          // is shown against the engine's answer, so it has to be shown.
          expect(shownAnswer(item.request.description)).toEqual({ data: { status: 'accepted' }, meta: {} });
        },
      }),
      fails('VALIDATION_ERROR', 'a body that breaks the rules of the request'),
      fails('PROVIDER_REJECTED', 'Graph answered 400', { condition: 'Graph answers 400' }),
      fails('UNAUTHENTICATED', NO_AUTHORIZATION),
      fails('REAUTH_REQUIRED', NEW_SIGN_IN, { condition: 'the account needs a new sign-in' }),
      fails('PROVIDER_FORBIDDEN', 'Graph answered 403', { condition: 'Graph answers 403' }),
      fails('MAILBOX_NOT_AVAILABLE', 'Graph reports the mailbox as unusable', {
        condition: 'the mailbox cannot be used',
      }),
      fails('PAYLOAD_TOO_LARGE', 'a body over 1 MB'),
      fails('RATE_LIMITED', 'Graph answered 429', { condition: 'Graph answers 429' }),
      fails('PROVIDER_UNAVAILABLE', 'Graph failed or could not be reached', { condition: 'Graph fails' }),
      fails('PROVIDER_TIMEOUT', 'Graph did not answer in 10 seconds', { condition: 'Graph does not answer' }),
      fails('INTERNAL_ERROR', NO_STORE, { condition: 'the store is away' }),
    ],
  },
  {
    folder: WEBHOOK_FOLDER,
    method: 'POST',
    path: '/webhook/graph',
    auth: 'none',
    query: ['validationToken'],
    body: true,
    redirects: false,
    rows: [
      succeeds('validation handshake', 200, {
        bodiless: true,
        shows: (answer, { variables, world }, item) => {
          const token = new URL(addressOf(item.request.url, variables)).searchParams.get('validationToken');
          expect(token).not.toBeNull();
          expect(answer.headers.get('content-type')).toBe('text/plain; charset=utf-8');
          expect(answer.text).toBe(token);
          // Microsoft sends its token URL-encoded, and the answer is the decoded one (4.8). The
          // sample has to show the difference, and its description the body to expect.
          expect(item.request.url.query?.[0]?.value).not.toBe(token);
          expect(item.request.description).toContain(`\`${token}\``);
          expect(world.logged).toEqual([]);
        },
      }),
      succeeds('change notification', 202, { shows: isAcceptedAndDropped }),
      succeeds('lifecycle event', 202, { shows: isAcceptedAndDropped }),
      fails('VALIDATION_ERROR', 'a body without a value array'),
      fails('INTERNAL_ERROR', NO_STORE, { condition: 'the store is away', sameAs: CHANGE_NOTIFICATION }),
    ],
  },
  {
    folder: CRON_FOLDER,
    method: 'POST',
    path: '/api/cron/maintenance',
    auth: 'cronSecret',
    query: [],
    body: false,
    redirects: false,
    rows: [
      succeeds('the daily run', 200, {
        shows: (answer, { world }, item) => {
          const { data, meta } = jsonOf(answer) as One;
          // The engine of the stage holds one account, and its mailbox setup has completed.
          const counts = { renewed: 1, recreated: 0, failed: 0, skipped: 0 };
          expect(data).toEqual(counts);
          expect(meta).toEqual({});
          // The description gives the same four counts as its example.
          const written = Object.entries(counts).map(([name, count]) => `"${name}": ${count}`);
          expect(item.request.description).toContain(`\`{ ${written.join(', ')} }\``);
          // The run was done, and it ended with its one line in the log (5.13).
          expect(world.logged).toEqual([{ level: 'info', event: 'daily-run-finished', fields: counts }]);
        },
      }),
      fails('UNAUTHENTICATED', NO_AUTHORIZATION, {
        shows: (_answer, { world }) => {
          // No run was started: not even its line is in the log.
          expect(world.logged).toEqual([]);
        },
      }),
      fails('INTERNAL_ERROR', NO_STORE, { condition: 'the store is away' }),
    ],
  },
];

// "Any other path or method is answered `404 NOT_FOUND`" (section 4). The code has no endpoint
// of its own, so its two requests have a folder of their own.
const OTHER: Array<[name: string, method: string, path: string]> = [
  ['NOT_FOUND — a path that the contract does not define', 'GET', '/api/v1/nothing'],
  ['NOT_FOUND — a method that the contract does not define', 'DELETE', '/api/v1/messages'],
];

// The variables, with the value that each has in the file. The four that hold a token, a code
// or a secret are empty. The four that a user fills in from an answer, or with an address of
// their own, say so in a value that the engine refuses as it stands.
const VARIABLES = new Map([
  ['baseUrl', 'http://localhost:3000'],
  ['jwt', ''],
  ['authCode', ''],
  ['oauthState', ''],
  ['folderId', 'replace-with-a-folder-id'],
  ['messageId', 'replace-with-a-message-id'],
  ['nextCursor', 'replace-with-a-next-cursor'],
  ['recipientAddress', 'replace-with-an-address-you-control'],
  ['cronSecret', ''],
]);

// Four limits of a message, as the description of "4.3 Message send" gives them: its words, the
// largest size that they allow, and what a message has to hold to be of a size.
const AT_EXAMPLE = '@example.com';
const LIMITS_OF_4_3: Array<[words: string, most: number, holding: (size: number) => object]> = [
  ['| `subject` | Yes | 0 to 255 characters |', 255, (size) => ({ subject: 'x'.repeat(size) })],
  [
    '| Recipient `address` | Yes | An email address, at most 320 characters |',
    320,
    (size) => ({ toRecipients: [{ address: `${'x'.repeat(size - AT_EXAMPLE.length)}${AT_EXAMPLE}` }] }),
  ],
  [
    '| Recipient `name` | No | At most 256 characters |',
    256,
    (size) => ({ toRecipients: [{ address: `sam${AT_EXAMPLE}`, name: 'x'.repeat(size) }] }),
  ],
  [
    'A message has at most 500 recipients in all',
    500,
    (size) => ({ toRecipients: Array.from({ length: size }, () => ({ address: `sam${AT_EXAMPLE}` })) }),
  ],
];

// The two examples of CONTRACT.md 4.8, copied by hand. The collection calls the bodies of its
// two deliveries "the example of CONTRACT.md 4.8", and this holds them to it.
const DELIVERY = {
  subscriptionId: '7f105c7d-2dc5-4530-97cd-4e7ae6534c07',
  clientState: 'c0ffee00c0ffee00c0ffee00c0ffee00c0ffee00c0ffee00c0ffee00c0ffee00',
  subscriptionExpirationDateTime: '2026-12-20T09:00:00Z',
  tenantId: '9188040d-6c67-4c5b-b112-36a304b66dad',
};
const EXAMPLE_MESSAGE = 'AQMkADAwATM0MDAAMS1iNTcwLWI2NTEtMDACLTAwCgBGAAAD';
const EXAMPLE_RESOURCE = `Users/00000000-0000-0000-0000-000000000000/Messages/${EXAMPLE_MESSAGE}`;
const EXAMPLES_OF_4_8: Array<[request: string, body: unknown]> = [
  [
    CHANGE_NOTIFICATION,
    {
      value: [
        {
          ...DELIVERY,
          changeType: 'created',
          resource: EXAMPLE_RESOURCE,
          resourceData: {
            '@odata.type': '#Microsoft.Graph.Message',
            '@odata.id': EXAMPLE_RESOURCE,
            '@odata.etag': 'W/"CQAAABYAAADkrWGo7bouTKlsgTZMr9KwAAAUWRHf"',
            id: EXAMPLE_MESSAGE,
          },
        },
      ],
    },
  ],
  [LIFECYCLE_EVENT, { value: [{ ...DELIVERY, lifecycleEvent: 'reauthorizationRequired' }] }],
];

const everyItem = (): Item[] => collection().item.flatMap((folder) => folder.item);

describe('the file of the collection', () => {
  test('is a collection in the format v2.1, with a name and a description', () => {
    expect(Object.keys(collection()).sort()).toEqual(['info', 'item', 'variable']);
    expect(Object.keys(collection().info).sort()).toEqual(['description', 'name', 'schema']);
    expect(collection().info.schema).toBe('https://schema.getpostman.com/json/collection/v2.1.0/collection.json');
    expect(collection().info.name).toBe('VibeMail API');
    expect(collection().info.description).not.toBe('');
  });

  test('declares its variables, with a local engine as the base address', () => {
    // A value that somebody saved into a variable by mistake is not printed by a failure.
    const shown = ({ key, value }: { key: string; value: string }): [string, string] => [
      key,
      value === VARIABLES.get(key) ? value : '(another value)',
    ];

    expect(collection().variable.map(shown)).toEqual([...VARIABLES]);
    // Where the engine of the tests is served, so a request can be sent as the file has it.
    expect(VARIABLES.get('baseUrl')).toBe(ENGINE_ORIGIN);
    for (const variable of collection().variable) {
      expect(Object.keys(variable).sort()).toEqual(['description', 'key', 'type', 'value']);
      expect(variable.type).toBe('string');
      expect(variable.description).not.toBe('');
      // The description of the collection has a table with a row for each: its name, the value
      // that the file gives it, and what it is for.
      const value = variable.value === '' ? '*(empty)*' : `\`${variable.value}\``;
      expect(collection().info.description).toContain(`\n| \`${variable.key}\` | ${value} | `);
      // A folder that the description of a variable names is one that there is.
      const folders = collection().item.map((folder) => folder.name);
      const named = variable.description.match(/4\.\d [^.,]+/g) ?? [];
      expect(named.filter((name) => !folders.includes(name))).toEqual([]);
    }
  });

  // The answers of the collection are those of the handlers. Nothing serves a handler whose
  // function file is not written (8.5). So the collection says that no endpoint is served while
  // no such file is there, and that files are not written for as long as one is missing. The
  // day that ends, this test fails until the note is changed or gone.
  test('says that no endpoint is served yet while that is so, and no longer', () => {
    const files = FUNCTION_FILES.filter(([, handler]) => handler !== 'notFound').map(([file]) => file);
    const missing = files.filter((file) => !existsSync(join(ROOT, file)));
    const { description } = collection().info;

    expect(description.includes('**No endpoint is served yet.**')).toBe(missing.length === files.length);
    expect(description.includes('(CONTRACT.md 8.5) are not written yet')).toBe(missing.length > 0);
  });

  // Every endpoint of section 4 has its handler. While some had none, their requests and their
  // folders said so, and such a note must not stay behind in a description.
  test('says of no endpoint that it is not built', () => {
    const text = fileText();

    expect(text).not.toMatch(/not built/i);
    expect(text).not.toMatch(/once the endpoint is built/i);
    expect(text).not.toMatch(/until the endpoint is built/i);
  });

  test('has a folder for each endpoint of section 4, and one for every other path', () => {
    expect(collection().item.map((folder) => folder.name)).toEqual([
      ...ENDPOINTS.map((endpoint) => endpoint.folder),
      OTHER_FOLDER,
    ]);
  });

  test('uses no variable that it does not declare, and declares none that it does not use', () => {
    const declared = collection().variable.map(({ key }) => key);
    const used = new Set<string>();
    const unknown: string[] = [];
    for (const item of everyItem()) {
      const own = [...declared, ...setByScripts(item).keys()];
      const filled = filledTexts(item).flatMap(namedIn);
      filled.forEach((name) => used.add(name));
      // A description may name a variable too, and then it names one that there is.
      for (const name of [...filled, ...namedIn(item.request.description)]) {
        if (!own.includes(name)) {
          unknown.push(`${item.name}: {{${name}}}`);
        }
      }
    }
    const elsewhere = [collection().info.description, ...collection().item.map((folder) => folder.description)];
    unknown.push(...elsewhere.flatMap(namedIn).filter((name) => !declared.includes(name)));

    expect(unknown).toEqual([]);
    expect(declared.filter((name) => !used.has(name))).toEqual([]);
  });

  // A description points its reader to a folder, to a request or to a part of a description,
  // by its name between double quotes. A name that nothing has sends the reader nowhere.
  test('names in its descriptions only the folders, the requests and the headings that it has', () => {
    const descriptions = [
      collection().info.description,
      ...collection().item.map((folder) => folder.description),
      ...everyItem().map((item) => item.request.description),
    ];
    const known = new Set([
      ...collection().item.map((folder) => folder.name),
      ...everyItem().map((item) => item.name),
      ...descriptions.flatMap((text) => [...text.matchAll(/^## (.+)$/gm)].map((found) => found[1])),
    ]);
    const quoted = descriptions.flatMap(quotedIn);

    expect(quoted.filter((name) => !known.has(name))).toEqual([]);
    expect(quoted).toContain('Getting a JWT');
    // An address that a description gives is the base address with the path of an endpoint.
    const paths = descriptions.flatMap((text) =>
      [...text.matchAll(/\{\{baseUrl\}\}([^\s`"]*)/g)].map((found) => found[1]),
    );
    expect(paths.filter((path) => !ENDPOINTS.some((endpoint) => endpoint.path === path))).toEqual([]);
  });

  // That the variables for a token, a code and a secret are empty is held above. Here too, a
  // failure prints no token and no address that somebody saved by mistake.
  test('holds no token, no secret and no address of a person', () => {
    const text = fileText();
    const asVariables = ['Bearer {{cronSecret}}', 'Bearer {{jwt}}'];

    // The start of every JWT, in base64url.
    expect(/eyJ[A-Za-z0-9_-]{8,}/.test(text)).toBe(false);
    // A token or a secret stands in the file as its variable, and nowhere as a value.
    const bearers = (text.match(/Bearer [^\s"`\\]*/g) ?? []).map((found) =>
      asVariables.includes(found) ? found : 'Bearer (a value, which the file must not hold)',
    );
    expect([...new Set(bearers)].sort()).toEqual(asVariables);
    const addresses = text.match(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g) ?? [];
    expect(addresses.every((address) => address.endsWith('@example.com'))).toBe(true);
  });

  test('runs a script before one request alone, and no script after any', () => {
    const scripted = everyItem().filter((item) => item.event !== undefined);

    expect(scripted.map((item) => item.name)).toEqual(['PAYLOAD_TOO_LARGE — a body over 1 MB']);
    expect(scripted[0].event).toEqual([
      { listen: 'prerequest', script: { type: 'text/javascript', exec: OVERSIZED_SCRIPT } },
    ]);
  });
});

/**
 * What the description of a request has to say, whatever its endpoint. An answer in the error
 * envelope is shown whole, and `expectAnswer` holds it against the engine's.
 */
function expectDescription(row: Pick<Row, 'status' | 'code' | 'condition'>, description: string): void {
  // The answer that the contract gives the request: its status, with the name of the status.
  expect(description).toContain(`Expected response: **${row.status} ${STATUS_CODES[row.status]}**`);
  // A request that cannot cause its answer alone says so first.
  expect(description.startsWith('**Server-side condition** — ')).toBe(row.condition !== undefined);
  if (row.code === null) {
    return;
  }
  if (row.status === 302) {
    expect(description).toContain(`#error=${row.code}`);
    return;
  }
  const shown = shownAnswer(description) as { error: Record<string, unknown> };
  expect(Object.keys(shown)).toEqual(['error']);
  expect(Object.keys(shown.error)).toEqual(['code', 'message', 'details']);
  expect(shown.error.code).toBe(row.code);
}

/** The form that section 4 gives a request of this endpoint. */
function expectForm(endpoint: Endpoint, row: Row, item: Item): void {
  const { request } = item;
  const { url } = request;
  const hasBody = endpoint.body && row.bodiless !== true;
  const scripted = row.code === 'PAYLOAD_TOO_LARGE';

  expect(Object.keys(item).sort()).toEqual(
    [
      'name',
      'request',
      ...(endpoint.redirects ? ['protocolProfileBehavior'] : []),
      ...(scripted ? ['event'] : []),
    ].sort(),
  );
  // Nothing else: no saved answer, and no authentication besides the header.
  expect(Object.keys(request).sort()).toEqual(
    ['description', 'header', 'method', 'url', ...(hasBody ? ['body'] : [])].sort(),
  );
  expect(request.method).toBe(endpoint.method);

  // The address: the base address of the variable, the path of the endpoint, and the query of a
  // request that has one. It has no other part: a client would use a `port` or a `protocol` too,
  // and send a `hash` to nobody.
  expect(url.host).toEqual(['{{baseUrl}}']);
  expect(url.raw).toBe(rawOf(url));
  const parts = ['raw', 'host', 'path', 'query', 'variable'];
  expect(Object.keys(url).filter((key) => !parts.includes(key))).toEqual([]);
  const segments = endpoint.path.slice(1).split('/');
  expect(url.path).toHaveLength(segments.length);
  segments.forEach((segment, at) => {
    if (segment !== '{id}') {
      expect(url.path[at]).toBe(segment);
    } else if (row.code === 'MESSAGE_NOT_FOUND') {
      // An id that is written out, and that no mailbox has.
      expect(url.path[at]).toMatch(/^[a-z0-9-]+$/);
      expect(url.variable).toBeUndefined();
    } else {
      expect(url.path[at]).toBe(':id');
      expect(url.variable).toEqual([
        { key: 'id', value: '{{messageId}}', description: expect.stringMatching(/\S/) },
      ]);
    }
  });
  if (!endpoint.path.includes('{id}')) {
    expect(url.variable).toBeUndefined();
  }
  for (const parameter of url.query ?? []) {
    expect(endpoint.query).toContain(parameter.key);
    expect(Object.keys(parameter).sort()).toEqual(['description', 'key', 'value']);
    expect(parameter.description).toMatch(/\S/);
  }

  // The headers: what authenticates the request (section 4), and the type of a body (3.1).
  // Each is held whole: a header with `disabled` in it is in the file and is not sent.
  const variable = endpoint.auth === 'jwt' ? 'jwt' : 'cronSecret';
  const authorization =
    endpoint.auth === 'none' || row.code === 'UNAUTHENTICATED'
      ? []
      : [{ key: 'Authorization', value: `Bearer {{${variable}}}` }];
  const contentType = hasBody ? [{ key: 'Content-Type', value: 'application/json' }] : [];
  expect(request.header.map(unprinted)).toEqual([...authorization, ...contentType]);

  if (request.body !== undefined) {
    expect(request.body).toEqual({ mode: 'raw', raw: expect.any(String), options: { raw: { language: 'json' } } });
    // The body is JSON once its variables are filled in, here with a plain letter for each.
    const filled = new Map([...collection().variable.map(({ key }) => key), ...setByScripts(item).keys()].map(
      (name): [string, string] => [name, 'x'],
    ));
    expect(() => JSON.parse(resolve(request.body?.raw ?? '', filled)) as unknown).not.toThrow();
  }

  // A client that follows the redirect of a sign-in shows another page, and not the answer.
  expect(item.protocolProfileBehavior).toEqual(endpoint.redirects ? { followRedirects: false } : undefined);

  expectDescription(row, request.description);
  if (row.condition !== undefined) {
    // Only the state of the engine tells the request from the happy path.
    const happy = requestNamed(endpoint.folder, row.sameAs ?? endpoint.rows[0].name);
    expect(sentOf(item)).toEqual(sentOf(happy));
    // The description says which happy path it is: by its name, where the folder has several.
    const several = endpoint.rows.filter((other) => other.code === null).length > 1;
    const which = several ? `"${happy.name}"` : 'the happy path of this folder';
    expect(request.description.startsWith(`**Server-side condition** — the request is ${which}. `)).toBe(true);
  }
}

/** The answer that the row says, with what belongs to an answer of its kind. */
function expectAnswer(row: Row, item: Item, answer: Answer): void {
  if (row.code === null) {
    expect(answer.status).toBe(row.status);
  } else if (row.status === 302) {
    // A failed sign-in: the code travels to the UI in the fragment (4.1).
    expect({ status: answer.status, location: answer.headers.get('location') }).toEqual({
      status: 302,
      location: `${TEST_FRONTEND_URL}#error=${row.code}`,
    });
  } else {
    expect(answer.headers.get('content-type')).toBe('application/json; charset=utf-8');
    const { error } = jsonOf(answer) as { error?: { code: string; details: unknown[] } };
    expect({ status: answer.status, code: error?.code }).toEqual({ status: row.status, code: row.code });
    // `details` lists the problems of a request that is not valid, and is empty otherwise (3.1).
    expect(error?.details.length === 0).toBe(row.code !== 'VALIDATION_ERROR');
  }
  // Where the description shows an answer, it is the answer.
  const shown = shownAnswer(item.request.description);
  if (shown !== undefined) {
    expect(jsonOf(answer)).toEqual(shown);
  }
}

describe.each(ENDPOINTS)('the folder "$folder"', (endpoint) => {
  test('holds the requests of the inventory, in its order, and says which endpoint it is for', () => {
    const folder = folderNamed(endpoint.folder);

    expect(folder.item.map((item) => item.name)).toEqual(endpoint.rows.map((row) => row.name));
    expect(Object.keys(folder).sort()).toEqual(['description', 'item', 'name']);
    expect(folder.description.startsWith(`${endpoint.method} ${endpoint.path}\n\n`)).toBe(true);
    // The first request is a happy path, and the requests for the codes follow.
    expect(endpoint.rows[0].code).toBeNull();
  });

  test.each(endpoint.rows)('"$name" has the form of the endpoint', (row) => {
    expectForm(endpoint, row, requestNamed(endpoint.folder, row.name));
  });

  test.each(endpoint.rows)('"$name" is answered as its name says', async (row) => {
    const item = requestNamed(endpoint.folder, row.name);
    const condition: Condition = row.condition === undefined ? {} : CONDITIONS[row.condition];
    const stage = await stageFor(endpoint, condition.options);
    await row.before?.(stage);
    await condition.arrange?.(stage);
    const askedOfGraph = stage.world.graph.requests.length;
    const askedOfMicrosoft = stage.world.microsoft.requests.length;

    const answer = condition.waits === true ? await sendThroughTheWait(stage, item) : await send(stage, item);
    await stage.world.settled();

    expectAnswer(row, item, answer);
    await row.shows?.(answer, stage, item);
    if (row.code !== null && row.condition === undefined && endpoint.auth !== 'none') {
      // A request that the engine refuses by itself reaches nothing of Microsoft's: not Graph,
      // and not the endpoint that a token is renewed at.
      expect(stage.world.graph.requests).toHaveLength(askedOfGraph);
      expect(stage.world.microsoft.requests).toHaveLength(askedOfMicrosoft);
    }
    if (row.code === 'RATE_LIMITED') {
      // Copied from Graph's answer, for the UI to wait by (3.4).
      expect(answer.headers.get('retry-after')).toBe('30');
    }
    if (endpoint.redirects && answer.status === 302) {
      // The address of a redirect holds a state, a token or a code, and is kept by no cache.
      expect(answer.headers.get('cache-control')).toBe('no-store');
    }
    if (endpoint.folder === CALLBACK_FOLDER && answer.status === 302) {
      // Every redirect of the callback ends the cookie: the next request needs a new sign-in.
      expect(stage.jar.for(CALLBACK_PATH)).toBeNull();
    }
  });

  const { pages } = endpoint;
  if (pages !== undefined) {
    // The sizes of a page, as the description of the folder gives them and as the engine has them.
    test('gives the sizes of a page that the engine has', async () => {
      const stage = await stageFor(endpoint);
      const happy = requestNamed(endpoint.folder, endpoint.rows[0].name);
      const sized = async (pageSize: number): Promise<number> =>
        (await send(stage, withQuery(happy, [['pageSize', String(pageSize)]]))).status;

      expect(folderNamed(endpoint.folder).description).toContain(
        `| \`pageSize\` | \`${pages.unasked}\` | 1 to ${pages.largest} |`,
      );
      // The first happy path names no size, and says which one the engine then takes.
      expect(happy.request.url.query).toBeUndefined();
      expect(happy.request.description).toContain(`"pageSize": ${pages.unasked}`);
      expect((jsonOf(await send(stage, happy)) as Page).meta.pageSize).toBe(pages.unasked);
      // A size below the range, its two ends, and a size above it.
      const answers: number[] = [];
      for (const pageSize of [0, 1, pages.largest, pages.largest + 1]) {
        answers.push(await sized(pageSize));
      }
      expect(answers).toEqual([400, 200, 200, 400]);
    });
  }
});

describe(`the folder "${OTHER_FOLDER}"`, () => {
  test('holds a request for a path and one for a method that the contract does not define', () => {
    const folder = folderNamed(OTHER_FOLDER);

    expect(folder.item.map((item) => [item.name, item.request.method, item.request.url.raw])).toEqual(
      OTHER.map(([name, method, path]) => [name, method, `{{baseUrl}}${path}`]),
    );
    expect(folder.description).not.toBe('');
    // Nothing that its requests would take from it: no script, and no authentication.
    expect(Object.keys(folder).sort()).toEqual(['description', 'item', 'name']);
    for (const item of folder.item) {
      expect(Object.keys(item).sort()).toEqual(['name', 'request']);
      expect(Object.keys(item.request).sort()).toEqual(['description', 'header', 'method', 'url']);
      expect(item.request.header.map(unprinted)).toEqual([]);
      expect(Object.keys(item.request.url).sort()).toEqual(['host', 'path', 'raw']);
      expect(item.request.url.raw).toBe(rawOf(item.request.url));
      expectDescription({ status: STATUS_OF.NOT_FOUND, code: 'NOT_FOUND' }, item.request.description);
    }
  });

  test.each(OTHER)('"%s" is answered 404 NOT_FOUND', async (name) => {
    const item = requestNamed(OTHER_FOLDER, name);
    const stage = await stageFor({ auth: 'none' });

    const answer = await send(stage, item);

    expectAnswer({ name, status: STATUS_OF.NOT_FOUND, code: 'NOT_FOUND' }, item, answer);
    expect(stage.world.logged).toEqual([]);
  });
});

describe('the requests of the collection, sent as a user sends them', () => {
  // An address is sent as it is written: no client has to encode a character of it, so no
  // answer depends on how a client encodes.
  test('every address is in the form in which it is sent', async () => {
    const { variables } = await stageFor({ auth: 'jwt' });
    variables.set('nextCursor', 'WyJtIiwiMjAyNi0xMi0wMVQwMDowMTowMFoiLCJhIl0');

    for (const item of everyItem()) {
      const address = addressOf(item.request.url, new Map([...variables, ...setByScripts(item)]));
      const sent = new URL(address);

      expect(`${sent.origin}${sent.pathname}${sent.search}`).toBe(address);
      expect(sent.origin).toBe(ENGINE_ORIGIN);
    }
  });

  // The callback wants the cookie of the attempt, and the browser that signs in does not hold
  // the cookie of an attempt that the client started. So the browser's own call of the callback
  // ends at step 1 (4.1), before the code is redeemed, and the code is still good when the
  // client sends it.
  test('a sign-in that the client starts and a browser makes can be finished by the client', async () => {
    const stage = await stageFor({ auth: 'none' });
    const { world } = stage;

    const started = await send(stage, requestNamed(LOGIN_FOLDER, START_SIGN_IN));
    const { code, state } = world.microsoft.authorize(started.headers.get('location') ?? '');
    // Microsoft sends the browser to the callback. The browser has no cookie to send along.
    const inTheBrowser = await world.callback({ code, state: state ?? '' }, null);

    expect(fragmentOf(inTheBrowser).get('error')).toBe('OAUTH_STATE_INVALID');
    expect(world.microsoft.issued).toEqual([]);

    // The user copies the code and the state from the address of that call.
    stage.variables.set('authCode', code);
    stage.variables.set('oauthState', state ?? '');
    const finished = await send(stage, requestNamed(CALLBACK_FOLDER, SIGN_IN));
    await world.settled();

    expect(finished.status).toBe(302);
    expect(fragmentOf(finished).get('token')).not.toBeNull();
    expect(world.microsoft.issued).toHaveLength(1);
  });

  // The request for this code carries a state of its own, and not the variable. So it is refused
  // also while a sign-in is under way, when the variables and the cookie belong to an attempt:
  // with the variables in it, it would finish that sign-in.
  test('the request for OAUTH_STATE_INVALID is refused also while a sign-in attempt is under way', async () => {
    const stage = await stageFor({ auth: 'none' });
    await startSignIn(stage);
    expect(stage.variables.get('authCode')).not.toBe('');
    expect(stage.jar.for(CALLBACK_PATH)).not.toBeNull();

    const answer = await send(
      stage,
      requestNamed(CALLBACK_FOLDER, 'OAUTH_STATE_INVALID — a state that no sign-in attempt has'),
    );

    expect(fragmentOf(answer).get('error')).toBe('OAUTH_STATE_INVALID');
    expect(stage.world.microsoft.issued).toEqual([]);
    expect(stage.jar.for(CALLBACK_PATH)).toBeNull();
  });

  test.each(EXAMPLES_OF_4_8)('the body of "%s" is the example of section 4.8', (name, example) => {
    expect(JSON.parse(requestNamed(WEBHOOK_FOLDER, name).request.body?.raw ?? '') as unknown).toEqual(example);
  });

  // On an endpoint that takes a JWT the token comes before the query and the body (3.2). A user
  // who has not filled in `jwt` yet therefore gets one answer from every request of those
  // folders, whatever its name, and the description of the collection says so.
  test('without a token, every request of an endpoint that takes one is answered 401 UNAUTHENTICATED', async () => {
    const stage = await stageFor({ auth: 'jwt' });
    const asked = stage.world.graph.requests.length;
    stage.variables.set('jwt', VARIABLES.get('jwt') ?? '');
    const withAToken = ENDPOINTS.filter((endpoint) => endpoint.auth === 'jwt');

    const answers: Array<[string, number, string | undefined]> = [];
    for (const endpoint of withAToken) {
      for (const item of folderNamed(endpoint.folder).item) {
        const answer = await send(stage, item);
        const { error } = jsonOf(answer) as { error?: { code: string } };
        answers.push([`${endpoint.folder}: ${item.name}`, answer.status, error?.code]);
      }
    }

    expect(answers.filter(([, status, code]) => status !== 401 || code !== 'UNAUTHENTICATED')).toEqual([]);
    expect(answers).toHaveLength(withAToken.flatMap((endpoint) => endpoint.rows).length);
    expect(stage.world.graph.requests).toHaveLength(asked);
    // The folders that the description names are these, by the numbers of their names.
    const numbers = withAToken.map((endpoint) => endpoint.folder.split(' ')[0]);
    expect(collection().info.description).toContain(
      `every request of the folders ${numbers.slice(0, -1).join(', ')} and ${numbers[numbers.length - 1]} ` +
        'is answered `401 UNAUTHENTICATED`, whatever its name says',
    );
  });

  // `cronSecret` is a variable that the file leaves empty. A request of the cron folder that is
  // sent before it was filled in therefore does no daily run, whatever its name says.
  test('no request does the daily run while the secret is as the file has it', async () => {
    const stage = await stageFor({ auth: 'cronSecret' });
    const stored = stage.world.stored();
    const asked = [stage.world.graph.requests.length, stage.world.microsoft.requests.length];
    stage.variables.set('cronSecret', VARIABLES.get('cronSecret') ?? '');
    const requests = folderNamed(CRON_FOLDER).item;

    const answers: Array<[string, number, string | undefined]> = [];
    for (const item of requests) {
      const answer = await send(stage, item);
      const { error } = jsonOf(answer) as { error?: { code: string } };
      answers.push([item.name, answer.status, error?.code]);
    }

    expect(answers).toEqual(requests.map((item) => [item.name, 401, 'UNAUTHENTICATED']));
    expect(answers.length).toBeGreaterThan(1);
    expect([stage.world.graph.requests.length, stage.world.microsoft.requests.length]).toEqual(asked);
    expect(stage.world.stored()).toBe(stored);
  });

  // The address to send to is a variable that the file leaves unset, so that a request that is
  // sent before anything was filled in sends no mail to anybody.
  test('no request sends mail while the address to send to is as the file has it', async () => {
    const stage = await stageFor({ auth: 'jwt' });
    stage.variables.set('recipientAddress', VARIABLES.get('recipientAddress') ?? '');

    const answers: Array<[string, number]> = [];
    for (const item of folderNamed(SEND_FOLDER).item) {
      answers.push([item.name, (await send(stage, item)).status]);
    }

    expect(stage.world.graph.sent).toEqual([]);
    expect(stage.world.graph.requests.filter((asked) => asked.path === '/v1.0/me/sendMail')).toEqual([]);
    // Each request with a recipient is refused for it, but for the two that are refused before.
    expect(answers.filter(([, status]) => status !== 400).map(([name]) => name)).toEqual([
      'UNAUTHENTICATED — no Authorization header',
      'PAYLOAD_TOO_LARGE — a body over 1 MB',
    ]);
  });

  test.each(LIMITS_OF_4_3)('the limit in "%s" is the one of the engine', async (words, most, holding) => {
    const stage = await stageFor({ auth: 'jwt' });
    const [happy] = folderNamed(SEND_FOLDER).item;
    const sample = JSON.parse(happy.request.body?.raw ?? '') as object;
    const sized = async (size: number): Promise<number> =>
      (await send(stage, withBody(happy, { ...sample, ...holding(size) }))).status;

    expect(folderNamed(SEND_FOLDER).description).toContain(words);
    expect([await sized(most), await sized(most + 1)]).toEqual([202, 400]);
  });

  // The body of this request is over the limit only once its script has run. A client that
  // runs no script sends the body as it is written, with the name of the variable in it: a
  // small one. So the request names a recipient that is no address. Without its script it is
  // refused as not valid, and it sends nothing either way, whatever the variables hold.
  test('the request for PAYLOAD_TOO_LARGE sends no mail when its script does not run', async () => {
    const stage = await stageFor({ auth: 'jwt' });
    const { event: _event, ...unscripted } = requestNamed(SEND_FOLDER, 'PAYLOAD_TOO_LARGE — a body over 1 MB');
    // What a client sends for a variable that nothing has set: its name, as it is written.
    stage.variables.set('oversizedContent', '{{oversizedContent}}');

    const answer = await send(stage, unscripted);

    expect(stage.world.graph.sent).toEqual([]);
    expect(answer.status).toBe(400);
    expect((jsonOf(answer) as { error: { code: string } }).error.code).toBe('VALIDATION_ERROR');
  });
});

/** The request with another body. */
function withBody(item: Item, body: unknown): Item {
  if (item.request.body === undefined) {
    throw new Error(`The request "${item.name}" has no body.`);
  }
  return {
    ...item,
    request: { ...item.request, body: { ...item.request.body, raw: JSON.stringify(body) } },
  };
}

/** The request with these parameters as its query. */
function withQuery(item: Item, query: Array<[key: string, value: string]>): Item {
  const url: Url = { ...item.request.url, query: query.map(([key, value]) => ({ key, value })) };
  return { ...item, request: { ...item.request, url: { ...url, raw: rawOf(url) } } };
}
