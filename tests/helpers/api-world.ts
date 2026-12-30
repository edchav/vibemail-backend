/**
 * What a test of the endpoints starts from: Microsoft and Graph faked at the HTTP boundary
 * (CONTRACT.md 2.2), every store in memory, the variables of 8.1 with keys of their own, and
 * the engine's handlers, built from these as a function file builds them (7.2, 8.5). Nobody has
 * signed in yet. Nothing here uses a network or a database.
 *
 * A test signs in through the login route and the callback, as a browser does. What it needs of
 * a JWT or of a cookie it reads and makes by hand or with the library, never with the engine's
 * own code.
 */
import { randomUUID } from 'node:crypto';

import { sign } from 'jsonwebtoken';
import type { SignOptions } from 'jsonwebtoken';

import type { AccountRow } from '../../src/db/accounts';
import { createInMemoryAccountStore } from '../../src/db/accounts.memory';
import type { InMemoryAccountStore } from '../../src/db/accounts.memory';
import type { TreeFolder } from '../../src/db/folders';
import { createInMemoryMirror } from '../../src/db/mirror.memory';
import type { InMemoryMirror } from '../../src/db/mirror.memory';
import { createInMemoryWebhookDeliveries } from '../../src/db/webhook-deliveries.memory';
import type { InMemoryWebhookDeliveries } from '../../src/db/webhook-deliveries.memory';
import { createHandlers } from '../../src/handlers';
import type { Handlers, HandlersOptions, Stores } from '../../src/handlers';
import type { Handler } from '../../src/middleware/error';
import type { Message } from '../../src/types/message';
import { createFakeGraph } from './fake-graph';
import type { FakeGraph } from './fake-graph';
import { createFakeMicrosoft } from './fake-microsoft';
import type { FakeMicrosoft } from './fake-microsoft';
import { openSealedTokenCache, parseTokenCache, sealTokenCache } from './sealed-token-cache';
import type { SerializedTokenCache } from './sealed-token-cache';
import { TEST_CLIENT_ID, TEST_CLIENT_SECRET, TEST_FRONTEND_URL, testEnv } from './test-env';
import type { TestEnv } from './test-env';
import type { LoggedLine } from './webhook-world';

/** Where the engine of the tests is served: the origin of `MICROSOFT_REDIRECT_URI`. */
export const ENGINE_ORIGIN = 'http://localhost:3000';
export const LOGIN_PATH = '/api/v1/auth/microsoft/login';
export const CALLBACK_PATH = '/api/v1/auth/microsoft/callback';

/** What a browser is left with when the callback has answered (4.1). */
export interface SignInOutcome {
  /** The answer of the callback. */
  response: Response;
  /** The JWT in the fragment of the address the browser is sent to. */
  jwt: string | null;
  /** The error code in that fragment. */
  error: string | null;
  /** The account that the JWT names. */
  accountId: string | null;
}

export interface CallOptions {
  /** The JWT of the `Authorization` header. */
  jwt?: string;
  /** Sent as JSON, with the content type of JSON, unless `headers` says otherwise. */
  body?: unknown;
  headers?: Record<string, string>;
}

export interface ApiWorld {
  env: TestEnv;
  microsoft: FakeMicrosoft;
  graph: FakeGraph;
  accounts: InMemoryAccountStore;
  mirror: InMemoryMirror;
  deliveries: InMemoryWebhookDeliveries;
  /** The handlers, as the function files export them (8.5). */
  handlers: Handlers;
  /** What the engine wrote to its log. */
  logged: LoggedLine[];
  /** Every piece of work that was given to `waitUntil`, in order. */
  handedOver: Promise<unknown>[];
  /** Resolves when the work that was given to `waitUntil` has ended. */
  settled(): Promise<void>;
  /** How often the engine asked for its stores. */
  storesAskedFor(): number;
  /** What the engine asked for its stores with, each time: the database of its settings. */
  storesAskedWith(): DatabaseSettings[];

  /** A request to a handler. `path` starts with `/` and may hold a query. */
  call(handler: Handler, method: string, path: string, options?: CallOptions): Promise<Response>;
  /** The login route, as a browser calls it (4.5). */
  login(): Promise<Response>;
  /** The callback, as a browser calls it: with the query Microsoft sent and the cookie it holds. */
  callback(query: Record<string, string>, cookie: string | null): Promise<Response>;
  /**
   * A whole sign-in of the faked Microsoft's user: the login route, Microsoft, the callback.
   * The work that follows the callback's answer has not run when this resolves.
   */
  signIn(): Promise<SignInOutcome>;
  /** A JWT for an account, made with the library: as the engine issues one, unless changed. */
  jwtFor(accountId: string, changes?: { key?: Buffer; payload?: object; options?: SignOptions }): string;
  /** Everything in the stores, as text: for a test that says nothing was written. */
  stored(): string;
}

/** The `name=value` of the `vm_oauth` cookie that an answer sets, as a browser sends it back. */
export function cookieOf(response: Response): string {
  const set = response.headers.getSetCookie().find((cookie) => cookie.startsWith('vm_oauth='));
  if (set === undefined) {
    throw new Error('The answer sets no vm_oauth cookie.');
  }
  return set.split(';')[0];
}

/** The fragment of the address that a redirect sends the browser to, as its fields. */
export function fragmentOf(response: Pick<Response, 'headers'>): URLSearchParams {
  const location = response.headers.get('location') ?? '';
  const at = location.indexOf('#');
  return new URLSearchParams(at === -1 ? '' : location.slice(at + 1));
}

/** The claims of a JWT, read without checking anything. */
export function claimsOf(token: string): Record<string, unknown> {
  const payload = token.split('.')[1] ?? '';
  return JSON.parse(Buffer.from(payload, 'base64url').toString('utf8')) as Record<string, unknown>;
}

/** What a function file is given to make its stores from (7.2). */
type DatabaseSettings = Parameters<HandlersOptions['stores']>[0];

export interface ApiWorldOptions {
  /** Replaces variables of the environment. One set to `undefined` is missing. */
  env?: TestEnv;
  /** Puts something else in the place of a store. */
  stores?: (stores: Stores) => Stores;
  /** Puts something else in the place of `waitUntil`. */
  waitUntil?: HandlersOptions['waitUntil'];
}

export function createApiWorld(options: ApiWorldOptions = {}): ApiWorld {
  const env = testEnv(options.env);
  const microsoft = createFakeMicrosoft({ clientId: TEST_CLIENT_ID, clientSecret: TEST_CLIENT_SECRET });
  const graph = createFakeGraph(microsoft);
  const accounts = createInMemoryAccountStore();
  const mirror = createInMemoryMirror();
  const deliveries = createInMemoryWebhookDeliveries();
  const stores = (options.stores ?? ((given) => given))({
    accounts,
    syncStates: mirror.syncStates,
    folders: mirror.folders,
    messages: mirror.messages,
    deliveries,
  });

  const logged: LoggedLine[] = [];
  const handedOver: Promise<unknown>[] = [];
  let waitedFor = 0;
  const askedForStoresWith: DatabaseSettings[] = [];

  const handlers = createHandlers({
    env,
    stores: (database) => {
      askedForStoresWith.push(database);
      return stores;
    },
    // One `fetch` for the token requests and for Graph, as in the engine.
    fetch: graph.fetch,
    waitUntil:
      options.waitUntil ??
      ((work) => {
        handedOver.push(work);
      }),
    log: (level, event, fields = {}) => {
      logged.push({ level, event, fields });
    },
  });
  // Graph checks the address of the webhook with the engine's own webhook (4.8).
  graph.webhook = handlers.webhook;

  const call: ApiWorld['call'] = (handler, method, path, given = {}) => {
    const headers: Record<string, string> = {};
    if (given.jwt !== undefined) {
      headers.Authorization = `Bearer ${given.jwt}`;
    }
    if (given.body !== undefined) {
      headers['Content-Type'] = 'application/json';
    }
    return handler(
      new Request(`${ENGINE_ORIGIN}${path}`, {
        method,
        headers: { ...headers, ...given.headers },
        body: given.body === undefined ? undefined : JSON.stringify(given.body),
      }),
    );
  };

  const login: ApiWorld['login'] = () => call(handlers.login, 'GET', LOGIN_PATH);

  const callback: ApiWorld['callback'] = (query, cookie) =>
    call(handlers.callback, 'GET', `${CALLBACK_PATH}?${new URLSearchParams(query).toString()}`, {
      headers: cookie === null ? {} : { Cookie: cookie },
    });

  return {
    env,
    microsoft,
    graph,
    accounts,
    mirror,
    deliveries,
    handlers,
    logged,
    handedOver,
    async settled() {
      while (waitedFor < handedOver.length) {
        waitedFor += 1;
        await handedOver[waitedFor - 1];
      }
    },
    storesAskedFor: () => askedForStoresWith.length,
    storesAskedWith: () => [...askedForStoresWith],
    call,
    login,
    callback,
    async signIn() {
      const started = await login();
      const { code, state } = microsoft.authorize(started.headers.get('location') ?? '');
      const response = await callback({ code, state: state ?? '' }, cookieOf(started));
      const fragment = fragmentOf(response);
      const jwt = fragment.get('token');
      const subject = jwt === null ? null : claimsOf(jwt).sub;
      return {
        response,
        jwt,
        error: fragment.get('error'),
        accountId: typeof subject === 'string' ? subject : null,
      };
    },
    jwtFor(accountId, changes = {}) {
      const signOptions: SignOptions = {
        algorithm: 'HS256',
        audience: 'vibemail-api',
        subject: accountId,
        expiresIn: 24 * 60 * 60,
        ...changes.options,
      };
      // The library refuses an option that is there without a value.
      for (const name of Object.keys(signOptions) as Array<keyof SignOptions>) {
        if (signOptions[name] === undefined) {
          delete signOptions[name];
        }
      }
      const key = changes.key ?? Buffer.from(env.JWT_SECRET ?? '', 'base64');
      return sign(changes.payload ?? {}, key, signOptions);
    },
    stored: () =>
      JSON.stringify([
        accounts.rows(),
        mirror.syncStates.rows(),
        mirror.folders.rows(),
        mirror.messages.rows(),
        deliveries.rows(),
      ]),
  };
}

/**
 * Puts a note in the place of every store: what was asked of it goes into `asked`, as
 * `store.operation`, and is then done, unless `fails` says of this call that it fails. For a
 * test that says what a request read or wrote, or that lets one call of a store fail.
 */
export function watched(
  asked: string[],
  fails: () => boolean = () => false,
): (stores: Stores) => Stores {
  const watch = <T extends object>(name: string, store: T): T =>
    new Proxy(store, {
      get(target, property, receiver) {
        const value: unknown = Reflect.get(target, property, receiver);
        if (typeof value !== 'function' || typeof property !== 'string') {
          return value;
        }
        const operation = value as (...given: unknown[]) => unknown;
        return (...given: unknown[]): unknown => {
          asked.push(`${name}.${property}`);
          return fails()
            ? Promise.reject(new Error('The database gave no answer.'))
            : operation.apply(target, given);
        };
      },
    });
  return (stores) => ({
    accounts: watch('accounts', stores.accounts),
    syncStates: watch('syncStates', stores.syncStates),
    folders: watch('folders', stores.folders),
    messages: watch('messages', stores.messages),
    deliveries: watch('deliveries', stores.deliveries),
  });
}

/**
 * Notes who opens the sealed token cache: `opened` gets the id of the account for every read of
 * its row in which the cache was taken. A read for the status of the account alone, such as the
 * JWT check's (3.2) or the catch-up's (5.10), takes none. A unit of work opens the cache once
 * (3.3), so the list tells the units of work apart.
 */
export function watchedTokenCache(opened: string[]): (stores: Stores) => Stores {
  return (stores) => ({
    ...stores,
    accounts: {
      ...stores.accounts,
      getTokens: async (accountId) => {
        const tokens = await stores.accounts.getTokens(accountId);
        if (tokens === null) {
          return null;
        }
        let taken = false;
        return {
          ...tokens,
          get tokenCacheCiphertext() {
            if (!taken) {
              taken = true;
              opened.push(accountId);
            }
            return tokens.tokenCacheCiphertext;
          },
        };
      },
    },
  });
}

/** A world in which the faked Microsoft's user has signed in, and the catch-up has ended. */
export interface SignedIn {
  world: ApiWorld;
  jwt: string;
  accountId: string;
}

/** `prepare` fills the faked mailbox before the sign-in: the mirror then holds what it left. */
export async function signedIn(
  options: ApiWorldOptions = {},
  prepare: (world: ApiWorld) => void = () => undefined,
): Promise<SignedIn> {
  const world = createApiWorld(options);
  prepare(world);
  const { jwt, accountId } = await world.signIn();
  if (jwt === null || accountId === null) {
    throw new Error('The sign-in of the test failed.');
  }
  await world.settled();
  return { world, jwt, accountId };
}

/** The body of an answer, as the JSON it is. */
export async function jsonOf(response: Response): Promise<Record<string, unknown>> {
  return (await response.json()) as Record<string, unknown>;
}

/** The row of an account, as the store holds it now. */
export function accountOf(world: ApiWorld, accountId: string): AccountRow {
  const row = world.accounts.rows().find((candidate) => candidate.id === accountId);
  if (row === undefined) {
    throw new Error('The store holds no such account.');
  }
  return row;
}

/**
 * Puts another token cache in the store for an account, sealed the way 3.3 says and with the
 * key of this engine, so that the engine can open it.
 */
export async function changeStoredCache(
  world: ApiWorld,
  accountId: string,
  change: (cache: SerializedTokenCache) => void,
): Promise<void> {
  const row = accountOf(world, accountId);
  const key = world.env.ENCRYPTION_KEY ?? '';
  const cache = parseTokenCache(openSealedTokenCache(row.token_cache_ciphertext ?? '', accountId, key));
  change(cache);
  await world.accounts.updateAccountTokens(accountId, {
    tokenCacheCiphertext: sealTokenCache(JSON.stringify(cache), accountId, key),
    grantedScopes: row.granted_scopes,
  });
}

/** An account that exists in the stores without a sign-in: for a test that needs a second one. */
export async function addAccount(world: ApiWorld, email = 'other@example.com'): Promise<string> {
  const accountId = randomUUID();
  const saved = await world.accounts.saveSignIn({
    accountId,
    microsoftUserId: `oid-of-${accountId}`,
    email,
    displayName: null,
    tokenCacheCiphertext: 'a-sealed-token-cache-of-another-account',
    grantedScopes: 'Mail.ReadWrite Mail.Send',
  });
  if (saved.status !== 'saved') {
    throw new Error('The account was not stored.');
  }
  return accountId;
}

/**
 * Gives an account that has no mirror yet a folder tree and messages, as a sync would have left
 * them. The root of the tree is the folder `root`.
 */
export async function fillMirror(
  world: ApiWorld,
  accountId: string,
  folders: TreeFolder[],
  messages: Message[] = [],
): Promise<void> {
  await world.mirror.syncStates.create(accountId);
  const stored = await world.mirror.folders.storeTree(accountId, {
    oldLink: null,
    newLink: 'https://graph.microsoft.com/v1.0/me/mailFolders/delta?$deltatoken=of-a-test',
    rootFolderId: 'root',
    folders,
  });
  if (!stored) {
    throw new Error('The folder tree was not stored.');
  }
  await world.mirror.messages.upsert(accountId, messages);
}

export { TEST_FRONTEND_URL };
