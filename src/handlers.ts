/**
 * Every handler of the engine, built from what a function file gives it (CONTRACT.md 7.2, 8.5):
 * the variables of the process, the stores, what sends requests to Microsoft, and `waitUntil`.
 * A file in `api/` passes in the real ones and exports one handler. The tests pass in stores in
 * memory and a faked Microsoft, and get the same handlers.
 *
 * The settings are read at the first request that needs them and not when a file is loaded:
 * with a variable that is missing or malformed, every endpoint answers `500 INTERNAL_ERROR` in
 * the error envelope, and the log names the variable (8.1). The stores are asked for after
 * that, with the settings of the database. What was read is kept for the requests that follow.
 * Settings that could not be read are read again at the next request.
 *
 * This is the one file that names the Graph provider. Every handler works with the provider
 * interface (7.6) and knows nothing of Microsoft Graph.
 *
 * Where this differs from the course's repository (D29): there each function file reads
 * `process.env`, creates its clients and holds its logic. Here a function file only builds its
 * handler from `src/` (8.5), so the building is written once, in this file.
 */
import { createCallbackHandler } from './auth/callback';
import { createLoginHandler } from './auth/login';
import { createCronHandler } from './cron/maintenance';
import type { AccountStore } from './db/accounts';
import type { FolderStore } from './db/folders';
import type { MessageStore } from './db/messages';
import type { SyncStateStore } from './db/sync-states';
import type { WebhookDeliveryStore } from './db/webhook-deliveries';
import { frontendOriginOf, readConfig } from './middleware/config';
import type { Config, Env } from './middleware/config';
import { jwtEndpoint } from './middleware/endpoint';
import type { AccountHandler, Routes } from './middleware/endpoint';
import { noSuchRoute, withErrors } from './middleware/error';
import type { Handler } from './middleware/error';
import type { JwtCheck } from './middleware/jwt';
import { consoleLog } from './middleware/log';
import type { Log } from './middleware/log';
import { notFound } from './middleware/not-found';
import { createGraphProvider } from './providers/graph';
import { createReadHandlers } from './read';
import type { ReadHandlers } from './read';
import { isMessagePath } from './read/request';
import { createSendHandler } from './send';
import { createGraphWebhook } from './webhook/graph';

// The paths of the endpoints (section 4). Every function checks the path that it is asked at.
const LOGIN_PATH = '/api/v1/auth/microsoft/login';
const CALLBACK_PATH = '/api/v1/auth/microsoft/callback';
const MESSAGES_PATH = '/api/v1/messages';
const FOLDERS_PATH = '/api/v1/folders';
// The webhook has two: the path that Microsoft calls, which a rewrite leads to the function,
// and the path of the function's own file, where it answers with the same checks (8.5).
const WEBHOOK_PATHS = ['/webhook/graph', '/api/webhook/graph'];
// The path of the cron function's file, which the schedule in `vercel.json` calls (8.5).
const CRON_PATH = '/api/cron/maintenance';

/** Every store of the engine (7.2). */
export interface Stores {
  accounts: AccountStore;
  syncStates: SyncStateStore;
  folders: FolderStore;
  messages: MessageStore;
  deliveries: WebhookDeliveryStore;
}

export interface HandlersOptions {
  /** The variables of the process (8.1). */
  env: Env;
  /**
   * The stores, for the database that the settings name. A function file gives the ones on
   * Supabase, a test the ones in memory (7.2). It is called once, after the settings were read.
   * It makes the stores and sends nothing to the database: it is called before an endpoint has
   * looked at who is asking, and the cron endpoint reads nothing for a wrong secret (4.9).
   */
  stores: (database: Config['database']) => Stores;
  /** What sends the requests to Microsoft. */
  fetch: typeof fetch;
  /** Keeps a function alive until the work that follows its answer has ended (8.5). */
  waitUntil: (work: Promise<unknown>) => void;
  log?: Log;
}

/** One handler for each function file of 8.5. */
export interface Handlers {
  /** `GET /api/v1/auth/microsoft/login` (4.5). */
  login: Handler;
  /** `GET /api/v1/auth/microsoft/callback` (4.1). */
  callback: Handler;
  /** `GET` and `POST /api/v1/messages` (4.2, 4.3). */
  messages: Handler;
  /** `GET` and `PATCH /api/v1/messages/{id}` (4.6, 4.4). */
  message: Handler;
  /** `GET /api/v1/folders` (4.7). */
  folders: Handler;
  /** `POST /webhook/graph` (4.8), and the same at the path of its file, `/api/webhook/graph`. */
  webhook: Handler;
  /** `POST /api/cron/maintenance` (4.9). */
  cron: Handler;
  /** Every path that the contract does not define (3.5). */
  notFound: Handler;
}

/** What the handlers are made of, once the settings are read. */
interface Engine {
  login: Handler;
  callback: Handler;
  webhook: Handler;
  cron: Handler;
  /** What the JWT check of every endpoint with a JWT works with (3.2). */
  jwtCheck: JwtCheck;
  read: ReadHandlers;
  send: AccountHandler;
}

function build(options: HandlersOptions, log: Log): Engine {
  const config = readConfig(options.env);
  const stores = options.stores(config.database);
  const provider = createGraphProvider({
    config: config.microsoft,
    tokenStore: stores.accounts,
    webhookUrl: config.webhookUrl,
    fetch: options.fetch,
  });
  // One unit of work for one request of the UI (3.3): a call to Microsoft is not repeated (3.4).
  const forTheUi = (accountId: string) => provider.mailbox(accountId, { mode: 'interactive' });
  // One unit of work for one account after a delivery or in the daily run (3.3). It is
  // background work: a call to Microsoft is tried up to 3 times (3.4).
  const inTheBackground = (accountId: string) => provider.mailbox(accountId, { mode: 'background' });

  return {
    login: createLoginHandler({
      provider,
      jwtKey: config.jwtKey,
      secureCookie: config.secureCookie,
    }),
    callback: createCallbackHandler({
      ...stores,
      provider,
      jwtKey: config.jwtKey,
      frontendUrl: config.frontendUrl,
      allowedEmails: config.allowedEmails,
      secureCookie: config.secureCookie,
      waitUntil: options.waitUntil,
      log,
    }),
    webhook: createGraphWebhook({
      ...stores,
      mailbox: inTheBackground,
      waitUntil: options.waitUntil,
      log,
    }),
    cron: createCronHandler({
      ...stores,
      mailbox: inTheBackground,
      cronSecret: config.cronSecret,
      log,
    }),
    jwtCheck: { key: config.jwtKey, accounts: stores.accounts },
    read: createReadHandlers({ ...stores, mailbox: forTheUi }),
    send: createSendHandler({ mailbox: forTheUi }),
  };
}

export function createHandlers(options: HandlersOptions): Handlers {
  const log = options.log ?? consoleLog;

  let built: Engine | undefined;
  const engine = (): Engine => {
    built ??= build(options, log);
    return built;
  };

  /**
   * A handler of the engine, behind the error envelope. Broken settings are answered there.
   * The method is looked at first: a method that the contract does not define for the path is
   * answered `404 NOT_FOUND` whatever the settings are, as on every other path (section 4).
   */
  const lazily = (method: string, pick: (engine: Engine) => Handler): Handler =>
    withErrors(async (request) => {
      if (request.method !== method) {
        throw noSuchRoute();
      }
      return pick(engine())(request);
    }, log);

  // The one origin that may call the endpoints with a JWT (3.2). It is read from `FRONTEND_URL`
  // alone, so that the UI can read the answer to a request that fails over another variable.
  const origin = frontendOriginOf(options.env);

  /**
   * An endpoint with a JWT: the preflight, the method, the JWT check, the headers for
   * cross-origin calls and the error envelope are those of every such endpoint (3.2).
   */
  const withJwt = (routes: Routes): Handler =>
    jwtEndpoint(routes, { origin, check: () => engine().jwtCheck, log });

  /**
   * A function that answers at its own paths alone: every other path is no route (section 4),
   * and is answered so before the method, the settings, the JWT or the body is looked at. Where
   * else the platform serves the file of a function has not been tried (8.5): under the name of
   * the file, with the ending of the file, with a slash at the end. With this check it does not
   * matter.
   */
  const at =
    (paths: readonly string[], handler: Handler): Handler =>
    (request) =>
      paths.includes(new URL(request.url).pathname) ? handler(request) : notFound(request);

  /** The logic of one method of an endpoint with a JWT. The JWT check before it has read the settings. */
  const route =
    (pick: (engine: Engine) => AccountHandler): AccountHandler =>
    (request, accountId) =>
      pick(engine())(request, accountId);

  const list = withJwt({
    GET: route((made) => made.read.listMessages),
    POST: route((made) => made.send),
  });
  const oneMessage = withJwt({
    GET: route((made) => made.read.getMessage),
    PATCH: route((made) => made.read.markRead),
  });

  /**
   * The list and a single message have a function file each (8.5). Which of the two a path
   * reaches is the platform's matter, and has not been tried: the file of the list is
   * `index.ts`, and should the platform serve it under that name too, the function of the list
   * is asked at `/api/v1/messages/index`. By section 4 that is the path of a message, the one
   * with the id "index". So both files get this one handler, which answers every path of the
   * messages as the contract has it, and any other path as no route.
   */
  const messages: Handler = (request) => {
    const { pathname } = new URL(request.url);
    if (pathname === MESSAGES_PATH) {
      return list(request);
    }
    return isMessagePath(pathname) ? oneMessage(request) : notFound(request);
  };

  return {
    login: at([LOGIN_PATH], lazily('GET', (made) => made.login)),
    callback: at([CALLBACK_PATH], lazily('GET', (made) => made.callback)),
    messages,
    message: messages,
    folders: at([FOLDERS_PATH], withJwt({ GET: route((made) => made.read.listFolders) })),
    webhook: at(WEBHOOK_PATHS, lazily('POST', (made) => made.webhook)),
    cron: at([CRON_PATH], lazily('POST', (made) => made.cron)),
    notFound,
  };
}
