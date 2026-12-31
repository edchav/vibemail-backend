import type { Server } from 'node:http';
import type { AddressInfo } from 'node:net';
import { join } from 'node:path';

import { start } from '../../scripts/local-server';
import type { Functions } from '../../scripts/local-server';
import {
  CALLBACK_PATH,
  cookieOf,
  fragmentOf,
  jsonOf,
  LOGIN_PATH,
  TEST_FRONTEND_URL,
} from '../helpers/api-world';
import type { CallOptions } from '../helpers/api-world';
import { createFakeGraph } from '../helpers/fake-graph';
import { AUTHORIZE_ENDPOINT, createFakeMicrosoft } from '../helpers/fake-microsoft';
import { createFakeSupabase } from '../helpers/fake-supabase';
import { FUNCTION_FILES } from '../helpers/http-server';
import { ROOT } from '../helpers/repository';
import { addMail, pause, receivedAt } from '../helpers/sync-world';
import { TEST_CLIENT_ID, TEST_CLIENT_SECRET, testEnv } from '../helpers/test-env';

// The function files of `api/` (CONTRACT.md 8.5), as `npm run dev` serves them: loaded into one
// process, behind the local server, and called over HTTP. Every other test hands the handlers
// what they work with. A function file takes it from its process: the variables, `fetch`, the
// stores on Supabase, and the `waitUntil` of Vercel. So these tests fake the process. Behind its
// `fetch` are the faked Microsoft, the faked Graph and the faked database.
//
// What an endpoint answers in every case is tested in `api-http.test.ts`. Here each endpoint is
// asked for what it can only answer when its file has built the right handler from the right parts.

const FOLDERS = '/api/v1/folders';
const MESSAGES = '/api/v1/messages';
const WEBHOOK = '/webhook/graph';
const CRON = '/api/cron/maintenance';

const microsoft = createFakeMicrosoft({ clientId: TEST_CLIENT_ID, clientSecret: TEST_CLIENT_SECRET });
const graph = createFakeGraph(microsoft);
const database = createFakeSupabase();
const env = testEnv({
  SUPABASE_URL: database.settings.url,
  SUPABASE_SERVICE_ROLE_KEY: database.settings.serviceRoleKey,
});

const real = { env: process.env, fetch: globalThis.fetch };
/** Where the package of Vercel looks for the request that a function is serving. Elsewhere it is empty. */
const VERCEL = Symbol.for('@vercel/request-context');
const surroundings = globalThis as unknown as Record<symbol, unknown>;

let functions: Functions;
let servers: Server[] = [];

beforeAll(async () => {
  process.env = env;
  globalThis.fetch = (input, init) => {
    const { origin } = new URL(input instanceof Request ? input.url : input);
    return (origin === database.settings.url ? database : graph).fetch(input, init);
  };
  functions = (await import('../../scripts/dev')).FUNCTIONS;
  // Graph checks the address of the webhook with the engine's own webhook (4.8).
  graph.webhook = functions['api/webhook/graph.ts'];
  servers = await start({ root: ROOT, functions }, 0);
});

afterAll(async () => {
  process.env = real.env;
  globalThis.fetch = real.fetch;
  await Promise.all(
    servers.map((server) => {
      server.closeAllConnections();
      return new Promise((closed) => server.close(closed));
    }),
  );
});

let troubles: jest.SpyInstance[] = [];

beforeEach(() => {
  // The function files write to the log of the engine, which is the console (3.7).
  jest.spyOn(console, 'info').mockImplementation(() => undefined);
  troubles = [
    jest.spyOn(console, 'warn').mockImplementation(() => undefined),
    jest.spyOn(console, 'error').mockImplementation(() => undefined),
  ];
});

afterEach(() => {
  delete surroundings[VERCEL];
  expect(troubles.flatMap((trouble) => trouble.mock.calls)).toEqual([]);
  expect(database.mistakes).toEqual([]);
});

/** The process as Vercel has it. Returns the work that is given to its `waitUntil`, in order. */
function onVercel(): Promise<unknown>[] {
  const given: Promise<unknown>[] = [];
  surroundings[VERCEL] = {
    get: () => ({
      waitUntil: (work: Promise<unknown>) => {
        given.push(work);
      },
    }),
  };
  return given;
}

/** A request over HTTP, as a browser or a tool sends it. A redirect is not followed. */
function ask(method: string, path: string, { jwt, body, headers = {} }: CallOptions = {}): Promise<Response> {
  const { port } = servers[0].address() as AddressInfo;
  return real.fetch(`http://127.0.0.1:${port}${path}`, {
    method,
    redirect: 'manual',
    headers: {
      ...(jwt === undefined ? {} : { Authorization: `Bearer ${jwt}` }),
      ...(body === undefined ? {} : { 'Content-Type': 'application/json' }),
      ...headers,
    },
    body: body === undefined ? undefined : JSON.stringify(body),
  });
}

/** Signs the faked user in through the login route, Microsoft and the callback. Gives the JWT. */
async function signIn(): Promise<string> {
  const started = await ask('GET', LOGIN_PATH);
  const signInUrl = started.headers.get('location') ?? '';
  expect({ status: started.status, page: signInUrl.split('?')[0] }).toEqual({
    status: 302,
    page: AUTHORIZE_ENDPOINT,
  });
  const { code, state } = microsoft.authorize(signInUrl);
  const query = new URLSearchParams({ code, state: state ?? '' }).toString();
  const back = await ask('GET', `${CALLBACK_PATH}?${query}`, { headers: { Cookie: cookieOf(started) } });
  expect(back.status).toBe(302);
  expect(back.headers.get('location')).toMatch(`${TEST_FRONTEND_URL}#token=`);
  return fragmentOf(back).get('token') ?? '';
}

/** The ids of the messages or the folders in an answer. */
async function idsIn(answer: Response): Promise<string[]> {
  const { data } = (await jsonOf(answer)) as { data: Array<{ id: string }> };
  return data.map(({ id }) => id);
}

test('the files ask nobody for anything while they are loaded (4.9, 8.1)', () => {
  expect([microsoft.requests, graph.requests, database.requests]).toEqual([[], [], []]);
});

test.each(FUNCTION_FILES.map(([file]) => file))('%s exports one handler as { fetch }, and nothing beside it', async (file) => {
  const loaded = (await import(join(ROOT, file))) as Record<string, Record<string, unknown>>;

  expect(Object.keys(loaded)).toEqual(['default']);
  expect(Object.keys(loaded.default)).toEqual(['fetch']);
  expect(typeof loaded.default.fetch).toBe('function');
});

test('every endpoint does its work with what its process has, and gives Vercel the work after an answer (4.1 to 4.9)', async () => {
  const given = onVercel();
  const [older, newer] = addMail(graph, 'inbox-id', 2);

  const jwt = await signIn();
  // The catch-up, which follows the answer of the callback (4.1, step 10).
  expect(given).toHaveLength(1);
  await given[0];

  expect(await idsIn(await ask('GET', FOLDERS, { jwt }))).toEqual(['archive-id', 'inbox-id']);
  expect(await idsIn(await ask('GET', MESSAGES, { jwt }))).toEqual([newer, older]);
  expect(await jsonOf(await ask('GET', `${MESSAGES}/${newer}`, { jwt }))).toMatchObject({
    data: { id: newer, isRead: false },
  });

  const marked = await ask('PATCH', `${MESSAGES}/${newer}`, { jwt, body: { isRead: true } });
  expect(marked.status).toBe(200);
  expect(graph.message(newer).isRead).toBe(true);

  const sent = await ask('POST', MESSAGES, {
    jwt,
    body: {
      subject: 'Lunch on Friday?',
      body: { contentType: 'text', content: 'Are you free at 12:30?' },
      toRecipients: [{ address: 'sam@example.com' }],
    },
  });
  expect(sent.status).toBe(202);
  expect(graph.sent.map(({ message }) => message.subject)).toEqual(['Lunch on Friday?']);

  const arrived = graph.addMessage('inbox-id', { id: 'just-arrived', receivedDateTime: receivedAt(50) });
  const delivery = await ask('POST', WEBHOOK, { body: { value: [graph.notification(arrived, 'created')] } });
  expect(delivery.status).toBe(202);
  // What the notification asks for, which follows the answer as well (4.8, step 5).
  expect(given).toHaveLength(2);
  await given[1];
  expect(await idsIn(await ask('GET', MESSAGES, { jwt }))).toEqual([arrived, newer, older]);

  const daily = await ask('POST', CRON, { headers: { Authorization: `Bearer ${env.CRON_SECRET}` } });
  expect(daily.status).toBe(200);
  expect(await jsonOf(daily)).toEqual({ data: { renewed: 1, recreated: 0, failed: 0, skipped: 0 }, meta: {} });

  const nowhere = await ask('GET', '/nowhere');
  expect(nowhere.status).toBe(404);
  expect(await jsonOf(nowhere)).toMatchObject({ error: { code: 'NOT_FOUND' } });
});

// The package of Vercel does nothing with the work outside Vercel, and nobody waits for it. A
// process that goes on running finishes it all the same.
test('on the local server the work after an answer is done with nobody waiting for it (8.5)', async () => {
  await signIn();
  const arrived = graph.addMessage('inbox-id', { id: 'arrived-at-home', receivedDateTime: receivedAt(60) });

  const delivery = await ask('POST', WEBHOOK, { body: { value: [graph.notification(arrived, 'created')] } });

  expect(delivery.status).toBe(202);
  // The message is stored, and nothing of the delivery or of the catch-up is left to do.
  const isDone = (): boolean =>
    database.rows('messages').some(({ id }) => id === arrived) &&
    database.rows('webhook_deliveries').length === 0 &&
    database
      .rows('sync_states')
      .every((row) => row.catch_up_requested_at === null && row.catch_up_started_at === null);
  const last = Date.now() + 5_000;
  while (!isDone()) {
    expect(Date.now()).toBeLessThan(last);
    await pause(5);
  }
});
