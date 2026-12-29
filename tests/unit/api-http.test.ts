import { randomBytes, randomUUID } from 'node:crypto';
import { readdirSync, readFileSync } from 'node:fs';
import { createServer, request as httpRequest } from 'node:http';
import type { AddressInfo } from 'node:net';
import { join } from 'node:path';

import request from 'supertest';

import notFoundFunction from '../../api/not-found';
import type { Handlers } from '../../src/handlers';
import type { Handler } from '../../src/middleware/error';
import {
  addAccount,
  CALLBACK_PATH,
  cookieOf,
  createApiWorld,
  fillMirror,
  LOGIN_PATH,
  signedIn,
  TEST_FRONTEND_URL,
  watched,
} from '../helpers/api-world';
import type { ApiWorld, SignedIn } from '../helpers/api-world';
import { AUTHORIZE_ENDPOINT } from '../helpers/fake-microsoft';
import { graphError } from '../helpers/fake-graph';
import {
  FUNCTION_FILES,
  functionAt,
  patternOf,
  rewrites,
  ROOT,
  serve,
  servedAt,
  vercelJson,
} from '../helpers/http-server';
import { storeTestFolder } from '../helpers/mirror-store-suite';
import { addMail, receivedAt } from '../helpers/sync-world';
import { TEST_FRONTEND_ORIGIN } from '../helpers/test-env';
import type { TestEnv } from '../helpers/test-env';

// The engine over HTTP, at the paths the contract gives its functions (CONTRACT.md 8.5). The
// handlers are the ones the function files export. They stand behind a local server that routes
// as Vercel's documentation says Vercel does, with the rewrites of the repository's
// `vercel.json`, and supertest calls them. What every endpoint has to do alike is tested here:
// the routes (section 4), the JWT (3.2), the headers for cross-origin calls (C-7), the error
// envelope (C-1), and the answer to settings that cannot be read (8.1).

const ID = 'the-lunch';
const MESSAGES = '/api/v1/messages';
const ONE_MESSAGE = `${MESSAGES}/${ID}`;
const FOLDERS = '/api/v1/folders';
const WEBHOOK = '/webhook/graph';
const CRON = '/api/cron/maintenance';
const DAY_S = 24 * 60 * 60;

// The request body of the example in 4.3.
const LUNCH = {
  subject: 'Lunch on Friday?',
  body: { contentType: 'text', content: 'Are you free at 12:30?' },
  toRecipients: [{ address: 'sam@example.com', name: 'Sam Rivera' }],
  ccRecipients: [],
  bccRecipients: [],
};

type Method = 'get' | 'post' | 'put' | 'patch' | 'delete' | 'options' | 'head';

interface Sent {
  jwt?: string;
  /** The whole `Authorization` header, for a request whose header is not a Bearer token. */
  authorization?: string;
  /** Sent as JSON. */
  body?: object;
  headers?: Record<string, string>;
}

/** What supertest read of an answer. */
interface Answer {
  status: number;
  headers: Record<string, string | string[] | undefined>;
  text: string | undefined;
  body: unknown;
}

async function call(world: ApiWorld, method: Method, path: string, sent: Sent = {}): Promise<Answer> {
  let test = request(serve(world.handlers))[method](path);
  const authorization = sent.jwt === undefined ? sent.authorization : `Bearer ${sent.jwt}`;
  if (authorization !== undefined) {
    test = test.set('Authorization', authorization);
  }
  for (const [name, value] of Object.entries(sent.headers ?? {})) {
    test = test.set(name, value);
  }
  if (sent.body !== undefined) {
    test = test.send(sent.body);
  }
  const response = await test;
  return {
    status: response.status,
    headers: response.headers as Answer['headers'],
    text: response.text as string | undefined,
    body: response.body as unknown,
  };
}

interface Failure {
  error: { code: string; message: string; details: unknown[] };
}

/** The code of an error answer, or null for an answer that is none. */
const codeOf = (answer: Answer): string | null => (answer.body as Partial<Failure>).error?.code ?? null;

/** An error as the contract shapes it (3.1, C-1): the envelope, and nothing beside it. */
function expectFailure(answer: Answer, status: number, code: string): Failure['error'] {
  expect({ status: answer.status, code: codeOf(answer) }).toEqual({ status, code });
  expect(answer.headers['content-type']).toBe('application/json; charset=utf-8');
  const body = answer.body as Failure;
  expect(Object.keys(body)).toEqual(['error']);
  expect(Object.keys(body.error).sort()).toEqual(['code', 'details', 'message']);
  expect(typeof body.error.message).toBe('string');
  expect(body.error.message).not.toBe('');
  expect(Array.isArray(body.error.details)).toBe(true);
  return body.error;
}

// What an answer of an endpoint with a JWT says to a browser (3.2).
const CORS: Record<string, string | undefined> = {
  'access-control-allow-origin': TEST_FRONTEND_ORIGIN,
  'access-control-allow-methods': 'GET, POST, PATCH',
  'access-control-allow-headers': 'Authorization, Content-Type',
  'access-control-expose-headers': 'Retry-After',
  // No credentials: the JWT travels in a header that the UI sets itself.
  'access-control-allow-credentials': undefined,
};

const corsOf = (answer: Answer): Record<string, string | string[] | undefined> =>
  Object.fromEntries(Object.keys(CORS).map((name) => [name, answer.headers[name]]));

const NO_CORS = Object.fromEntries(Object.keys(CORS).map((name) => [name, undefined]));

/** A JWT that says it needs no signature. */
function unsigned(accountId: string): string {
  const now = Math.floor(Date.now() / 1000);
  const part = (value: object): string => Buffer.from(JSON.stringify(value)).toString('base64url');
  return `${part({ alg: 'none', typ: 'JWT' })}.${part({
    sub: accountId,
    aud: 'vibemail-api',
    iat: now,
    exp: now + DAY_S,
  })}.`;
}

/** Every method and path with a JWT (section 4), with a body where it has one, and its success. */
const JWT_ENDPOINTS: Array<[name: string, method: Method, path: string, body: object | undefined, ok: number]> = [
  ['GET /api/v1/messages', 'get', MESSAGES, undefined, 200],
  ['POST /api/v1/messages', 'post', MESSAGES, LUNCH, 202],
  ['GET /api/v1/messages/{id}', 'get', ONE_MESSAGE, undefined, 200],
  ['PATCH /api/v1/messages/{id}', 'patch', ONE_MESSAGE, { isRead: true }, 200],
  ['GET /api/v1/folders', 'get', FOLDERS, undefined, 200],
];

/** A signed-in account whose Inbox holds one unread message. */
const withTheLunch = (options: Parameters<typeof signedIn>[0] = {}): Promise<SignedIn> =>
  signedIn(options, ({ graph }) => {
    graph.addMessage('inbox-id', { id: ID, subject: 'Lunch on Friday?', isRead: false });
  });

function filesBelow(folder: string): string[] {
  return readdirSync(join(ROOT, folder), { withFileTypes: true }).flatMap((entry) =>
    entry.isDirectory() ? filesBelow(`${folder}/${entry.name}`) : [`${folder}/${entry.name}`],
  );
}

describe('the files of 8.5', () => {
  // The course's prompt asks for a `crons` array. The contract has a schedule of Vercel
  // Schedules in its place, and this comparison allows no key beside the ones it names.
  test('vercel.json is the one of the contract, in its final form', () => {
    expect(vercelJson()).toEqual({
      $schema: 'https://openapi.vercel.sh/vercel.json',
      framework: null,
      // The install command is named, as in the course's file. An empty value would skip the
      // installation (D32).
      installCommand: 'npm install',
      // No build script runs, and nothing but `public/` is served as a file (D31).
      buildCommand: '',
      outputDirectory: 'public',
      // A push deploys nothing, not even a push to `main` (A17).
      git: { deploymentEnabled: false },
      rewrites: [
        { source: '/webhook/graph', destination: '/api/webhook/graph' },
        { source: '/api/v1/messages/:id', destination: '/api/v1/messages/item' },
        { source: '/(.*)', destination: '/api/not-found' },
      ],
      // The daily run, at 03:00 UTC. The schedule keeps its name: a new name resets its history.
      schedules: {
        maintenance: { schedule: '0 3 * * *', path: '/api/cron/maintenance' },
      },
    });
  });

  // A schedule that names no method calls its path with POST, which is the one method of the
  // cron endpoint (4.9). The path is the one of the function's own file: no rewrite leads there.
  test('the schedule calls the cron function at the path of its file', () => {
    const { maintenance } = vercelJson().schedules as Record<string, Record<string, unknown>>;

    expect(maintenance.requestMethod).toBeUndefined();
    expect(servedAt('api/cron/maintenance.ts')).toEqual([maintenance.path]);
    expect(functionAt(String(maintenance.path))).toBe('cron');
  });

  test('every rewrite leads to a function of the table', () => {
    const served = FUNCTION_FILES.flatMap(([file]) => servedAt(file));

    expect(rewrites().map((rewrite) => rewrite.destination).filter((path) => !served.includes(path))).toEqual([]);
  });

  test('the last rewrite takes every path that nothing else takes', () => {
    const last = rewrites()[rewrites().length - 1];

    expect(last).toEqual({ source: '/(.*)', destination: '/api/not-found' });
    for (const path of ['/', '/a', '/a/b/c', '/api/v1/messages/a/b', '/package.json']) {
      expect(functionAt(path)).toBe('notFound');
    }
  });

  test('the files of api/ are files of the table, and none has a parameter in its name', () => {
    const files = filesBelow('api');

    expect(files).toContain('api/not-found.ts');
    expect(files.filter((file) => !FUNCTION_FILES.some(([known]) => known === file))).toEqual([]);
    // Vercel matches such a file only after the rewrites, and the last one would take its requests.
    expect(files.filter((file) => /[[\]]/.test(file))).toEqual([]);
  });

  // The test server gives a path to a handler by the table, whether the file of the function
  // is written or not. Seven files are not: each gives its handler the stores on Supabase and
  // `waitUntil`, and they wait for both (7.2). A store in memory never goes behind a function
  // file. The day one of the seven is written, this list has to say so.
  test('the files of the table are in api/, but for the seven that wait for the stores', () => {
    const files = filesBelow('api');

    expect(FUNCTION_FILES.map(([file]) => file).filter((file) => !files.includes(file))).toEqual([
      'api/v1/auth/microsoft/login.ts',
      'api/v1/auth/microsoft/callback.ts',
      'api/v1/messages/index.ts',
      'api/v1/messages/item.ts',
      'api/v1/folders.ts',
      'api/webhook/graph.ts',
      'api/cron/maintenance.ts',
    ]);
  });

  test('api/not-found.ts exports its handler in the form of a function file', async () => {
    expect(Object.keys(notFoundFunction)).toEqual(['fetch']);

    const response = await notFoundFunction.fetch(new Request('https://engine.example.com/nowhere'));

    expect(response.status).toBe(404);
    expect(await response.json()).toEqual({
      error: { code: 'NOT_FOUND', message: 'No such route.', details: [] },
    });
  });

  test('public/ holds one file, which keeps search engines out', async () => {
    expect(readdirSync(join(ROOT, 'public'))).toEqual(['robots.txt']);

    const answer = await call(createApiWorld(), 'get', '/robots.txt');

    expect(answer.status).toBe(200);
    expect((answer.text ?? '').split(/\r?\n/).filter((line) => line !== '')).toEqual([
      'User-agent: *',
      'Disallow: /',
    ]);
  });

  test('the test server reads the sources of the rewrites as Vercel documents them', () => {
    expect(patternOf('/api/v1/messages/:id').test('/api/v1/messages/abc')).toBe(true);
    expect(patternOf('/api/v1/messages/:id').test('/api/v1/messages/a%2Fb')).toBe(true);
    expect(patternOf('/api/v1/messages/:id').test('/api/v1/messages/')).toBe(false);
    expect(patternOf('/api/v1/messages/:id').test('/api/v1/messages/abc/def')).toBe(false);
    expect(patternOf('/api/v1/messages/:id').test('/API/v1/messages/abc')).toBe(false);
    expect(patternOf('/webhook/graph').test('/webhook/graph')).toBe(true);
    expect(patternOf('/webhook/graph').test('/webhook/graphs')).toBe(false);
    expect(patternOf('/a.b').test('/aXb')).toBe(false);
    expect(() => patternOf('/docs/:path*')).toThrow('cannot read the source');
  });
});

// The handlers hand their work to the provider's interface and hold nothing of Graph (7.6): the
// provider is the only code that knows Microsoft's packages and the hosts that it asks. One
// file builds the provider, the composition. The reader of the settings takes from it the type
// of the settings that it wants, and nothing that runs.
describe('only the provider knows Microsoft (7.6)', () => {
  const OUTSIDE = [...filesBelow('src'), ...filesBelow('api')]
    .filter((file) => !file.startsWith('src/providers/'))
    .sort();
  const textOf = (file: string): string => readFileSync(join(ROOT, file), 'utf8');
  /** The modules that a file names: in an import, in an export, or in a call of `import` or `require`. */
  const namedIn = (file: string): string[] =>
    [
      ...textOf(file).matchAll(
        /\b(?:from|import)\s+['"]([^'"]+)['"]|\b(?:import|require)\s*\(\s*['"]([^'"]+)['"]/g,
      ),
    ].map((found) => found[1] ?? found[2]);

  test('the scan reads the files of the engine, the handlers among them', () => {
    expect(OUTSIDE).toEqual(
      expect.arrayContaining([
        'api/not-found.ts',
        'src/auth/callback.ts',
        'src/auth/login.ts',
        'src/handlers.ts',
        'src/read/index.ts',
        'src/send/index.ts',
        'src/webhook/graph.ts',
      ]),
    );
    expect(namedIn('src/handlers.ts')).toContain('./providers/graph');
  });

  test('no file outside the provider imports a package of Microsoft', () => {
    const importing = OUTSIDE.filter((file) => namedIn(file).some((name) => /^@(azure|microsoft)\//.test(name)));

    expect(importing).toEqual([]);
  });

  test('no file outside the provider names a host that the provider asks', () => {
    const naming = OUTSIDE.filter((file) => /graph\.microsoft\.com|login\.microsoftonline\.com/.test(textOf(file)));

    expect(naming).toEqual([]);
  });

  test('the composition alone imports the Graph provider, and the reader of the settings a type of it', () => {
    const importing = OUTSIDE.flatMap((file) =>
      namedIn(file)
        .filter((name) => /(^|\/)providers\/graph(\/|$)/.test(name))
        .map((name) => `${file} imports ${name}`),
    );

    expect(importing).toEqual([
      'src/handlers.ts imports ./providers/graph',
      'src/middleware/config.ts imports ../providers/graph/auth',
    ]);
    expect(textOf('src/middleware/config.ts')).toContain(
      "import type { GraphAuthConfig } from '../providers/graph/auth';",
    );
  });
});

describe('the engine over HTTP, from the sign-in on (4.1 to 4.8)', () => {
  test('a user signs in, reads the mirror, marks a message read, sends one, and gets a new one', async () => {
    const world = createApiWorld();
    const inbox = addMail(world.graph, 'inbox-id', 3);
    addMail(world.graph, 'archive-id', 1);
    const [oldest, middle, newest] = inbox;

    // 4.5: the login route sends the browser to Microsoft, with the cookie of this attempt.
    const started = await call(world, 'get', LOGIN_PATH);
    expect(started.status).toBe(302);
    const signInUrl = String(started.headers.location);
    expect(signInUrl.startsWith(`${AUTHORIZE_ENDPOINT}?`)).toBe(true);
    const cookie = (started.headers['set-cookie'] as string[])[0].split(';')[0];
    expect(cookie.startsWith('vm_oauth=')).toBe(true);

    // 4.1: Microsoft sends the browser back, and the callback sends it on to the UI with a JWT.
    const { code, state } = world.microsoft.authorize(signInUrl);
    const query = new URLSearchParams({ code, state: state ?? '' }).toString();
    const back = await call(world, 'get', `${CALLBACK_PATH}?${query}`, { headers: { Cookie: cookie } });
    expect(back.status).toBe(302);
    const address = String(back.headers.location);
    expect(address.startsWith(`${TEST_FRONTEND_URL}#token=`)).toBe(true);
    const jwt = address.slice(`${TEST_FRONTEND_URL}#token=`.length);
    await world.settled();

    // 4.7: the folders.
    const folders = await call(world, 'get', FOLDERS, { jwt });
    expect(folders.status).toBe(200);
    expect((folders.body as { data: Array<{ id: string }> }).data.map((folder) => folder.id)).toEqual([
      'archive-id',
      'inbox-id',
    ]);

    // 4.2: the list of one folder, page after page.
    interface Page {
      data: Array<{ id: string; isRead: boolean }>;
      meta: { pageSize: number; nextCursor: string | null };
    }
    const first = await call(world, 'get', `${MESSAGES}?folderId=inbox-id&pageSize=2`, { jwt });
    expect(first.status).toBe(200);
    const firstPage = first.body as Page;
    expect(firstPage.data.map((message) => message.id)).toEqual([newest, middle]);
    const cursor = encodeURIComponent(firstPage.meta.nextCursor ?? '');
    const second = await call(world, 'get', `${MESSAGES}?folderId=inbox-id&pageSize=2&cursor=${cursor}`, { jwt });
    expect((second.body as Page).data.map((message) => message.id)).toEqual([oldest]);
    expect((second.body as Page).meta).toEqual({ pageSize: 2, nextCursor: null });

    // 4.6: one message, with its body.
    const one = await call(world, 'get', `${MESSAGES}/${newest}`, { jwt });
    expect(one.status).toBe(200);
    expect(one.body).toMatchObject({ data: { id: newest, isRead: false, body: { contentType: 'html' } }, meta: {} });

    // 4.4: mark it read, in Outlook and in the mirror.
    const marked = await call(world, 'patch', `${MESSAGES}/${newest}`, { jwt, body: { isRead: true } });
    expect(marked.status).toBe(200);
    expect(marked.body).toMatchObject({ data: { id: newest, isRead: true }, meta: {} });
    expect(world.graph.message(newest).isRead).toBe(true);

    // 4.3: send a message.
    const sent = await call(world, 'post', MESSAGES, { jwt, body: LUNCH });
    expect(sent.status).toBe(202);
    const sendMail = world.graph.requests.filter((asked) => asked.path === '/v1.0/me/sendMail');
    expect(sendMail).toHaveLength(1);
    expect(sendMail[0].body).toMatchObject({ message: { subject: 'Lunch on Friday?' }, saveToSentItems: true });

    // 4.8: Microsoft reports a new message, and the mirror has it once the work has ended.
    const arrived = world.graph.addMessage('inbox-id', { id: 'just-arrived', receivedDateTime: receivedAt(50) });
    const delivery = await call(world, 'post', WEBHOOK, {
      body: { value: [world.graph.notification(arrived, 'created')] },
    });
    expect(delivery.status).toBe(202);
    await world.settled();
    const after = await call(world, 'get', `${MESSAGES}?pageSize=1`, { jwt });
    expect((after.body as Page).data.map((message) => message.id)).toEqual(['just-arrived']);

    // Nothing went wrong on the way.
    expect(world.logged).toEqual([]);
  });
});

describe('after a rewrite a function sees the path and the query that were sent (8.5)', () => {
  test('the function of one message reads the id from the path', async () => {
    const id = 'AQMkAD-with_a=sign and a space';
    const { world, jwt } = await signedIn({}, ({ graph }) => {
      graph.addMessage('inbox-id', { id });
    });

    const answer = await call(world, 'get', `${MESSAGES}/${encodeURIComponent(id)}?id=another&fields=subject`, { jwt });

    expect(answer.status).toBe(200);
    expect(answer.body).toMatchObject({ data: { id } });
  });

  test('the webhook reads the validationToken from the query, and answers the handshake (4.8)', async () => {
    const world = createApiWorld();

    const answer = await call(world, 'post', `${WEBHOOK}?validationToken=${encodeURIComponent('a token & more')}`);

    expect(answer.status).toBe(200);
    expect(String(answer.headers['content-type'])).toMatch(/^text\/plain/);
    expect(answer.text).toBe('a token & more');
  });

  test('the two functions behind a rewrite answer at their own paths as well, with the same checks', async () => {
    const { world, jwt } = await withTheLunch();

    const handshake = await call(world, 'post', '/api/webhook/graph?validationToken=hello');
    const withoutJwt = await call(world, 'get', `${MESSAGES}/item`);
    const withJwt = await call(world, 'get', `${MESSAGES}/item`, { jwt });

    expect(handshake.status).toBe(200);
    expect(handshake.text).toBe('hello');
    expectFailure(withoutJwt, 401, 'UNAUTHENTICATED');
    // There it is the function of the message whose id is "item".
    expectFailure(withJwt, 404, 'MESSAGE_NOT_FOUND');
  });
});

// The test server reads the path of a request once: it routes by the path that the function is
// handed. A test therefore never shows a function at a path that the server took for another
// one. What Vercel does with the paths below has not been tried (8.5).
describe('the test server routes by the path that the function is handed (8.5)', () => {
  /** A handler that tells which function was asked, and what it was handed. */
  const telling =
    (name: string): Handler =>
    async (asked) => {
      const { pathname, search } = new URL(asked.url);
      return Response.json({ name, pathname, search });
    };
  const TELLING: Handlers = {
    login: telling('login'),
    callback: telling('callback'),
    messages: telling('messages'),
    message: telling('message'),
    folders: telling('folders'),
    webhook: telling('webhook'),
    cron: telling('cron'),
    notFound: telling('notFound'),
  };

  test.each<[string, string, string]>([
    [FOLDERS, 'folders', FOLDERS],
    [WEBHOOK, 'webhook', WEBHOOK],
    ['/api/webhook/graph', 'webhook', '/api/webhook/graph'],
    [ONE_MESSAGE, 'message', ONE_MESSAGE],
    [CRON, 'cron', CRON],
    // Two slashes at the start are a part of the path. What follows them is no host.
    [`//x${FOLDERS}`, 'notFound', `//x${FOLDERS}`],
    [`//x${WEBHOOK}`, 'notFound', `//x${WEBHOOK}`],
    [`//localhost${MESSAGES}`, 'notFound', `//localhost${MESSAGES}`],
    // A segment of one or two dots is resolved, as a web-standard `Request` resolves it.
    [`/x/..${FOLDERS}`, 'folders', FOLDERS],
    [`/x/%2e%2e${WEBHOOK}`, 'webhook', WEBHOOK],
    ['/api/./v1/folders', 'folders', FOLDERS],
    [`${FOLDERS}/..`, 'notFound', '/api/v1/'],
    // The path is taken to the letter: a slash more, an escaped letter, another case or a slash
    // at the end makes another path.
    [`/${FOLDERS}`, 'notFound', `/${FOLDERS}`],
    [`/${WEBHOOK}`, 'notFound', `/${WEBHOOK}`],
    ['/api/v1/folder%73', 'notFound', '/api/v1/folder%73'],
    [FOLDERS.toUpperCase(), 'notFound', FOLDERS.toUpperCase()],
    [`${FOLDERS}/`, 'notFound', `${FOLDERS}/`],
    // An escaped slash is no slash: an id that holds one is one segment of the path (3.1).
    [`${MESSAGES}/a%2Fb`, 'message', `${MESSAGES}/a%2Fb`],
  ])('%s goes to the function of %s, which is handed %s', async (sent, name, handed) => {
    const answer = await request(serve(TELLING)).get(`${sent}?a=1`);

    expect(answer.body).toEqual({ name, pathname: handed, search: '?a=1' });
  });

  // The Host header of the caller is no part of the path. Whatever it holds, the server and the
  // function read the path that was sent.
  test.each<[string, string, string, string]>([
    ['', FOLDERS, 'folders', FOLDERS],
    ['', `//x${WEBHOOK}`, 'notFound', `//x${WEBHOOK}`],
    ['engine.example.com', WEBHOOK, 'webhook', WEBHOOK],
    ['x/api/v1', '/folders', 'notFound', '/folders'],
    ['x#', WEBHOOK, 'webhook', WEBHOOK],
    ['x?', WEBHOOK, 'webhook', WEBHOOK],
    ['a@b', WEBHOOK, 'webhook', WEBHOOK],
  ])('with the Host header "%s", %s goes to the function of %s, which is handed %s', async (host, sent, name, handed) => {
    const answer = await request(serve(TELLING)).get(`${sent}?a=1`).set('Host', host);

    expect(answer.body).toEqual({ name, pathname: handed, search: '?a=1' });
  });

  test('the host that the caller named stays a header, and the address has a host of its own', async () => {
    const hearing: Handlers = {
      ...TELLING,
      folders: async (asked) => Response.json({ header: asked.headers.get('host'), address: new URL(asked.url).host }),
    };

    const answer = await request(serve(hearing)).get(FOLDERS).set('Host', 'engine.example.com');

    expect(answer.body).toEqual({ header: 'engine.example.com', address: 'localhost' });
  });

  /** A request by Node's own client, which sends a request target as it is written here. */
  const sentAsWritten = async (target: (port: number) => string): Promise<{ status: number; text: string }> => {
    const server = createServer(serve(TELLING));
    await new Promise<void>((listening) => {
      server.listen(0, '127.0.0.1', listening);
    });
    try {
      const { port } = server.address() as AddressInfo;
      return await new Promise((resolve, reject) => {
        const asking = httpRequest(
          { host: '127.0.0.1', port, method: 'GET', path: target(port), agent: false },
          (response) => {
            const chunks: Buffer[] = [];
            response.on('data', (chunk: Buffer) => chunks.push(chunk));
            response.on('end', () => {
              resolve({ status: response.statusCode ?? 0, text: Buffer.concat(chunks).toString('utf8') });
            });
          },
        );
        asking.on('error', reject);
        asking.end();
      });
    } finally {
      await new Promise<void>((closed) => {
        server.close(() => closed());
      });
    }
  };

  test('a backslash is a slash to a `Request`, for the server and for the function alike', async () => {
    const answer = await sentAsWritten(() => '/webhook\\graph?a=1');

    expect(JSON.parse(answer.text)).toEqual({ name: 'webhook', pathname: WEBHOOK, search: '?a=1' });
  });

  test('a request target that is no path is answered by the server itself, and no function is asked', async () => {
    // supertest sends a path. Node's client can send a whole address in its place, as a proxy
    // is sent one.
    const answer = await sentAsWritten((port) => `http://127.0.0.1:${port}${WEBHOOK}?a=1`);

    expect(answer).toEqual({
      status: 400,
      text: 'The test server takes a request target that starts with a slash.',
    });
  });
});

describe('a function answers at the paths of the contract alone', () => {
  // Where else the platform serves the file of a function has not been tried (8.5): under the
  // name of the file, with the ending of the file, with a slash at the end. Wherever that is,
  // a path that is none of the contract gets the answer of every such path, before anything
  // else is looked at: the method, the JWT, the body.
  let signed: SignedIn;
  beforeAll(async () => {
    signed = await withTheLunch();
  });

  const NO_ROUTE = { error: { code: 'NOT_FOUND', message: 'No such route.', details: [] } };

  // Every path of the contract (section 4, 8.5). No function answers at the path of another.
  const EVERY_PATH = [LOGIN_PATH, CALLBACK_PATH, MESSAGES, ONE_MESSAGE, FOLDERS, WEBHOOK, '/api/webhook/graph', CRON];

  const ALONE: Array<['login' | 'callback' | 'folders', string]> = [
    ['login', LOGIN_PATH],
    ['callback', CALLBACK_PATH],
    ['folders', FOLDERS],
  ];

  describe.each(ALONE)('the function of %s', (name, path) => {
    const elsewhere = [
      `${path}/`,
      `${path}.ts`,
      `${path}.js`,
      `${path}/index`,
      `${path}/index.ts`,
      `${path}s`,
      path.toUpperCase(),
      `/x${path}`,
      '/',
      // The path to the letter: two slashes are not one, and an escape is not the character that
      // it stands for. An escape that cannot be read is no route either.
      `/${path}`,
      path.replace('/v1/', '/v1//'),
      path.replace(/\/([^/]+)$/, '%2F$1'),
      `${path.slice(0, -1)}%${path.charCodeAt(path.length - 1).toString(16)}`,
      '/%zz',
      // The path of another function.
      ...EVERY_PATH.filter((other) => other !== path),
    ];

    test.each(elsewhere)('at %s it answers 404 NOT_FOUND, whatever the method', async (other) => {
      const stored = signed.world.stored();
      const sentToGraph = signed.world.graph.requests.length;

      for (const method of ['GET', 'POST', 'PATCH', 'OPTIONS']) {
        const response = await signed.world.call(signed.world.handlers[name], method, `${other}?code=a&state=b`, {
          jwt: signed.jwt,
        });

        expect([method, response.status]).toEqual([method, 404]);
        expect(await response.json()).toEqual({
          error: { code: 'NOT_FOUND', message: 'No such route.', details: [] },
        });
        expect(response.headers.get('access-control-allow-origin')).toBeNull();
        expect(response.headers.get('set-cookie')).toBeNull();
        expect(response.headers.get('location')).toBeNull();
      }
      expect(signed.world.stored()).toBe(stored);
      expect(signed.world.graph.requests).toHaveLength(sentToGraph);
    });

    test('at its own path it answers, with a query or without one', async () => {
      const plain = await signed.world.call(signed.world.handlers[name], 'GET', path, { jwt: signed.jwt });
      const asked = await signed.world.call(signed.world.handlers[name], 'GET', `${path}?x=1`, { jwt: signed.jwt });

      expect(plain.status).not.toBe(404);
      expect(asked.status).not.toBe(404);
    });
  });

  // The webhook has two paths (8.5): the one that Microsoft calls, which a rewrite leads to the
  // function, and the path of the function's own file. At any other path it is no route
  // either, and says so before it looks at a validationToken, at a delivery or at the settings.
  describe('the function of the webhook', () => {
    const OWN = [WEBHOOK, '/api/webhook/graph'];
    const elsewhere = [
      `${WEBHOOK}/`,
      '/api/webhook/graph/',
      '/api/webhook/graph.ts',
      '/api/webhook/graph.js',
      '/api/webhook/graph/index',
      `${WEBHOOK}s`,
      WEBHOOK.toUpperCase(),
      `/x${WEBHOOK}`,
      `//x${WEBHOOK}`,
      '/webhook',
      '/api/webhook',
      '/',
      // The path to the letter: two slashes are not one, and an escape is not the character that
      // it stands for. An escape that cannot be read is no route either.
      `/${WEBHOOK}`,
      '/webhook//graph',
      '//api/webhook/graph',
      '/webhook%2Fgraph',
      '/api%2Fwebhook%2Fgraph',
      '/%77ebhook/graph',
      '/%zz',
      // The webhook is not under the base path of the client's endpoints.
      '/api/v1/webhook/graph',
      // The path of another function.
      ...EVERY_PATH.filter((other) => !OWN.includes(other)),
    ];

    test.each(OWN)('at %s it answers the handshake and takes a delivery (4.8)', async (path) => {
      const { world, jwt } = await signedIn();
      const arrived = world.graph.addMessage('inbox-id', { id: 'just-arrived' });

      const handshake = await world.call(world.handlers.webhook, 'POST', `${path}?validationToken=abc`);
      const delivery = await world.call(world.handlers.webhook, 'POST', path, {
        body: { value: [world.graph.notification(arrived, 'created')] },
      });
      await world.settled();

      expect([handshake.status, await handshake.text()]).toEqual([200, 'abc']);
      expect(delivery.status).toBe(202);
      // The delivery was worked on: the mirror holds the message that it named.
      const read = await world.call(world.handlers.message, 'GET', `${MESSAGES}/just-arrived`, { jwt });
      expect(read.status).toBe(200);
    });

    test.each(elsewhere)('at %s it answers 404 NOT_FOUND, to a handshake and to a delivery', async (other) => {
      const stored = signed.world.stored();
      const sentToGraph = signed.world.graph.requests.length;
      const handedOver = signed.world.handedOver.length;
      const logged = signed.world.logged.length;
      const delivery = { value: [signed.world.graph.notification(ID, 'updated')] };

      const answers = [
        await signed.world.call(signed.world.handlers.webhook, 'POST', `${other}?validationToken=abc`),
        await signed.world.call(signed.world.handlers.webhook, 'POST', other, { body: delivery }),
        await signed.world.call(signed.world.handlers.webhook, 'GET', `${other}?validationToken=abc`),
        await signed.world.call(signed.world.handlers.webhook, 'OPTIONS', other),
      ];

      for (const response of answers) {
        expect(response.status).toBe(404);
        expect(await response.json()).toEqual(NO_ROUTE);
        expect(response.headers.get('access-control-allow-origin')).toBeNull();
      }
      // No delivery was noted, nothing was handed to waitUntil, and Graph was not asked.
      expect(signed.world.stored()).toBe(stored);
      expect(signed.world.handedOver).toHaveLength(handedOver);
      expect(signed.world.graph.requests).toHaveLength(sentToGraph);
      expect(signed.world.logged).toHaveLength(logged);
    });

    test('at another path it answers so while a setting cannot be read (8.1)', async () => {
      const world = createApiWorld({ env: { ENCRYPTION_KEY: undefined } });

      const response = await world.call(world.handlers.webhook, 'POST', '/api/webhook/graph.ts?validationToken=abc');

      expect([response.status, await response.json()]).toEqual([404, NO_ROUTE]);
      expect(world.logged).toEqual([]);
    });
  });

  // The cron endpoint has one path, the one of its file (4.9). At any other path it is no route
  // either, and says so before it looks at the secret or at the settings: no daily run is done
  // for a call that came in somewhere else.
  describe('the function of the cron endpoint', () => {
    const elsewhere = [
      `${CRON}/`,
      `${CRON}.ts`,
      `${CRON}.js`,
      `${CRON}/index`,
      `${CRON}s`,
      CRON.toUpperCase(),
      `/x${CRON}`,
      `//x${CRON}`,
      '/api/cron',
      '/cron/maintenance',
      '/',
      // The path to the letter: two slashes are not one, and an escape is not the character that
      // it stands for. An escape that cannot be read is no route either.
      `/${CRON}`,
      '/api/cron//maintenance',
      '/api/cron%2Fmaintenance',
      '/api/cron/%6daintenance',
      '/%zz',
      // The cron endpoint is not under the base path of the client's endpoints.
      '/api/v1/cron/maintenance',
      // The path of the course's prompt, and the one of the course's repository.
      '/api/cron/renew-subscriptions',
      '/api/cron/renew-watch',
      // The path of another function.
      ...EVERY_PATH.filter((other) => other !== CRON),
    ];
    const withSecret = (world: ApiWorld): { headers: Record<string, string> } => ({
      headers: { authorization: `Bearer ${world.env.CRON_SECRET}` },
    });

    test('at its own path it does the daily run, with a query or without one (4.9)', async () => {
      const { world } = await signedIn();
      const sentToGraph = world.graph.requests.length;

      const plain = await world.call(world.handlers.cron, 'POST', CRON, withSecret(world));
      const asked = await world.call(world.handlers.cron, 'POST', `${CRON}?x=1`, withSecret(world));

      for (const response of [plain, asked]) {
        expect(response.status).toBe(200);
        expect(await response.json()).toEqual({
          data: { renewed: 1, recreated: 0, failed: 0, skipped: 0 },
          meta: {},
        });
      }
      // Each of the two runs has renewed the subscription of the account.
      expect(
        world.graph.requests
          .slice(sentToGraph)
          .filter((sent) => sent.method === 'PATCH' && sent.path.startsWith('/v1.0/subscriptions/')),
      ).toHaveLength(2);
    });

    test.each(elsewhere)('at %s it answers 404 NOT_FOUND, with the secret or without it', async (other) => {
      const stored = signed.world.stored();
      const sentToGraph = signed.world.graph.requests.length;
      const logged = signed.world.logged.length;

      const answers = [
        await signed.world.call(signed.world.handlers.cron, 'POST', other, withSecret(signed.world)),
        await signed.world.call(signed.world.handlers.cron, 'POST', other),
        await signed.world.call(signed.world.handlers.cron, 'GET', other, withSecret(signed.world)),
        await signed.world.call(signed.world.handlers.cron, 'OPTIONS', other),
      ];

      for (const response of answers) {
        expect(response.status).toBe(404);
        expect(await response.json()).toEqual(NO_ROUTE);
        expect(response.headers.get('access-control-allow-origin')).toBeNull();
      }
      // No run was done: nothing was written, Graph was not asked, and no line was logged.
      expect(signed.world.stored()).toBe(stored);
      expect(signed.world.graph.requests).toHaveLength(sentToGraph);
      expect(signed.world.logged).toHaveLength(logged);
    });

    test('at another path it asks nothing of a store, with the secret or without it', async () => {
      const asked: string[] = [];
      const world = createApiWorld({ stores: watched(asked) });

      const answers = [
        await world.call(world.handlers.cron, 'POST', `${CRON}.ts`, withSecret(world)),
        await world.call(world.handlers.cron, 'POST', `${CRON}/`),
      ];

      for (const response of answers) {
        expect([response.status, await response.json()]).toEqual([404, NO_ROUTE]);
      }
      // The path is looked at first: no store was made, and none was read.
      expect(asked).toEqual([]);
      expect(world.storesAskedFor()).toBe(0);
    });

    test('at another path it answers so while a setting cannot be read (8.1)', async () => {
      const world = createApiWorld({ env: { CRON_SECRET: undefined } });

      const response = await world.call(world.handlers.cron, 'POST', `${CRON}.ts`);

      expect([response.status, await response.json()]).toEqual([404, NO_ROUTE]);
      expect(world.logged).toEqual([]);
    });
  });

  // The list and a single message have a function file each (8.5), and which of the two a path
  // reaches is the platform's matter. The file of the list is `index.ts`: should the platform
  // serve it under that name too, the function of the list gets `/api/v1/messages/index`, and
  // by section 4 that is the path of a message, the one with the id "index". Ids are opaque
  // (3.1). So each of the two functions answers every path of the messages as the contract has
  // it, and the answer does not depend on which of them the platform asked.
  describe.each<'messages' | 'message'>(['messages', 'message'])('the function exported as %s', (name) => {
    const ask = (method: string, path: string, sent: { jwt?: string; body?: unknown } = {}): Promise<Response> =>
      signed.world.call(signed.world.handlers[name], method, path, sent);
    const codeIn = async (response: Response): Promise<string> =>
      ((await response.json()) as { error: { code: string } }).error.code;

    test('answers for the list at the path of the list (4.2, 4.3)', async () => {
      const listed = await ask('GET', `${MESSAGES}?folderId=inbox-id`, { jwt: signed.jwt });
      const withoutJwt = await ask('GET', MESSAGES);
      const preflight = await ask('OPTIONS', MESSAGES);
      const patched = await ask('PATCH', MESSAGES, { jwt: signed.jwt, body: { isRead: true } });

      expect(listed.status).toBe(200);
      expect(((await listed.json()) as { data: Array<{ id: string }> }).data.map((message) => message.id)).toEqual([ID]);
      expect([withoutJwt.status, await codeIn(withoutJwt)]).toEqual([401, 'UNAUTHENTICATED']);
      expect(preflight.status).toBe(204);
      // The list has no PATCH.
      expect([patched.status, await codeIn(patched)]).toEqual([404, 'NOT_FOUND']);
      for (const response of [listed, withoutJwt, preflight, patched]) {
        expect(response.headers.get('access-control-allow-origin')).toBe(TEST_FRONTEND_ORIGIN);
      }
    });

    test('answers for the message at the path of a message (4.4, 4.6)', async () => {
      const read = await ask('GET', ONE_MESSAGE, { jwt: signed.jwt });
      const marked = await ask('PATCH', ONE_MESSAGE, { jwt: signed.jwt, body: { isRead: false } });

      expect(read.status).toBe(200);
      expect(((await read.json()) as { data: { id: string } }).data.id).toBe(ID);
      expect(marked.status).toBe(200);
      expect(((await marked.json()) as { data: { id: string; isRead: boolean } }).data).toMatchObject({ id: ID, isRead: false });
    });

    // The names of the two files, with and without their ending, and the last word of the
    // course's path for sending.
    test.each(['index', 'index.ts', 'item', 'item.ts', 'send'])(
      'takes %p for the id of a message, which no mirror holds',
      async (id) => {
        const path = `${MESSAGES}/${id}`;
        const sentToGraph = signed.world.graph.requests.length;

        const withoutJwt = await ask('GET', path);
        const read = await ask('GET', path, { jwt: signed.jwt });
        const marked = await ask('PATCH', path, { jwt: signed.jwt, body: { isRead: true } });
        const preflight = await ask('OPTIONS', path);
        const posted = await ask('POST', path, { jwt: signed.jwt, body: LUNCH });

        expect([withoutJwt.status, await codeIn(withoutJwt)]).toEqual([401, 'UNAUTHENTICATED']);
        expect([read.status, await codeIn(read)]).toEqual([404, 'MESSAGE_NOT_FOUND']);
        expect([marked.status, await codeIn(marked)]).toEqual([404, 'MESSAGE_NOT_FOUND']);
        expect(preflight.status).toBe(204);
        // A message has no POST, so nothing is sent (4.3).
        expect([posted.status, await codeIn(posted)]).toEqual([404, 'NOT_FOUND']);
        // Each is the answer of an endpoint with a JWT, which the UI can read (3.2).
        for (const response of [withoutJwt, read, marked, preflight, posted]) {
          expect(response.headers.get('access-control-allow-origin')).toBe(TEST_FRONTEND_ORIGIN);
        }
        expect(signed.world.graph.requests).toHaveLength(sentToGraph);
      },
    );

    test.each([
      `${MESSAGES}/`,
      `${MESSAGES}/item/`,
      `${MESSAGES}/a/b`,
      `${MESSAGES}//a`,
      `${MESSAGES}.ts`,
      `${MESSAGES}s`,
      MESSAGES.toUpperCase(),
      `${MESSAGES.toUpperCase()}/a`,
      `/x${MESSAGES}`,
      `/x${MESSAGES}/a`,
      '/api/v1/message/a',
      '/',
    ])('at %s it answers 404 NOT_FOUND, whatever the method, the JWT and the body', async (other) => {
      const stored = signed.world.stored();
      const sentToGraph = signed.world.graph.requests.length;

      for (const method of ['GET', 'POST', 'PATCH', 'OPTIONS']) {
        for (const jwt of [signed.jwt, undefined]) {
          // A body that the endpoint of a message would refuse, were the path one of a message.
          const body = method === 'GET' || method === 'OPTIONS' ? undefined : { isRead: 'yes' };
          const response = await ask(method, `${other}?folderId=inbox-id`, { jwt, body });

          expect([method, response.status]).toEqual([method, 404]);
          expect(await response.json()).toEqual(NO_ROUTE);
          expect(response.headers.get('access-control-allow-origin')).toBeNull();
        }
      }
      expect(signed.world.stored()).toBe(stored);
      expect(signed.world.graph.requests).toHaveLength(sentToGraph);
    });
  });
});

describe('any other path or method is answered 404 NOT_FOUND (section 4)', () => {
  let signed: SignedIn;
  beforeAll(async () => {
    signed = await withTheLunch();
  });

  test.each([
    '/',
    '/api',
    '/api/v1',
    '/api/v1/',
    '/api/v1/unknown',
    '/api/v1/message',
    '/api/v1/Messages',
    '/api/v1/messages/',
    `${ONE_MESSAGE}/`,
    `${ONE_MESSAGE}/attachments`,
    '/api/v1/folders/inbox-id',
    '/api/v1/auth/microsoft',
    `${LOGIN_PATH}/`,
    '/api/v1/auth/google/callback',
    '/webhook',
    '/webhook/graph/',
    '/webhook/gmail',
    '/api/webhook',
    '/api/not-found',
    '/package.json',
    '/CONTRACT.md',
    '/src/handlers.ts',
    '/.env',
    '/favicon.ico',
    // The paths of the course's prompt that the contract does not have.
    '/api/v1/auth/microsoft/start',
    `${ONE_MESSAGE}/read`,
    '/api/cron/renew-subscriptions',
    // The course's prompt calls the daily job with GET. The contract has POST alone (4.9).
    CRON,
    `${CRON}/`,
    '/api/cron',
  ])('GET %s', async (path) => {
    const answer = await call(signed.world, 'get', path, { jwt: signed.jwt });

    expect(expectFailure(answer, 404, 'NOT_FOUND')).toEqual({
      code: 'NOT_FOUND',
      message: 'No such route.',
      details: [],
    });
    expect(corsOf(answer)).toEqual(NO_CORS);
  });

  // The file of the list is `api/v1/messages/index.ts`, and this server serves it under that
  // name too, as Vercel may. By section 4 the path is the one of the message with the id
  // "index": it is answered as `/api/v1/messages/item` is, which the rewrite takes.
  test.each(['index', 'item'])('/api/v1/messages/%s is the path of a message', async (id) => {
    const sentToGraph = signed.world.graph.requests.length;
    const path = `${MESSAGES}/${id}`;

    const withoutJwt = await call(signed.world, 'get', path);
    const read = await call(signed.world, 'get', path, { jwt: signed.jwt });
    const marked = await call(signed.world, 'patch', path, { jwt: signed.jwt, body: { isRead: true } });
    const preflight = await call(signed.world, 'options', path);
    const posted = await call(signed.world, 'post', path, { jwt: signed.jwt, body: LUNCH });

    expectFailure(withoutJwt, 401, 'UNAUTHENTICATED');
    expectFailure(read, 404, 'MESSAGE_NOT_FOUND');
    expectFailure(marked, 404, 'MESSAGE_NOT_FOUND');
    expect(preflight.status).toBe(204);
    // A message has no POST, so nothing is sent (4.3).
    expectFailure(posted, 404, 'NOT_FOUND');
    for (const answer of [withoutJwt, read, marked, preflight, posted]) {
      expect(corsOf(answer)).toEqual(CORS);
    }
    expect(signed.world.graph.requests).toHaveLength(sentToGraph);
  });

  // [method, path, whether the path is one of an endpoint with a JWT]
  test.each<[Method, string, boolean]>([
    ['post', LOGIN_PATH, false],
    ['put', LOGIN_PATH, false],
    ['patch', LOGIN_PATH, false],
    ['delete', LOGIN_PATH, false],
    ['options', LOGIN_PATH, false],
    ['post', CALLBACK_PATH, false],
    ['delete', CALLBACK_PATH, false],
    ['options', CALLBACK_PATH, false],
    ['put', MESSAGES, true],
    ['patch', MESSAGES, true],
    ['delete', MESSAGES, true],
    ['post', ONE_MESSAGE, true],
    ['put', ONE_MESSAGE, true],
    ['delete', ONE_MESSAGE, true],
    ['post', FOLDERS, true],
    ['put', FOLDERS, true],
    ['patch', FOLDERS, true],
    ['delete', FOLDERS, true],
    ['get', WEBHOOK, false],
    ['put', WEBHOOK, false],
    ['patch', WEBHOOK, false],
    ['delete', WEBHOOK, false],
    ['options', WEBHOOK, false],
    ['get', '/api/webhook/graph', false],
    ['put', CRON, false],
    ['patch', CRON, false],
    ['delete', CRON, false],
    ['options', CRON, false],
    ['post', '/api/cron/renew-subscriptions', false],
    ['post', '/nowhere', false],
    ['delete', '/nowhere', false],
    ['options', '/nowhere', false],
    // The course's prompt sends mail to `POST /api/v1/messages/send`. The contract has no such
    // path: there it is a message with the id "send", which has no POST.
    ['post', `${MESSAGES}/send`, true],
  ])('%s %s, with a JWT or without one', async (method, path, ofJwtEndpoint) => {
    const stored = signed.world.stored();
    const sentToGraph = signed.world.graph.requests.length;

    const withJwt = await call(signed.world, method, path, { jwt: signed.jwt, body: { isRead: true } });
    const without = await call(signed.world, method, path);

    for (const answer of [withJwt, without]) {
      expect(expectFailure(answer, 404, 'NOT_FOUND').message).toBe('No such route.');
      // An answer of an endpoint with a JWT can be read by the UI, whatever it says (3.2).
      expect(corsOf(answer)).toEqual(ofJwtEndpoint ? CORS : NO_CORS);
    }
    expect(signed.world.stored()).toBe(stored);
    expect(signed.world.graph.requests).toHaveLength(sentToGraph);
  });

  test.each([LOGIN_PATH, CALLBACK_PATH, MESSAGES, ONE_MESSAGE, FOLDERS, WEBHOOK, CRON, '/nowhere'])(
    'HEAD %s',
    async (path) => {
      const answer = await call(signed.world, 'head', path, { jwt: signed.jwt });

      expect(answer.status).toBe(404);
    },
  );
});

describe('an endpoint with a JWT refuses a request whose JWT it cannot place (T6.2)', () => {
  let signed: SignedIn;
  beforeAll(async () => {
    signed = await withTheLunch();
  });

  const expired = (): { payload: object; options: { expiresIn: undefined } } => {
    const now = Math.floor(Date.now() / 1000);
    return { payload: { iat: now - DAY_S - 60, exp: now - 60 }, options: { expiresIn: undefined } };
  };

  /** The `Authorization` header of each refused request. Null: there is none. */
  const REFUSED: Array<[string, (given: SignedIn) => Promise<string | null> | string | null]> = [
    ['is missing', () => null],
    ['is no JWT', () => 'Bearer not-a-token'],
    ['comes without the scheme', ({ jwt }) => jwt],
    ['has expired', ({ world, accountId }) => `Bearer ${world.jwtFor(accountId, expired())}`],
    ['was signed with another key', ({ world, accountId }) => `Bearer ${world.jwtFor(accountId, { key: randomBytes(32) })}`],
    [
      'was signed with another algorithm',
      ({ world, accountId }) => `Bearer ${world.jwtFor(accountId, { options: { algorithm: 'HS512' } })}`,
    ],
    ['says that it needs no signature', ({ accountId }) => `Bearer ${unsigned(accountId)}`],
    [
      'was issued for another audience',
      ({ world, accountId }) => `Bearer ${world.jwtFor(accountId, { options: { audience: 'another-api' } })}`,
    ],
    ['names an account that does not exist', ({ world }) => `Bearer ${world.jwtFor(randomUUID())}`],
    [
      'is the value of a vm_oauth cookie',
      async ({ world }) => `Bearer ${cookieOf(await world.login()).slice('vm_oauth='.length)}`,
    ],
  ];

  describe.each(JWT_ENDPOINTS)('%s', (_name, method, path, body) => {
    test.each(REFUSED)('when the JWT %s', async (_when, headerOf) => {
      const authorization = (await headerOf(signed)) ?? undefined;
      const stored = signed.world.stored();
      const sentToGraph = signed.world.graph.requests.length;

      const answer = await call(signed.world, method, path, { authorization, body });

      expect(expectFailure(answer, 401, 'UNAUTHENTICATED').details).toEqual([]);
      expect(corsOf(answer)).toEqual(CORS);
      // Nothing of what was sent comes back (3.1), and nothing was done.
      if (authorization !== undefined && authorization.length > 20) {
        expect(answer.text).not.toContain(authorization.slice(7));
      }
      expect(signed.world.stored()).toBe(stored);
      expect(signed.world.graph.requests).toHaveLength(sentToGraph);
    });

    test('with the JWT of the account it answers', async () => {
      const answer = await call(signed.world, method, path, { jwt: signed.jwt, body });

      expect(answer.status).toBeLessThan(300);
      expect(corsOf(answer)).toEqual(CORS);
    });
  });
});

describe('an account that needs a new sign-in (T6.3)', () => {
  test('is answered 401 REAUTH_REQUIRED on every endpoint with a JWT, until the next sign-in', async () => {
    const { world, jwt, accountId } = await withTheLunch();
    const tokens = await world.accounts.getTokens(accountId);
    expect(await world.accounts.markReauthRequired(accountId, tokens?.updatedAt ?? '')).toBe(true);
    const sentToGraph = world.graph.requests.length;

    const refused: Array<[string, number, string | null]> = [];
    for (const [name, method, path, body] of JWT_ENDPOINTS) {
      const answer = await call(world, method, path, { jwt, body });
      expectFailure(answer, 401, 'REAUTH_REQUIRED');
      expect(corsOf(answer)).toEqual(CORS);
      refused.push([name, answer.status, codeOf(answer)]);
    }
    expect(refused).toEqual(JWT_ENDPOINTS.map(([name]) => [name, 401, 'REAUTH_REQUIRED']));
    // The engine sends nothing for an account whose grant Microsoft no longer honours.
    expect(world.graph.requests).toHaveLength(sentToGraph);

    // The user signs in again. The JWT of before names the same account, and is good again.
    const again = await world.signIn();
    await world.settled();
    expect(again.accountId).toBe(accountId);

    const answered: Array<[string, number]> = [];
    for (const token of [jwt, again.jwt ?? '']) {
      for (const [name, method, path, body] of JWT_ENDPOINTS) {
        answered.push([name, (await call(world, method, path, { jwt: token, body })).status]);
      }
    }
    const ok = JWT_ENDPOINTS.map(([name, , , , status]): [string, number] => [name, status]);
    expect(answered).toEqual([...ok, ...ok]);
  });
});

describe("calls from the UI's origin (3.2, C-7)", () => {
  const PREFLIGHT = {
    Origin: TEST_FRONTEND_ORIGIN,
    'Access-Control-Request-Method': 'PATCH',
    'Access-Control-Request-Headers': 'authorization,content-type',
  };

  test.each([MESSAGES, ONE_MESSAGE, FOLDERS])(
    'a preflight of %s is answered 204, without a JWT and without the store (A30)',
    async (path) => {
      const asked: string[] = [];
      const world = createApiWorld({ stores: watched(asked) });

      const answer = await call(world, 'options', path, { headers: PREFLIGHT });

      expect(answer.status).toBe(204);
      expect(answer.text ?? '').toBe('');
      expect(corsOf(answer)).toEqual(CORS);
      expect(asked).toEqual([]);
      expect(world.storesAskedFor()).toBe(0);
      expect(world.logged).toEqual([]);
    },
  );

  test('a preflight from another origin is told the one origin that may call, and no other', async () => {
    const world = createApiWorld();

    const answer = await call(world, 'options', MESSAGES, {
      headers: { ...PREFLIGHT, Origin: 'https://another.example' },
    });

    expect(answer.status).toBe(204);
    expect(corsOf(answer)).toEqual(CORS);
  });

  test('the origin is that of FRONTEND_URL, without its path', async () => {
    const world = createApiWorld({ env: { FRONTEND_URL: 'http://localhost:5173/inbox?view=all' } });

    const answer = await call(world, 'options', FOLDERS, { headers: PREFLIGHT });

    expect(answer.headers['access-control-allow-origin']).toBe('http://localhost:5173');
  });

  test('every answer of an endpoint with a JWT carries the headers, whatever it says', async () => {
    const failing = await withTheLunch({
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
    const { world, jwt } = failing;
    const answers: Array<[string, number, string | null, Answer]> = [];
    const note = async (what: string, answer: Promise<Answer>): Promise<void> => {
      const got = await answer;
      answers.push([what, got.status, codeOf(got), got]);
    };

    await note('a list', call(world, 'get', MESSAGES, { jwt }));
    await note('a send', call(world, 'post', MESSAGES, { jwt, body: LUNCH }));
    await note('a query that is wrong', call(world, 'get', `${MESSAGES}?pageSize=0`, { jwt }));
    await note('no JWT', call(world, 'get', MESSAGES));
    await note('no such message', call(world, 'get', `${MESSAGES}/no-such-message`, { jwt }));
    await note('no such folder', call(world, 'get', `${MESSAGES}?folderId=no-such-folder`, { jwt }));
    await note('no such method', call(world, 'delete', MESSAGES, { jwt }));
    world.graph.answerNext(429, graphError('ApplicationThrottled'), { 'retry-after': '30' });
    await note('Graph throttles', call(world, 'patch', ONE_MESSAGE, { jwt, body: { isRead: true } }));
    world.graph.failNext(new TypeError('fetch failed'));
    await note('Graph cannot be reached', call(world, 'patch', ONE_MESSAGE, { jwt, body: { isRead: true } }));
    await note('the store fails', call(world, 'get', FOLDERS, { jwt }));

    expect(answers.map(([what, status, code]) => [what, status, code])).toEqual([
      ['a list', 200, null],
      ['a send', 202, null],
      ['a query that is wrong', 400, 'VALIDATION_ERROR'],
      ['no JWT', 401, 'UNAUTHENTICATED'],
      ['no such message', 404, 'MESSAGE_NOT_FOUND'],
      ['no such folder', 404, 'FOLDER_NOT_FOUND'],
      ['no such method', 404, 'NOT_FOUND'],
      ['Graph throttles', 429, 'RATE_LIMITED'],
      ['Graph cannot be reached', 502, 'PROVIDER_UNAVAILABLE'],
      ['the store fails', 500, 'INTERNAL_ERROR'],
    ]);
    for (const [what, status, code, answer] of answers) {
      expect([what, corsOf(answer)]).toEqual([what, CORS]);
      if (code !== null) {
        expectFailure(answer, status, code);
      }
    }
    // The header that the UI may read besides the body (3.4).
    const throttled = answers.find(([what]) => what === 'Graph throttles');
    expect(throttled?.[3].headers['retry-after']).toBe('30');
  });

  test('the endpoints without a JWT carry none of the headers', async () => {
    const world = createApiWorld();
    const started = await call(world, 'get', LOGIN_PATH, { headers: { Origin: TEST_FRONTEND_ORIGIN } });

    const answers = [
      started,
      await call(world, 'get', `${CALLBACK_PATH}?code=a&state=b`, { headers: { Origin: TEST_FRONTEND_ORIGIN } }),
      await call(world, 'post', WEBHOOK, { body: { value: [] } }),
      await call(world, 'post', `${WEBHOOK}?validationToken=abc`),
      await call(world, 'get', '/nowhere', { headers: { Origin: TEST_FRONTEND_ORIGIN } }),
    ];

    expect(answers.map((answer) => answer.status)).toEqual([302, 302, 202, 200, 404]);
    for (const answer of answers) {
      expect(corsOf(answer)).toEqual(NO_CORS);
    }
  });
});

describe('how often the engine asks Graph again (3.4)', () => {
  const SEND_MAIL = '/v1.0/me/sendMail';
  const unavailable = { status: 503, body: graphError('ServiceUnavailable'), headers: { 'retry-after': '0' } };

  test('a send goes to Graph once, whatever Graph answers: the message could go out twice (4.3)', async () => {
    const { world, jwt } = await signedIn();
    world.graph.intercept((asked) => (asked.path === SEND_MAIL ? unavailable : undefined));

    const answer = await call(world, 'post', MESSAGES, { jwt, body: LUNCH });

    expectFailure(answer, 502, 'PROVIDER_UNAVAILABLE');
    expect(world.graph.requests.filter((asked) => asked.path === SEND_MAIL)).toHaveLength(1);
  });

  test('a mark-as-read from the UI goes to Graph once as well', async () => {
    const { world, jwt } = await withTheLunch();
    world.graph.intercept((asked) => (asked.method === 'PATCH' ? unavailable : undefined));

    const answer = await call(world, 'patch', ONE_MESSAGE, { jwt, body: { isRead: true } });

    expectFailure(answer, 502, 'PROVIDER_UNAVAILABLE');
    expect(world.graph.requests.filter((asked) => asked.method === 'PATCH')).toHaveLength(1);
  });

  test('the work after a delivery of the webhook is background work: it asks again', async () => {
    const { world, jwt } = await signedIn();
    const arrived = world.graph.addMessage('inbox-id', { id: 'just-arrived' });
    const ONE = '/v1.0/me/messages/just-arrived';
    let failed = false;
    world.graph.intercept((asked) => {
      if (asked.path === ONE && !failed) {
        failed = true;
        return unavailable;
      }
      return undefined;
    });
    const sentBefore = world.graph.requests.length;

    const delivery = await call(world, 'post', WEBHOOK, {
      body: { value: [world.graph.notification(arrived, 'created')] },
    });
    await world.settled();

    expect(delivery.status).toBe(202);
    // The same request a second time, and nothing else: no failure, and no catch-up for one.
    expect(world.graph.requests.slice(sentBefore).map((asked) => asked.path)).toEqual([ONE, ONE]);
    expect(world.logged).toEqual([]);
    expect((await call(world, 'get', `${MESSAGES}/just-arrived`, { jwt })).status).toBe(200);
  });
});

describe('what the composition gives the handlers that work after their answer (7.2, 8.5)', () => {
  test('the callback and the webhook give that work to waitUntil', async () => {
    const world = createApiWorld();

    await world.signIn();

    // The catch-up that the callback requests (4.1, step 10).
    expect(world.handedOver).toHaveLength(1);
    await world.settled();

    const arrived = world.graph.addMessage('inbox-id', { id: 'just-arrived' });
    const delivery = await call(world, 'post', WEBHOOK, {
      body: { value: [world.graph.notification(arrived, 'created')] },
    });

    // What the webhook does with a delivery that it has accepted (4.8).
    expect(delivery.status).toBe(202);
    expect(world.handedOver).toHaveLength(2);
    await world.settled();
  });

  test('the webhook writes to the log of the engine, and never a clientState (3.7)', async () => {
    const { world } = await signedIn();
    const arrived = world.graph.addMessage('inbox-id', { id: 'just-arrived' });
    const forged = { ...world.graph.notification(arrived, 'created'), clientState: 'not-the-state-of-the-subscription' };

    const delivery = await call(world, 'post', WEBHOOK, { body: { value: [forged] } });
    await world.settled();

    expect(delivery.status).toBe(202);
    expect(world.logged).toEqual([{ level: 'warn', event: 'webhook-items-dropped', fields: { dropped: 1 } }]);
    expect(JSON.stringify(world.logged)).not.toContain('not-the-state-of-the-subscription');
    // The forged item brought nothing into the mirror.
    expect(world.graph.requests.filter((asked) => asked.path === '/v1.0/me/messages/just-arrived')).toEqual([]);
  });
});

// Each handler has its own tests for what it does with a setting. These show that the
// composition gives every handler the setting that the environment holds (8.1).
describe('what the composition gives the handlers of the settings (7.2, 8.1)', () => {
  test('the settings are read and the stores are asked for once, and kept for the requests that follow', async () => {
    const { world, jwt } = await withTheLunch();

    await call(world, 'get', MESSAGES, { jwt });
    await call(world, 'get', FOLDERS, { jwt });
    await call(world, 'get', LOGIN_PATH);

    expect(world.storesAskedFor()).toBe(1);
  });

  test('the stores are asked for with the database of the settings, and with no other setting', async () => {
    const world = createApiWorld();

    await world.signIn();

    // The two variables of the database, as the environment holds them (8.1).
    expect(typeof world.env.SUPABASE_URL).toBe('string');
    expect(typeof world.env.SUPABASE_SERVICE_ROLE_KEY).toBe('string');
    expect(world.storesAskedWith()).toStrictEqual([
      { url: world.env.SUPABASE_URL, serviceRoleKey: world.env.SUPABASE_SERVICE_ROLE_KEY },
    ]);
  });

  const isSecure = (cookie: string): boolean =>
    cookie
      .split(';')
      .map((part) => part.trim())
      .includes('Secure');

  // The cookie of a sign-in attempt is Secure, but for an engine at http://localhost: no browser
  // would send it back there (3.2). The login route sets the cookie and the callback clears it,
  // and a cookie is cleared with the attributes it was set with.
  test.each<[string, boolean]>([
    ['http://localhost:3000/api/v1/auth/microsoft/callback', false],
    ['https://engine.example.com/api/v1/auth/microsoft/callback', true],
  ])('with the callback at %s, whether the cookie of a sign-in attempt is Secure: %p', async (redirectUri, secure) => {
    const world = createApiWorld({ env: { MICROSOFT_REDIRECT_URI: redirectUri } });

    const started = await world.login();
    const ended = await world.callback({ code: 'a-code', state: 'not-the-state-of-the-attempt' }, cookieOf(started));

    const set = started.headers.getSetCookie();
    const cleared = ended.headers.getSetCookie();
    expect(set).toHaveLength(1);
    expect(cleared).toHaveLength(1);
    expect(isSecure(set[0])).toBe(secure);
    expect(isSecure(cleared[0])).toBe(secure);
  });

  test('with ALLOWED_EMAILS, an account that is not on the list cannot sign in, and nothing is stored (A1)', async () => {
    const world = createApiWorld({ env: { ALLOWED_EMAILS: 'somebody-else@example.com' } });

    const outcome = await world.signIn();

    expect(outcome.jwt).toBeNull();
    expect(outcome.error).toBe('ACCOUNT_NOT_ALLOWED');
    expect(world.accounts.rows()).toEqual([]);
    expect(world.graph.requests).toEqual([]);
  });

  test('with ALLOWED_EMAILS, an account on the list can sign in, however the list writes its address', async () => {
    // The user of the faked Microsoft is `Someone@Example.com`.
    const world = createApiWorld({ env: { ALLOWED_EMAILS: 'somebody-else@example.com, SOMEONE@example.com' } });

    const outcome = await world.signIn();
    await world.settled();

    expect(outcome.error).toBeNull();
    expect(outcome.jwt).not.toBeNull();
    expect(world.accounts.rows()).toHaveLength(1);
  });

  test('the subscription names the address of GRAPH_WEBHOOK_URL (5.4)', async () => {
    const address = 'https://abc-123.tunnel.example.dev/webhook/graph';
    const { world } = await signedIn({ env: { GRAPH_WEBHOOK_URL: address } });

    expect(world.graph.subscriptions().map((subscription) => subscription.notificationUrl)).toEqual([address]);
  });

  test('the callback writes to the log of the engine', async () => {
    const world = createApiWorld();
    const started = await world.login();

    await world.callback({ code: 'a-code', state: 'not-the-state-of-the-attempt' }, cookieOf(started));

    expect(world.logged).toEqual([
      { level: 'warn', event: 'sign-in-failed', fields: { code: 'OAUTH_STATE_INVALID' } },
    ]);
  });
});

describe('the cron endpoint over HTTP (4.9)', () => {
  const COUNTS_OF_ONE = { renewed: 1, recreated: 0, failed: 0, skipped: 0 };
  const NONE = { renewed: 0, recreated: 0, failed: 0, skipped: 0 };
  const secretOf = (world: ApiWorld): string => `Bearer ${world.env.CRON_SECRET}`;
  const isRenewal = (sent: { method: string; path: string }): boolean =>
    sent.method === 'PATCH' && sent.path.startsWith('/v1.0/subscriptions/');

  test('with the secret of the environment it does the daily run, and answers 200 with the four counts', async () => {
    const { world } = await signedIn();
    const sentToGraph = world.graph.requests.length;
    const handedOver = world.handedOver.length;

    const answer = await call(world, 'post', CRON, { authorization: secretOf(world) });

    expect(answer.status).toBe(200);
    expect(answer.headers['content-type']).toBe('application/json; charset=utf-8');
    expect(answer.body).toEqual({ data: COUNTS_OF_ONE, meta: {} });
    // The endpoint is not for a browser (3.2).
    expect(corsOf(answer)).toEqual(NO_CORS);
    // T3.10: the subscription PATCH and the folder delta request, and nothing else.
    expect(world.graph.requests.slice(sentToGraph).map((sent) => `${sent.method} ${sent.path}`)).toEqual([
      `PATCH /v1.0/subscriptions/${world.graph.subscriptions()[0]?.id}`,
      'GET /v1.0/me/mailFolders/delta',
    ]);
    // The answer waited for the run (A24): nothing of it was left to waitUntil.
    expect(world.handedOver).toHaveLength(handedOver);
    expect(world.logged).toEqual([{ level: 'info', event: 'daily-run-finished', fields: COUNTS_OF_ONE }]);
  });

  // T3.15, and V4 of the deployed check (2.4).
  test.each<[string, (signed: SignedIn) => string | undefined]>([
    ['no Authorization header', () => undefined],
    ['another secret', () => `Bearer ${randomBytes(24).toString('base64url')}`],
    ['the JWT of an account', ({ jwt }) => `Bearer ${jwt}`],
    ['the secret without its scheme', ({ world }) => String(world.env.CRON_SECRET)],
  ])('to %s it answers 401 UNAUTHENTICATED, sends nothing to Graph and changes nothing in the store (T3.15)', async (_what, header) => {
    const signed = await signedIn();
    const stored = signed.world.stored();
    const sentToGraph = signed.world.graph.requests.length;
    const sentToMicrosoft = signed.world.microsoft.requests.length;

    const answer = await call(signed.world, 'post', CRON, { authorization: header(signed) });

    expect(expectFailure(answer, 401, 'UNAUTHENTICATED')).toEqual({
      code: 'UNAUTHENTICATED',
      message: 'The request does not carry the right secret.',
      details: [],
    });
    expect(corsOf(answer)).toEqual(NO_CORS);
    expect(signed.world.stored()).toBe(stored);
    expect(signed.world.graph.requests).toHaveLength(sentToGraph);
    expect(signed.world.microsoft.requests).toHaveLength(sentToMicrosoft);
    expect(signed.world.logged).toEqual([]);
  });

  test('the secret of the cron endpoint opens no endpoint of the UI', async () => {
    const { world } = await signedIn();

    const answer = await call(world, 'get', FOLDERS, { authorization: secretOf(world) });

    expectFailure(answer, 401, 'UNAUTHENTICATED');
  });

  test('the daily run is background work: it asks Graph again (3.4)', async () => {
    const { world } = await signedIn();
    const unavailable = { status: 503, body: graphError('ServiceUnavailable'), headers: { 'retry-after': '0' } };
    let failed = false;
    world.graph.intercept((sent) => {
      if (isRenewal(sent) && !failed) {
        failed = true;
        return unavailable;
      }
      return undefined;
    });
    const sentToGraph = world.graph.requests.length;

    const answer = await call(world, 'post', CRON, { authorization: secretOf(world) });

    expect(answer.body).toEqual({ data: COUNTS_OF_ONE, meta: {} });
    expect(world.graph.requests.slice(sentToGraph).filter(isRenewal)).toHaveLength(2);
  });

  test('a run that cannot go through the accounts is answered 500 INTERNAL_ERROR', async () => {
    const { world } = await signedIn({
      stores: (stores) => ({
        ...stores,
        accounts: {
          ...stores.accounts,
          listIds: async () => {
            throw new Error('The database is away.');
          },
        },
      }),
    });
    const sentToGraph = world.graph.requests.length;

    const answer = await call(world, 'post', CRON, { authorization: secretOf(world) });

    expect(expectFailure(answer, 500, 'INTERNAL_ERROR').message).toBe('The engine could not handle the request.');
    expect(corsOf(answer)).toEqual(NO_CORS);
    expect(world.graph.requests).toHaveLength(sentToGraph);
    expect(world.logged).toEqual([
      { level: 'error', event: 'request-failed', fields: { failure: 'Error', message: 'The database is away.' } },
    ]);
  });

  // The course's function lets every call through while the variable is not set. Here no call
  // does a run then, whatever it carries: the endpoint answers as every endpoint does (8.1).
  test.each<[string, string | undefined, string]>([
    ['is missing', undefined, 'CRON_SECRET is not set.'],
    ['is empty', '', 'CRON_SECRET is not set.'],
    ['is too short', 'fifteen-letters', 'CRON_SECRET must have at least 16 characters.'],
  ])('when CRON_SECRET %s, no call does the daily run', async (_when, value, message) => {
    const world = createApiWorld({ env: { CRON_SECRET: value } });

    const answers = [
      await call(world, 'post', CRON),
      await call(world, 'post', CRON, { authorization: 'Bearer' }),
      await call(world, 'post', CRON, { authorization: `Bearer ${value ?? ''}` }),
      // What a function sends that builds the header from a variable that is not set.
      await call(world, 'post', CRON, { authorization: 'Bearer undefined' }),
      await call(world, 'post', CRON, { authorization: 'Bearer null' }),
    ];

    for (const answer of answers) {
      expectFailure(answer, 500, 'INTERNAL_ERROR');
    }
    expect(world.logged).toEqual(
      answers.map(() => ({ level: 'error', event: 'request-failed', fields: { failure: 'Error', message } })),
    );
    expect(world.storesAskedFor()).toBe(0);
    expect(world.graph.requests).toEqual([]);
  });

  // A value that was piped into `vercel env add` can end in a line break. The engine does not
  // trim it to make the calls of the schedule match: the value is malformed, and the log says so.
  test('when CRON_SECRET ends in a line break, no call does the daily run, also not one with the value without it', async () => {
    const piped = `${randomBytes(24).toString('base64url')}\n`;
    const world = createApiWorld({ env: { CRON_SECRET: piped } });

    const answer = await call(world, 'post', CRON, { authorization: `Bearer ${piped.trim()}` });

    expectFailure(answer, 500, 'INTERNAL_ERROR');
    expect(world.logged).toEqual([
      {
        level: 'error',
        event: 'request-failed',
        fields: {
          failure: 'Error',
          message: 'CRON_SECRET must have no white space around it and no control character in it.',
        },
      },
    ]);
    expect(world.storesAskedFor()).toBe(0);
  });

  // L12 (7.7), as far as a test goes. The check itself is the owner's: a real mailbox, and
  // `vercel schedules invoke maintenance --local` beside a running `vercel dev`.
  test('after the run the folder list has the new name of a folder that was renamed in Outlook (L12)', async () => {
    const { world, jwt, accountId } = await signedIn({}, ({ graph }) => {
      graph.addFolder({ id: 'projects-id', displayName: 'Projects' });
    });
    const names = async (): Promise<string[]> => {
      const listed = await call(world, 'get', FOLDERS, { jwt });
      return (listed.body as { data: Array<{ displayName: string }> }).data.map((folder) => folder.displayName);
    };
    // Two days are left of the subscription's six.
    const expiry = new Date(Date.now() + 2 * DAY_S * 1000).toISOString();
    await world.mirror.syncStates.storeSubscriptionExpiry(accountId, String(world.graph.subscriptions()[0]?.id), expiry);
    world.graph.changeFolder('projects-id', { displayName: 'Clients' });
    // Graph sends no notification for a folder (5.13): the list still has the old name.
    expect(await names()).toContain('Projects');

    const answer = await call(world, 'post', CRON, { authorization: secretOf(world) });

    expect(answer.body).toEqual({ data: COUNTS_OF_ONE, meta: {} });
    const after = await names();
    expect(after).toContain('Clients');
    expect(after).not.toContain('Projects');
    const state = world.mirror.syncStates.rows().find((row) => row.account_id === accountId);
    expect(Date.parse(state?.subscription_expires_at ?? '')).toBeGreaterThan(Date.parse(expiry));
  });

  test('a subscription that Graph no longer has is created anew: Graph checks the webhook again and its notifications are taken (T3.7)', async () => {
    const { world, jwt } = await signedIn();
    const old = String(world.graph.subscriptions()[0]?.id);
    world.graph.removeSubscription(old);
    const handshakes = world.graph.handshakes.length;

    const answer = await call(world, 'post', CRON, { authorization: secretOf(world) });

    expect(answer.body).toEqual({ data: { ...NONE, recreated: 1 }, meta: {} });
    const held = world.graph.subscriptions().map((subscription) => subscription.id);
    expect(held).toHaveLength(1);
    expect(held).not.toContain(old);
    // Graph created it after the engine's own webhook had answered the handshake for each of
    // its two addresses (4.8).
    expect(world.graph.handshakes).toHaveLength(handshakes + 2);
    expect(world.logged).toEqual([{ level: 'info', event: 'daily-run-finished', fields: { ...NONE, recreated: 1 } }]);

    // A notification of the new subscription carries the new clientState, and is taken.
    const arrived = world.graph.addMessage('inbox-id', { id: 'after-the-run', receivedDateTime: receivedAt(50) });
    const delivery = await call(world, 'post', WEBHOOK, {
      body: { value: [world.graph.notification(arrived, 'created')] },
    });
    await world.settled();
    expect(delivery.status).toBe(202);
    expect((await call(world, 'get', `${MESSAGES}/after-the-run`, { jwt })).status).toBe(200);
  });

  test('an account whose grant has ended is counted failed on that day, and skipped from the next (5.13)', async () => {
    const { world, jwt, accountId } = await signedIn();
    // The user took the consent back: no token of before is taken, and no new one is issued (3.3).
    world.microsoft.revokeGrant();
    world.graph.refuseTokensIssuedSoFar();

    const first = await call(world, 'post', CRON, { authorization: secretOf(world) });

    expect(first.status).toBe(200);
    expect(first.body).toEqual({ data: { ...NONE, failed: 1 }, meta: {} });
    expect((await world.accounts.getTokens(accountId))?.status).toBe('reauth_required');
    // The UI is told to sign in again.
    expectFailure(await call(world, 'get', FOLDERS, { jwt }), 401, 'REAUTH_REQUIRED');
    const sent = [world.graph.requests.length, world.microsoft.requests.length];

    const second = await call(world, 'post', CRON, { authorization: secretOf(world) });

    expect(second.body).toEqual({ data: { ...NONE, skipped: 1 }, meta: {} });
    expect([world.graph.requests.length, world.microsoft.requests.length]).toEqual(sent);
  });

  test('an account whose mailbox setup has not completed is counted skipped, beside one that is renewed', async () => {
    const { world } = await signedIn();
    const signedInOnly = await addAccount(world);
    const withFolders = await addAccount(world, 'third@example.com');
    await fillMirror(world, withFolders, [storeTestFolder('their-folder')]);
    const sent = [world.graph.requests.length, world.microsoft.requests.length];

    const answer = await call(world, 'post', CRON, { authorization: secretOf(world) });

    expect(answer.body).toEqual({ data: { ...COUNTS_OF_ONE, skipped: 2 }, meta: {} });
    // The one account that is set up: its renewal and its folder round, and no token request.
    expect([world.graph.requests.length, world.microsoft.requests.length]).toEqual([sent[0] + 2, sent[1]]);
    for (const accountId of [signedInOnly, withFolders]) {
      expect((await world.accounts.getTokens(accountId))?.status).toBe('active');
    }
  });

  test('an account whose stored tokens cannot be read is counted failed, the answer is still 200, and the account is left as it was (3.3, A24)', async () => {
    const { world } = await signedIn();
    const other = await addAccount(world);
    await fillMirror(world, other, [storeTestFolder('their-folder')]);
    await world.mirror.syncStates.completeMailboxSetup(other, new Date().toISOString());
    const before = await world.accounts.getTokens(other);

    const answer = await call(world, 'post', CRON, { authorization: secretOf(world) });

    expect(answer.status).toBe(200);
    expect(answer.body).toEqual({ data: { ...COUNTS_OF_ONE, failed: 1 }, meta: {} });
    expect(await world.accounts.getTokens(other)).toEqual(before);
    // Every step that needed a token failed, and each line names the account and no other.
    const failures = world.logged.filter((line) => line.event === 'daily-run-step-failed');
    expect(failures.length).toBeGreaterThan(0);
    for (const line of failures) {
      expect(line.fields).toMatchObject({
        accountId: other,
        failure: 'Error',
        message: 'The stored tokens of the account cannot be read.',
      });
    }
    expect(world.logged.filter((line) => line.event !== 'daily-run-step-failed')).toEqual([
      { level: 'info', event: 'daily-run-finished', fields: { ...COUNTS_OF_ONE, failed: 1 } },
    ]);
    expect(JSON.stringify(world.logged)).not.toContain(String(before?.tokenCacheCiphertext));
  });

  test('an id that is listed and is no account any more is counted skipped, and nothing is sent for it', async () => {
    const gone = randomUUID();
    const { world } = await signedIn({
      stores: (stores) => ({
        ...stores,
        accounts: {
          ...stores.accounts,
          // The account was deleted between the listing and its turn (5.13).
          listIds: async () => [...(await stores.accounts.listIds()), gone].sort(),
        },
      }),
    });
    const sent = [world.graph.requests.length, world.microsoft.requests.length];

    const answer = await call(world, 'post', CRON, { authorization: secretOf(world) });

    expect(answer.body).toEqual({ data: { ...COUNTS_OF_ONE, skipped: 1 }, meta: {} });
    expect([world.graph.requests.length, world.microsoft.requests.length]).toEqual([sent[0] + 2, sent[1]]);
    expect(world.logged).toEqual([
      { level: 'info', event: 'daily-run-finished', fields: { ...COUNTS_OF_ONE, skipped: 1 } },
    ]);
  });

  test('an engine in which nobody has signed in answers four zeros, and reads nothing for a wrong secret', async () => {
    const asked: string[] = [];
    const world = createApiWorld({ stores: watched(asked) });

    const refused = await call(world, 'post', CRON, { authorization: `Bearer ${randomBytes(24).toString('base64url')}` });

    expectFailure(refused, 401, 'UNAUTHENTICATED');
    // The stores were made, and nothing was asked of them (4.9).
    expect(asked).toEqual([]);

    const answer = await call(world, 'post', CRON, { authorization: secretOf(world) });

    expect(answer.status).toBe(200);
    expect(answer.body).toEqual({ data: NONE, meta: {} });
    expect(asked).toEqual(['accounts.listIds']);
    expect(world.graph.requests).toEqual([]);
    expect(world.microsoft.requests).toEqual([]);
  });

  test('a secret with a space and signs in it is compared to the letter', async () => {
    const secret = 'a secret: with=signs, "quotes" & one space';
    const { world } = await signedIn({ env: { CRON_SECRET: secret } });
    const sentToGraph = world.graph.requests.length;

    const refused = [
      await call(world, 'post', CRON, { authorization: `Bearer ${secret.replace('with=signs', 'with=Signs')}` }),
      await call(world, 'post', CRON, { authorization: `Bearer ${encodeURIComponent(secret)}` }),
      await call(world, 'post', CRON, { authorization: `Bearer ${secret.replace('one space', 'one  space')}` }),
      await call(world, 'post', CRON, { authorization: `Bearer "${secret}"` }),
    ];

    for (const answer of refused) {
      expectFailure(answer, 401, 'UNAUTHENTICATED');
    }
    expect(world.graph.requests).toHaveLength(sentToGraph);

    const answer = await call(world, 'post', CRON, { authorization: `Bearer ${secret}` });

    expect(answer.body).toEqual({ data: COUNTS_OF_ONE, meta: {} });
  });
});

describe('settings that cannot be read (8.1)', () => {
  // [what is wrong, the environment, what the log says, whether the origin of the UI can be read]
  const BROKEN: Array<[string, TestEnv, string, boolean]> = [
    ['ENCRYPTION_KEY is missing', { ENCRYPTION_KEY: undefined }, 'ENCRYPTION_KEY is not set.', true],
    // The next three can be read as addresses, and could not be used as they are written: the
    // callback sends the browser to `{FRONTEND_URL}#token=…` (4.1). They are refused before any
    // work, and not when the redirect is written, after the account has been stored.
    [
      'FRONTEND_URL ends in a line break',
      { FRONTEND_URL: `${TEST_FRONTEND_URL}\n` },
      'FRONTEND_URL must have no white space around it and no control character in it.',
      false,
    ],
    [
      'FRONTEND_URL begins with a space',
      { FRONTEND_URL: ` ${TEST_FRONTEND_URL}` },
      'FRONTEND_URL must have no white space around it and no control character in it.',
      false,
    ],
    [
      'FRONTEND_URL has a host that is not written in ASCII',
      { FRONTEND_URL: 'https://例え.example/app' },
      'FRONTEND_URL must be written in ASCII, without white space.',
      false,
    ],
  ];

  // [name, method, path, body, whether it is an endpoint with a JWT]
  const EVERY_ENDPOINT: Array<[string, Method, string, object | undefined, boolean]> = [
    ['GET /api/v1/auth/microsoft/login', 'get', LOGIN_PATH, undefined, false],
    ['GET /api/v1/auth/microsoft/callback', 'get', `${CALLBACK_PATH}?code=a&state=b`, undefined, false],
    ...JWT_ENDPOINTS.map(
      ([name, method, path, body]): [string, Method, string, object | undefined, boolean] => [name, method, path, body, true],
    ),
    ['POST /webhook/graph', 'post', WEBHOOK, { value: [] }, false],
    ['the handshake of the webhook', 'post', `${WEBHOOK}?validationToken=abc`, undefined, false],
    // The secret of the endpoint is a setting itself: before the settings are read, no header
    // can be compared with it.
    ['POST /api/cron/maintenance', 'post', CRON, undefined, false],
  ];

  describe.each(EVERY_ENDPOINT)('%s', (_name, method, path, body, withJwt) => {
    test.each(BROKEN)('answers 500 INTERNAL_ERROR when %s, and the log names the variable', async (_what, env, message, originIsRead) => {
      const world = createApiWorld({ env });

      const answer = await call(world, method, path, { jwt: withJwt ? world.jwtFor(randomUUID()) : undefined, body });

      expect(expectFailure(answer, 500, 'INTERNAL_ERROR')).toEqual({
        code: 'INTERNAL_ERROR',
        message: 'The engine could not handle the request.',
        details: [],
      });
      // The UI can read the answer when its own address could be read.
      expect(corsOf(answer)).toEqual(withJwt && originIsRead ? CORS : NO_CORS);
      expect(world.logged).toEqual([{ level: 'error', event: 'request-failed', fields: { failure: 'Error', message } }]);
      // Nothing was begun: no store was asked for, so no account is stored and no mailbox set up.
      expect(world.storesAskedFor()).toBe(0);
      expect(world.graph.requests).toEqual([]);
      expect(answer.headers.location).toBeUndefined();
    });

    test('still answers 404 NOT_FOUND to a method that it does not have', async () => {
      const world = createApiWorld({ env: { ENCRYPTION_KEY: undefined } });

      const answer = await call(world, 'delete', path);

      expectFailure(answer, 404, 'NOT_FOUND');
      expect(world.logged).toEqual([]);
    });
  });

  test('an unknown path is still 404 NOT_FOUND, and a preflight is still answered', async () => {
    const world = createApiWorld({ env: { ENCRYPTION_KEY: undefined } });

    const unknown = await call(world, 'get', '/nowhere');
    const preflight = await call(world, 'options', MESSAGES);

    expectFailure(unknown, 404, 'NOT_FOUND');
    expect(preflight.status).toBe(204);
    expect(corsOf(preflight)).toEqual(CORS);
    expect(world.logged).toEqual([]);
  });

  test.each([
    ['is missing', undefined, 'FRONTEND_URL is not set.'],
    ['is no address', 'not an address', null],
  ])('when FRONTEND_URL %s, no origin is allowed: not on an answer, and not on a preflight', async (_when, value, message) => {
    const world = createApiWorld({ env: { FRONTEND_URL: value } });

    const answer = await call(world, 'get', FOLDERS, { jwt: world.jwtFor(randomUUID()) });
    const preflight = await call(world, 'options', FOLDERS);

    expectFailure(answer, 500, 'INTERNAL_ERROR');
    expectFailure(preflight, 500, 'INTERNAL_ERROR');
    expect(corsOf(answer)).toEqual(NO_CORS);
    expect(corsOf(preflight)).toEqual(NO_CORS);
    expect(world.logged).toHaveLength(2);
    expect(String(world.logged[0].fields.message)).toContain('FRONTEND_URL');
    if (message !== null) {
      expect(world.logged[0].fields.message).toBe(message);
    }
  });

  test('no value of a variable reaches an answer or the log', async () => {
    const world = createApiWorld({ env: { MICROSOFT_REDIRECT_URI: 'not-an-address-but-a-secret-looking-value' } });

    const answers = [
      await call(world, 'get', LOGIN_PATH),
      await call(world, 'get', MESSAGES, { jwt: world.jwtFor(randomUUID()) }),
      await call(world, 'post', WEBHOOK, { body: { value: [] } }),
      // With the right secret, which no answer and no line may repeat either.
      await call(world, 'post', CRON, { authorization: `Bearer ${world.env.CRON_SECRET}` }),
    ];

    const said = JSON.stringify([answers.map((answer) => answer.text), world.logged]);
    for (const answer of answers) {
      expectFailure(answer, 500, 'INTERNAL_ERROR');
    }
    expect(said).toContain('MICROSOFT_REDIRECT_URI');
    for (const value of Object.values(world.env)) {
      if (value !== undefined && value.length > 8) {
        expect(said).not.toContain(value);
      }
    }
  });
});
