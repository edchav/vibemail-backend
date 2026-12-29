/**
 * The engine's handlers behind a local HTTP server (CONTRACT.md 8.5), so that supertest can call
 * them at the paths of the contract. A request is routed as Vercel's documentation says Vercel
 * routes one:
 *
 * 1. A path at which a file is served goes to that file: a file of `public/`, or the function of
 *    a file of `api/`.
 * 2. Any other path goes through the rewrites of `vercel.json`, in their order. The first whose
 *    source matches names the function.
 * 3. The function gets the request as it was sent. After a rewrite it still sees the path and
 *    the query that the caller sent, and not the destination of the rewrite.
 *
 * Vercel may also add to the query what a source names, as `id` in `/api/v1/messages/:id`. This
 * server adds nothing. The engine takes the id of a message from the path alone and reads no
 * `id` from a query, which a test shows by sending one.
 *
 * The server reads the path of a request once, as the function does: it routes by the path of
 * the address that the function is handed. Three things follow for paths that no client of the
 * engine sends. Two slashes at the start are a part of the path, so `//x/webhook/graph` is no
 * path of the webhook. A segment of one or two dots, also written as `%2e`, is resolved before
 * the path is read, because a web-standard `Request` resolves it: `/x/../webhook/graph` is the
 * path of the webhook, for the server and for the function alike. And a backslash is a slash to
 * a `Request`, so `/webhook\graph` is that path as well. What Vercel does with any of these
 * paths has not been tried.
 *
 * The address that the function is handed has the host `localhost`, whatever host the caller
 * named: the Host header stays a header, and is no part of the path. The engine reads no host
 * from a request. And the request target has to be a path, as supertest sends it. A target of
 * another form, such as the whole address that a proxy is sent, is answered by this server
 * itself with a `400`, and no function is asked.
 *
 * This is what the stub check of 8.5 has to show under `vercel dev`. Until that check has run,
 * the tests behind this helper show that the engine answers rightly if Vercel routes this way.
 * They do not show that it does.
 */
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import type { IncomingMessage, RequestListener, ServerResponse } from 'node:http';
import { join } from 'node:path';

import type { Handlers } from '../../src/handlers';

/** The root of the repository. */
export const ROOT = join(__dirname, '..', '..');

/** The files of `api/` (8.5), and the handler that each one exports. */
export const FUNCTION_FILES: ReadonlyArray<readonly [file: string, handler: keyof Handlers]> = [
  ['api/v1/auth/microsoft/login.ts', 'login'],
  ['api/v1/auth/microsoft/callback.ts', 'callback'],
  ['api/not-found.ts', 'notFound'],
  ['api/v1/messages/index.ts', 'messages'],
  ['api/v1/messages/item.ts', 'message'],
  ['api/v1/folders.ts', 'folders'],
  ['api/webhook/graph.ts', 'webhook'],
  ['api/cron/maintenance.ts', 'cron'],
];

/**
 * The paths at which Vercel serves the function of a file: the path of the file without its
 * extension. A file named `index` is served at the path of its folder. It is taken to be served
 * under its own name as well, so that the tests show what the engine answers there.
 */
export function servedAt(file: string): string[] {
  const path = `/${file.replace(/\.ts$/, '')}`;
  return path.endsWith('/index') ? [path.slice(0, -'/index'.length), path] : [path];
}

export interface Rewrite {
  source: string;
  destination: string;
}

/** `vercel.json` as it is in the repository. */
export function vercelJson(): Record<string, unknown> {
  return JSON.parse(readFileSync(join(ROOT, 'vercel.json'), 'utf8')) as Record<string, unknown>;
}

/** The rewrites of `vercel.json`, in their order. */
export function rewrites(): Rewrite[] {
  return (vercelJson().rewrites ?? []) as Rewrite[];
}

const PARAMETER = /^:[A-Za-z_]+$/;
const ANYTHING = '(.*)';

/**
 * The source of a rewrite as a pattern. `:name` stands for one segment of a path, `(.*)` for
 * anything at all, and every other character for itself. These are the forms that the
 * contract's `vercel.json` uses. A source in another form is refused: this helper would not
 * route it as Vercel does.
 */
export function patternOf(source: string): RegExp {
  const pattern = source
    .split(/(:[A-Za-z_]+|\(\.\*\))/)
    .map((part) => {
      if (part === ANYTHING) {
        return '.*';
      }
      if (PARAMETER.test(part)) {
        return '[^/]+';
      }
      if (!/^[A-Za-z0-9/_.-]*$/.test(part)) {
        throw new Error(`The test server cannot read the source ${source} of a rewrite.`);
      }
      return part.replace(/[.]/g, '\\.');
    })
    .join('');
  return new RegExp(`^${pattern}$`);
}

/** The handler that Vercel gives a path to, or null when no file and no rewrite takes it. */
export function functionAt(pathname: string): keyof Handlers | null {
  const own = FUNCTION_FILES.find(([file]) => servedAt(file).includes(pathname));
  if (own !== undefined) {
    return own[1];
  }
  for (const rewrite of rewrites()) {
    if (patternOf(rewrite.source).test(pathname)) {
      const behind = FUNCTION_FILES.find(([file]) => servedAt(file).includes(rewrite.destination));
      if (behind === undefined) {
        throw new Error(`The rewrite of ${rewrite.source} leads to no function.`);
      }
      return behind[1];
    }
  }
  return null;
}

/** The file of `public/` that is served at a path, as its text. Null when there is none. */
function staticFile(pathname: string): string | null {
  const folder = join(ROOT, 'public');
  if (!existsSync(folder)) {
    return null;
  }
  const name = readdirSync(folder).find((file) => `/${file}` === pathname);
  return name === undefined ? null : readFileSync(join(folder, name), 'utf8');
}

/** The request target: what stands between the method and the version in the first line. */
const targetOf = (incoming: IncomingMessage): string => incoming.url ?? '/';

/**
 * The address of a request as the function is handed it (8.5): the path and the query as they
 * were sent, after a host that is always the same. The Host header is left out of it, because
 * a header that holds no host, or none at all, would become a part of the path. The server
 * routes by the path of this same address, so that it and the function read one path, and not
 * two.
 */
function addressOf(incoming: IncomingMessage): URL {
  return new URL(`http://localhost${targetOf(incoming)}`);
}

/** The request of Node's server as the web-standard `Request` that a function gets (8.5). */
async function requestOf(incoming: IncomingMessage): Promise<Request> {
  const chunks: Buffer[] = [];
  for await (const chunk of incoming) {
    chunks.push(chunk as Buffer);
  }
  const body = Buffer.concat(chunks);
  const headers = new Headers();
  for (let at = 0; at < incoming.rawHeaders.length; at += 2) {
    headers.append(incoming.rawHeaders[at], incoming.rawHeaders[at + 1]);
  }
  const method = incoming.method ?? 'GET';
  // A `Request` of these two methods has no body, whatever the caller sent along.
  const bodiless = method === 'GET' || method === 'HEAD' || body.length === 0;
  return new Request(addressOf(incoming), {
    method,
    headers,
    body: bodiless ? undefined : body,
  });
}

/** Writes the `Response` of a function to Node's server. */
async function send(response: Response, outgoing: ServerResponse): Promise<void> {
  outgoing.statusCode = response.status;
  response.headers.forEach((value, name) => {
    if (name !== 'set-cookie') {
      outgoing.setHeader(name, value);
    }
  });
  // A cookie is a header of its own, and is never joined with another.
  const cookies = response.headers.getSetCookie();
  if (cookies.length > 0) {
    outgoing.setHeader('set-cookie', cookies);
  }
  outgoing.end(Buffer.from(await response.arrayBuffer()));
}

async function answer(
  handlers: Handlers,
  incoming: IncomingMessage,
  outgoing: ServerResponse,
): Promise<void> {
  // A request target of another form than a path is not routed: it has no path to route by.
  if (!targetOf(incoming).startsWith('/')) {
    outgoing.statusCode = 400;
    outgoing.setHeader('content-type', 'text/plain; charset=utf-8');
    outgoing.end('The test server takes a request target that starts with a slash.');
    return;
  }
  const { pathname } = addressOf(incoming);

  const file = staticFile(pathname);
  if (file !== null) {
    outgoing.statusCode = 200;
    outgoing.setHeader('content-type', 'text/plain; charset=utf-8');
    outgoing.end(file);
    return;
  }

  const name = functionAt(pathname);
  if (name === null) {
    // What Vercel answers by itself when nothing takes a path. It is not the engine's answer,
    // and a test that gets it has found a path that the last rewrite does not catch.
    outgoing.statusCode = 404;
    outgoing.setHeader('content-type', 'text/plain; charset=utf-8');
    outgoing.end('The platform found nothing at this path.');
    return;
  }
  await send(await handlers[name](await requestOf(incoming)), outgoing);
}

/**
 * What supertest calls: `request(serve(handlers)).get('/api/v1/folders')`. A handler answers
 * every failure in the error envelope (3.1). Should one throw instead, the answer here says so
 * in plain text, and the test that expected the envelope fails.
 */
export function serve(handlers: Handlers): RequestListener {
  return (incoming, outgoing) => {
    answer(handlers, incoming, outgoing).catch((failure: unknown) => {
      outgoing.statusCode = 500;
      outgoing.setHeader('content-type', 'text/plain; charset=utf-8');
      outgoing.end(`The handler threw: ${String(failure)}`);
    });
  };
}
