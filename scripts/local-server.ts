/**
 * The local server (CONTRACT.md 8.5, D37): the functions of `api/` in one process on the owner's
 * machine, at the paths that Vercel gives them. `dev.ts` starts it with the real function files. The
 * tests put handlers of their own behind it (`tests/helpers/http-server.ts`), so what they show of
 * the routes they show of this server.
 *
 * A request is routed as Vercel's documentation says Vercel routes one:
 *
 * 1. A path at which a file is served goes to that file: a file of `public/`, or the function of
 *    a file of `api/`.
 * 2. Any other path goes through the rewrites of `vercel.json`, in their order. The first whose
 *    source matches names the function.
 * 3. The function gets the request as it was sent. After a rewrite it still sees the path that
 *    the caller sent, and not the destination of the rewrite.
 *
 * The stub check of 8.5 showed that `vercel dev` routes every path of the contract so. It also
 * showed four things that this server does not copy, and no client of the engine needs one of them:
 *
 * - A rewrite adds to the query what its source names, as `id=…` for `/api/v1/messages/:id`. The
 *   engine takes the id from the path alone, and a test sends another `id` in the query.
 * - A path with `//` in it is answered with a `301` to the path with one slash. Here two slashes are
 *   a part of the path, so `//x/webhook/graph` is no path of the webhook.
 * - The function is chosen by the path as it was written, also where a `..` in it leads elsewhere.
 *   Here the server routes by the path that the function is handed. A web-standard `Request`
 *   resolves a segment of one or two dots, also when it is written as `%2e`, and takes a backslash
 *   for a slash. So `/x/../webhook/graph` is the path of the webhook, for both alike.
 * - A function is also asked at the path of its file with the ending `.ts`, or with a slash at
 *   the end. It answers `404 NOT_FOUND` there, and here `api/not-found.ts` answers the same.
 *
 * The address that a function is handed has the host `localhost`, whatever host the caller named.
 * The engine reads no host from a request.
 *
 * The server writes nothing about a request that is answered. The address of a handshake holds a
 * `validationToken`, and that of the callback the code of a sign-in, and neither may be logged (3.7).
 *
 * Where this differs from the course's repository (D29): there the engine runs under `vercel dev`,
 * and there is no folder `scripts/`. Under `vercel dev` Microsoft's handshake fails (8.5).
 */
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { createServer } from 'node:http';
import type { IncomingMessage, RequestListener, Server, ServerResponse } from 'node:http';
import type { AddressInfo } from 'node:net';
import { join } from 'node:path';

import type { Handler } from '../src/middleware/error';
import { consoleLog, failureFields } from '../src/middleware/log';

/** The functions, each under the path of its file from the root, such as `api/v1/folders.ts`. */
export type Functions = Readonly<Record<string, Handler>>;

export interface Served {
  /** The folder that holds `vercel.json` and `public/`. */
  root: string;
  functions: Functions;
}

export interface Rewrite {
  source: string;
  destination: string;
}

/** The rewrites of the `vercel.json` in this folder, in their order. */
export function rewritesIn(root: string): Rewrite[] {
  const { rewrites = [] } = JSON.parse(readFileSync(join(root, 'vercel.json'), 'utf8')) as {
    rewrites?: Rewrite[];
  };
  return rewrites;
}

/**
 * The paths at which Vercel serves the function of a file: the path of the file without its
 * extension. A file named `index` is served at the path of its folder. It is served under its
 * own name here as well, so that the tests show what the engine answers there.
 */
export function servedAt(file: string): string[] {
  const path = `/${file.replace(/\.ts$/, '')}`;
  return path.endsWith('/index') ? [path.slice(0, -'/index'.length), path] : [path];
}

const PARAMETER = /^:[A-Za-z_]+$/;
const ANYTHING = '(.*)';

/**
 * The source of a rewrite as a pattern. `:name` stands for one segment of a path, `(.*)` for
 * anything at all, and every other character for itself. These are the forms that the
 * contract's `vercel.json` uses. A source in another form is refused: this server would not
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
        throw new Error(`The local server cannot read the source ${source} of a rewrite.`);
      }
      return part.replace(/[.]/g, '\\.');
    })
    .join('');
  return new RegExp(`^${pattern}$`);
}

/** The file whose function answers at a path, or null when no file and no rewrite takes it. */
export function fileAt(
  pathname: string,
  files: readonly string[],
  rewrites: readonly Rewrite[],
): string | null {
  const servedAs = (path: string): string | undefined =>
    files.find((file) => servedAt(file).includes(path));

  const own = servedAs(pathname);
  if (own !== undefined) {
    return own;
  }
  const rewrite = rewrites.find(({ source }) => patternOf(source).test(pathname));
  if (rewrite === undefined) {
    return null;
  }
  const behind = servedAs(rewrite.destination);
  if (behind === undefined) {
    throw new Error(`The rewrite of ${rewrite.source} leads to no function.`);
  }
  return behind;
}

/** The file of `public/` that is served at a path, as its text. Null when there is none. */
function staticFile(root: string, pathname: string): string | null {
  const folder = join(root, 'public');
  if (!existsSync(folder)) {
    return null;
  }
  const name = readdirSync(folder).find((file) => `/${file}` === pathname);
  return name === undefined ? null : readFileSync(join(folder, name), 'utf8');
}

/** Vercel refuses a larger body before a function sees it (3.6). */
const LARGEST_BODY = 4.5 * 1024 * 1024;

/**
 * The body of a request, read to its end: an answer in the middle of an upload would break the
 * connection (8.5). Null when it is too large. What goes over the limit is not kept, so that no
 * caller can fill the memory of the machine through the tunnel.
 */
async function bodyOf(incoming: IncomingMessage): Promise<Buffer | null> {
  const chunks: Buffer[] = [];
  let size = 0;
  for await (const chunk of incoming) {
    const piece = chunk as Buffer;
    size += piece.length;
    if (size <= LARGEST_BODY) {
      chunks.push(piece);
    }
  }
  return size > LARGEST_BODY ? null : Buffer.concat(chunks);
}

/** The request of Node's server as the web-standard `Request` that a function gets (8.5). */
function requestOf(incoming: IncomingMessage, address: URL, body: Buffer): Request {
  const headers = new Headers();
  for (let at = 0; at < incoming.rawHeaders.length; at += 2) {
    headers.append(incoming.rawHeaders[at], incoming.rawHeaders[at + 1]);
  }
  const method = incoming.method ?? 'GET';
  // A `Request` of these two methods has no body, whatever the caller sent along.
  const bodiless = method === 'GET' || method === 'HEAD' || body.length === 0;
  return new Request(address, { method, headers, body: bodiless ? undefined : body });
}

/** Writes the `Response` of a function to Node's server. */
async function send(response: Response, outgoing: ServerResponse): Promise<void> {
  const body = Buffer.from(await response.arrayBuffer());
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
  outgoing.end(body);
}

/** An answer of the server itself, or a file of `public/`, whose one file is a text. */
function sendText(outgoing: ServerResponse, status: number, text: string): void {
  outgoing.statusCode = status;
  outgoing.setHeader('content-type', 'text/plain; charset=utf-8');
  outgoing.end(text);
}

/** What answers every request to the server. `vercel.json` is read once, here. */
export function listenerOf({ root, functions }: Served): RequestListener {
  const files = Object.keys(functions);
  const rewrites = rewritesIn(root);

  async function answer(incoming: IncomingMessage, outgoing: ServerResponse): Promise<void> {
    // A request target of another form than a path, such as the whole address that a proxy is
    // sent, has no path to route by.
    const target = incoming.url ?? '/';
    if (!target.startsWith('/')) {
      sendText(outgoing, 400, 'This server takes a request target that starts with a slash.');
      return;
    }
    // The Host header is left out of the address: one that holds no host would become a part of
    // the path.
    const address = new URL(`http://localhost${target}`);

    const text = staticFile(root, address.pathname);
    if (text !== null) {
      sendText(outgoing, 200, text);
      return;
    }
    const file = fileAt(address.pathname, files, rewrites);
    if (file === null) {
      // What Vercel answers by itself when nothing takes a path. The last rewrite takes every
      // path, so whoever gets this answer has found a fault in `vercel.json`.
      sendText(outgoing, 404, 'The platform found nothing at this path.');
      return;
    }
    const body = await bodyOf(incoming);
    if (body === null) {
      sendText(outgoing, 413, 'The request body is over 4.5 MB.');
      return;
    }
    await send(await functions[file](requestOf(incoming, address, body)), outgoing);
  }

  return (incoming, outgoing) => {
    answer(incoming, outgoing).catch((failure: unknown) => {
      // The caller went away before its request had ended. Nobody is left to answer.
      if (outgoing.destroyed) {
        return;
      }
      consoleLog('error', 'function-failed', failureFields(failure));
      sendText(outgoing, 500, 'The function failed. The log names the failure.');
    });
  };
}

const listen = (listener: RequestListener, host: string, port: number): Promise<Server> =>
  new Promise((resolve, reject) => {
    const server = createServer(listener);
    server.once('error', reject);
    server.listen({ host, port }, () => resolve(server));
  });

const isMissing = (error: unknown): boolean =>
  ['EADDRNOTAVAIL', 'EAFNOSUPPORT'].includes((error as NodeJS.ErrnoException).code ?? '');

/**
 * Starts the server, for this machine alone. `localhost` has two addresses, and a caller may try
 * only one of them, so it listens at both. Not every machine has the second. With the port 0 the
 * system chooses one. Rejects when the port is taken at either address, and then listens at none.
 */
export async function start(served: Served, port: number): Promise<Server[]> {
  const listener = listenerOf(served);
  const first = await listen(listener, '127.0.0.1', port);
  try {
    return [first, await listen(listener, '::1', (first.address() as AddressInfo).port)];
  } catch (error) {
    if (isMissing(error)) {
      return [first];
    }
    await new Promise((closed) => first.close(closed));
    throw error;
  }
}
