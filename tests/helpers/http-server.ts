/**
 * The engine's handlers behind the local server (CONTRACT.md 8.5), so that supertest can call them
 * at the paths of the contract. The server is the one that `npm run dev` starts. It routes as
 * Vercel's documentation says Vercel does, and its header says where `vercel dev` was seen to do
 * more (`scripts/local-server.ts`). So the tests behind this helper show that the engine answers
 * rightly if a deployment of Vercel routes this way. They do not show that it does.
 *
 * `npm run dev` gives the server the function files of `api/`. A test gives it the handlers of its
 * own world here, with stores in memory and a faked Microsoft. That the files themselves export
 * these handlers is shown in `tests/unit/function-files.test.ts`.
 */
import { readFileSync } from 'node:fs';
import type { RequestListener } from 'node:http';
import { join } from 'node:path';

import { fileAt, listenerOf, patternOf, rewritesIn, servedAt } from '../../scripts/local-server';
import type { Rewrite } from '../../scripts/local-server';
import type { Handlers } from '../../src/handlers';
import type { Handler } from '../../src/middleware/error';
import { ROOT } from './repository';

export { patternOf, servedAt };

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

/** `vercel.json` as it is in the repository. */
export function vercelJson(): Record<string, unknown> {
  return JSON.parse(readFileSync(join(ROOT, 'vercel.json'), 'utf8')) as Record<string, unknown>;
}

/** The rewrites of `vercel.json`, in their order. */
export const rewrites = (): Rewrite[] => rewritesIn(ROOT);

/** The handler that the server gives a path to, or null when no file and no rewrite takes it. */
export function functionAt(pathname: string): keyof Handlers | null {
  const files = FUNCTION_FILES.map(([file]) => file);
  const at = fileAt(pathname, files, rewrites());
  return FUNCTION_FILES.find(([file]) => file === at)?.[1] ?? null;
}

/**
 * A handler answers every failure in the error envelope (3.1). Should one throw instead, the
 * answer here says what it threw, and the test that expected the envelope fails with it.
 */
const telling =
  (handler: Handler): Handler =>
  async (request) => {
    try {
      return await handler(request);
    } catch (failure) {
      return new Response(`The handler threw: ${String(failure)}`, { status: 500 });
    }
  };

/** What supertest calls: `request(serve(handlers)).get('/api/v1/folders')`. */
export function serve(handlers: Handlers): RequestListener {
  return listenerOf({
    root: ROOT,
    functions: Object.fromEntries(
      FUNCTION_FILES.map(([file, name]) => [file, telling(handlers[name])]),
    ),
  });
}
