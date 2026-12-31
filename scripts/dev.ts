/**
 * `npm run dev`: the engine on the owner's machine (CONTRACT.md 8.5, D37). The command compiles the
 * repository into `dist/` and runs this file from there, with the variables of `.env` (8.1). The
 * function files find those variables in their process, as they do on Vercel. A change to the code
 * or to `.env` takes effect after a restart.
 *
 * Node does not run the sources themselves, because their imports leave out the ending of a file.
 */
import type { AddressInfo } from 'node:net';

import maintenance from '../api/cron/maintenance';
import notFound from '../api/not-found';
import callback from '../api/v1/auth/microsoft/callback';
import login from '../api/v1/auth/microsoft/login';
import folders from '../api/v1/folders';
import messages from '../api/v1/messages';
import message from '../api/v1/messages/item';
import graph from '../api/webhook/graph';
import type { Env } from '../src/middleware/config';
import { start } from './local-server';
import type { Functions } from './local-server';

/** Every file of `api/` with its function. A test holds the list to the files that there are. */
export const FUNCTIONS: Functions = {
  'api/cron/maintenance.ts': maintenance.fetch,
  'api/not-found.ts': notFound.fetch,
  'api/v1/auth/microsoft/callback.ts': callback.fetch,
  'api/v1/auth/microsoft/login.ts': login.fetch,
  'api/v1/folders.ts': folders.fetch,
  'api/v1/messages/index.ts': messages.fetch,
  'api/v1/messages/item.ts': message.fetch,
  'api/webhook/graph.ts': graph.fetch,
};

/** The port that `PORT` names, or 3000. A line of `.env` without a value names none. */
export const portOf = (env: Env): number => Number(env.PORT || 3000);

async function run(): Promise<void> {
  const [server] = await start({ root: process.cwd(), functions: FUNCTIONS }, portOf(process.env));
  const { port } = server.address() as AddressInfo;
  console.info(`The engine answers at http://localhost:${port}. Ctrl+C stops it.`);
}

// Only when this file is the program, and not when a test loads it.
if (require.main === module) {
  run().catch((failure: unknown) => {
    console.error(String(failure));
    process.exitCode = 1;
  });
}
