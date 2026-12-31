/**
 * The function for `POST /webhook/graph`, which Microsoft calls when the mail of an account has
 * changed (CONTRACT.md 4.8, 8.5). A rewrite of `vercel.json` leads here. The logic is in
 * `src/webhook/graph.ts`.
 */
import { waitUntil } from '@vercel/functions';

import { createSupabaseStores } from '../../src/db';
import { createHandlers } from '../../src/handlers';

const { webhook } = createHandlers({ env: process.env, stores: createSupabaseStores, fetch, waitUntil });

export default { fetch: webhook };
