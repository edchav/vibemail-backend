/**
 * The function for `GET` and `PATCH /api/v1/messages/{id}`: one message, and marking it read
 * (CONTRACT.md 4.6, 4.4, 8.5). A rewrite of `vercel.json` leads here, and the handler reads the id
 * from the path that the caller sent. The course's file is named `[id].ts`. That name does not work
 * here: the rewrite for unknown paths would take its requests (8.5, D29). The logic is in
 * `src/read/`.
 */
import { waitUntil } from '@vercel/functions';

import { createSupabaseStores } from '../../../src/db';
import { createHandlers } from '../../../src/handlers';

const { message } = createHandlers({ env: process.env, stores: createSupabaseStores, fetch, waitUntil });

export default { fetch: message };
