/**
 * The function for `GET` and `POST /api/v1/messages`: the list, and sending a message (CONTRACT.md
 * 4.2, 4.3, 8.5). The logic is in `src/read/` and `src/send/`.
 */
import { waitUntil } from '@vercel/functions';

import { createSupabaseStores } from '../../../src/db';
import { createHandlers } from '../../../src/handlers';

const { messages } = createHandlers({ env: process.env, stores: createSupabaseStores, fetch, waitUntil });

export default { fetch: messages };
