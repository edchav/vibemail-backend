/**
 * The function for `GET /api/v1/folders`, the folders of the mirror (CONTRACT.md 4.7, 8.5). The logic
 * is in `src/read/`.
 */
import { waitUntil } from '@vercel/functions';

import { createSupabaseStores } from '../../src/db';
import { createHandlers } from '../../src/handlers';

const { folders } = createHandlers({ env: process.env, stores: createSupabaseStores, fetch, waitUntil });

export default { fetch: folders };
