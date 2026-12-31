/**
 * The function for `POST /api/cron/maintenance`, the daily run over every account (CONTRACT.md 4.9,
 * 8.5). The schedule in `vercel.json` calls it. The logic is in `src/cron/maintenance.ts`.
 */
import { waitUntil } from '@vercel/functions';

import { createSupabaseStores } from '../../src/db';
import { createHandlers } from '../../src/handlers';

const { cron } = createHandlers({ env: process.env, stores: createSupabaseStores, fetch, waitUntil });

export default { fetch: cron };
