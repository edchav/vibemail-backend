/**
 * The function for `GET /api/v1/auth/microsoft/callback`, where Microsoft sends the browser after a
 * sign-in (CONTRACT.md 4.1, 8.5). The logic is in `src/auth/callback.ts`.
 */
import { waitUntil } from '@vercel/functions';

import { createSupabaseStores } from '../../../../src/db';
import { createHandlers } from '../../../../src/handlers';

const { callback } = createHandlers({ env: process.env, stores: createSupabaseStores, fetch, waitUntil });

export default { fetch: callback };
