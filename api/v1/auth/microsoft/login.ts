/**
 * The function for `GET /api/v1/auth/microsoft/login`, which starts a sign-in (CONTRACT.md 4.5,
 * 8.5). The logic is in `src/auth/login.ts`.
 */
import { waitUntil } from '@vercel/functions';

import { createSupabaseStores } from '../../../../src/db';
import { createHandlers } from '../../../../src/handlers';

const { login } = createHandlers({ env: process.env, stores: createSupabaseStores, fetch, waitUntil });

export default { fetch: login };
