/**
 * Runs before every test file of `npm run test:db` (jest.db.config.js names this file).
 *
 * A database test reaches the Supabase instance kept for tests, and nothing else beyond this
 * machine: Graph and Microsoft's token endpoint stay faked there too (CONTRACT.md 2.2, 8.3). So
 * the guard of `helpers/no-network.ts` lets one host through, the host of TEST_SUPABASE_URL.
 * `globalSetup.ts` has already refused to start when that is the address of the engine's own
 * database. It cannot tell whether any other database is the one kept for tests.
 */
import { join } from 'node:path';

import { failOnNetworkAttempts, refuseNetwork } from './helpers/no-network';
import { testDatabaseHost } from './helpers/test-database';

refuseNetwork([testDatabaseHost(join(__dirname, '..'), process.env)]);

// A test of the stores makes up to about sixty calls, one after another, and the test database may
// be a hosted project (8.3), which answers over the internet. Jest's five seconds can be too short.
jest.setTimeout(60_000);

afterEach(failOnNetworkAttempts);
