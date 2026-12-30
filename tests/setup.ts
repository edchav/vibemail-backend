/**
 * Runs before every test file of `npm test` (jest.config.js names this file).
 *
 * `npm test` needs no network (CONTRACT.md 2.2, 7.1). The guard of `helpers/no-network.ts` refuses
 * every connection that leaves this machine, and a test that tried one fails.
 *
 * The course's repository has a `tests/setup.ts` in this place. It stops the tests when a variable
 * of the database is missing. The tests of `npm test` need no variable, so this file has another
 * job (D29).
 */
import { failOnNetworkAttempts, refuseNetwork } from './helpers/no-network';

refuseNetwork();

afterEach(failOnNetworkAttempts);
