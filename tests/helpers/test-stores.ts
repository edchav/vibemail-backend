/**
 * The stores of the engine on the Supabase instance kept for tests (CONTRACT.md 8.3), for the files
 * of `tests/integration/`.
 *
 * The contract lets those tests empty their database. They delete no more than the accounts they
 * have made, and every other row goes with its account (6.1 to 6.6): the check behind
 * `testDatabaseOf` cannot tell whether an address is that of the instance kept for tests, so a wrong
 * one must not cost what the database behind it holds. A run that is cut off leaves its accounts.
 * No later run minds them, because every test makes ids of its own.
 */
import { createSupabaseStores } from '../../src/db';
import type { Stores } from '../../src/db';
import { createDatabaseClient, done } from '../../src/db/client';
import { ROOT } from './repository';
import { testDatabaseOf } from './test-database';

export const TEST_DATABASE = testDatabaseOf(ROOT, process.env);

/** The ids under which the tests of one file have signed in. */
const made = new Set<string>();

/** The stores with the secret key, as a file in `api/` makes them. */
export function createTestStores(): Stores {
  const stores = createSupabaseStores(TEST_DATABASE);
  return {
    ...stores,
    accounts: {
      ...stores.accounts,
      saveSignIn: (signIn) => {
        made.add(signIn.accountId);
        return stores.accounts.saveSignIn(signIn);
      },
    },
  };
}

/** For `afterAll`: deletes the accounts that the tests of this file have made. */
export async function deleteTestAccounts(): Promise<void> {
  const client = createDatabaseClient(TEST_DATABASE, fetch);
  const ids = [...made];
  // The filter goes into the address of the request, so the ids go in small groups (6.7).
  for (let start = 0; start < ids.length; start += 50) {
    await done(client.from('accounts').delete().in('id', ids.slice(start, start + 50)));
  }
}
