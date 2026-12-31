/**
 * The stores on Supabase, on a real database (CONTRACT.md 7.2, 8.3). They pass the tests that the
 * stores in memory pass, so what `npm test` shows of the engine with the one kind holds for the
 * other. The tables, the SQL functions and the locks that the migrations make are at work here, and
 * nowhere else in the tests.
 */
import { describeSupabaseStores } from '../helpers/supabase-stores-suite';
import { createTestStores, deleteTestAccounts } from '../helpers/test-stores';

afterAll(deleteTestAccounts);

describeSupabaseStores('on Supabase', createTestStores);
