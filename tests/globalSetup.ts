/**
 * Runs once, before `npm run test:db` loads a test (jest.db.config.js names this file).
 *
 * The database tests may empty the database they run on (CONTRACT.md 8.3). So nothing is loaded
 * until the check in `helpers/test-database.ts` has found the three TEST_SUPABASE_ variables and
 * has seen that they do not name the engine's own database. A refusal ends the command with its
 * words, and no test runs.
 *
 * Jest calls this file only when it has found a test file. Given a name that no file of
 * `tests/integration/` has, the command ends with Jest's `No tests found`, and the check is not
 * asked.
 *
 * `npm test` does not come through here: it needs no variable, no database and no network (7.1,
 * 7.3).
 *
 * The course's repository has a `tests/globalSetup.js` in this place, which loads `.env` for all
 * of its tests. Its header says that the file must be plain JavaScript. Jest compiles this file as
 * it compiles a test, so it is TypeScript here and the type check covers it (D29, D30).
 */
import { testDatabaseOf } from './helpers/test-database';

export default function globalSetup(_globalConfig: unknown, projectConfig: { rootDir: string }): void {
  testDatabaseOf(projectConfig.rootDir, process.env);
}
