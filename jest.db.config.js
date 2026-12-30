const unit = require('./jest.config');

/**
 * `npm run test:db`: the tests that run on the Supabase instance kept for tests (CONTRACT.md 7.1,
 * 8.3). `npm test` uses jest.config.js and never comes here, so it needs no database (7.3).
 *
 * Everything but the three lines below is the configuration of `npm test`.
 *
 * @type {import('jest').Config}
 */
module.exports = {
  ...unit,
  testMatch: ['**/tests/integration/**/*.test.ts'],
  // Refuses to start without the three TEST_SUPABASE_ variables, or on the engine's own database.
  // Jest asks it only when it has found a test file.
  globalSetup: '<rootDir>/tests/globalSetup.ts',
  // Lets a test reach the test database, and no other machine.
  setupFilesAfterEnv: ['<rootDir>/tests/setup.db.ts'],
};
