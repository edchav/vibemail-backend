/** @type {import('jest').Config} */
module.exports = {
  testEnvironment: 'node',
  rootDir: '.',
  // `npm test` runs the tests that need no database and no network (CONTRACT.md 7.1).
  // No <rootDir> in this pattern: on Windows, Jest then finds no test in a working tree whose
  // path has a folder that starts with a dot, such as .claude/worktrees/<name>.
  testMatch: ['**/tests/unit/**/*.test.ts'],
  // Refuses every connection that leaves this machine, and fails the test that tried one.
  setupFilesAfterEnv: ['<rootDir>/tests/setup.ts'],
  // TypeScript 7: @swc/jest compiles the tests and checks no types (D30).
  // `npx tsc --noEmit -p tsconfig.test.json` checks them.
  // useDefineForClassFields is off because the compiler has it off for ES2020, the target in
  // tsconfig.json. With it on, a class behaves differently here than in the compiled engine.
  transform: {
    '^.+\\.ts$': [
      '@swc/jest',
      {
        jsc: {
          parser: { syntax: 'typescript' },
          transform: { useDefineForClassFields: false },
        },
      },
    ],
  },
  // Other working trees live below .claude/worktrees/. Their files are not this tree's.
  testPathIgnorePatterns: ['/node_modules/', '<rootDir>/.claude/'],
  modulePathIgnorePatterns: ['<rootDir>/.claude/'],
  watchPathIgnorePatterns: ['<rootDir>/.claude/'],
  clearMocks: true,
  restoreMocks: true,
};
