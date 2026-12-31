import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { parseEnv } from 'node:util';

import globalSetup from '../globalSetup';
import { isRefusedHost } from '../helpers/no-network';
import { textOf } from '../helpers/repository';
import {
  engineDatabaseUrls,
  localEnv,
  readTestDatabase,
  testDatabaseHost,
  testDatabaseOf,
} from '../helpers/test-database';

// `npm run test:db` runs the tests of tests/integration on the Supabase instance kept for tests
// (CONTRACT.md 7.1, 8.3). Those tests may empty their database. So the command connects with the
// three TEST_SUPABASE_ variables and with nothing else, and it refuses to run when one of them is
// missing or when TEST_SUPABASE_URL is the engine's own SUPABASE_URL. It reads the variables from
// a git-ignored .env.local in the working tree (8.1). The check needs no database, so it is
// tested here, where `npm test` runs it.

const TEST_INSTANCE = {
  TEST_SUPABASE_URL: 'https://the-test-instance.supabase.co',
  TEST_SUPABASE_SERVICE_ROLE_KEY: 'the-secret-key-of-the-test-instance',
  TEST_SUPABASE_ANON_KEY: 'the-public-key-of-the-test-instance',
};
const NAMES = Object.keys(TEST_INSTANCE);
const SETTINGS = {
  url: TEST_INSTANCE.TEST_SUPABASE_URL,
  serviceRoleKey: TEST_INSTANCE.TEST_SUPABASE_SERVICE_ROLE_KEY,
  anonKey: TEST_INSTANCE.TEST_SUPABASE_ANON_KEY,
};
const ENGINE_URL = 'https://the-development-project.supabase.co';

function failureOf(work: () => unknown): Error {
  try {
    work();
  } catch (error) {
    if (error instanceof Error) {
      return error;
    }
  }
  throw new Error('Expected a refusal, and there was none.');
}

const folders: string[] = [];

/** A folder that stands for a working tree, with the files a test gives it. */
function workingTree(files: Record<string, string>): string {
  const folder = mkdtempSync(join(tmpdir(), 'vibemail-test-database-'));
  folders.push(folder);
  for (const [name, text] of Object.entries(files)) {
    writeFileSync(join(folder, name), text);
  }
  return folder;
}

const envFile = (values: Record<string, string>): string =>
  Object.entries(values)
    .map(([name, value]) => `${name}=${value}\n`)
    .join('');

afterEach(() => {
  for (const folder of folders.splice(0)) {
    rmSync(folder, { recursive: true, force: true });
  }
});

describe('the three variables of the test database (8.3)', () => {
  test('reads the address and the two keys of the instance kept for tests', () => {
    expect(readTestDatabase(TEST_INSTANCE, [ENGINE_URL])).toEqual(SETTINGS);
  });

  test.each(NAMES)('refuses to run when %s is missing', (name) => {
    const refusal = failureOf(() => readTestDatabase({ ...TEST_INSTANCE, [name]: undefined }, []));

    expect(refusal.message).toMatch(new RegExp(`^npm run test:db does not run: ${name} is not set\\.`));
  });

  test.each(NAMES)('refuses to run when %s is empty', (name) => {
    const refusal = failureOf(() => readTestDatabase({ ...TEST_INSTANCE, [name]: '' }, []));

    expect(refusal.message).toMatch(new RegExp(`^npm run test:db does not run: ${name} is not set\\.`));
  });

  test('names every missing variable at once', () => {
    const refusal = failureOf(() => readTestDatabase({}, []));

    expect(refusal.message).toMatch(
      /^npm run test:db does not run: TEST_SUPABASE_URL, TEST_SUPABASE_SERVICE_ROLE_KEY and TEST_SUPABASE_ANON_KEY are not set\./,
    );
  });

  test('says where the variables belong', () => {
    const refusal = failureOf(() => readTestDatabase({}, []));

    expect(refusal.message).toContain('.env.local');
    expect(refusal.message).toContain('CONTRACT.md 8.1');
  });

  test("refuses to run on the engine's own database", () => {
    const refusal = failureOf(() =>
      readTestDatabase(TEST_INSTANCE, [TEST_INSTANCE.TEST_SUPABASE_URL]),
    );

    expect(refusal.message).toMatch(
      /^npm run test:db does not run: TEST_SUPABASE_URL is the address that SUPABASE_URL has\./,
    );
    expect(refusal.message).toContain('CONTRACT.md 8.3');
  });

  test.each([
    ['a slash at the end', 'https://the-test-instance.supabase.co/'],
    ['capital letters in the host', 'https://The-Test-Instance.Supabase.CO'],
    ['the port that https has anyway', 'https://the-test-instance.supabase.co:443'],
    ['white space around it', '  https://the-test-instance.supabase.co  '],
    ['http where the tests have https', 'http://the-test-instance.supabase.co'],
    ['no scheme at all', 'The-Test-Instance.supabase.co/'],
    ['a dot at the end of the host', 'https://the-test-instance.supabase.co.'],
  ])("takes the engine's address with %s as the same database", (_what, engineUrl) => {
    expect(() => readTestDatabase(TEST_INSTANCE, [engineUrl])).toThrow(/SUPABASE_URL has/);
  });

  // A local stack can be named in more than one way, and each of them is this machine.
  test.each([
    ['localhost', 'http://localhost:54321'],
    ['a name under .localhost', 'http://supabase.localhost:54321'],
    ['localhost with a dot at its end', 'http://localhost.:54321'],
    ['another address that starts with 127', 'http://127.8.9.10:54321'],
    ['the IPv6 address of this machine', 'http://[::1]:54321'],
    ['0.0.0.0', 'http://0.0.0.0:54321'],
    ['the IPv6 address that stands for every address', 'http://[::]:54321'],
  ])('takes %s and 127.0.0.1 for one database, whichever of the two has which', (_what, other) => {
    const address = 'http://127.0.0.1:54321';

    expect(() =>
      readTestDatabase({ ...TEST_INSTANCE, TEST_SUPABASE_URL: address }, [other]),
    ).toThrow(/SUPABASE_URL has/);
    expect(() =>
      readTestDatabase({ ...TEST_INSTANCE, TEST_SUPABASE_URL: other }, [address]),
    ).toThrow(/SUPABASE_URL has/);
  });

  test('another port on this machine is another database, by whatever name', () => {
    const local = { ...TEST_INSTANCE, TEST_SUPABASE_URL: 'http://localhost:54321' };

    expect(readTestDatabase(local, ['http://127.0.0.1:54421', 'http://[::1]:54421']).url).toBe(
      'http://localhost:54321',
    );
  });

  test("refuses when any one of the engine's addresses is the test database", () => {
    expect(() =>
      readTestDatabase(TEST_INSTANCE, [ENGINE_URL, TEST_INSTANCE.TEST_SUPABASE_URL]),
    ).toThrow(/SUPABASE_URL has/);
  });

  test('runs when the engine has another database, or none that is known', () => {
    expect(readTestDatabase(TEST_INSTANCE, [ENGINE_URL])).toEqual(SETTINGS);
    expect(readTestDatabase(TEST_INSTANCE, [])).toEqual(SETTINGS);
    expect(readTestDatabase(TEST_INSTANCE, ['zzz-no-address'])).toEqual(SETTINGS);
  });

  test('another path or another port on the same host is another database', () => {
    const local = { ...TEST_INSTANCE, TEST_SUPABASE_URL: 'http://127.0.0.1:54321' };

    expect(readTestDatabase(local, ['http://127.0.0.1:54421']).url).toBe('http://127.0.0.1:54321');
    expect(() => readTestDatabase(local, ['http://127.0.0.1:54321'])).toThrow(/SUPABASE_URL has/);

    const behindOneHost = { ...TEST_INSTANCE, TEST_SUPABASE_URL: 'https://gateway.example/tests' };

    expect(readTestDatabase(behindOneHost, ['https://gateway.example/development']).url).toBe(
      'https://gateway.example/tests',
    );
    expect(() => readTestDatabase(behindOneHost, ['https://gateway.example/tests/'])).toThrow(
      /SUPABASE_URL has/,
    );
  });

  test.each(['zzz-no-address', 'the-test-instance.supabase.co', 'ftp://the-test-instance.supabase.co'])(
    'refuses an address that is not an http or https address: %s',
    (url) => {
      const refusal = failureOf(() =>
        readTestDatabase({ ...TEST_INSTANCE, TEST_SUPABASE_URL: url }, []),
      );

      expect(refusal.message).toMatch(
        /^npm run test:db does not run: TEST_SUPABASE_URL is not an http or https address\./,
      );
    },
  );

  test('no refusal holds a value', () => {
    const refusals = [
      failureOf(() => readTestDatabase({ ...TEST_INSTANCE, TEST_SUPABASE_ANON_KEY: undefined }, [])),
      failureOf(() => readTestDatabase(TEST_INSTANCE, [TEST_INSTANCE.TEST_SUPABASE_URL])),
      failureOf(() => readTestDatabase({ ...TEST_INSTANCE, TEST_SUPABASE_URL: 'zzz-no-address' }, [])),
    ];

    for (const refusal of refusals) {
      for (const value of [...Object.values(TEST_INSTANCE), 'the-test-instance', 'zzz-no-address']) {
        expect(refusal.message).not.toContain(value);
      }
    }
  });
});

describe('where the variables come from (8.1)', () => {
  test('reads .env.local in the working tree', () => {
    const folder = workingTree({ '.env.local': envFile(TEST_INSTANCE) });

    expect(localEnv(folder, {})).toEqual(TEST_INSTANCE);
  });

  test('a variable that the command was started with comes before the file', () => {
    const folder = workingTree({ '.env.local': envFile(TEST_INSTANCE) });
    const started = { TEST_SUPABASE_URL: 'https://another-instance.supabase.co' };

    expect(localEnv(folder, started)).toEqual({ ...TEST_INSTANCE, ...started });
  });

  test('a variable that the command was started with empty does not hide the file', () => {
    const folder = workingTree({ '.env.local': envFile(TEST_INSTANCE) });

    expect(localEnv(folder, { TEST_SUPABASE_URL: '', TEST_SUPABASE_ANON_KEY: undefined })).toEqual(
      TEST_INSTANCE,
    );
  });

  test('a working tree without .env.local gives what the command was started with', () => {
    expect(localEnv(workingTree({}), TEST_INSTANCE)).toEqual(TEST_INSTANCE);
  });

  test('does not take the test database from .env', () => {
    const folder = workingTree({ '.env': envFile(TEST_INSTANCE) });

    expect(localEnv(folder, {})).toEqual({});
  });

  test("looks for the engine's address in the command, in .env.local and in .env", () => {
    const folder = workingTree({
      '.env.local': envFile({ SUPABASE_URL: 'https://in-env-local.supabase.co' }),
      '.env': envFile({ SUPABASE_URL: 'https://in-env.supabase.co' }),
    });

    expect(engineDatabaseUrls(folder, { SUPABASE_URL: 'https://in-the-command.supabase.co' })).toEqual([
      'https://in-the-command.supabase.co',
      'https://in-env-local.supabase.co',
      'https://in-env.supabase.co',
    ]);
  });

  test('reads a file as a Windows editor may save it, with a byte order mark and CRLF', () => {
    const saved = (values: Record<string, string>): string =>
      `\uFEFF${envFile(values).replace(/\n/g, '\r\n')}`;
    const folder = workingTree({
      '.env.local': saved({ SUPABASE_URL: ENGINE_URL, ...TEST_INSTANCE }),
      '.env': saved({ SUPABASE_URL: 'https://in-env.supabase.co' }),
    });

    expect(engineDatabaseUrls(folder, {})).toEqual([ENGINE_URL, 'https://in-env.supabase.co']);
    expect(localEnv(folder, {})).toEqual({ SUPABASE_URL: ENGINE_URL, ...TEST_INSTANCE });
    expect(() =>
      testDatabaseOf(folder, { TEST_SUPABASE_URL: `${ENGINE_URL}/` }),
    ).toThrow(/SUPABASE_URL has/);
  });

  test('finds no address of the engine where none is written', () => {
    const folder = workingTree({ '.env.local': envFile(TEST_INSTANCE), '.env': 'JWT_SECRET=x\n' });

    expect(engineDatabaseUrls(folder, { SUPABASE_URL: '' })).toEqual([]);
    expect(engineDatabaseUrls(workingTree({}), {})).toEqual([]);
  });
});

describe('the check before a database test is loaded', () => {
  test('lets the tests start on an instance of their own', () => {
    const folder = workingTree({
      '.env.local': envFile({ ...TEST_INSTANCE, SUPABASE_URL: ENGINE_URL }),
    });

    expect(testDatabaseOf(folder, {})).toEqual(SETTINGS);
  });

  test('refuses a working tree with no .env.local and no variables', () => {
    expect(() => testDatabaseOf(workingTree({}), {})).toThrow(/are not set/);
  });

  test('refuses when .env.local gives the tests the address that it has for the engine', () => {
    const folder = workingTree({
      '.env.local': envFile({ ...TEST_INSTANCE, SUPABASE_URL: TEST_INSTANCE.TEST_SUPABASE_URL }),
    });

    expect(() => testDatabaseOf(folder, {})).toThrow(/SUPABASE_URL has/);
  });

  test('refuses when .env.local gives the tests the address that .env has for the engine', () => {
    const folder = workingTree({
      '.env.local': envFile(TEST_INSTANCE),
      '.env': envFile({ SUPABASE_URL: `${TEST_INSTANCE.TEST_SUPABASE_URL}/` }),
    });

    expect(() => testDatabaseOf(folder, {})).toThrow(/SUPABASE_URL has/);
  });

  test('refuses when the command was started with the address that the tests are given', () => {
    const folder = workingTree({ '.env.local': envFile(TEST_INSTANCE) });

    expect(() =>
      testDatabaseOf(folder, { SUPABASE_URL: TEST_INSTANCE.TEST_SUPABASE_URL }),
    ).toThrow(/SUPABASE_URL has/);
  });

  // tests/setup.db.ts names this host to the guard. The test of that file, in no-network.test.ts,
  // gives it a made-up host, so the function that finds the real one is tested here.
  test('the host that the guard lets through is that of the test database, without its port', () => {
    const folder = workingTree({
      '.env.local': envFile({
        ...TEST_INSTANCE,
        TEST_SUPABASE_URL: 'https://The-Test-Instance.supabase.co:6543/',
        SUPABASE_URL: ENGINE_URL,
      }),
    });

    const host = testDatabaseHost(folder, {});

    expect(host).toBe('the-test-instance.supabase.co');
    expect(isRefusedHost('the-test-instance.supabase.co', [host])).toBe(false);
    expect(isRefusedHost(new URL(ENGINE_URL).hostname, [host])).toBe(true);
    expect(isRefusedHost('graph.microsoft.com', [host])).toBe(true);
  });

  test('a test database at an IPv6 address is named so that the guard lets it through', () => {
    const folder = workingTree({
      '.env.local': envFile({ ...TEST_INSTANCE, TEST_SUPABASE_URL: 'http://[fd00::1]:54321' }),
    });

    expect(isRefusedHost('fd00::1', [testDatabaseHost(folder, {})])).toBe(false);
  });

  test('no host is named for a working tree that the check refuses', () => {
    const onTheEngine = workingTree({
      '.env.local': envFile({ ...TEST_INSTANCE, SUPABASE_URL: TEST_INSTANCE.TEST_SUPABASE_URL }),
    });

    expect(() => testDatabaseHost(workingTree({}), {})).toThrow(/are not set/);
    expect(() => testDatabaseHost(onTheEngine, {})).toThrow(/SUPABASE_URL has/);
  });

  test('Jest asks the check for the folder of the project, with the variables of the command', () => {
    const watched = [...NAMES, 'SUPABASE_URL'];
    const kept = watched.map((name) => [name, process.env[name]] as const);
    for (const name of watched) {
      delete process.env[name];
    }

    try {
      const without = workingTree({});
      const withFile = workingTree({ '.env.local': envFile(TEST_INSTANCE) });

      expect(() => globalSetup(undefined, { rootDir: without })).toThrow(/are not set/);
      expect(() => globalSetup(undefined, { rootDir: withFile })).not.toThrow();

      process.env.SUPABASE_URL = TEST_INSTANCE.TEST_SUPABASE_URL;
      expect(() => globalSetup(undefined, { rootDir: withFile })).toThrow(/SUPABASE_URL has/);
    } finally {
      for (const [name, value] of kept) {
        if (value === undefined) {
          delete process.env[name];
        } else {
          process.env[name] = value;
        }
      }
    }
  });
});

describe('the two commands (7.2, 7.3)', () => {
  const scripts = (): Record<string, string> =>
    (JSON.parse(textOf('package.json')) as {
      scripts: Record<string, string>;
    }).scripts;
  const unitConfig = (): Record<string, unknown> =>
    jest.requireActual<Record<string, unknown>>('../../jest.config.js');
  const databaseConfig = (): Record<string, unknown> =>
    jest.requireActual<Record<string, unknown>>('../../jest.db.config.js');

  test('npm test runs the tests of tests/unit alone and asks for no variable', () => {
    expect(scripts().test).toBe('jest --runInBand');
    expect(unitConfig().testMatch).toEqual(['**/tests/unit/**/*.test.ts']);
    expect(unitConfig().globalSetup).toBeUndefined();
  });

  test('npm run test:db runs the tests of tests/integration, one after another, behind the check', () => {
    expect(scripts()['test:db']).toBe('jest --runInBand --config jest.db.config.js');
    expect(databaseConfig().testMatch).toEqual(['**/tests/integration/**/*.test.ts']);
    expect(databaseConfig().globalSetup).toBe('<rootDir>/tests/globalSetup.ts');
  });

  test('the database tests are compiled and found as the others are', () => {
    const { testMatch: unitMatch, setupFilesAfterEnv: unitSetup, ...shared } = unitConfig();
    const {
      testMatch: databaseMatch,
      setupFilesAfterEnv: databaseSetup,
      globalSetup: check,
      ...rest
    } = databaseConfig();

    expect(rest).toEqual(shared);
    expect([unitMatch, unitSetup, databaseMatch, databaseSetup, check]).not.toContain(undefined);
  });
});

describe('the files around the variables (7.4, 8.1)', () => {
  test('.env.example has the names of the table in 8.1, and no others', () => {
    const contract = textOf('CONTRACT.md').replace(/\r\n/g, '\n');
    const variables = contract.slice(contract.indexOf('\n### 8.1 '), contract.indexOf('\n### 8.2 '));
    // The first two lines of the table are its head. The first cell of a row holds one name or more.
    const rows = variables.split('\n').filter((line) => line.startsWith('|')).slice(2);
    const names = rows.flatMap((row) => row.split('|')[1].match(/[A-Z][A-Z0-9_]+/g) ?? []);

    expect(names).toEqual(expect.arrayContaining(NAMES));
    expect(Object.keys(parseEnv(textOf('.env.example'))).sort()).toEqual([...names].sort());
  });

  test('.gitignore keeps .env and every .env.* file out of git, .env.example excepted', () => {
    const lines = textOf('.gitignore').split(/\r?\n/);

    expect(lines).toContain('.env');
    expect(lines).toContain('.env.*');
    expect(lines).toContain('!.env.example');
    expect(lines.indexOf('!.env.example')).toBeGreaterThan(lines.indexOf('.env.*'));
    // No other line takes a file back out: a later `!.env.local` would undo the lines above.
    expect(lines.filter((line) => line.startsWith('!'))).toEqual(['!.env.example']);
  });

  // The command that deploys does not read .gitignore. Without this file it uploads .env.
  test('.vercelignore lets a deployment upload only what it is built from, and no .env file', () => {
    const lines = textOf('.vercelignore')
      .split(/\r?\n/)
      .filter((line) => line !== '' && !line.startsWith('#'));

    expect(lines).toEqual([
      '/*',
      '!/api',
      '!/src',
      '!/public',
      '!/package.json',
      '!/package-lock.json',
      '!/tsconfig.json',
      '!/vercel.json',
      '.env*',
    ]);
  });
});
