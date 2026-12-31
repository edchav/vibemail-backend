import { execFile } from 'node:child_process';
import { createServer, get } from 'node:http';
import { connect, Socket } from 'node:net';
import type { AddressInfo } from 'node:net';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

import {
  failOnNetworkAttempts,
  hostsLetThrough,
  isRefusedHost,
  refuseNetwork,
  takeNetworkAttempts,
} from '../helpers/no-network';
import { ROOT } from '../helpers/repository';

// `npm test` needs no network (CONTRACT.md 2.2, 7.1). The engine reaches Microsoft through
// the `fetch` that it is handed, and a test hands it a fake. The guard of helpers/no-network.ts
// holds a test to that: one that forgot the fake would otherwise call the real Graph.
// tests/setup.ts puts the guard before every test file. The first group below installs nothing:
// its tests of a refusal pass only because that file ran.
//
// The hosts below end in `.invalid`, a name that never resolves, so that even a broken guard
// reaches nobody.

// What tests/setup.ts has named to the guard, read before a test of this file names anything.
const LET_THROUGH_BY_THE_SETUP_FILE = hostsLetThrough();
const GRAPH = 'graph.microsoft.com.invalid';
const LOGIN = 'login.microsoftonline.com.invalid';

const messageOf = (error: unknown): string =>
  String((error as { message?: unknown } | null)?.message);
const causeOf = (error: unknown): string =>
  messageOf((error as { cause?: unknown } | null)?.cause);

/** What trying gave: the error that was thrown at once, or null when the attempt got under way. */
function thrownBy(attempt: () => { on(event: 'error', listener: () => void): { destroy(): unknown } }): unknown {
  try {
    attempt()
      .on('error', () => undefined)
      .destroy();
    return null;
  } catch (error) {
    return error;
  }
}

describe('a test that reaches for the network (2.2, 7.1)', () => {
  test('a fetch to another machine is refused, and the attempt is noted', async () => {
    const failure: unknown = await fetch(`https://${GRAPH}/v1.0/me`).then(
      () => null,
      (error: unknown) => error,
    );

    expect(causeOf(failure)).toMatch(
      /^A test tried to open a connection to graph\.microsoft\.com\.invalid:443\./,
    );
    expect(takeNetworkAttempts()).toEqual([`${GRAPH}:443`]);
  });

  test('plain http and a bare socket are refused in the same way', () => {
    const overHttp = thrownBy(() => get(`http://${LOGIN}/consumers/oauth2/v2.0/token`));
    const overSocket = thrownBy(() => connect(443, GRAPH));

    expect(messageOf(overHttp)).toContain(`${LOGIN}:80.`);
    expect(messageOf(overSocket)).toContain(`${GRAPH}:443.`);
    expect(takeNetworkAttempts()).toEqual([`${LOGIN}:80`, `${GRAPH}:443`]);
  });

  test('a socket that is connected by port and host is refused too', () => {
    // A port may be a number or its digits, as Node reads it.
    const digits = new Socket() as unknown as { connect(port: string, host: string): Socket };

    expect(messageOf(thrownBy(() => new Socket().connect(443, GRAPH)))).toContain(`${GRAPH}:443.`);
    expect(messageOf(thrownBy(() => digits.connect('443', LOGIN)))).toContain(`${LOGIN}:443.`);
    expect(takeNetworkAttempts()).toEqual([`${GRAPH}:443`, `${LOGIN}:443`]);
  });

  test('a request to a server on this machine goes through', async () => {
    const server = createServer((_request, response) => response.end('here'));
    await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
    const { port } = server.address() as AddressInfo;

    try {
      const response = await fetch(`http://127.0.0.1:${port}/`);

      expect(await response.text()).toBe('here');
      expect(takeNetworkAttempts()).toEqual([]);
    } finally {
      server.closeAllConnections();
      await new Promise((resolve) => server.close(resolve));
    }
  });

  test('a test that swallowed the refusal is failed once it has run', async () => {
    await fetch(`https://${GRAPH}/v1.0/me`).catch(() => undefined);

    expect(() => failOnNetworkAttempts()).toThrow(
      /^This test tried to reach graph\.microsoft\.com\.invalid:443\./,
    );
    expect(() => failOnNetworkAttempts()).not.toThrow();
  });
});

describe('a connection that the guard lets through', () => {
  afterEach(() => refuseNetwork());

  test('goes to a host that was named, while every other host is still refused', async () => {
    refuseNetwork(['the-test-database.invalid']);

    // The lookup of the name fails here, so no name server is asked for it.
    const failure = await new Promise<Error>((resolve) => {
      connect({
        host: 'the-test-database.invalid',
        port: 443,
        lookup: (_host, _options, done) => done(new Error('no lookup in a test'), '', 4),
      }).on('error', resolve);
    });

    expect(failure.message).toBe('no lookup in a test');
    expect(messageOf(thrownBy(() => connect(443, GRAPH)))).toContain(`${GRAPH}:443.`);
    expect(takeNetworkAttempts()).toEqual([`${GRAPH}:443`]);
  });

  test('goes to a pipe on this machine, whatever host is named with it', async () => {
    const path =
      process.platform === 'win32'
        ? '\\\\.\\pipe\\vibemail-no-such-pipe'
        : join(tmpdir(), 'vibemail-no-such-pipe');

    const failure = await new Promise<NodeJS.ErrnoException>((resolve) => {
      connect({ path, host: GRAPH }).on('error', resolve);
    });

    expect(failure.code).toBe('ENOENT');
    expect(takeNetworkAttempts()).toEqual([]);
  });

  test('goes to this machine when it names no host, as Node reads it', async () => {
    // The lookup fails here as well: the guard has let the call through, and no port is tried.
    const failure = await new Promise<Error>((resolve) => {
      connect({
        port: 443,
        lookup: (_host, _options, done) => done(new Error('no lookup in a test'), '', 4),
      }).on('error', resolve);
    });

    expect(failure.message).toBe('no lookup in a test');
    expect(takeNetworkAttempts()).toEqual([]);
  });

  test('is refused again once a later call of the guard no longer names its host', () => {
    refuseNetwork(['the-test-database.invalid']);
    refuseNetwork();

    expect(messageOf(thrownBy(() => connect(443, 'the-test-database.invalid')))).toContain(
      'the-test-database.invalid:443.',
    );
    expect(takeNetworkAttempts()).toEqual(['the-test-database.invalid:443']);
  });
});

describe('which hosts a test may reach', () => {
  test.each(['localhost', 'LOCALHOST', 'engine.localhost', '127.0.0.1', '127.8.9.10', '::1', '[::1]'])(
    'takes %s as this machine',
    (host) => {
      expect(isRefusedHost(host, [])).toBe(false);
    },
  );

  test.each([
    'graph.microsoft.com',
    'login.microsoftonline.com',
    'localhost.example.com',
    '127.0.0.1.example.com',
    '128.0.0.1',
    '192.168.1.20',
    'the-test-instance.supabase.co',
  ])('takes %s as another machine', (host) => {
    expect(isRefusedHost(host, [])).toBe(true);
  });

  test('the database tests may reach the one host that they name, and no other', () => {
    const named = ['the-test-instance.supabase.co'];

    expect(isRefusedHost('the-test-instance.supabase.co', named)).toBe(false);
    expect(isRefusedHost('The-Test-Instance.Supabase.CO', named)).toBe(false);
    expect(isRefusedHost('graph.microsoft.com', named)).toBe(true);
    expect(isRefusedHost('not-the-test-instance.supabase.co', named)).toBe(true);
    expect(isRefusedHost('the-test-instance.supabase.co.example.com', named)).toBe(true);
  });

  test('a host that is named as a URL gives it is let through: an IPv6 address stands in brackets there', () => {
    const named = [new URL('http://[FD00::1]:54321').hostname];

    expect(isRefusedHost('fd00::1', named)).toBe(false);
    expect(isRefusedHost('[fd00::1]', named)).toBe(false);
    expect(isRefusedHost('fd00::2', named)).toBe(true);
  });
});

interface JestReport {
  numTotalTests: number;
  testResults: Array<{
    assertionResults: Array<{ title: string; status: string; failureMessages: string[] }>;
  }>;
}

/** Starts a Jest of its own, with jest.config.js, on the files that a pattern names. */
function runJest(pattern: string): Promise<JestReport> {
  return new Promise((resolve, reject) => {
    execFile(
      process.execPath,
      // Jest's entry is found as every package is, and so also from a working tree that has no
      // node_modules of its own, such as one below .claude/worktrees/.
      [require.resolve('jest/bin/jest'), '--runInBand', '--json', `--testMatch=${pattern}`],
      { cwd: ROOT, maxBuffer: 16 * 1024 * 1024 },
      // Jest ends with 1 when a test fails, which is what is looked for here: the report decides.
      (_ended, stdout, stderr) => {
        try {
          resolve(JSON.parse(stdout) as JestReport);
        } catch {
          reject(new Error(`The Jest that was started gave no report. It said:\n${stderr.slice(-2000)}`));
        }
      },
    );
  });
}

describe('a whole run of Jest, with jest.config.js', () => {
  test('fails the test whose code swallowed a refused call, and no test after it', async () => {
    const report = await runJest('**/tests/helpers/swallowed-call.fixture.ts');

    const results = report.testResults.flatMap((file) => file.assertionResults);
    expect(results.map((result) => [result.title, result.status])).toEqual([
      ['swallows the refusal of a call to another machine', 'failed'],
      ['comes after it, and is not failed for it', 'passed'],
    ]);
    expect(results[0].failureMessages.join('\n')).toContain(
      `This test tried to reach ${GRAPH}:443.`,
    );
  }, 120_000);
});

describe('where the guard is put in place', () => {
  const unitConfig = (): Record<string, unknown> =>
    jest.requireActual<Record<string, unknown>>('../../jest.config.js');
  const databaseConfig = (): Record<string, unknown> =>
    jest.requireActual<Record<string, unknown>>('../../jest.db.config.js');

  test('jest.config.js names tests/setup.ts as the file that runs before every test file of npm test', () => {
    expect(unitConfig().setupFilesAfterEnv).toEqual(['<rootDir>/tests/setup.ts']);
  });

  test('tests/setup.ts has put the guard in place, with no host let through', () => {
    expect(LET_THROUGH_BY_THE_SETUP_FILE).toEqual([]);
  });

  test('jest.db.config.js names tests/setup.db.ts as the file that runs before every database test', () => {
    expect(databaseConfig().setupFilesAfterEnv).toEqual(['<rootDir>/tests/setup.db.ts']);
  });

  // `npm test` runs no database test, so nothing else in it runs that file. The host is made up
  // here: the function that finds the real one has its tests in test-database.test.ts, and it looks
  // into the `.env` files of this working tree, on which `npm test` must not depend.
  test('tests/setup.db.ts lets the host of the test database through and no other, and looks after every test', () => {
    const host = 'the-test-database.invalid';
    const afterEveryTest = jest.spyOn(globalThis, 'afterEach').mockImplementation(() => undefined);
    jest.doMock('../helpers/test-database', () => ({ testDatabaseHost: () => host }));
    try {
      jest.isolateModules(() => {
        const guard = jest.requireActual<typeof import('../helpers/no-network')>('../helpers/no-network');

        jest.requireActual<object>('../setup.db');

        expect(guard.hostsLetThrough()).toEqual([host]);
        expect(afterEveryTest.mock.calls).toEqual([[guard.failOnNetworkAttempts]]);
      });
    } finally {
      jest.dontMock('../helpers/test-database');
      refuseNetwork();
    }
  });
});
