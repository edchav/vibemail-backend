/**
 * Keeps a test from reaching another machine (CONTRACT.md 2.2, 7.1).
 *
 * The engine reaches Microsoft through the `fetch` that it is handed, and a test hands it a fake
 * (`fake-graph.ts`, `fake-microsoft.ts`). Nothing else holds a test to that: one that forgot the
 * fake would call the real Graph, and would pass or fail with the network. So every connection
 * that a test opens is looked at here first. One to this machine goes through, which is how
 * supertest reaches the local server of `http-server.ts`. Any other is refused where it is
 * opened, before a name is looked up, and it is noted, so that a test whose code swallowed the
 * refusal fails all the same once it has run.
 *
 * A noted attempt is charged to the test after which the list is next looked at, and that is
 * done after each test that is not a `test.concurrent`. So a call fails the next such test of
 * the file when it is opened after its own test has ended, in an `afterEach` that stands outside
 * every `describe`, in the `afterAll` of a `describe`, or in a `test.concurrent`. When no such
 * test comes after it, it fails none. It is refused all the same.
 *
 * `tests/setup.ts` puts the guard in place for `npm test`. `tests/setup.db.ts` does it for
 * `npm run test:db` and lets one more host through, the test database (8.3).
 *
 * `fetch`, `http`, `https` and a bare socket all open their connection with the one method that
 * is replaced here, `connect` of `net.Socket`. A lookup of a name that is asked for on its own
 * (`node:dns`) and UDP do not come through it, and nothing in the engine or its tests uses them.
 * Neither does a connection that Node itself sends through a proxy on this machine
 * (`NODE_USE_ENV_PROXY`), one that is opened in a worker thread or in a child process, or a
 * pipe whose path names another machine. With such a proxy switched on, the tests of the guard
 * fail, so `npm test` says so.
 *
 * The course's repository has no such guard, and neither `nock` nor `msw` is installed here: the
 * fakes are handed in, so this file only has to refuse (D29).
 */
import { Socket } from 'node:net';

type Connect = (this: Socket, ...args: unknown[]) => Socket;

/** The method of Node itself, kept where every test file of one process finds it again. */
const ORIGINAL = Symbol.for('vibemail.tests.no-network.connect');

interface Patched {
  connect: Connect;
  [ORIGINAL]?: Connect;
}

/** The refused attempts since the last look, as `host:port`. */
const attempts: string[] = [];

/** The hosts that the last call of `refuseNetwork` in this test file named, or null before one. */
let letThrough: readonly string[] | null = null;

/** A host as it is compared: in small letters, and an IPv6 address without its brackets. */
const plain = (host: string): string => host.toLowerCase().replace(/^\[(.*)\]$/, '$1');

/**
 * Whether a connection to this host leaves the machine, and is to none of the hosts let through.
 * `allowed` holds host names as a URL gives them, where an IPv6 address stands in brackets.
 */
export function isRefusedHost(host: string, allowed: readonly string[]): boolean {
  const name = plain(host);
  if (
    name === 'localhost' ||
    name.endsWith('.localhost') ||
    name === '::1' ||
    /^127(\.\d{1,3}){3}$/.test(name)
  ) {
    return false;
  }
  return !allowed.some((one) => plain(one) === name);
}

/**
 * Where a call of `connect` goes, as Node reads its arguments: an options object, the same inside
 * the list that `net.connect` hands on, or a port and a host. A call that names a path opens a
 * pipe and has no host to look at: it goes through, also when the path names another machine.
 */
function targetOf(args: readonly unknown[]): { host: string; port: unknown } | null {
  const first: unknown = Array.isArray(args[0]) ? args[0][0] : args[0];
  if (typeof first === 'object' && first !== null) {
    const options = first as { host?: unknown; port?: unknown; path?: unknown };
    if (typeof options.path === 'string' && options.path !== '') {
      return null;
    }
    const host = typeof options.host === 'string' && options.host !== '' ? options.host : 'localhost';
    return { host, port: options.port };
  }
  if (typeof first === 'number' || (typeof first === 'string' && Number(first) >= 0)) {
    return { host: typeof args[1] === 'string' && args[1] !== '' ? args[1] : 'localhost', port: first };
  }
  return null;
}

/**
 * Puts the guard in place for the test file that calls it. `allowed` names the hosts beyond this
 * machine that a connection may go to. A second call replaces the first.
 */
export function refuseNetwork(allowed: readonly string[] = []): void {
  const sockets = Socket.prototype as unknown as Patched;
  const original = sockets[ORIGINAL] ?? sockets.connect;
  sockets[ORIGINAL] = original;
  letThrough = [...allowed];

  sockets.connect = function connect(this: Socket, ...args: unknown[]): Socket {
    const target = targetOf(args);
    if (target !== null && isRefusedHost(target.host, allowed)) {
      const where = `${target.host}:${String(target.port)}`;
      attempts.push(where);
      throw new Error(
        `A test tried to open a connection to ${where}. ` +
          'A test reaches no machine but this one, and a database test the test database besides ' +
          '(CONTRACT.md 2.2, 7.1, 8.3). Hand the engine a fake fetch.',
      );
    }
    return original.apply(this, args);
  };
}

/**
 * The hosts beyond this machine that the last call of `refuseNetwork` in this test file named,
 * or null when the file has made no such call: it has then put no guard in place.
 */
export function hostsLetThrough(): readonly string[] | null {
  return letThrough;
}

/** The refused attempts since the last look. A test that provokes one takes it from the list. */
export function takeNetworkAttempts(): string[] {
  return attempts.splice(0);
}

/** For `afterEach`: fails the test that has just run when a connection of its was refused. */
export function failOnNetworkAttempts(): void {
  const refused = takeNetworkAttempts();
  if (refused.length > 0) {
    throw new Error(
      `This test tried to reach ${refused.join(', ')}. ` +
        'A test reaches no machine but this one, and a database test the test database besides ' +
        '(CONTRACT.md 2.2, 7.1, 8.3).',
    );
  }
}
