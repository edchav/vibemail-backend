/**
 * The settings of `npm run test:db` (CONTRACT.md 8.1, 8.3).
 *
 * The database tests run on a Supabase instance kept for tests, and they may empty it. So the
 * command connects with the three TEST_SUPABASE_ variables and with nothing else, and it refuses
 * to run when one of them is missing or when TEST_SUPABASE_URL is the engine's own SUPABASE_URL.
 * `tests/globalSetup.ts` asks here before Jest loads a database test.
 *
 * Three rules here are this file's, and not the contract's:
 *
 * - The engine's address is looked for in `.env.local` as well as in `.env` (8.1 names the
 *   second alone). A working tree that keeps the engine's variables beside those of the tests
 *   would otherwise let the tests onto the development database unnoticed.
 * - Two spellings of one address count as one address, so that a `/` at the end, `http` for
 *   `https`, an address of the engine that lacks its scheme, a dot at the end of the host, or
 *   another name for this machine (`localhost`, `127.0.0.1`, `[::1]`, `0.0.0.0`) does not get
 *   past the check. A name for this machine that only a lookup shows, such as the machine's own
 *   name or `host.docker.internal`, is taken for another database.
 * - An address that is not an http or https address is refused, because it cannot be compared.
 *
 * No refusal holds a value: its words name variables and files only (8.1).
 */
import { existsSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { parseEnv } from 'node:util';

export type Env = Record<string, string | undefined>;

/** The address and the two keys of the Supabase instance kept for tests (8.1). */
export interface TestDatabase {
  url: string;
  /** The secret key: the tests read and write everything with it. */
  serviceRoleKey: string;
  /** The public key: the tests prove with it that it can read and change nothing (6.7). */
  anonKey: string;
}

const NAMES = [
  'TEST_SUPABASE_URL',
  'TEST_SUPABASE_SERVICE_ROLE_KEY',
  'TEST_SUPABASE_ANON_KEY',
] as const;

const REFUSED = 'npm run test:db does not run: ';

const isSet = (value: string | undefined): value is string => value !== undefined && value !== '';

/**
 * The variables of one file. A byte order mark at its start is left out first: Node's parser
 * would take it for a part of the first name, and the check would then miss that variable.
 */
function fileEnv(folder: string, name: string): Env {
  const path = join(folder, name);
  return existsSync(path) ? parseEnv(readFileSync(path, 'utf8').replace(/^\uFEFF/, '')) : {};
}

/**
 * What the command sees (8.1): `.env.local` in the working tree, and before it every variable
 * that the command itself was started with. An empty variable counts as one that is not set.
 */
export function localEnv(folder: string, started: Env): Env {
  const env: Env = { ...fileEnv(folder, '.env.local') };
  for (const [name, value] of Object.entries(started)) {
    if (isSet(value)) {
      env[name] = value;
    }
  }
  return env;
}

/** Every address that the working tree has for the engine's own database. */
export function engineDatabaseUrls(folder: string, started: Env): string[] {
  return [
    started.SUPABASE_URL,
    fileEnv(folder, '.env.local').SUPABASE_URL,
    fileEnv(folder, '.env').SUPABASE_URL,
  ].filter(isSet);
}

/**
 * The host of an address as it is compared: no dot at its end, and one name for this machine,
 * whether it is written as `localhost`, as a name under `.localhost`, as an address that starts
 * with 127, or as `0.0.0.0`, `[::1]` or `[::]`. So a local stack is one database under each of
 * these.
 */
function hostOf(url: URL): string {
  const name = url.hostname.replace(/\.$/, '');
  const thisMachine =
    name === 'localhost' ||
    name.endsWith('.localhost') ||
    name === '[::1]' ||
    name === '0.0.0.0' ||
    name === '[::]' ||
    /^127(\.\d{1,3}){3}$/.test(name);
  return thisMachine ? 'localhost' : name;
}

/** An address as it is compared: its host, its port if it names one, the path, and no `/` at the end. */
function addressOf(text: string): string | null {
  let url: URL;
  try {
    url = new URL(text);
  } catch {
    return null;
  }
  if (url.protocol !== 'http:' && url.protocol !== 'https:') {
    return null;
  }
  const port = url.port === '' ? '' : `:${url.port}`;
  return `${hostOf(url)}${port}${url.pathname.replace(/\/+$/, '')}`;
}

function listed(names: readonly string[]): string {
  return names.length === 1
    ? names[0]
    : `${names.slice(0, -1).join(', ')} and ${names[names.length - 1]}`;
}

/**
 * The three settings, or a refusal (8.3): when one of them is missing, when the address is none,
 * and when it is an address of the engine's own database.
 */
export function readTestDatabase(env: Env, engineUrls: readonly string[]): TestDatabase {
  const missing = NAMES.filter((name) => !isSet(env[name]));
  if (missing.length > 0) {
    throw new Error(
      `${REFUSED}${listed(missing)} ${missing.length === 1 ? 'is' : 'are'} not set. ` +
        `The database tests connect with ${listed(NAMES)} alone. ` +
        'Write them into .env.local in the working tree, which git ignores (CONTRACT.md 8.1, 8.3).',
    );
  }

  const [url, serviceRoleKey, anonKey] = NAMES.map((name) => env[name] as string);
  const address = addressOf(url);
  if (address === null) {
    throw new Error(`${REFUSED}TEST_SUPABASE_URL is not an http or https address.`);
  }
  const ofEngine = (written: string): string | null =>
    addressOf(written) ?? addressOf(`https://${written}`);
  if (engineUrls.some((engineUrl) => ofEngine(engineUrl) === address)) {
    throw new Error(
      `${REFUSED}TEST_SUPABASE_URL is the address that SUPABASE_URL has. ` +
        'The database tests may empty their database, so it has to be an instance of its own ' +
        '(CONTRACT.md 8.3).',
    );
  }

  return { url, serviceRoleKey, anonKey };
}

/** The whole check, for one working tree and the variables its command was started with. */
export function testDatabaseOf(folder: string, started: Env): TestDatabase {
  return readTestDatabase(localEnv(folder, started), engineDatabaseUrls(folder, started));
}

/**
 * The one host beyond this machine that a database test may reach (8.3): that of the test
 * database, after the whole check. `tests/setup.db.ts` names it to the guard.
 */
export function testDatabaseHost(folder: string, started: Env): string {
  return new URL(testDatabaseOf(folder, started).url).hostname;
}
