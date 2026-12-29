/**
 * The engine's settings (CONTRACT.md 8.1): the environment variables, read and checked in one
 * place. When a required variable is missing or malformed, every endpoint answers
 * `500 INTERNAL_ERROR`, and the log names the variable but never its value. So what is thrown
 * here is a plain `Error`, the one kind whose words the log takes (3.7), and those words never
 * hold a value.
 *
 * A value is used as it is written: an address goes into a header or to Microsoft to the letter
 * (4.1, 8.1), and a secret is compared with what a header holds. A value that would only work
 * after a repair is therefore malformed. Node's reader of addresses makes some such repairs
 * without a word, so an address is also checked as text.
 *
 * Where this differs from the course's repository (D29): the course reads `process.env` where
 * it needs a value, and a missing one shows as whatever fails first. The contract wants one
 * answer for every endpoint, so the variables are checked together before any other work.
 */
import type { GraphAuthConfig } from '../providers/graph/auth';

/** The variables of a process, as Node gives them. */
export type Env = Record<string, string | undefined>;

export interface Config {
  /** The app registration, and the key that encrypts the token cache (3.3). */
  microsoft: GraphAuthConfig;
  /** `GRAPH_WEBHOOK_URL`: the full public address of the webhook (5.4). */
  webhookUrl: string;
  /** `CRON_SECRET`: what Vercel sends to the cron endpoint in a header (4.9). It is in ASCII. */
  cronSecret: string;
  /** `SUPABASE_URL` and `SUPABASE_SERVICE_ROLE_KEY`: for the code in `src/db/` alone. */
  database: { url: string; serviceRoleKey: string };
  /**
   * The key that signs the JWTs and the sign-in cookie (3.2): the bytes that `JWT_SECRET`
   * holds in base64, and not the text of the variable.
   */
  jwtKey: Buffer;
  /** `FRONTEND_URL`: the page of the UI that the browser returns to after sign-in (4.1). */
  frontendUrl: string;
  /** The one origin that may call the API (3.2). */
  frontendOrigin: string;
  /** `ALLOWED_EMAILS` in lower case. Null when every account may sign in (A1). */
  allowedEmails: string[] | null;
  /** False only where the callback is served by `http://localhost` (3.2). */
  secureCookie: boolean;
}

const CALLBACK_PATH = '/api/v1/auth/microsoft/callback';
const WEBHOOK_PATH = '/webhook/graph';
const TENANT = 'consumers';
const CRON_SECRET_MIN_LENGTH = 16;
const JWT_KEY_MIN_BYTES = 32;
const ENCRYPTION_KEY_BYTES = 32;

// Either alphabet of base64, with its padding or without. Node reads both.
const BASE64 = /^[A-Za-z0-9+/_-]+={0,2}$/;
// What an entry of ALLOWED_EMAILS has to look like. Whether the address exists is not checked.
const ADDRESS = /^[^\s@,;]+@[^\s@,;]+$/;
// What no value holds: a line break that came along when the value was pasted is the usual one.
const CONTROL_CHARACTER = /[\u0000-\u001f\u007f]/;
// An address as it is written: in the characters of ASCII that can be seen, so without any
// white space. A host in other letters is written in its `xn--` form.
const VISIBLE_ASCII = /^[\x21-\x7e]+$/;
// What a header carries as it is written: the same characters, and spaces between them.
const HEADER_TEXT = /^[\x20-\x7e]+$/;

/**
 * The value of a required variable. An empty value is no value, and a value with white space
 * around it or a control character in it is malformed: it would be used with them.
 */
function required(env: Env, name: string): string {
  const value = env[name];
  if (value === undefined || value === '') {
    throw new Error(`${name} is not set.`);
  }
  if (value !== value.trim() || CONTROL_CHARACTER.test(value)) {
    throw new Error(`${name} must have no white space around it and no control character in it.`);
  }
  return value;
}

/** The value of a required variable that holds an address. */
function requiredAddress(env: Env, name: string): string {
  const value = required(env, name);
  if (!VISIBLE_ASCII.test(value)) {
    throw new Error(`${name} must be written in ASCII, without white space.`);
  }
  return value;
}

/**
 * The address when it is one of the web as it is written, and null otherwise. Node reads more
 * than that: it drops white space around an address and line breaks inside one, rewrites a
 * host in other letters, and takes `https:host` for an address with a host, which a browser
 * that is sent there takes for a path.
 */
function webAddress(text: string, protocols: string[]): URL | null {
  if (!VISIBLE_ASCII.test(text)) {
    return null;
  }
  let url: URL;
  try {
    url = new URL(text);
  } catch {
    return null;
  }
  const start = `${url.protocol}//`;
  return protocols.includes(url.protocol) && text.slice(0, start.length).toLowerCase() === start ? url : null;
}

/**
 * An address that ends in a path of the engine, with nothing after it: no query and no
 * fragment, not even one that ends in the same path.
 */
function addressOf(text: string, protocols: string[], path: string): URL | null {
  const url = webAddress(text, protocols);
  const ends =
    url !== null &&
    text.endsWith(path) &&
    url.pathname.endsWith(path) &&
    url.search === '' &&
    url.hash === '';
  return ends ? url : null;
}

/** The bytes that a variable holds in base64, or null when it is not base64. */
function bytesOf(text: string): Buffer | null {
  return BASE64.test(text) ? Buffer.from(text, 'base64') : null;
}

/** The page of the UI, or null: an address of the web without a fragment. */
function frontendAddress(text: string | undefined): URL | null {
  if (text === undefined || text.includes('#')) {
    return null;
  }
  return webAddress(text, ['http:', 'https:']);
}

/**
 * The origin of the UI, read from `FRONTEND_URL` alone. Null when that variable cannot be read.
 * The answer to a request that fails over another variable can then still be read by the UI.
 */
export function frontendOriginOf(env: Env): string | null {
  return frontendAddress(env.FRONTEND_URL)?.origin ?? null;
}

function allowedEmailsOf(text: string | undefined): string[] | null {
  if (text === undefined || text === '') {
    return null;
  }
  const entries = text
    .split(',')
    .map((entry) => entry.trim().toLowerCase())
    .filter((entry) => entry !== '');
  // A list that names nobody is not read as "everybody": the engine stops instead.
  if (entries.length === 0 || !entries.every((entry) => ADDRESS.test(entry))) {
    throw new Error('ALLOWED_EMAILS must be email addresses, separated by commas.');
  }
  return entries;
}

/** Every setting of the engine, or an error that names the first variable that is wrong. */
export function readConfig(env: Env): Config {
  const clientId = required(env, 'MICROSOFT_CLIENT_ID');
  const clientSecret = required(env, 'MICROSOFT_CLIENT_SECRET');

  const tenant = required(env, 'MICROSOFT_TENANT');
  if (tenant !== TENANT) {
    throw new Error(`MICROSOFT_TENANT must be "${TENANT}".`);
  }

  const redirectUri = requiredAddress(env, 'MICROSOFT_REDIRECT_URI');
  const callback = addressOf(redirectUri, ['http:', 'https:'], CALLBACK_PATH);
  if (callback === null) {
    throw new Error(
      `MICROSOFT_REDIRECT_URI must be an http or https address that ends in ${CALLBACK_PATH}.`,
    );
  }

  const webhookUrl = requiredAddress(env, 'GRAPH_WEBHOOK_URL');
  if (addressOf(webhookUrl, ['https:'], WEBHOOK_PATH) === null) {
    throw new Error(`GRAPH_WEBHOOK_URL must be an https address that ends in ${WEBHOOK_PATH}.`);
  }

  const cronSecret = required(env, 'CRON_SECRET');
  // Vercel sends the secret in the `Authorization` header (4.9). What arrives there of a
  // character outside ASCII depends on how the sender writes it and how the runtime reads it,
  // and neither has been seen. So the secret has to be in ASCII, which a header carries as it
  // is written.
  if (!HEADER_TEXT.test(cronSecret)) {
    throw new Error('CRON_SECRET must be written in ASCII.');
  }
  if (cronSecret.length < CRON_SECRET_MIN_LENGTH) {
    throw new Error(`CRON_SECRET must have at least ${CRON_SECRET_MIN_LENGTH} characters.`);
  }

  const databaseUrl = requiredAddress(env, 'SUPABASE_URL');
  if (webAddress(databaseUrl, ['http:', 'https:']) === null) {
    throw new Error('SUPABASE_URL must be an http or https address.');
  }
  const serviceRoleKey = required(env, 'SUPABASE_SERVICE_ROLE_KEY');

  const jwtKey = bytesOf(required(env, 'JWT_SECRET'));
  if (jwtKey === null || jwtKey.length < JWT_KEY_MIN_BYTES) {
    throw new Error(`JWT_SECRET must hold at least ${JWT_KEY_MIN_BYTES} bytes, in base64.`);
  }

  const encryptionKey = required(env, 'ENCRYPTION_KEY');
  if (bytesOf(encryptionKey)?.length !== ENCRYPTION_KEY_BYTES) {
    throw new Error(`ENCRYPTION_KEY must hold exactly ${ENCRYPTION_KEY_BYTES} bytes, in base64.`);
  }

  const frontendUrl = requiredAddress(env, 'FRONTEND_URL');
  const frontend = frontendAddress(frontendUrl);
  if (frontend === null) {
    throw new Error('FRONTEND_URL must be an http or https address without a fragment.');
  }

  return {
    microsoft: { clientId, clientSecret, tenant, redirectUri, encryptionKey },
    webhookUrl,
    cronSecret,
    database: { url: databaseUrl, serviceRoleKey },
    jwtKey,
    frontendUrl,
    frontendOrigin: frontend.origin,
    allowedEmails: allowedEmailsOf(env.ALLOWED_EMAILS),
    // Left out only for local development, where the callback is served without TLS (3.2).
    secureCookie: !(callback.protocol === 'http:' && callback.hostname === 'localhost'),
  };
}
