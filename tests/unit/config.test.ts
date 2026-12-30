import { randomBytes } from 'node:crypto';

import * as configModule from '../../src/middleware/config';
import { frontendOriginOf, readConfig } from '../../src/middleware/config';
import {
  TEST_CLIENT_ID,
  TEST_CLIENT_SECRET,
  TEST_FRONTEND_ORIGIN,
  TEST_FRONTEND_URL,
  TEST_REDIRECT_URI,
  TEST_WEBHOOK_URL,
  testEnv,
} from '../helpers/test-env';

// The variables of CONTRACT.md 8.1. A required variable that is missing or malformed makes every
// endpoint answer 500, and the log names the variable but never its value: so the error that
// says so is a plain Error, whose words the log takes (3.7), and those words never hold a value.

const REQUIRED = [
  'MICROSOFT_CLIENT_ID',
  'MICROSOFT_CLIENT_SECRET',
  'MICROSOFT_TENANT',
  'MICROSOFT_REDIRECT_URI',
  'GRAPH_WEBHOOK_URL',
  'CRON_SECRET',
  'SUPABASE_URL',
  'SUPABASE_SERVICE_ROLE_KEY',
  'JWT_SECRET',
  'ENCRYPTION_KEY',
  'FRONTEND_URL',
];

function failureOf(work: () => unknown): Error {
  try {
    work();
  } catch (error) {
    if (error instanceof Error) {
      return error;
    }
  }
  throw new Error('Expected a failure, and there was none.');
}

describe('readConfig (8.1)', () => {
  test('reads a whole environment into the settings of the engine', () => {
    const env = testEnv();

    const config = readConfig(env);

    expect(config.microsoft).toEqual({
      clientId: TEST_CLIENT_ID,
      clientSecret: TEST_CLIENT_SECRET,
      tenant: 'consumers',
      redirectUri: TEST_REDIRECT_URI,
      encryptionKey: env.ENCRYPTION_KEY,
    });
    expect(config.webhookUrl).toBe(TEST_WEBHOOK_URL);
    expect(config.cronSecret).toBe(env.CRON_SECRET);
    expect(config.database).toEqual({
      url: env.SUPABASE_URL,
      serviceRoleKey: env.SUPABASE_SERVICE_ROLE_KEY,
    });
    expect(config.frontendUrl).toBe(TEST_FRONTEND_URL);
    expect(config.frontendOrigin).toBe(TEST_FRONTEND_ORIGIN);
    expect(config.allowedEmails).toBeNull();
  });

  test('the key of the JWTs is the bytes that JWT_SECRET holds in base64', () => {
    const bytes = randomBytes(48);

    const config = readConfig(testEnv({ JWT_SECRET: bytes.toString('base64') }));

    expect(Buffer.isBuffer(config.jwtKey)).toBe(true);
    expect(config.jwtKey.equals(bytes)).toBe(true);
  });

  test('a CRON_SECRET of 16 characters is long enough', () => {
    expect(readConfig(testEnv({ CRON_SECRET: 'sixteen-letters!' })).cronSecret).toBe('sixteen-letters!');
  });

  // Vercel sends the secret in a header (4.9), and a header carries these as they are written.
  test('a CRON_SECRET may hold every character of ASCII that can be seen, and spaces inside', () => {
    const visible = Array.from({ length: 0x7e - 0x21 + 1 }, (_, at) => String.fromCharCode(0x21 + at)).join('');
    const spaced = 'four words of secret';

    expect(readConfig(testEnv({ CRON_SECRET: visible })).cronSecret).toBe(visible);
    expect(readConfig(testEnv({ CRON_SECRET: spaced })).cronSecret).toBe(spaced);
  });

  test('a key of either kind, a client secret and an address keep the characters that such values have', () => {
    const part = (): string => randomBytes(24).toString('base64url');
    // The secret key of a Supabase project, and the older kind, which is a JWT.
    for (const key of [`sb_secret_${part()}`, [part(), part(), part()].join('.')]) {
      expect(readConfig(testEnv({ SUPABASE_SERVICE_ROLE_KEY: key })).database.serviceRoleKey).toBe(key);
    }
    const secret = `${part()}~.+/=${part()}`;
    expect(readConfig(testEnv({ MICROSOFT_CLIENT_SECRET: secret })).microsoft.clientSecret).toBe(secret);
    const addresses = ['kim+mail@example.com', "pat.o'neil_2@mail-2.example.com"];
    expect(readConfig(testEnv({ ALLOWED_EMAILS: addresses.join(', ') })).allowedEmails).toEqual(addresses);
  });

  test('ignores a variable that the engine does not read', () => {
    const config = readConfig(testEnv({ GRAPH_WEBHOOK_CLIENT_STATE: 'a-fixed-value', PATH: '/bin' }));

    expect(JSON.stringify(config)).not.toContain('a-fixed-value');
  });

  test.each(REQUIRED)('%s is required: without it the error names it', (name) => {
    const error = failureOf(() => readConfig(testEnv({ [name]: undefined })));

    expect(error.message).toBe(`${name} is not set.`);
    // A plain Error: the log takes the words of no other class (3.7).
    expect(Object.getPrototypeOf(error)).toBe(Error.prototype);
  });

  test.each(REQUIRED)('%s is required: an empty value is no value', (name) => {
    expect(failureOf(() => readConfig(testEnv({ [name]: '' }))).message).toBe(`${name} is not set.`);
  });

  test.each<[string, string, string]>([
    ['MICROSOFT_TENANT', 'common', 'MICROSOFT_TENANT must be "consumers".'],
    ['MICROSOFT_TENANT', 'Consumers', 'MICROSOFT_TENANT must be "consumers".'],
    [
      'MICROSOFT_REDIRECT_URI',
      'localhost:3000/api/v1/auth/microsoft/callback',
      'MICROSOFT_REDIRECT_URI must be an http or https address that ends in /api/v1/auth/microsoft/callback.',
    ],
    [
      'MICROSOFT_REDIRECT_URI',
      'https://engine.example.com/api/v1/auth/microsoft/login',
      'MICROSOFT_REDIRECT_URI must be an http or https address that ends in /api/v1/auth/microsoft/callback.',
    ],
    [
      'MICROSOFT_REDIRECT_URI',
      'https://engine.example.com/api/v1/auth/microsoft/callback?next=1',
      'MICROSOFT_REDIRECT_URI must be an http or https address that ends in /api/v1/auth/microsoft/callback.',
    ],
    [
      'MICROSOFT_REDIRECT_URI',
      'https://engine.example.com/api/v1/auth/microsoft/callback/',
      'MICROSOFT_REDIRECT_URI must be an http or https address that ends in /api/v1/auth/microsoft/callback.',
    ],
    [
      'GRAPH_WEBHOOK_URL',
      'http://engine.example.com/webhook/graph',
      'GRAPH_WEBHOOK_URL must be an https address that ends in /webhook/graph.',
    ],
    [
      'GRAPH_WEBHOOK_URL',
      'https://engine.example.com/api/webhook',
      'GRAPH_WEBHOOK_URL must be an https address that ends in /webhook/graph.',
    ],
    [
      'GRAPH_WEBHOOK_URL',
      'https://engine.example.com/webhook/graph#top',
      'GRAPH_WEBHOOK_URL must be an https address that ends in /webhook/graph.',
    ],
    // The text of each of the next four ends in the path, and the address does not: the path
    // stands in its fragment or in its query.
    [
      'GRAPH_WEBHOOK_URL',
      'https://engine.example.com/#/webhook/graph',
      'GRAPH_WEBHOOK_URL must be an https address that ends in /webhook/graph.',
    ],
    [
      'GRAPH_WEBHOOK_URL',
      'https://engine.example.com/webhook/graph?to=/webhook/graph',
      'GRAPH_WEBHOOK_URL must be an https address that ends in /webhook/graph.',
    ],
    [
      'MICROSOFT_REDIRECT_URI',
      'https://engine.example.com/#/api/v1/auth/microsoft/callback',
      'MICROSOFT_REDIRECT_URI must be an http or https address that ends in /api/v1/auth/microsoft/callback.',
    ],
    [
      'MICROSOFT_REDIRECT_URI',
      'https://engine.example.com/api/v1/auth/microsoft/callback?next=/api/v1/auth/microsoft/callback',
      'MICROSOFT_REDIRECT_URI must be an http or https address that ends in /api/v1/auth/microsoft/callback.',
    ],
    // In each of the next six the address ends in the path, and so does the text: a fragment
    // follows the address, and the fragment ends in the path as well. Microsoft would be given
    // the fragment as a part of the address (5.4, 8.1).
    [
      'GRAPH_WEBHOOK_URL',
      'https://engine.example.com/webhook/graph#/webhook/graph',
      'GRAPH_WEBHOOK_URL must be an https address that ends in /webhook/graph.',
    ],
    [
      'GRAPH_WEBHOOK_URL',
      'https://engine.example.com/webhook/graph#x/webhook/graph',
      'GRAPH_WEBHOOK_URL must be an https address that ends in /webhook/graph.',
    ],
    [
      'GRAPH_WEBHOOK_URL',
      'https://engine.example.com/webhook/graph?#/webhook/graph',
      'GRAPH_WEBHOOK_URL must be an https address that ends in /webhook/graph.',
    ],
    [
      'MICROSOFT_REDIRECT_URI',
      'https://engine.example.com/api/v1/auth/microsoft/callback#/api/v1/auth/microsoft/callback',
      'MICROSOFT_REDIRECT_URI must be an http or https address that ends in /api/v1/auth/microsoft/callback.',
    ],
    [
      'MICROSOFT_REDIRECT_URI',
      'http://localhost:3000/api/v1/auth/microsoft/callback#state/api/v1/auth/microsoft/callback',
      'MICROSOFT_REDIRECT_URI must be an http or https address that ends in /api/v1/auth/microsoft/callback.',
    ],
    [
      'MICROSOFT_REDIRECT_URI',
      'http://localhost:3000/api/v1/auth/microsoft/callback?#/api/v1/auth/microsoft/callback',
      'MICROSOFT_REDIRECT_URI must be an http or https address that ends in /api/v1/auth/microsoft/callback.',
    ],
    // An empty query or an empty fragment is nothing to Node's reader of addresses, and the
    // text still does not end in the path.
    [
      'GRAPH_WEBHOOK_URL',
      'https://engine.example.com/webhook/graph?',
      'GRAPH_WEBHOOK_URL must be an https address that ends in /webhook/graph.',
    ],
    [
      'GRAPH_WEBHOOK_URL',
      'https://engine.example.com/webhook/graph#',
      'GRAPH_WEBHOOK_URL must be an https address that ends in /webhook/graph.',
    ],
    [
      'MICROSOFT_REDIRECT_URI',
      'https://engine.example.com/api/v1/auth/microsoft/callback?',
      'MICROSOFT_REDIRECT_URI must be an http or https address that ends in /api/v1/auth/microsoft/callback.',
    ],
    [
      'MICROSOFT_REDIRECT_URI',
      'https://engine.example.com/api/v1/auth/microsoft/callback#',
      'MICROSOFT_REDIRECT_URI must be an http or https address that ends in /api/v1/auth/microsoft/callback.',
    ],
    // The text of the next two ends in the path, and nothing follows it. The address does not
    // end in the path: the first part of what looks like the path is the name of the host.
    [
      'GRAPH_WEBHOOK_URL',
      'https://webhook/graph',
      'GRAPH_WEBHOOK_URL must be an https address that ends in /webhook/graph.',
    ],
    [
      'MICROSOFT_REDIRECT_URI',
      'http://api/v1/auth/microsoft/callback',
      'MICROSOFT_REDIRECT_URI must be an http or https address that ends in /api/v1/auth/microsoft/callback.',
    ],
    // The text of the next two does not end in the path, and Node's reading of it does: to Node
    // a backslash is a slash. Microsoft would be given the backslash (5.4, 8.1).
    [
      'GRAPH_WEBHOOK_URL',
      'https://engine.example.com/webhook\\graph',
      'GRAPH_WEBHOOK_URL must be an https address that ends in /webhook/graph.',
    ],
    [
      'MICROSOFT_REDIRECT_URI',
      'http://localhost:3000/api/v1/auth/microsoft\\callback',
      'MICROSOFT_REDIRECT_URI must be an http or https address that ends in /api/v1/auth/microsoft/callback.',
    ],
    ['CRON_SECRET', 'fifteen-letters', 'CRON_SECRET must have at least 16 characters.'],
    // Outside ASCII: a letter with an accent, letters of another script, signs that take two
    // units each, a control character above ASCII, a line separator. A `Request` refuses a
    // header with a character above U+00FF, and what arrives of the others depends on the
    // sender. Only ASCII is sure to reach the comparison as it is written.
    ['CRON_SECRET', 'pässwörd-sixteen-x', 'CRON_SECRET must be written in ASCII.'],
    ['CRON_SECRET', '秘密'.repeat(8), 'CRON_SECRET must be written in ASCII.'],
    ['CRON_SECRET', '🔑'.repeat(8), 'CRON_SECRET must be written in ASCII.'],
    ['CRON_SECRET', 'sixteen\u0085letters-and-more', 'CRON_SECRET must be written in ASCII.'],
    ['CRON_SECRET', 'sixteen\u2028letters-and-more', 'CRON_SECRET must be written in ASCII.'],
    ['SUPABASE_URL', 'the-test-project', 'SUPABASE_URL must be an http or https address.'],
    ['SUPABASE_URL', 'postgres://db.example.com', 'SUPABASE_URL must be an http or https address.'],
    // The value stands in the name of the test, so the bytes of these four are always the same.
    [
      'JWT_SECRET',
      Buffer.alloc(31, 'k').toString('base64'),
      'JWT_SECRET must hold at least 32 bytes, in base64.',
    ],
    [
      'JWT_SECRET',
      'forty characters that are not base64 !!!!',
      'JWT_SECRET must hold at least 32 bytes, in base64.',
    ],
    [
      'ENCRYPTION_KEY',
      Buffer.alloc(31, 'k').toString('base64'),
      'ENCRYPTION_KEY must hold exactly 32 bytes, in base64.',
    ],
    [
      'ENCRYPTION_KEY',
      Buffer.alloc(33, 'k').toString('base64'),
      'ENCRYPTION_KEY must hold exactly 32 bytes, in base64.',
    ],
    [
      'ENCRYPTION_KEY',
      `"${Buffer.alloc(32, 'k').toString('base64')}"`,
      'ENCRYPTION_KEY must hold exactly 32 bytes, in base64.',
    ],
    ['FRONTEND_URL', 'mail.example.com', 'FRONTEND_URL must be an http or https address without a fragment.'],
    [
      'FRONTEND_URL',
      'https://mail.example.com/app#inbox',
      'FRONTEND_URL must be an http or https address without a fragment.',
    ],
    [
      'FRONTEND_URL',
      'https://mail.example.com/app#',
      'FRONTEND_URL must be an http or https address without a fragment.',
    ],
    ['FRONTEND_URL', 'file:///app/index.html', 'FRONTEND_URL must be an http or https address without a fragment.'],
    // Node reads each of the next six as an address with a host. A browser that is sent to the
    // first one takes it for a path on the page it is on.
    ['FRONTEND_URL', 'https:mail.example.com/app', 'FRONTEND_URL must be an http or https address without a fragment.'],
    ['FRONTEND_URL', 'https:/mail.example.com/app', 'FRONTEND_URL must be an http or https address without a fragment.'],
    [
      'FRONTEND_URL',
      'https:\\\\mail.example.com\\app',
      'FRONTEND_URL must be an http or https address without a fragment.',
    ],
    ['SUPABASE_URL', 'https:the-test-project.supabase.co', 'SUPABASE_URL must be an http or https address.'],
    [
      'MICROSOFT_REDIRECT_URI',
      'http:localhost:3000/api/v1/auth/microsoft/callback',
      'MICROSOFT_REDIRECT_URI must be an http or https address that ends in /api/v1/auth/microsoft/callback.',
    ],
    [
      'GRAPH_WEBHOOK_URL',
      'https:engine.example.com/webhook/graph',
      'GRAPH_WEBHOOK_URL must be an https address that ends in /webhook/graph.',
    ],
    ['ALLOWED_EMAILS', ' ,, ', 'ALLOWED_EMAILS must be email addresses, separated by commas.'],
    [
      'ALLOWED_EMAILS',
      'sam@example.com, not-an-address',
      'ALLOWED_EMAILS must be email addresses, separated by commas.',
    ],
    [
      'ALLOWED_EMAILS',
      'sam@example.com; kim@example.com',
      'ALLOWED_EMAILS must be email addresses, separated by commas.',
    ],
  ])('%s is malformed as %p: the error names the variable and never its value', (name, value, message) => {
    const error = failureOf(() => readConfig(testEnv({ [name]: value })));

    expect(error.message).toBe(message);
    expect(Object.getPrototypeOf(error)).toBe(Error.prototype);
    expect(error.message).not.toContain(value.trim());
  });

  // A value is used as it is written. The redirect after sign-in is `{FRONTEND_URL}#token=…`
  // (4.1), the redirect address goes to Microsoft "exactly as the app registration has it"
  // (8.1), and a secret is compared with what a header holds. So a value that could only be
  // used after a repair is malformed. Node's reader of addresses makes some of those repairs
  // without a word: it drops the white space around an address and the line breaks inside one,
  // and it rewrites a host that is not in ASCII. That Node can read a value therefore does not
  // show that the engine can use it.
  describe('a value that could only be used after a repair is malformed', () => {
    const DAMAGE: Array<[string, (value: string) => string]> = [
      ['a line break after it', (value) => `${value}\n`],
      ['a carriage return and a line break after it', (value) => `${value}\r\n`],
      ['a space after it', (value) => `${value} `],
      ['a space before it', (value) => ` ${value}`],
      ['a tab before it', (value) => `\t${value}`],
      ['a no-break space after it', (value) => `${value}\u00a0`],
      ['a byte order mark before it', (value) => `\ufeff${value}`],
      ['a line break inside it', (value) => `${value.slice(0, 5)}\n${value.slice(5)}`],
      ['a tab inside it', (value) => `${value.slice(0, 5)}\t${value.slice(5)}`],
      ['a NUL inside it', (value) => `${value.slice(0, 5)}\u0000${value.slice(5)}`],
      ['a delete character inside it', (value) => `${value.slice(0, 5)}\u007f${value.slice(5)}`],
    ];
    const DAMAGED = REQUIRED.flatMap((name) =>
      DAMAGE.map(([what, damage]): [string, string, (value: string) => string] => [name, what, damage]),
    );

    test.each(DAMAGED)('%s with %s', (name, _what, damage) => {
      const env = testEnv();
      const good = env[name];
      if (good === undefined) {
        throw new Error(`The test environment has no ${name}.`);
      }

      const error = failureOf(() => readConfig({ ...env, [name]: damage(good) }));

      expect(error.message).toBe(`${name} must have no white space around it and no control character in it.`);
      expect(Object.getPrototypeOf(error)).toBe(Error.prototype);
      expect(error.message).not.toContain(good);
    });

    test.each<[string, string, string]>([
      ['FRONTEND_URL', 'a space inside it', 'https://mail.example.com/my app'],
      ['FRONTEND_URL', 'a host in other letters than those of ASCII', 'https://例え.example/app'],
      ['FRONTEND_URL', 'a path in other letters than those of ASCII', 'https://mail.example.com/café'],
      ['SUPABASE_URL', 'a space inside it', 'https://the-test-project.supabase.co/a b'],
      ['SUPABASE_URL', 'a host in other letters than those of ASCII', 'https://例え.example'],
      [
        'MICROSOFT_REDIRECT_URI',
        'a space inside it',
        'https://engine.example.com/a b/api/v1/auth/microsoft/callback',
      ],
      [
        'MICROSOFT_REDIRECT_URI',
        'a host in other letters than those of ASCII',
        'https://例え.example/api/v1/auth/microsoft/callback',
      ],
      ['GRAPH_WEBHOOK_URL', 'a space inside it', 'https://engine.example.com/a b/webhook/graph'],
      ['GRAPH_WEBHOOK_URL', 'a host in other letters than those of ASCII', 'https://例え.example/webhook/graph'],
    ])('%s with %s: an address is written in ASCII', (name, _what, value) => {
      const error = failureOf(() => readConfig(testEnv({ [name]: value })));

      expect(error.message).toBe(`${name} must be written in ASCII, without white space.`);
      expect(Object.getPrototypeOf(error)).toBe(Error.prototype);
      expect(error.message).not.toContain(value);
    });

    test.each<[string, string]>([
      ['FRONTEND_URL', 'HTTPS://Mail.Example.com:443/app/?tab=1'],
      ['FRONTEND_URL', 'https://xn--r8jz45g.example/caf%C3%A9'],
      ['SUPABASE_URL', 'http://127.0.0.1:54321'],
      ['MICROSOFT_REDIRECT_URI', 'HTTPS://Engine.Example.com/api/v1/auth/microsoft/callback'],
      ['GRAPH_WEBHOOK_URL', 'https://abc-123.tunnel.example.dev/webhook/graph'],
    ])('%s as %s needs no repair, and is kept to the letter', (name, value) => {
      const config = readConfig(testEnv({ [name]: value }));

      const kept = {
        FRONTEND_URL: config.frontendUrl,
        SUPABASE_URL: config.database.url,
        MICROSOFT_REDIRECT_URI: config.microsoft.redirectUri,
        GRAPH_WEBHOOK_URL: config.webhookUrl,
      }[name];
      expect(kept).toBe(value);
    });
  });

  test('no error ever holds a value of the environment', () => {
    const env = testEnv();
    const secrets = [env.MICROSOFT_CLIENT_SECRET, env.SUPABASE_SERVICE_ROLE_KEY, env.JWT_SECRET, env.ENCRYPTION_KEY, env.CRON_SECRET];

    for (const name of REQUIRED) {
      const error = failureOf(() => readConfig({ ...env, [name]: undefined }));
      for (const secret of secrets) {
        expect(error.message).not.toContain(secret);
      }
    }
  });

  test('a key may be written in either alphabet of base64, with or without its padding', () => {
    // Bytes whose base64 holds the characters in which the two alphabets differ.
    const key = Buffer.alloc(32, 0xfb);
    const jwtKey = Buffer.alloc(33, 0xff);

    const config = readConfig(
      testEnv({
        ENCRYPTION_KEY: key.toString('base64url'),
        JWT_SECRET: jwtKey.toString('base64').replace(/=+$/, ''),
      }),
    );

    expect(config.microsoft.encryptionKey).toBe(key.toString('base64url'));
    expect(config.jwtKey.equals(jwtKey)).toBe(true);
  });

  describe('ALLOWED_EMAILS (A1)', () => {
    test.each([undefined, ''])('%p means that every account may sign in', (value) => {
      expect(readConfig(testEnv({ ALLOWED_EMAILS: value })).allowedEmails).toBeNull();
    });

    test.each([' ', '   ', '\t', '\n'])('%j names nobody, and never means everybody', (value) => {
      let allowed: string[] | null = [];
      try {
        allowed = readConfig(testEnv({ ALLOWED_EMAILS: value })).allowedEmails;
      } catch {
        // Settings that stop the engine let nobody in either.
      }

      // Null is the engine's word for "everybody".
      expect(allowed).not.toBeNull();
    });

    test('is a list of addresses, each without the space around it and in lower case', () => {
      const config = readConfig(
        testEnv({ ALLOWED_EMAILS: ' Sam@Example.com,kim@example.com ,\tLEE@EXAMPLE.ORG' }),
      );

      expect(config.allowedEmails).toEqual(['sam@example.com', 'kim@example.com', 'lee@example.org']);
    });

    test('a single address is a list of one, and a comma at the end adds nobody', () => {
      expect(readConfig(testEnv({ ALLOWED_EMAILS: 'sam@example.com' })).allowedEmails).toEqual([
        'sam@example.com',
      ]);
      expect(readConfig(testEnv({ ALLOWED_EMAILS: 'sam@example.com,' })).allowedEmails).toEqual([
        'sam@example.com',
      ]);
    });
  });

  describe('the Secure attribute of the sign-in cookie (3.2)', () => {
    test.each([
      'http://localhost:3000/api/v1/auth/microsoft/callback',
      'http://localhost/api/v1/auth/microsoft/callback',
      // A scheme and a host have no case.
      'HTTP://LOCALHOST:3000/api/v1/auth/microsoft/callback',
    ])('is left out for %s', (redirectUri) => {
      expect(readConfig(testEnv({ MICROSOFT_REDIRECT_URI: redirectUri })).secureCookie).toBe(false);
    });

    test.each([
      'https://engine.example.com/api/v1/auth/microsoft/callback',
      'https://localhost:3000/api/v1/auth/microsoft/callback',
      'http://127.0.0.1:3000/api/v1/auth/microsoft/callback',
      // It starts with the same letters, and it is another host.
      'http://localhost.example.com/api/v1/auth/microsoft/callback',
    ])('is set for %s', (redirectUri) => {
      expect(readConfig(testEnv({ MICROSOFT_REDIRECT_URI: redirectUri })).secureCookie).toBe(true);
    });
  });

  describe('the origin of the UI (3.2)', () => {
    test.each<[string, string]>([
      ['https://mail.example.com/app', 'https://mail.example.com'],
      ['https://mail.example.com', 'https://mail.example.com'],
      ['http://localhost:3001', 'http://localhost:3001'],
      ['https://MAIL.example.com:443/app/?tab=1', 'https://mail.example.com'],
      ['https://mail.example.com:8443/', 'https://mail.example.com:8443'],
    ])('of %s is %s', (frontendUrl, origin) => {
      expect(readConfig(testEnv({ FRONTEND_URL: frontendUrl })).frontendOrigin).toBe(origin);
      expect(frontendOriginOf({ FRONTEND_URL: frontendUrl })).toBe(origin);
    });

    test('can be read from an environment in which another variable is wrong', () => {
      expect(frontendOriginOf(testEnv({ JWT_SECRET: undefined }))).toBe(TEST_FRONTEND_ORIGIN);
    });

    test.each([
      undefined,
      '',
      'mail.example.com',
      'https://mail.example.com/app#inbox',
      // What `readConfig` refuses is no address here either: no origin is allowed for it.
      'https://mail.example.com/app\n',
      ' https://mail.example.com/app',
      'https://mail.example.com/my app',
      'https://例え.example/app',
      'https:mail.example.com/app',
    ])(
      'is null when FRONTEND_URL is %p',
      (frontendUrl) => {
        expect(frontendOriginOf({ FRONTEND_URL: frontendUrl })).toBeNull();
      },
    );
  });
});

describe('what the module gives away', () => {
  test('the two readers, and nothing else', () => {
    expect(Object.keys(configModule).sort()).toEqual(['frontendOriginOf', 'readConfig']);
  });
});
