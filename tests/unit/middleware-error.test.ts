import { randomBytes } from 'node:crypto';

import { ApiError, errorResponse, withErrors } from '../../src/middleware/error';
import type { ErrorCode } from '../../src/middleware/error';
import type { Log } from '../../src/middleware/log';
import { ProviderError } from '../../src/types/provider';
import type { ProviderErrorCode } from '../../src/types/provider';
import { engineFiles, textOf } from '../helpers/repository';

// What every handler shares (CONTRACT.md 3): a handler throws a typed error, and one wrapper
// turns it into a response in the envelope of 3.1.

// Compile-time proofs. Jest compiles the tests and checks no types, so what is asserted with
// these two is held by `npx tsc --noEmit -p tsconfig.test.json`, and by no run of Jest.
type Equal<A, B> =
  (<T>() => T extends A ? 1 : 2) extends (<T>() => T extends B ? 1 : 2) ? true : false;
type Assert<Proof extends true> = Proof;

// The table of CONTRACT.md 3.5, written out here so that a change to the engine's own shows.
const STATUS_OF = [
  ['VALIDATION_ERROR', 400],
  ['PROVIDER_REJECTED', 400],
  ['UNAUTHENTICATED', 401],
  ['REAUTH_REQUIRED', 401],
  ['PROVIDER_FORBIDDEN', 403],
  ['MAILBOX_NOT_AVAILABLE', 403],
  ['MESSAGE_NOT_FOUND', 404],
  ['FOLDER_NOT_FOUND', 404],
  ['NOT_FOUND', 404],
  ['PAYLOAD_TOO_LARGE', 413],
  ['RATE_LIMITED', 429],
  ['INTERNAL_ERROR', 500],
  ['PROVIDER_UNAVAILABLE', 502],
  ['PROVIDER_TIMEOUT', 504],
] as const;

// Compile-time: the table is every code that the engine can give a response (3.5), no more and
// no fewer. A fifteenth code in the engine's own table has to be added here, where it shows
// against the contract, or the type check of the tests fails.
const everyCode: Assert<Equal<(typeof STATUS_OF)[number][0], ErrorCode>> = true;

interface Logged {
  level: string;
  event: string;
  fields: unknown;
}

const logInto =
  (lines: Logged[]): Log =>
  (level, event, fields) => {
    lines.push({ level, event, fields });
  };

const aRequest = (): Request => new Request('https://engine.example/webhook/graph', { method: 'POST' });

describe('an error response (3.1)', () => {
  test.each(STATUS_OF)('%s is answered with %i', (code, status) => {
    const error = new ApiError(code, 'Words for people.');

    expect(error.status).toBe(status);
    expect(errorResponse(error).status).toBe(status);
  });

  test('carries the code, the message and no details, in the envelope', async () => {
    const response = errorResponse(new ApiError('NOT_FOUND', 'There is no such route.'));

    expect(await response.json()).toEqual({
      error: { code: 'NOT_FOUND', message: 'There is no such route.', details: [] },
    });
  });

  test('lists each problem of a request that failed validation', async () => {
    const response = errorResponse(
      new ApiError('VALIDATION_ERROR', 'The request is not valid.', [
        { path: 'value', message: 'must be an array' },
        { path: 'toRecipients[0].address', message: 'must be an email address' },
      ]),
    );

    expect(await response.json()).toEqual({
      error: {
        code: 'VALIDATION_ERROR',
        message: 'The request is not valid.',
        details: [
          { path: 'value', message: 'must be an array' },
          { path: 'toRecipients[0].address', message: 'must be an email address' },
        ],
      },
    });
  });

  test('is JSON in UTF-8', () => {
    const response = errorResponse(new ApiError('NOT_FOUND', 'There is no such route.'));

    expect(response.headers.get('content-type')).toBe('application/json; charset=utf-8');
  });

  test('is an Error that says what it is', () => {
    const error = new ApiError('PAYLOAD_TOO_LARGE', 'The request body is too large.');

    expect(error).toBeInstanceOf(Error);
    expect(error.name).toBe('ApiError');
    expect(error.code).toBe('PAYLOAD_TOO_LARGE');
    expect(error.message).toBe('The request body is too large.');
    expect(error.details).toEqual([]);
  });
});

// These are all the codes a JSON response can carry (3.5). The engine keeps its own table of
// them, which no test can read: it is not exported. The type check holds the two tables equal
// (`everyCode` above), and Jest checks no types, so one test asks the engine at run time.
describe('the codes that a JSON response can carry (3.5)', () => {
  /**
   * Every word that the engine's code holds, and so every one of its error codes: a code has to
   * be written out where the engine gives it a status. The text is read, so the words of a
   * comment count as well. A code that is put together from parts would not be found, and
   * neither would one in a response that is written without `ApiError`.
   */
  const wordsOfTheEngine = (): string[] => {
    const words = engineFiles().flatMap((file) => textOf(file).match(/[A-Za-z_][A-Za-z0-9_]*/g) ?? []);
    return [...new Set(words)];
  };

  test('are the fourteen of the table: the engine has a status for no other word of its code', () => {
    // An error has a status, a number, when its code is in the engine's table. For a word such
    // as `constructor` it has what every object holds under that name, and that is no number.
    const known = wordsOfTheEngine().filter(
      (word) => typeof new ApiError(word as ErrorCode, 'Words for people.').status === 'number',
    );

    expect(known.sort()).toEqual(STATUS_OF.map(([code]) => code).sort());
    expect(everyCode).toBe(true);
  });
});

describe('the wrapper around a handler', () => {
  test('hands the request to the handler and passes its response on', async () => {
    const lines: Logged[] = [];
    const answer = new Response(null, { status: 202 });
    const seen: Request[] = [];
    const handler = withErrors(async (request) => {
      seen.push(request);
      return answer;
    }, logInto(lines));
    const request = aRequest();

    expect(await handler(request)).toBe(answer);
    expect(seen).toEqual([request]);
    expect(lines).toEqual([]);
  });

  test('turns a typed error into its response, and logs nothing', async () => {
    const lines: Logged[] = [];
    const handler = withErrors(async () => {
      throw new ApiError('VALIDATION_ERROR', 'The request body must be JSON.', [
        { path: '', message: 'must be JSON' },
      ]);
    }, logInto(lines));

    const response = await handler(aRequest());

    expect(response.status).toBe(400);
    expect(await response.json()).toEqual({
      error: {
        code: 'VALIDATION_ERROR',
        message: 'The request body must be JSON.',
        details: [{ path: '', message: 'must be JSON' }],
      },
    });
    expect(lines).toEqual([]);
  });

  test('answers any other failure with 500 INTERNAL_ERROR, in words of its own', async () => {
    const handler = withErrors(async () => {
      throw new Error('relation "sync_states" does not exist');
    }, logInto([]));

    const response = await handler(aRequest());
    const text = await response.text();

    expect(response.status).toBe(500);
    expect(response.headers.get('content-type')).toBe('application/json; charset=utf-8');
    expect(JSON.parse(text)).toEqual({
      error: { code: 'INTERNAL_ERROR', message: expect.any(String), details: [] },
    });
    // No response carries a stack trace, SQL or the words of what failed (3.1).
    expect(text).not.toContain('sync_states');
    expect(text).not.toContain('relation');
    expect(text).not.toMatch(/\bat\b.*\.ts/);
  });

  test('logs the failure that it hides, once', async () => {
    const lines: Logged[] = [];
    const handler = withErrors(async () => {
      throw new Error('The store could not be reached.');
    }, logInto(lines));

    await handler(aRequest());

    expect(lines).toEqual([
      {
        level: 'error',
        event: 'request-failed',
        fields: { failure: 'Error', message: 'The store could not be reached.' },
      },
    ]);
  });

  test('answers 500 as well when what was thrown is not an error', async () => {
    const lines: Logged[] = [];
    const handler = withErrors(async () => {
      // eslint-disable-next-line @typescript-eslint/only-throw-error
      throw 'a client state that must not be repeated';
    }, logInto(lines));

    const response = await handler(aRequest());

    expect(response.status).toBe(500);
    expect(await response.text()).not.toContain('client state');
    expect(JSON.stringify(lines)).not.toContain('client state');
    expect(lines).toHaveLength(1);
  });

  test.each<[string, unknown]>([
    ['the engine', new Error('The store could not be reached.')],
    ['the provider', new ProviderError('PROVIDER_UNAVAILABLE', 'Words of the provider.')],
    ['a value that is no error', 'thrown as it is'],
  ])('the log of a failure of %s holds no Authorization header, cookie, validationToken or message body of the request (3.7)', async (_whose, failure) => {
    const lines: Logged[] = [];
    const secret = randomBytes(24).toString('base64url');
    const request = new Request(`https://engine.example/webhook/graph?validationToken=${secret}`, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${secret}`,
        Cookie: `vm_oauth=${secret}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({ body: { contentType: 'text', content: secret } }),
    });

    await withErrors(async () => {
      throw failure;
    }, logInto(lines))(request);

    expect(lines).toHaveLength(1);
    expect(JSON.stringify(lines)).not.toContain(secret);
  });

  test('writes the failure to the console when it is given no log of its own', async () => {
    const error = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    const handler = withErrors(async () => {
      throw new Error('The store could not be reached.');
    });

    const response = await handler(aRequest());

    expect(response.status).toBe(500);
    expect(error.mock.calls).toEqual([
      ['{"event":"request-failed","failure":"Error","message":"The store could not be reached."}'],
    ]);
  });
});

describe('a failure at the provider (3.4, 3.5)', () => {
  // Every code that a provider can cause and a JSON response can carry, with its status.
  const PROVIDER_FAILURES = [
    ['PROVIDER_REJECTED', 400],
    ['REAUTH_REQUIRED', 401],
    ['PROVIDER_FORBIDDEN', 403],
    ['MAILBOX_NOT_AVAILABLE', 403],
    ['PAYLOAD_TOO_LARGE', 413],
    ['RATE_LIMITED', 429],
    ['PROVIDER_UNAVAILABLE', 502],
    ['PROVIDER_TIMEOUT', 504],
  ] as const;

  // What a careless provider could put into its error: the words of Graph, with a token in them.
  const NOT_FOR_A_CALLER = 'Graph says: the token access-token-1 is not valid for sam@example.com.';

  const answerTo = (error: unknown, lines: Logged[] = []): Promise<Response> =>
    withErrors(async () => {
      throw error;
    }, logInto(lines))(aRequest());

  test.each(PROVIDER_FAILURES)('%s is answered with %i, under its own code', async (code, status) => {
    const response = await answerTo(new ProviderError(code, 'Words of the provider.'));

    expect(response.status).toBe(status);
    expect(response.headers.get('content-type')).toBe('application/json; charset=utf-8');
    expect(await response.json()).toEqual({
      error: { code, message: expect.stringMatching(/^[A-Z].+\.$/), details: [] },
    });
  });

  test.each(PROVIDER_FAILURES)('%s is told in the engine’s words, whatever the error says', async (code) => {
    const response = await answerTo(new ProviderError(code, NOT_FOR_A_CALLER));
    const text = await response.text();

    // No response carries a token or the text of a Graph error (3.1).
    expect(text).not.toContain('access-token-1');
    expect(text).not.toContain('sam@example.com');
    expect(text).not.toContain('Graph says');
  });

  test('is logged as a warning, with the provider’s code and its id for the request (3.7)', async () => {
    const lines: Logged[] = [];

    await answerTo(
      new ProviderError('PROVIDER_UNAVAILABLE', NOT_FOR_A_CALLER, {
        providerCode: 'ServiceUnavailable',
        providerRequestId: '00000000-0000-4000-8000-000000000001',
      }),
      lines,
    );

    expect(lines).toEqual([
      {
        level: 'warn',
        event: 'provider-failed',
        fields: {
          failure: 'PROVIDER_UNAVAILABLE',
          providerCode: 'ServiceUnavailable',
          providerRequestId: '00000000-0000-4000-8000-000000000001',
        },
      },
    ]);
  });

  test.each(['30', 'Wed, 23 Dec 2026 07:28:00 GMT'])(
    'RATE_LIMITED carries the Retry-After of the provider, copied as it came: %s',
    async (retryAfter) => {
      const response = await answerTo(
        new ProviderError('RATE_LIMITED', 'Words of the provider.', { retryAfter }),
      );

      expect(response.status).toBe(429);
      expect(response.headers.get('retry-after')).toBe(retryAfter);
      // Whatever else the answer carries is what every error response carries.
      expect([...response.headers.keys()].sort()).toEqual(['content-type', 'retry-after']);
    },
  );

  test('RATE_LIMITED carries no Retry-After when the provider named none', async () => {
    const response = await answerTo(new ProviderError('RATE_LIMITED', 'Words of the provider.'));

    expect(response.status).toBe(429);
    expect([...response.headers.keys()]).toEqual(['content-type']);
  });

  test('no other code carries a Retry-After', async () => {
    const response = await answerTo(
      new ProviderError('PROVIDER_UNAVAILABLE', 'Words of the provider.', { retryAfter: '30' }),
    );

    expect(response.status).toBe(502);
    expect([...response.headers.keys()]).toEqual(['content-type']);
  });

  test.each([
    ['a line break', '30\r\nX-Injected: 1'],
    ['a NUL', '30\u0000'],
    ['a character that no header holds', 'in 30 seconds ✉'],
  ])('a Retry-After with %s is left out, and the answer still goes', async (_what, retryAfter) => {
    const response = await answerTo(
      new ProviderError('RATE_LIMITED', 'Words of the provider.', { retryAfter }),
    );

    expect(response.status).toBe(429);
    expect([...response.headers.keys()]).toEqual(['content-type']);
    expect(await response.json()).toMatchObject({ error: { code: 'RATE_LIMITED', details: [] } });
  });

  // The two codes of a sign-in travel in a redirect (4.1). Outside the callback they are a
  // failure of the engine's own.
  test.each<ProviderErrorCode>(['OAUTH_CODE_EXCHANGE_FAILED', 'OAUTH_INSUFFICIENT_SCOPE'])(
    '%s is no code of a JSON response: it ends as 500 INTERNAL_ERROR, and is logged',
    async (code) => {
      const lines: Logged[] = [];

      const response = await answerTo(new ProviderError(code, NOT_FOR_A_CALLER), lines);
      const text = await response.text();

      expect(response.status).toBe(500);
      expect(JSON.parse(text)).toEqual({
        error: { code: 'INTERNAL_ERROR', message: expect.any(String), details: [] },
      });
      expect(text).not.toContain(code);
      expect(text).not.toContain('access-token-1');
      expect(lines).toEqual([
        {
          level: 'error',
          event: 'request-failed',
          fields: { failure: code, providerCode: null, providerRequestId: null },
        },
      ]);
    },
  );

  // Compile-time: the table above is every code that both a provider and a response know. A
  // code added to either side has to be added here, or the type check of the tests fails.
  type InTheTable = (typeof PROVIDER_FAILURES)[number][0];
  const proof: Assert<Equal<InTheTable, Extract<ProviderErrorCode, ErrorCode>>> = true;

  test('the table names every code that both a provider and a response know', () => {
    expect(proof).toBe(true);
    expect(new Set(PROVIDER_FAILURES.map(([code]) => code)).size).toBe(PROVIDER_FAILURES.length);
  });
});
