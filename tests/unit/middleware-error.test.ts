import { ApiError, errorResponse, withErrors } from '../../src/middleware/error';
import type { ErrorCode } from '../../src/middleware/error';
import type { Log } from '../../src/middleware/log';

// What every handler shares (CONTRACT.md 3): a handler throws a typed error, and one wrapper
// turns it into a response in the envelope of 3.1.

// The table of CONTRACT.md 3.5, written out here so that a change to the engine's own shows.
const STATUS_OF: Array<[ErrorCode, number]> = [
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
];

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
