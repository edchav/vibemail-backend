import { ApiError } from '../../src/middleware/error';
import { consoleLog, failureFields } from '../../src/middleware/log';
import { ProviderError } from '../../src/types/provider';

// The engine's log (CONTRACT.md 3.7). What it may hold of a failure is decided in one place, so
// that no caller writes a token, a clientState or a piece of a payload into it by accident.

describe('the log on the console', () => {
  test('writes a warning as one line of JSON', () => {
    const info = jest.spyOn(console, 'info').mockImplementation(() => undefined);
    const warn = jest.spyOn(console, 'warn').mockImplementation(() => undefined);
    const error = jest.spyOn(console, 'error').mockImplementation(() => undefined);

    consoleLog('warn', 'webhook-item-dropped', { reason: 'unknown-subscription', items: 2 });

    expect(warn.mock.calls).toEqual([
      ['{"event":"webhook-item-dropped","reason":"unknown-subscription","items":2}'],
    ]);
    expect(error).not.toHaveBeenCalled();
    expect(info).not.toHaveBeenCalled();
  });

  test('writes an error to the error stream', () => {
    const info = jest.spyOn(console, 'info').mockImplementation(() => undefined);
    const warn = jest.spyOn(console, 'warn').mockImplementation(() => undefined);
    const error = jest.spyOn(console, 'error').mockImplementation(() => undefined);

    consoleLog('error', 'request-failed', { failure: 'Error' });

    expect(error.mock.calls).toEqual([['{"event":"request-failed","failure":"Error"}']]);
    expect(warn).not.toHaveBeenCalled();
    expect(info).not.toHaveBeenCalled();
  });

  // What is no failure: the one line that the daily run ends with (5.13).
  test('writes an ordinary event as one line of JSON, and as no warning', () => {
    const info = jest.spyOn(console, 'info').mockImplementation(() => undefined);
    const warn = jest.spyOn(console, 'warn').mockImplementation(() => undefined);
    const error = jest.spyOn(console, 'error').mockImplementation(() => undefined);

    consoleLog('info', 'daily-run-finished', { renewed: 1, recreated: 0, failed: 0, skipped: 0 });

    expect(info.mock.calls).toEqual([
      ['{"event":"daily-run-finished","renewed":1,"recreated":0,"failed":0,"skipped":0}'],
    ]);
    expect(warn).not.toHaveBeenCalled();
    expect(error).not.toHaveBeenCalled();
  });

  test('writes an event that has no fields', () => {
    const warn = jest.spyOn(console, 'warn').mockImplementation(() => undefined);

    consoleLog('warn', 'something-happened');

    expect(warn.mock.calls).toEqual([['{"event":"something-happened"}']]);
  });
});

describe('what the log holds of a failure', () => {
  test("a failure at the provider: the engine's code, and Graph's code and request id", () => {
    const failure = new ProviderError('RATE_LIMITED', 'Microsoft Graph is limiting the requests.', {
      providerCode: 'TooManyRequests',
      providerRequestId: '00000000-0000-4000-8000-000000000001',
      retryAfter: '30',
    });

    expect(failureFields(failure)).toEqual({
      failure: 'RATE_LIMITED',
      providerCode: 'TooManyRequests',
      providerRequestId: '00000000-0000-4000-8000-000000000001',
    });
  });

  test('a failure at the provider that Graph gave no code for', () => {
    const failure = new ProviderError('PROVIDER_TIMEOUT', 'Microsoft Graph did not answer.');

    expect(failureFields(failure)).toEqual({
      failure: 'PROVIDER_TIMEOUT',
      providerCode: null,
      providerRequestId: null,
    });
  });

  test('a typed error of a handler: the name of its class', () => {
    expect(failureFields(new ApiError('NOT_FOUND', 'There is no such route.'))).toEqual({
      failure: 'ApiError',
    });
  });

  test("an error of the engine's own: its words", () => {
    expect(failureFields(new Error('The account has no sync state.'))).toEqual({
      failure: 'Error',
      message: 'The account has no sync state.',
    });
  });

  test("an error of the engine's own with many words: the first 300 characters", () => {
    const fields = failureFields(new Error('x'.repeat(301)));

    expect(fields).toEqual({ failure: 'Error', message: 'x'.repeat(300) });
  });

  test('an error of any other class: its name alone, because its words can quote data', () => {
    const secret = 'c0ffee00c0ffee00';
    let thrown: unknown;
    try {
      JSON.parse(secret);
    } catch (error) {
      thrown = error;
    }

    // The runtime quotes what it could not parse.
    expect((thrown as Error).message).toContain('c0ffee');
    expect(failureFields(thrown)).toEqual({ failure: 'SyntaxError' });
  });

  test('a subclass of Error that some library defines: its name alone', () => {
    class PostgrestError extends Error {
      constructor(message: string) {
        super(message);
        this.name = 'PostgrestError';
      }
    }

    expect(failureFields(new PostgrestError('Key (subscription_id)=(abc) already exists.'))).toEqual({
      failure: 'PostgrestError',
    });
  });

  test('a subclass of Error that gives itself no name: the name alone, and none of its words', () => {
    class Unnamed extends Error {}
    const thrown = new Unnamed('Key (client_state_hash)=(c0ffee00) already exists.');

    // Its name is that of the engine's own errors, and its words are not the engine's.
    expect(thrown.name).toBe('Error');
    expect(failureFields(thrown)).toEqual({ failure: 'Error' });
  });

  test('an Error that a library gave a name of its own: the name alone, and none of its words', () => {
    // The Graph client makes its errors so: `new Error()`, and a name written to it afterwards.
    const thrown = new Error('Key (client_state_hash)=(c0ffee00) already exists.');
    thrown.name = 'InvalidMiddlewareChain';

    // Its class is that of the engine's own errors, and its words are not the engine's.
    expect(Object.getPrototypeOf(thrown)).toBe(Error.prototype);
    expect(failureFields(thrown)).toEqual({ failure: 'InvalidMiddlewareChain' });
  });

  test.each([
    ['a string', 'a client state that must not be repeated'],
    ['an object', { clientState: 'a client state that must not be repeated' }],
    ['nothing', undefined],
    ['null', null],
    ['a number', 42],
  ])('a thrown value that is no error (%s): nothing of it', (_what, thrown) => {
    expect(failureFields(thrown)).toEqual({ failure: 'unknown' });
  });

  test('an error whose name is not a short word: nothing of the name', () => {
    const odd = new Error('Words.');
    odd.name = 'a client state that must not be repeated';

    expect(failureFields(odd)).toEqual({ failure: 'unknown' });
  });
});
