import { inspect } from 'node:util';

import { createHandlers } from '../../src/handlers';
import { ApiError } from '../../src/middleware/error';
import { consoleLog, failureFields } from '../../src/middleware/log';
import { ProviderError } from '../../src/types/provider';
import { ENGINE_ORIGIN, LOGIN_PATH, signedIn } from '../helpers/api-world';
import { testEnv } from '../helpers/test-env';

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

  // A function file will give the handlers no log, and the tests of the endpoints give them one of
  // their own. This one shows where the lines go when the engine runs.
  test('is where the handlers write when they are given no log of their own', async () => {
    const written: string[] = [];
    for (const method of ['debug', 'error', 'info', 'log', 'warn'] as const) {
      jest.spyOn(console, method).mockImplementation((...parts: unknown[]) => {
        written.push(parts.map(String).join(' '));
      });
    }
    const notAskedFor = () => {
      throw new Error('With settings that cannot be read, nothing else is asked for.');
    };
    const { login } = createHandlers({
      env: testEnv({ JWT_SECRET: undefined }),
      stores: notAskedFor,
      fetch: notAskedFor,
      waitUntil: notAskedFor,
    });

    const response = await login(new Request(`${ENGINE_ORIGIN}${LOGIN_PATH}`));

    expect(response.status).toBe(500);
    // The log names the variable that is missing (8.1).
    expect(written.join('\n')).toContain('JWT_SECRET');
  });

  test('writes an event that has no fields', () => {
    const warn = jest.spyOn(console, 'warn').mockImplementation(() => undefined);

    consoleLog('warn', 'something-happened');

    expect(warn.mock.calls).toEqual([['{"event":"something-happened"}']]);
  });
});

// Most tests look at what is given to the log. A line that some file writes to the console by
// itself, as one that was left there while a fault was looked for, passes by all of them.
describe('what reaches the console besides the log (3.7)', () => {
  const MESSAGES = '/api/v1/messages';
  const RECEIVED = 'words-of-a-message-that-was-received';
  const SENT = 'words-of-a-message-that-is-sent';

  test('no request of a signed-in client writes a token, a JWT or the body of a message there', async () => {
    const written: string[] = [];
    for (const method of ['log', 'info', 'warn', 'error', 'debug', 'trace', 'dir'] as const) {
      jest.spyOn(console, method).mockImplementation((...parts: unknown[]) => {
        written.push(inspect(parts, { depth: null }));
      });
    }
    const { world, jwt, accountId } = await signedIn({}, ({ graph }) => {
      graph.addMessage('inbox-id', { id: 'the-lunch', body: { contentType: 'html', content: `<p>${RECEIVED}</p>` } });
    });
    const expired = world.jwtFor(accountId, { options: { expiresIn: -60 } });
    const { messages, message, folders } = world.handlers;
    const lunch = {
      subject: 'Lunch',
      body: { contentType: 'text', content: SENT },
      toRecipients: [{ address: 'sam@example.com' }],
    };
    const mark = (): Promise<Response> =>
      world.call(message, 'PATCH', `${MESSAGES}/the-lunch`, { jwt, body: { isRead: true } });
    const send = (body: unknown = lunch): Promise<Response> => world.call(messages, 'POST', MESSAGES, { jwt, body });

    const answered = [
      await world.call(messages, 'GET', MESSAGES, { jwt }),
      await world.call(message, 'GET', `${MESSAGES}/the-lunch`, { jwt }),
      await world.call(folders, 'GET', '/api/v1/folders', { jwt }),
      await mark(),
      await send(),
      // What is refused, by the engine and by Graph, and what does not get to Graph.
      await world.call(messages, 'GET', MESSAGES, { jwt: expired }),
      await send({ ...lunch, subject: 42 }),
    ];
    for (const ask of [mark, send]) {
      world.graph.answerNext(500, {});
      answered.push(await ask());
      world.graph.failNext(new Error('The connection was closed.'));
      answered.push(await ask());
    }

    expect(answered.map((response) => response.status)).toEqual([200, 200, 200, 200, 202, 401, 400, 502, 502, 502, 502]);
    const secrets = [
      RECEIVED,
      SENT,
      jwt,
      expired,
      ...world.microsoft.issued.flatMap(({ accessToken, refreshToken }) => [accessToken, refreshToken ?? accessToken]),
    ];
    expect(secrets.filter((secret) => written.join('\n').includes(secret))).toEqual([]);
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
