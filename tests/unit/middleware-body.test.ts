import { BODY_LIMIT_BYTES, readJsonBody } from '../../src/middleware/body';
import { ApiError } from '../../src/middleware/error';

// Reading a request body (CONTRACT.md 3.1, 3.5, 8.5). A handler takes a web-standard Request, so
// the engine reads the body itself: the size limit and the answer to a body that is not JSON are
// its own.

const URL_OF_ANY_ENDPOINT = 'https://engine.example/webhook/graph';

const requestWith = (body: string | Uint8Array | null): Request =>
  new Request(URL_OF_ANY_ENDPOINT, { method: 'POST', body });

/** A request whose body arrives in these pieces. `pulled` counts the pieces that were read. */
function requestInPieces(pieces: Uint8Array[]): { request: Request; pulled: () => number } {
  let pulled = 0;
  const body = new ReadableStream<Uint8Array>({
    pull(controller) {
      const piece = pieces[pulled];
      if (piece === undefined) {
        controller.close();
        return;
      }
      pulled += 1;
      controller.enqueue(piece);
    },
  });
  const request = new Request(URL_OF_ANY_ENDPOINT, {
    method: 'POST',
    body,
    duplex: 'half',
  } as RequestInit);
  return { request, pulled: () => pulled };
}

/** What the read of a body fails with on Node when the caller goes away. */
const callerWentAway = (): Error => Object.assign(new Error('aborted'), { code: 'ECONNRESET' });

/**
 * A request whose body breaks off after these pieces, as when the caller goes away. The read
 * then fails with `failure`.
 */
function requestThatBreaksOff(
  pieces: Array<string | Uint8Array> = ['{"value":['],
  failure: unknown = new TypeError('terminated'),
): Request {
  let pulled = 0;
  const body = new ReadableStream<Uint8Array>({
    pull(controller) {
      const piece = pieces[pulled];
      if (piece === undefined) {
        controller.error(failure);
        return;
      }
      pulled += 1;
      controller.enqueue(typeof piece === 'string' ? new TextEncoder().encode(piece) : piece);
    },
  });
  return new Request(URL_OF_ANY_ENDPOINT, {
    method: 'POST',
    body,
    duplex: 'half',
  } as RequestInit);
}

async function failureOf(work: Promise<unknown>): Promise<ApiError> {
  try {
    await work;
  } catch (error) {
    expect(error).toBeInstanceOf(ApiError);
    return error as ApiError;
  }
  throw new Error('Expected a failure, and there was none.');
}

describe('a request body that is JSON', () => {
  test.each([
    ['an object', '{"value":[{"subscriptionId":"abc"}]}', { value: [{ subscriptionId: 'abc' }] }],
    ['an array', '[1,2,3]', [1, 2, 3]],
    ['a string', '"hello"', 'hello'],
    ['a number', '42', 42],
    ['null', 'null', null],
  ])('is returned as what it says: %s', async (_what, text, value) => {
    expect(await readJsonBody(requestWith(text))).toEqual(value);
  });

  test('is put together from the pieces it arrives in, whatever they cut apart', async () => {
    const bytes = new TextEncoder().encode('{"subject":"Grüße aus Köln ✉"}');
    // One byte at a time: every character of more than one byte is cut apart.
    const pieces = Array.from(bytes, (byte) => new Uint8Array([byte]));

    const { request } = requestInPieces(pieces);

    expect(await readJsonBody(request)).toEqual({ subject: 'Grüße aus Köln ✉' });
  });

  test('may be exactly as large as the limit', async () => {
    const text = `"${'a'.repeat(BODY_LIMIT_BYTES - 2)}"`;

    const value = await readJsonBody(requestWith(text));

    expect(BODY_LIMIT_BYTES).toBe(1_048_576);
    expect(value).toHaveLength(BODY_LIMIT_BYTES - 2);
  });
});

describe('a request body that is not JSON', () => {
  const NOT_JSON = {
    status: 400,
    code: 'VALIDATION_ERROR',
    details: [{ path: '', message: 'must be JSON' }],
  };

  test.each([
    ['words', 'c0ffee00 is no JSON'],
    ['JSON that is cut off', '{"value":['],
    ['an empty body', ''],
    ['spaces', '   '],
  ])('is a validation error: %s', async (_what, text) => {
    const failure = await failureOf(readJsonBody(requestWith(text)));

    expect(failure).toMatchObject(NOT_JSON);
    // The error does not repeat what the body held (3.7).
    expect(failure.message).not.toContain('c0ffee');
  });

  test('is a validation error when the request has no body at all', async () => {
    const failure = await failureOf(readJsonBody(requestWith(null)));

    expect(failure).toMatchObject(NOT_JSON);
  });

  test('is a validation error when it is not UTF-8', async () => {
    // "{"a":"<0xFF>"}": the byte 0xFF is in no UTF-8 text.
    const bytes = new Uint8Array([0x7b, 0x22, 0x61, 0x22, 0x3a, 0x22, 0xff, 0x22, 0x7d]);

    const failure = await failureOf(readJsonBody(requestWith(bytes)));

    expect(failure).toMatchObject(NOT_JSON);
  });

  test('is a validation error when it breaks off before its end', async () => {
    // What came is no JSON, and the caller is to blame: this is no failure of the engine's.
    const failure = await failureOf(readJsonBody(requestThatBreaksOff()));

    expect(failure).toMatchObject(NOT_JSON);
  });

  test('is a validation error when it breaks off, although what came so far reads as JSON', async () => {
    // Nothing says that the body ended there: what is missing may be more than white space.
    const failure = await failureOf(readJsonBody(requestThatBreaksOff(['{"value":[]}'])));

    expect(failure).toMatchObject(NOT_JSON);
  });

  test.each<[string, string[], () => unknown]>([
    ['with the error that Node has for a caller who went away', ['{"value":['], callerWentAway],
    ['before its first piece', [], callerWentAway],
    ['before its first piece, with the error of a fetch body', [], () => new TypeError('terminated')],
    ['with something that is no Error', ['{"value":['], () => 'gone'],
  ])('is a validation error when it breaks off %s', async (_what, pieces, failure) => {
    const request = requestThatBreaksOff(pieces, failure());

    expect(await failureOf(readJsonBody(request))).toMatchObject(NOT_JSON);
  });
});

describe('a request body over the limit (3.5)', () => {
  test('is refused when it is one byte too large', async () => {
    const text = `"${'a'.repeat(BODY_LIMIT_BYTES - 1)}"`;

    const failure = await failureOf(readJsonBody(requestWith(text)));

    expect(failure).toMatchObject({ status: 413, code: 'PAYLOAD_TOO_LARGE', details: [] });
  });

  test('is read to its end first, so that the caller gets the answer (8.5)', async () => {
    const piece = new Uint8Array(256 * 1024).fill(0x20);
    // Ten pieces of 256 KB: the limit is passed in the fifth.
    const { request, pulled } = requestInPieces(Array.from({ length: 10 }, () => piece));

    const failure = await failureOf(readJsonBody(request));

    expect(failure.code).toBe('PAYLOAD_TOO_LARGE');
    expect(pulled()).toBe(10);
  });

  test('is refused for its size even when it is not JSON either', async () => {
    const text = 'x'.repeat(BODY_LIMIT_BYTES + 1);

    const failure = await failureOf(readJsonBody(requestWith(text)));

    expect(failure.code).toBe('PAYLOAD_TOO_LARGE');
  });

  test('is refused for its size when it breaks off after the limit is passed', async () => {
    // As much as a body may hold, and one byte more. Then the caller goes away.
    const request = requestThatBreaksOff(
      [new Uint8Array(BODY_LIMIT_BYTES).fill(0x20), new Uint8Array(1).fill(0x20)],
      callerWentAway(),
    );

    const failure = await failureOf(readJsonBody(request));

    expect(failure).toMatchObject({ status: 413, code: 'PAYLOAD_TOO_LARGE', details: [] });
  });

  test('is a validation error when it breaks off at exactly the limit: it was not over it', async () => {
    // What came is as large as a body may be, and reads as JSON. Nothing says that it ended there.
    const text = `"${'a'.repeat(BODY_LIMIT_BYTES - 2)}"`;

    const failure = await failureOf(readJsonBody(requestThatBreaksOff([text], callerWentAway())));

    expect(failure).toMatchObject({ status: 400, code: 'VALIDATION_ERROR' });
  });
});
