/**
 * Reading a request body (CONTRACT.md 3.1, 3.5, 8.5). A handler takes a web-standard `Request`,
 * so the engine reads the body itself: the size limit, the answer to a body that is not JSON
 * and, on the endpoints that take a JWT, the answer to one that does not say it is JSON are
 * its own.
 */
import { ApiError } from './error';

/** 1 MB (3.5). */
export const BODY_LIMIT_BYTES = 1_048_576;

// The error says nothing of what the body held (3.7).
const notJson = (): ApiError =>
  new ApiError('VALIDATION_ERROR', 'The request body must be JSON.', [
    { path: '', message: 'must be JSON' },
  ]);

/**
 * The bytes of the body. A body over the limit is read to its end without being kept, and only
 * then refused, so that the caller gets the answer (8.5).
 */
async function readBytes(request: Request): Promise<Uint8Array> {
  if (request.body === null) {
    return new Uint8Array(0);
  }
  const reader = request.body.getReader();
  let pieces: Uint8Array[] = [];
  let size = 0;
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) {
        break;
      }
      size += value.byteLength;
      if (size > BODY_LIMIT_BYTES) {
        pieces = [];
      } else {
        pieces.push(value);
      }
    }
  } catch {
    // The body broke off before its end, as when the caller goes away. Any caller can do that,
    // so it is the caller's error, like every other body that cannot be read as JSON. One that
    // was over the limit by then is refused for its size, like one that came whole.
    if (size <= BODY_LIMIT_BYTES) {
      throw notJson();
    }
  }
  if (size > BODY_LIMIT_BYTES) {
    throw new ApiError('PAYLOAD_TOO_LARGE', 'The request body is over 1 MB.');
  }
  const bytes = new Uint8Array(size);
  let offset = 0;
  for (const piece of pieces) {
    bytes.set(piece, offset);
    offset += piece.byteLength;
  }
  return bytes;
}

function parse(bytes: Uint8Array): unknown {
  try {
    const text = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    return JSON.parse(text) as unknown;
  } catch {
    throw notJson();
  }
}

/** The body as the JSON value it holds. Whether that value has the right shape is the caller's. */
export async function readJsonBody(request: Request): Promise<unknown> {
  return parse(await readBytes(request));
}

/** Whether the request says that its body is JSON. A parameter such as a charset may follow. */
function declaresJson(request: Request): boolean {
  const [mediaType] = (request.headers.get('content-type') ?? '').split(';');
  return mediaType.trim().toLowerCase() === 'application/json';
}

/**
 * The body of a request to an endpoint that takes a JWT: JSON that is sent as
 * `application/json` (3.1). The body is read to its end before it is refused for its type as
 * well, and one that is too large is refused for its size, whatever its type.
 */
export async function readDeclaredJsonBody(request: Request): Promise<unknown> {
  const bytes = await readBytes(request);
  if (!declaresJson(request)) {
    throw new ApiError('VALIDATION_ERROR', 'The request body must be sent as application/json.', [
      { path: '', message: 'must be sent as application/json' },
    ]);
  }
  return parse(bytes);
}
