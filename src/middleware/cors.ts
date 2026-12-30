/**
 * Cross-origin calls (CONTRACT.md 3.2, A30). The UI is served from another origin than the
 * engine, so a browser asks the engine whether the UI may call it. On the endpoints that take a
 * JWT the engine allows exactly one origin, that of `FRONTEND_URL`. The answers that report an
 * error carry the same headers as the others, so that the UI can read the error's code.
 *
 * No credentials are allowed, because these endpoints use no cookie: the JWT travels in the
 * `Authorization` header, which the UI sets itself.
 */

// The methods of the endpoints that take a JWT (section 4), and the two headers a call sets.
const ALLOWED_METHODS = 'GET, POST, PATCH';
const ALLOWED_HEADERS = 'Authorization, Content-Type';
// What the UI may read of an answer besides its body: how long to wait after a `429` (3.4).
const EXPOSED_HEADERS = 'Retry-After';

/**
 * The answer with the headers for cross-origin calls. `origin` is the one origin that may call
 * the API. With null there is none to allow, and the answer stays as it is.
 */
export function withCors(response: Response, origin: string | null): Response {
  if (origin === null) {
    return response;
  }
  const headers = new Headers(response.headers);
  headers.set('Access-Control-Allow-Origin', origin);
  headers.set('Access-Control-Allow-Methods', ALLOWED_METHODS);
  headers.set('Access-Control-Allow-Headers', ALLOWED_HEADERS);
  headers.set('Access-Control-Expose-Headers', EXPOSED_HEADERS);
  return new Response(response.body, {
    status: response.status,
    statusText: response.statusText,
    headers,
  });
}
