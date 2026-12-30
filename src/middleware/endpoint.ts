/**
 * What every endpoint that takes a JWT shares (CONTRACT.md 3.2), around the logic of the
 * endpoint itself: the answer to a preflight, the answer to a method the endpoint does not
 * have, the JWT check, the headers for cross-origin calls, the header that keeps every answer
 * out of caches (D34), and the error envelope (3.1).
 *
 * The order is the contract's. A preflight is answered without a JWT and without the store
 * (A30). A method that the endpoint does not have is no route at all, so it is answered
 * `404 NOT_FOUND` before anything is checked (section 4). Then the JWT is checked, before the
 * request's own input (3.1), and the route gets the id of the account that the JWT names.
 *
 * Where this differs from the course's repository (D29): there each function file checks the
 * method, answers `405` for another one, and calls `verifyJwt` itself. Here the three steps are
 * written once, because the contract wants the same answers from every endpoint.
 */
import { withCors } from './cors';
import { noSuchRoute, withErrors } from './error';
import type { Handler } from './error';
import { authenticate } from './jwt';
import type { JwtCheck } from './jwt';
import type { Log } from './log';

/** The logic of one endpoint, for the account that the JWT check let through. */
export type AccountHandler = (request: Request, accountId: string) => Promise<Response>;

/** The methods an endpoint with a JWT can have: those that a cross-origin call may use (3.2). */
export type Routes = Readonly<Partial<Record<'GET' | 'POST' | 'PATCH', AccountHandler>>>;

export interface JwtEndpointOptions {
  /** The origin of the UI. Null when `FRONTEND_URL` cannot be read: then none is allowed. */
  origin: string | null;
  /**
   * What the JWT check works with. It is asked for at each request that needs it, and it
   * throws when the engine's settings cannot be read: every endpoint then answers
   * `500 INTERNAL_ERROR` (8.1).
   */
  check: () => JwtCheck;
  log?: Log;
}

/** The route of a method. A name that every object has, such as `constructor`, is none. */
function routeOf(routes: Routes, method: string): AccountHandler | undefined {
  return Object.prototype.hasOwnProperty.call(routes, method)
    ? routes[method as keyof Routes]
    : undefined;
}

export function jwtEndpoint(routes: Routes, options: JwtEndpointOptions): Handler {
  const answer = withErrors(async (request) => {
    if (request.method === 'OPTIONS') {
      if (options.origin === null) {
        // No origin can be allowed, because the settings are broken. Reading them says how.
        options.check();
      }
      // The headers say what a call may do. The browser compares them with what it asked.
      return new Response(null, { status: 204 });
    }
    const route = routeOf(routes, request.method);
    if (route === undefined) {
      throw noSuchRoute();
    }
    const accountId = await authenticate(request, options.check());
    return route(request, accountId);
  }, options.log);

  return async (request) => {
    const response = withCors(await answer(request), options.origin);
    // What these endpoints answer is one user's mail: no cache keeps a copy (3.2, D34).
    response.headers.set('Cache-Control', 'no-store');
    return response;
  };
}
