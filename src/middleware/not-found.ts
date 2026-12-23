/**
 * The answer to every path that the contract does not define (CONTRACT.md 3.5, 8.5):
 * `404 NOT_FOUND` in the error envelope, whatever the method. `vercel.json` sends every such
 * path here, so that none of them is answered by a page of Vercel's.
 *
 * It reads no setting and no store. A path that does not exist is answered the same way while
 * the engine's variables are broken (8.1).
 */
import { errorResponse, noSuchRoute } from './error';
import type { Handler } from './error';

// Public: there is nothing here that a JWT could protect.
export const notFound: Handler = async () => errorResponse(noSuchRoute());
