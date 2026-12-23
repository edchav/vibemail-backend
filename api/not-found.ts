/**
 * The function for every path that the contract does not define (CONTRACT.md 3.5, 8.5). The
 * last rewrite of `vercel.json` sends such a path here, and the answer is `404 NOT_FOUND` in the
 * error envelope. It reads no settings and uses no store.
 */
import { notFound } from '../src/middleware/not-found';

export default { fetch: notFound };
