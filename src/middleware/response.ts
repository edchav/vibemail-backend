/**
 * The envelope of a success (CONTRACT.md 3.1): `{ "data": …, "meta": … }`. No endpoint returns
 * a bare object or a bare array. An error has its own envelope, in `error.ts`.
 */

/** `meta` holds the page of a list (`pageSize`, `nextCursor`), and is empty everywhere else. */
export function dataResponse(data: unknown, meta: Record<string, unknown> = {}): Response {
  return new Response(JSON.stringify({ data, meta }), {
    status: 200,
    headers: { 'Content-Type': 'application/json; charset=utf-8' },
  });
}
