/**
 * The database client, and what every store on Supabase needs of it (CONTRACT.md 6.7). This is the
 * only file that imports `@supabase/supabase-js`.
 *
 * The client is signed in with `SUPABASE_SERVICE_ROLE_KEY`, for reads as well as for writes: Row
 * Level Security keeps every other key out of the tables. It also means that no policy keeps the
 * mail of two accounts apart. The stores do that, with `account_id` in every filter.
 *
 * Three things the client does not do by itself, and the functions below do:
 *
 * - It resolves with a failure in `error`. Here a failure rejects, because the engine has no other
 *   way to learn of it. The words of the error are the engine's own: the database's can quote a
 *   row, and they would go into the log (3.7). Every such failure is `500 INTERNAL_ERROR` to a
 *   client of the API (3.5, D33), so no error here carries a code of the contract.
 * - It waits without a limit. Here every query has one.
 * - It returns at most 1,000 rows and does not say that it has cut off the rest. `everyRow` reads
 *   on until nothing is left.
 */
import { createClient } from '@supabase/supabase-js';
import type { PostgrestSingleResponse, SupabaseClient } from '@supabase/supabase-js';

import type { Config } from '../middleware/config';
import type { Database } from '../types/database';
import type { AccountRow } from './accounts';
import type { FolderRow } from './folders';
import type { MessageRow } from './messages';
import type { TableName, Tables } from './rows';
import type { SyncStateRow } from './sync-states';
import type { WebhookDeliveryRow } from './webhook-deliveries';

/** Every row as its store declares it. */
type Rows = {
  accounts: AccountRow;
  folders: FolderRow;
  messages: MessageRow;
  sync_states: SyncStateRow;
  webhook_deliveries: WebhookDeliveryRow;
};

type Functions = Database['public']['Functions'];
type TreeArguments = Functions['store_folder_tree']['Args'];

/** The generated types, with the rows of the stores and one correction. */
type EngineDatabase = Omit<Database, 'public'> & {
  public: Omit<Database['public'], 'Tables' | 'Functions'> & {
    Tables: { [Table in TableName]: Omit<Tables[Table], 'Row'> & { Row: Rows[Table] } };
    Functions: Omit<Functions, 'store_folder_tree'> & {
      // The generator takes no argument of a function for one that can be null. These two can (6.8).
      store_folder_tree: Omit<Functions['store_folder_tree'], 'Args'> & {
        Args: Omit<TreeArguments, 'p_old_link' | 'p_root_folder_id'> & {
          p_old_link: string | null;
          p_root_folder_id: string | null;
        };
      };
    };
  };
};

export type DatabaseClient = SupabaseClient<EngineDatabase>;

/**
 * The client takes a `404` for a success when the answer has no body or a list in it. A table that
 * is missing is answered with an object, so such an answer comes from somewhere else, for example
 * from another host. With an object in its place, the client reports it for what it is.
 */
const withPlain404 =
  (send: typeof fetch): typeof fetch =>
  async (input, init) => {
    const response = await send(input, init);
    if (response.status !== 404) {
      return response;
    }
    const body = await response.text();
    return new Response(body.startsWith('{') ? body : '{}', { status: 404 });
  };

/** Makes the client. It sends nothing until a query is awaited, and starts no timer. */
export function createDatabaseClient(
  { url, serviceRoleKey }: Config['database'],
  send: typeof fetch,
): DatabaseClient {
  return createClient<EngineDatabase>(url, serviceRoleKey, {
    // There is no user of Supabase here, so there is no session to keep, renew or look for.
    auth: { persistSession: false, autoRefreshToken: false, detectSessionInUrl: false },
    global: { fetch: withPlain404(send) },
  });
}

/** The time a query has in all, with the client's own repetitions of a read: that of a call to Graph (3.4). */
const TIME_LIMIT_MS = 10_000;

/**
 * The time for each of the two queries that the webhook makes before it answers. Microsoft waits 3
 * seconds (4.8), and sends a delivery again that is answered with `500`.
 */
export const BEFORE_THE_ANSWER_MS = 1_000;

/** A query as the client builds it. Awaiting it sends it. */
interface Query<Data> extends PromiseLike<PostgrestSingleResponse<Data>> {
  abortSignal(signal: AbortSignal): PromiseLike<PostgrestSingleResponse<Data>>;
}

/** The codes of Postgres and of the Data API. Whatever has another form is not repeated. */
const DATABASE_CODE = /^(?:[0-9A-Z]{5}|PGRST[0-9A-Z]{3})$/;

/** The code of a network failure, such as `ENOTFOUND`, where the client puts it. */
const NETWORK_CODE = /^Caused by: .*\(([A-Z][A-Z0-9_]+)\)$/m;

const codeOf = (error: unknown): string | null => {
  const code = typeof error === 'object' && error !== null && 'code' in error ? error.code : null;
  return typeof code === 'string' && DATABASE_CODE.test(code) ? code : null;
};

/** What Postgres answers to a second row with a value that is unique. */
export const UNIQUE_VIOLATION = '23505';

/** Whether a query rejected with this error because the database refused it with this code. */
export const wasRefusedWith = (code: string, error: unknown): boolean => codeOf(error) === code;

/** Sends a query and returns its data. Rejects when it fails, takes too long or has other data. */
async function answerTo<Data>(
  query: Query<Data>,
  isExpected: (data: unknown) => boolean,
  limit: number,
): Promise<Data> {
  const controller = new AbortController();
  let isLate = false;
  const timer = setTimeout(() => {
    isLate = true;
    controller.abort();
  }, limit);
  let answer: PostgrestSingleResponse<Data>;
  try {
    answer = await query.abortSignal(controller.signal);
  } finally {
    clearTimeout(timer);
  }

  const { status, error, data } = answer;
  // The client's status for a request that got no answer, or not a whole one.
  if (status === 0) {
    if (isLate) {
      throw new Error(`The database did not answer within ${limit} ms.`);
    }
    const network = NETWORK_CODE.exec(error?.details ?? '');
    throw new Error(`The database could not be reached${network === null ? '' : ` (${network[1]})`}.`);
  }
  if (status < 200 || status > 299) {
    const code = codeOf(error);
    const words = `The database answered with an error (${status}${code === null ? '' : `, ${code}`}).`;
    throw code === null ? new Error(words) : Object.assign(new Error(words), { code });
  }
  if (error !== null || !isExpected(data)) {
    throw new Error(`The database gave an answer that cannot be read (${status}).`);
  }
  return data;
}

/** The rows that a query returns: those of a `select`, or those that a write has changed. */
export const rowsOf = <Row>(query: Query<Row[]>, limit = TIME_LIMIT_MS): Promise<Row[]> =>
  answerTo(query, Array.isArray, limit);

/** The answer of an SQL function that returns a `boolean`. */
export const flagOf = (query: Query<boolean>, limit = TIME_LIMIT_MS): Promise<boolean> =>
  answerTo(query, (data) => typeof data === 'boolean', limit);

/** Waits for a write that returns nothing. */
export async function done(query: Query<null | undefined>, limit = TIME_LIMIT_MS): Promise<void> {
  await answerTo(query, (data) => data === null, limit);
}

/** The most rows one request returns, unless the project is set to fewer (6.7). */
const ROWS_PER_REQUEST = 1_000;

/** A `select` that can be read in pages. */
interface PagedQuery<Row> extends Query<Row[]> {
  order(column: 'id'): this;
  limit(count: number): this;
  gt(column: 'id', value: string): this;
}

/**
 * Every row of a `select`, in the order of their ids. It is read in pages, each from the last id of
 * the one before, until one comes back empty: a page that is shorter than was asked for is no sign
 * of the end, because the project can be set to fewer rows. When a page cannot be read, this
 * rejects and returns no part of the list.
 */
export async function everyRow<Row extends { id: string }>(
  select: () => PagedQuery<Row>,
): Promise<Row[]> {
  const rows: Row[] = [];
  let last: Row | null = null;
  for (;;) {
    const page = select().order('id').limit(ROWS_PER_REQUEST);
    const next: Row[] = await rowsOf(last === null ? page : page.gt('id', last.id));
    if (next.length === 0) {
      return rows;
    }
    rows.push(...next);
    last = next[next.length - 1];
  }
}

/**
 * A value inside an `or` filter. The client sends the text of such a filter as it is given, so a
 * comma or a parenthesis in the value would otherwise end it. Elsewhere a value is never quoted.
 */
export const quoted = (value: string): string => `"${value.replace(/["\\]/g, '\\$&')}"`;

/**
 * A time in the form of the API (3.1). The database writes the offset as `+00:00`. Only that is
 * replaced, so no digit of a fraction is lost.
 */
export function inUtc(time: string): string;
export function inUtc(time: string | null): string | null;
export function inUtc(time: string | null): string | null {
  if (time === null) {
    return null;
  }
  return time.endsWith('+00:00') ? `${time.slice(0, -6)}Z` : new Date(time).toISOString();
}
