/**
 * The Data API of a Supabase project with the engine's tables, faked at the HTTP boundary
 * (CONTRACT.md 2.2, 6.7). `fetch` answers what the Supabase client sends the way PostgREST answers
 * it, so that `npm test` can run the stores on Supabase without a database. Nothing here uses a
 * network.
 *
 * It is no Postgres. It shows that the stores send the requests they should and read the answers
 * rightly, as far as this copy goes. That the real tables, functions and rights do what the engine
 * needs is shown by `npm run test:db` alone (8.3).
 *
 * What it copies, because the stores rely on it:
 * - the tables with their types, keys and checks, as the migrations make them (`migrations.ts`);
 * - the grammar of PostgREST's filters: a value that stands on its own is taken as it is, and a
 *   value inside `or=(…)` ends at a comma or a parenthesis unless it is in double quotes;
 * - a comparison with an empty column is neither true nor false, and finds no row;
 * - a time comes back with `+00:00`, to the microsecond, without the zeros at the end of its
 *   fraction (6.7);
 * - no answer to a read holds more than `maxRows` rows, and nothing says so (6.7);
 * - a statement writes all of its rows or none of them, and a deletion cascades;
 * - an error of the database quotes the row that it is about, which the engine must not repeat;
 * - the three SQL functions of 6.8, copied by hand from their migration. A `void` one is answered
 *   with `204` and no body.
 *
 * Where it is stricter than the real one, to make a mistake show: what no store should ever send
 * is refused and noted in `mistakes`, also where the real one would let it pass, such as the order
 * of texts whose collation the database decides. Rows that were asked for in no order come in the
 * wrong one.
 */
import { randomBytes } from 'node:crypto';

import { readMigrations } from './migrations';
import type { Column, Key, SqlType, Table } from './migrations';

/** A request to the Data API, as the engine sent it. */
export interface DataRequest {
  method: string;
  /** The table, or `rpc/` and the name of the function. */
  target: string;
  /** The parameters of the address, decoded. */
  query: URLSearchParams;
  /** Names in lower case. */
  headers: Record<string, string>;
  /** The body, read as JSON. `undefined` when the request has none. */
  body: unknown;
}

/**
 * What an interceptor answers with. A body that is a string is sent as it is, anything else as
 * JSON. An error fails the request before any answer, as when the network is down. With
 * `no answer` nothing ever comes, and with `half an answer` the end of the body never does.
 * `undefined` lets the request through.
 */
export type Interception =
  | { status: number; body: unknown; headers?: Record<string, string> }
  | Error
  | 'no answer'
  | 'half an answer'
  | undefined;

export interface FakeSupabase {
  /** What the settings of the engine say about this database (8.1). */
  settings: { url: string; serviceRoleKey: string };
  /** Give this to the code under test in place of the real `fetch`. */
  fetch: typeof fetch;
  /** Every request that arrived, in order. */
  requests: DataRequest[];
  /** What was sent that no store should ever send. A test holds this to be empty. */
  mistakes: string[];
  /** The most rows that a read returns: a setting of the project, 1,000 unless it is changed. */
  maxRows: number;
  /** Every row of a table as the Data API writes it, in the order in which they were stored. */
  rows(table: string): Record<string, unknown>[];
  /**
   * Looks at every request before it is answered. Returns a function that takes the interceptor
   * away again.
   */
  intercept(handler: (request: DataRequest) => Interception | Promise<Interception>): () => void;
}

type Json = Record<string, unknown>;
/** A stored row. It is never changed: a write puts a new one in its place. */
type Row = Readonly<Json>;
/** Whether a row is what a filter asks for. Null: the database cannot tell, as with an empty column. */
type Test = (row: Row) => boolean | null;

const isRecord = (value: unknown): value is Json =>
  typeof value === 'object' && value !== null && !Array.isArray(value);

/** An answer that is an error, in the four fields that PostgREST gives one. */
class Refusal extends Error {
  constructor(
    readonly status: number,
    readonly code: string,
    message: string,
    readonly details: string | null = null,
  ) {
    super(message);
  }
}

/** Something that no store should ever send. */
class Mistake extends Refusal {}

// --- The values of the columns ---------------------------------------------------------------------

/** What the texts of a value must not hold: Postgres stores neither. */
const NOT_STORED = /[\u0000\p{Surrogate}]/u;

function storedText(value: unknown): string {
  if (typeof value !== 'string') {
    throw new Mistake(400, '22P02', `invalid input syntax for type text: ${JSON.stringify(value)}`);
  }
  if (NOT_STORED.test(value)) {
    throw new Mistake(400, '22P05', 'unsupported Unicode escape sequence', JSON.stringify(value));
  }
  return value;
}

/** A copy of a JSON value whose texts can all be stored. */
function storedJson(value: unknown): unknown {
  if (typeof value === 'string') {
    return storedText(value);
  }
  if (Array.isArray(value)) {
    return value.map(storedJson);
  }
  return isRecord(value)
    ? Object.fromEntries(Object.entries(value).map(([key, held]) => [key, storedJson(held)]))
    : value;
}

const UUID = /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i;
const TIME = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.(\d+))?(Z|[+-]\d{2}:\d{2})$/;

/** A time as Postgres holds it: in microseconds. */
function microsecondsOf(text: string): bigint {
  const match = TIME.exec(text);
  if (match === null) {
    throw new Mistake(400, '22007', `invalid input syntax for type timestamp with time zone: "${text}"`);
  }
  const [, fraction = '0', zone] = match;
  const clock = text.slice(0, 19);
  const asWritten = Date.parse(`${clock}Z`);
  if (Number.isNaN(asWritten) || clock.startsWith('0000') || !new Date(asWritten).toISOString().startsWith(clock)) {
    throw new Mistake(400, '22008', `date/time field value out of range: "${text}"`);
  }
  return BigInt(Date.parse(`${clock}${zone}`)) * 1_000n + BigInt(Math.round(Number(`0.${fraction}`) * 1e6));
}

/** A time as the Data API writes it. */
function writtenTime(time: bigint): string {
  const fraction = ((time % 1_000_000n) + 1_000_000n) % 1_000_000n;
  const clock = new Date(Number((time - fraction) / 1_000n)).toISOString().slice(0, 19);
  const digits = String(fraction).padStart(6, '0').replace(/0+$/, '');
  return `${clock}${digits === '' ? '' : `.${digits}`}+00:00`;
}

/** A value of a body for a column of this type, as the database holds it. */
function held(type: SqlType, value: unknown): unknown {
  if (value === null || value === undefined) {
    return null;
  }
  if (type === 'jsonb') {
    return storedJson(value);
  }
  if (type === 'text[]') {
    if (!Array.isArray(value)) {
      throw new Mistake(400, '22P02', `malformed array literal: ${JSON.stringify(value)}`);
    }
    return value.map(storedText);
  }
  if (type === 'boolean') {
    if (typeof value !== 'boolean') {
      throw new Mistake(400, '22P02', `invalid input syntax for type boolean: ${JSON.stringify(value)}`);
    }
    return value;
  }
  const text = storedText(value);
  if (type === 'timestamptz') {
    return microsecondsOf(text);
  }
  if (type === 'uuid') {
    if (!UUID.test(text)) {
      throw new Mistake(400, '22P02', `invalid input syntax for type uuid: "${text}"`);
    }
    return text.toLowerCase();
  }
  return text;
}

const written = (value: unknown): unknown =>
  typeof value === 'bigint' ? writtenTime(value) : structuredClone(value);

/** Compares two values of a column, neither of them empty: below 0, 0 or above 0. */
function compared(first: unknown, second: unknown): number {
  if (typeof first === 'bigint' && typeof second === 'bigint') {
    return first < second ? -1 : first > second ? 1 : 0;
  }
  return Buffer.compare(Buffer.from(String(first)), Buffer.from(String(second)));
}

// --- The filters -------------------------------------------------------------------------------------

const COMPARISONS: Record<string, (order: number) => boolean> = {
  eq: (order) => order === 0,
  neq: (order) => order !== 0,
  gt: (order) => order > 0,
  gte: (order) => order >= 0,
  lt: (order) => order < 0,
  lte: (order) => order <= 0,
};

function columnOf(table: Table, name: string): Column {
  const column = table.columns.get(name);
  if (column === undefined) {
    throw new Mistake(400, '42703', `column ${table.name}.${name} does not exist`);
  }
  return column;
}

/** The order of a column that every database agrees on. */
function ordered(table: Table, name: string): Column {
  const column = columnOf(table, name);
  if (column.type !== 'timestamptz' && column.type !== 'uuid' && !column.bytewise) {
    throw new Mistake(400, 'PGRST100', `the order of ${table.name}.${name} depends on the database`);
  }
  return column;
}

function conditionOn(table: Table, name: string, operation: string, operands: string[]): Test {
  const column = columnOf(table, name);
  if (operation === 'is') {
    if (operands[0] !== 'null' && !(column.type === 'boolean' && /^(true|false)$/.test(operands[0]))) {
      throw new Mistake(400, 'PGRST100', `is.${operands[0]} on ${table.name}.${name}`);
    }
    const wanted = operands[0] === 'null' ? null : operands[0] === 'true';
    return (row) => row[name] === wanted;
  }
  const comparison = COMPARISONS[operation === 'in' ? 'eq' : operation];
  if (comparison === undefined || column.type === 'jsonb' || column.type === 'text[]') {
    throw new Mistake(400, 'PGRST100', `the filter ${operation} on ${table.name}.${name}`);
  }
  if (!['eq', 'neq', 'in'].includes(operation)) {
    ordered(table, name);
  }
  const wanted = operands.map((operand) => {
    if (column.type === 'boolean') {
      return held('boolean', operand === 'true' ? true : operand === 'false' ? false : operand);
    }
    return held(column.type, operand);
  });
  return (row) =>
    row[name] === null ? null : wanted.some((value) => comparison(compared(row[name], value)));
}

const negated = (test: Test): Test => (row) => {
  const result = test(row);
  return result === null ? null : !result;
};

/** `and` or `or` of several conditions, by SQL's three values. */
const joined = (word: string, tests: Test[]): Test => (row) => {
  const results = tests.map((test) => test(row));
  const settles = word === 'or';
  return results.includes(settles) ? settles : results.includes(null) ? null : !settles;
};

/**
 * Reads the conditions between parentheses that follow `or` or `and`, as PostgREST's parser does:
 * a value is in double quotes, with a backslash before any character that is to be taken as it
 * is, or else it goes on to the next comma or closing parenthesis.
 */
function conditionsOf(table: Table, word: string, text: string): Test {
  let at = 0;
  const unreadable = (): never => {
    throw new Mistake(400, 'PGRST100', `"failed to parse logic tree (${text})" (column ${at + 1})`);
  };
  const take = (wanted: string): boolean => {
    const found = text.startsWith(wanted, at);
    at += found ? wanted.length : 0;
    return found;
  };
  const name = (): string => {
    const found = /^\w*/.exec(text.slice(at))?.[0] ?? '';
    at += found.length;
    return found === '' ? unreadable() : found;
  };
  const value = (): string => {
    if (!take('"')) {
      const raw = /^[^,)]*/.exec(text.slice(at))?.[0] ?? '';
      at += raw.length;
      return raw;
    }
    let read = '';
    while (!take('"')) {
      take('\\');
      read += text[at] ?? unreadable();
      at += 1;
    }
    return read;
  };
  const list = <Item>(item: () => Item): Item[] => {
    const items: Item[] = [];
    if (!take('(')) {
      unreadable();
    }
    do {
      items.push(item());
    } while (take(','));
    return take(')') ? items : unreadable();
  };
  const condition = (): Test => {
    const not = take('not.');
    const first = name();
    let test: Test;
    if (first === 'and' || first === 'or') {
      test = joined(first, list(condition));
    } else {
      take('.');
      const notHere = take('not.');
      const operation = name();
      take('.');
      const own = conditionOn(table, first, operation, operation === 'in' ? list(value) : [value()]);
      test = notHere ? negated(own) : own;
    }
    return not ? negated(test) : test;
  };
  const test = joined(word, list(condition));
  return at === text.length ? test : unreadable();
}

/** The parameters of an address that are no filters. */
const NO_FILTERS = ['select', 'order', 'limit', 'columns', 'on_conflict'];

/** What the filters of an address ask for, all of them together. Null when it has none. */
function filterOf(table: Table, query: URLSearchParams): Test | null {
  const tests = [...query].flatMap(([name, text]): Test[] => {
    if (NO_FILTERS.includes(name)) {
      return [];
    }
    if (name === 'or' || name === 'and') {
      return [conditionsOf(table, name, text)];
    }
    const parts = /^(not\.)?([a-z]+)\.([^]*)$/.exec(text);
    if (parts === null) {
      throw new Mistake(400, 'PGRST100', `"failed to parse filter (${text})" (column 1)`);
    }
    const [, not, operation, operand] = parts;
    const operands =
      operation === 'in' ? [...operand.replace(/^\(|\)$/g, '').split(',')] : [operand];
    const test = conditionOn(table, name, operation, operands);
    return [not === undefined ? test : negated(test)];
  });
  return tests.length === 0 ? null : joined('and', tests);
}

// --- The database --------------------------------------------------------------------------------------

export function createFakeSupabase(): FakeSupabase {
  const schema = readMigrations();
  const stored = new Map([...schema.tables.keys()].map((name) => [name, new Map<string, Row>()]));
  const interceptors = new Set<(request: DataRequest) => Interception | Promise<Interception>>();

  const tableOf = (name: string): Table => {
    const table = schema.tables.get(name);
    if (table === undefined) {
      throw new Mistake(404, 'PGRST205', `Could not find the table 'public.${name}' in the schema cache`);
    }
    return table;
  };
  const rowsOf = (table: Table): Map<string, Row> => stored.get(table.name) as Map<string, Row>;
  const keyOf = (row: Row, columns: readonly string[]): string =>
    JSON.stringify(columns.map((name) => row[name]));
  const find = (table: string, ...key: unknown[]): Row | undefined =>
    rowsOf(tableOf(table)).get(JSON.stringify(key));

  /** The columns of a key with their values, the way Postgres quotes them in an error. */
  const quoted = (row: Row, columns: readonly string[]): string =>
    `(${columns.join(', ')})=(${columns.map((name) => String(written(row[name]))).join(', ')})`;

  /** Stores a row, new or in place of `before`, when the constraints of its table let it. */
  function put(table: Table, row: Row, before: Row | null = null): void {
    const rows = rowsOf(table);
    for (const { name, notNull } of table.columns.values()) {
      if (notNull && row[name] === null) {
        const failing = Object.values(row).map((value) => JSON.stringify(written(value)));
        throw new Mistake(
          400,
          '23502',
          `null value in column "${name}" of relation "${table.name}" violates not-null constraint`,
          `Failing row contains (${failing.join(', ')}).`,
        );
      }
    }
    for (const { name, columns, values } of table.checks) {
      const value = row[columns[0]];
      if (value !== null && !values.includes(String(value))) {
        throw new Mistake(
          400,
          '23514',
          `new row for relation "${table.name}" violates check constraint "${name}"`,
          `Failing row contains (${String(value)}).`,
        );
      }
    }
    const taken = (key: Key): boolean =>
      key === table.primaryKey
        ? before === null && rows.has(keyOf(row, key.columns))
        : key.columns.every((name) => row[name] !== null) &&
          [...rows.values()].some(
            (other) => other !== before && keyOf(other, key.columns) === keyOf(row, key.columns),
          );
    for (const key of [table.primaryKey, ...table.uniques]) {
      if (taken(key)) {
        throw new Refusal(
          409,
          '23505',
          `duplicate key value violates unique constraint "${key.name}"`,
          `Key ${quoted(row, key.columns)} already exists.`,
        );
      }
    }
    for (const { name, columns, table: other } of table.foreignKeys) {
      if (!rowsOf(tableOf(other)).has(keyOf(row, columns))) {
        throw new Refusal(
          409,
          '23503',
          `insert or update on table "${table.name}" violates foreign key constraint "${name}"`,
          `Key ${quoted(row, columns)} is not present in table "${other}".`,
        );
      }
    }
    rows.set(keyOf(row, table.primaryKey.columns), row);
  }

  /** Deletes the rows, and every row that refers to one of them. */
  function drop(table: Table, gone: Row[]): void {
    const rows = rowsOf(table);
    for (const row of gone) {
      rows.delete(keyOf(row, table.primaryKey.columns));
    }
    for (const other of gone.length === 0 ? [] : schema.tables.values()) {
      for (const { columns, table: named, references } of other.foreignKeys) {
        if (named === table.name) {
          const keys = new Set(gone.map((row) => keyOf(row, references)));
          drop(other, [...rowsOf(other).values()].filter((row) => keys.has(keyOf(row, columns))));
        }
      }
    }
  }

  /**
   * A whole row from the values that a statement names. A row of a function's list is populated: a
   * column that it leaves out is empty there, whatever its default is.
   */
  function rowFrom(table: Table, values: Json, populated = false): Row {
    for (const name of Object.keys(values)) {
      if (!table.columns.has(name)) {
        throw new Mistake(
          400,
          'PGRST204',
          `Could not find the '${name}' column of '${table.name}' in the schema cache`,
        );
      }
    }
    return Object.fromEntries(
      [...table.columns.values()].map(({ name, type, byDefault }) => [
        name,
        name in values ? held(type, values[name]) : populated ? null : byDefault,
      ]),
    );
  }

  /** One statement, or one call of a function: all of it happens, or nothing does. */
  function atomically<Result>(statement: () => Result): Result {
    const before = new Map([...stored].map(([name, rows]) => [name, new Map(rows)]));
    try {
      return statement();
    } catch (error) {
      for (const [name, rows] of before) {
        stored.set(name, rows);
      }
      throw error;
    }
  }

  /** `now()`, with the microseconds that the clock of a database has and that of JavaScript has not. */
  const now = (): bigint => BigInt(Date.now()) * 1_000n + 321n;

  // --- The SQL functions of 6.8, by hand from supabase/migrations/20261218200200_sync_functions.sql -----

  const listOf = (name: string, value: unknown): Json[] => {
    if (!Array.isArray(value) || !value.every(isRecord)) {
      throw new Mistake(400, '22023', `${name}: the list must be a JSON array of objects`);
    }
    return value;
  };

  const messagesOf = (accountId: unknown): Row[] =>
    [...rowsOf(tableOf('messages')).values()].filter((row) => row.account_id === accountId);

  function upsertMessages(accountId: unknown, list: unknown): void {
    const messages = tableOf('messages');
    // One copy for each id: the one that was fetched last, and of two of one moment the later one.
    const incoming = new Map<unknown, Row>();
    for (const entry of listOf('upsert_messages', list)) {
      const copy: Row = { ...rowFrom(messages, entry, true), account_id: accountId };
      if (copy.id === null || copy.parent_folder_id === null || copy.fetched_at === null) {
        throw new Mistake(400, '22023', 'upsert_messages: every message needs id, parent_folder_id and fetched_at');
      }
      const other = incoming.get(copy.id);
      if (other === undefined || compared(other.fetched_at, copy.fetched_at) <= 0) {
        incoming.set(copy.id, copy);
      }
    }
    for (const copy of incoming.values()) {
      const before = find('messages', accountId, copy.id);
      if (before !== undefined && compared(before.fetched_at, copy.fetched_at) > 0) {
        continue;
      }
      if (find('folders', accountId, copy.parent_folder_id)?.synced === true) {
        put(messages, copy, before ?? null);
      } else if (before !== undefined) {
        drop(messages, [before]);
      }
    }
  }

  function replaceFolderMessages(accountId: unknown, folderId: unknown, syncedFrom: unknown, list: unknown): void {
    const folders = tableOf('folders');
    const given = new Set(listOf('replace_folder_messages', list).map((entry) => entry.id));
    const folder = find('folders', accountId, folderId);
    if (folder !== undefined) {
      put(folders, { ...folder, synced_from: syncedFrom, updated_at: now() }, folder);
    }
    drop(
      tableOf('messages'),
      messagesOf(accountId).filter((row) => row.parent_folder_id === folderId && !given.has(row.id)),
    );
    upsertMessages(accountId, list);
  }

  function storeFolderTree(
    accountId: unknown,
    oldLink: unknown,
    newLink: unknown,
    rootFolderId: unknown,
    list: unknown,
  ): boolean {
    const folders = tableOf('folders');
    const time = now();
    const tree = listOf('store_folder_tree', list).map((entry) => rowFrom(folders, entry, true));
    if (new Set(tree.map((folder) => folder.id)).size < tree.length) {
      throw new Mistake(400, '21000', 'ON CONFLICT DO UPDATE command cannot affect row a second time');
    }
    const state = find('sync_states', accountId);
    if (state === undefined) {
      const account = String(accountId);
      throw new Refusal(500, 'P0002', `store_folder_tree: account ${account} has no row in sync_states`);
    }
    if (state.folders_delta_link !== oldLink) {
      return false;
    }
    const inTree = new Set(tree.map((folder) => folder.id));
    drop(
      folders,
      [...rowsOf(folders).values()].filter((row) => row.account_id === accountId && !inTree.has(row.id)),
    );
    for (const folder of tree) {
      const before = find('folders', accountId, folder.id) ?? null;
      const kept = folder.synced === true ? before : null;
      put(
        folders,
        {
          ...folder,
          account_id: accountId,
          synced_from: kept?.synced_from ?? null,
          delta_link: kept?.delta_link ?? null,
          initial_synced_at: kept?.initial_synced_at ?? null,
          last_delta_at: kept?.last_delta_at ?? null,
          updated_at: time,
        },
        before,
      );
      if (folder.synced !== true) {
        drop(
          tableOf('messages'),
          messagesOf(accountId).filter((row) => row.parent_folder_id === folder.id),
        );
      }
    }
    put(
      tableOf('sync_states'),
      { ...state, root_folder_id: rootFolderId, folders_delta_link: newLink, updated_at: time },
      state,
    );
    return true;
  }

  const FUNCTIONS: Record<string, (args: Json) => unknown> = {
    upsert_messages: (args) => upsertMessages(args.p_account_id, args.p_messages),
    replace_folder_messages: (args) =>
      replaceFolderMessages(args.p_account_id, args.p_folder_id, args.p_synced_from, args.p_messages),
    store_folder_tree: (args) =>
      storeFolderTree(
        args.p_account_id,
        args.p_old_link,
        args.p_new_link,
        args.p_root_folder_id,
        args.p_folders,
      ),
  };
  if (Object.keys(FUNCTIONS).sort().join() !== [...schema.functions.keys()].sort().join()) {
    throw new Error('The migrations make other functions than the ones that the fake database copies.');
  }

  // --- The requests --------------------------------------------------------------------------------------

  const json = (status: number, body: unknown): Response =>
    new Response(JSON.stringify(body), {
      status,
      headers: { 'Content-Type': 'application/json; charset=utf-8' },
    });

  /** The rows of an answer, with the columns that `select` names. */
  function selected(table: Table, query: URLSearchParams, rows: Row[]): Json[] {
    const wanted = query.get('select') ?? '*';
    const names = wanted === '*' ? [...table.columns.keys()] : wanted.split(',');
    names.forEach((name) => columnOf(table, name));
    return rows.map((row) => Object.fromEntries(names.map((name) => [name, written(row[name])])));
  }

  /** The preferences of a request, by name. */
  function preferencesOf({ headers }: DataRequest): Map<string, string> {
    const preferences = new Map<string, string>();
    for (const preference of (headers.prefer ?? '').split(',').filter((text) => text !== '')) {
      const [name, value] = preference.trim().split('=');
      if (!['return=representation', 'return=minimal', 'resolution=ignore-duplicates'].includes(preference.trim())) {
        throw new Mistake(400, 'PGRST122', `the preference ${preference}`);
      }
      preferences.set(name, value);
    }
    return preferences;
  }

  function read(table: Table, request: DataRequest): Response {
    const { query } = request;
    const test = filterOf(table, query);
    const order = (query.get('order') ?? '')
      .split(',')
      .filter((text) => text !== '')
      .map((text) => {
        const [, name, direction] = /^(\w+)\.(asc|desc)$/.exec(text) ?? [];
        if (name === undefined) {
          throw new Mistake(400, 'PGRST100', `"failed to parse order (${text})" (column 1)`);
        }
        return { name: ordered(table, name).name, sign: direction === 'asc' ? 1 : -1 };
      });
    const limit = query.get('limit');
    if (limit !== null && !/^\d+$/.test(limit)) {
      throw new Mistake(400, 'PGRST100', `"failed to parse limit parameter (${limit})"`);
    }
    const rows = [...rowsOf(table).values()]
      .filter((row) => test === null || test(row) === true)
      // With no order the rows come as they like, so the last one stored comes first here.
      .reverse()
      .sort((first, second) => {
        for (const { name, sign } of order) {
          const difference = sign * compared(first[name], second[name]);
          if (difference !== 0) {
            return difference;
          }
        }
        return 0;
      })
      .slice(0, Math.min(limit === null ? Infinity : Number(limit), fake.maxRows));
    return json(200, selected(table, query, rows));
  }

  function insert(table: Table, request: DataRequest): Response {
    const { query, body } = request;
    const preferences = preferencesOf(request);
    const given = Array.isArray(body) ? body : [body];
    if (!given.every(isRecord)) {
      throw new Mistake(400, 'PGRST102', 'Empty or invalid json');
    }
    const conflict = query.get('on_conflict')?.split(',') ?? null;
    const target = [table.primaryKey, ...table.uniques].find(
      ({ columns }) => columns.join() === conflict?.join(),
    );
    if ((conflict === null) !== (preferences.get('resolution') === undefined) || (conflict !== null && target === undefined)) {
      throw new Mistake(400, '42P10', 'there is no unique constraint matching the ON CONFLICT specification');
    }
    const columns = query.get('columns')?.split(',').map((name) => name.replace(/^"(.*)"$/, '$1'));
    const rows = given.flatMap((values): Row[] => {
      // A column that the request names and a row leaves out is empty, whatever its default is.
      const row = rowFrom(table, {
        ...Object.fromEntries((columns ?? []).map((name) => [name, null])),
        ...values,
      });
      const taken =
        target !== undefined &&
        [...rowsOf(table).values()].some((other) => keyOf(other, target.columns) === keyOf(row, target.columns));
      if (taken) {
        return [];
      }
      put(table, row);
      return [row];
    });
    return preferences.get('return') === 'representation'
      ? json(201, selected(table, query, rows))
      : new Response('', { status: 201 });
  }

  function change(table: Table, request: DataRequest): Response {
    const { method, query, body } = request;
    const preferences = preferencesOf(request);
    const test = filterOf(table, query);
    if (test === null) {
      throw new Mistake(400, '21000', `${method} requires a WHERE clause`);
    }
    const found = [...rowsOf(table).values()].filter((row) => test(row) === true);
    let rows = found;
    if (method === 'DELETE') {
      drop(table, found);
    } else {
      if (!isRecord(body) || Object.keys(body).length === 0) {
        throw new Mistake(400, 'PGRST102', 'Empty or invalid json');
      }
      const changes = Object.fromEntries(
        Object.entries(rowFrom(table, body)).filter(([name]) => name in body),
      );
      if (table.primaryKey.columns.some((name) => name in changes)) {
        throw new Mistake(400, 'PGRST100', `an update that changes the key of ${table.name}`);
      }
      rows = found.map((row) => ({ ...row, ...changes }));
      rows.forEach((row, index) => put(table, row, found[index]));
    }
    return preferences.get('return') === 'representation'
      ? json(200, selected(table, query, rows))
      : new Response(null, { status: 204 });
  }

  function call(name: string, request: DataRequest): Response {
    const wanted = schema.functions.get(name);
    const given = isRecord(request.body) ? request.body : {};
    if (wanted === undefined || Object.keys(given).sort().join() !== [...wanted.args.keys()].sort().join()) {
      throw new Mistake(
        404,
        'PGRST202',
        `Could not find the function public.${name}(${Object.keys(given).join(', ')}) in the schema cache`,
      );
    }
    const args = Object.fromEntries(
      [...wanted.args].map(([arg, type]) => [arg, held(type, given[arg])]),
    );
    const result = FUNCTIONS[name](args);
    return wanted.returns === 'void' ? new Response(null, { status: 204 }) : json(200, result);
  }

  function execute(request: DataRequest): Response {
    const { method, target, headers } = request;
    const key = fake.settings.serviceRoleKey;
    if (headers.apikey !== key || headers.authorization !== `Bearer ${key}`) {
      throw new Mistake(401, 'PGRST301', 'Invalid API key');
    }
    const called = /^rpc\/(\w+)$/.exec(target);
    if (called !== null && method === 'POST') {
      return call(called[1], request);
    }
    const table = tableOf(target);
    if (method === 'GET') {
      return read(table, request);
    }
    if (method === 'POST') {
      return insert(table, request);
    }
    if (method === 'PATCH' || method === 'DELETE') {
      return change(table, request);
    }
    throw new Mistake(405, 'PGRST117', `Unsupported HTTP method: ${method}`);
  }

  function answer(request: DataRequest): Response {
    try {
      return atomically(() => execute(request));
    } catch (error) {
      if (!(error instanceof Refusal)) {
        throw error;
      }
      if (error instanceof Mistake) {
        fake.mistakes.push(`${request.method} ${request.target}: ${error.message}`);
      }
      const { status, code, message, details } = error;
      return json(status, { code, message, details, hint: null });
    }
  }

  /** What becomes of a request whose answer never ends: it fails when the one who sent it gives up. */
  function played(interception: Exclude<Interception, undefined>, signal: AbortSignal): Promise<Response> {
    if (interception instanceof Error) {
      return Promise.reject(interception);
    }
    if (interception === 'no answer') {
      return new Promise((_resolve, reject) => {
        signal.addEventListener('abort', () => reject(signal.reason));
      });
    }
    if (interception === 'half an answer') {
      const body = new ReadableStream<Uint8Array>({
        start(controller) {
          controller.enqueue(new TextEncoder().encode('[{"id":'));
          signal.addEventListener('abort', () => controller.error(signal.reason));
        },
      });
      return Promise.resolve(new Response(body, { status: 200 }));
    }
    const { status, body, headers } = interception;
    const text = typeof body === 'string' ? body : JSON.stringify(body);
    // No answer with one of these statuses has a body.
    return Promise.resolve(new Response(status === 204 || status === 304 ? null : text, { status, headers }));
  }

  const fake: FakeSupabase = {
    settings: {
      url: 'https://the-test-project.supabase.co',
      serviceRoleKey: `service-role-key-of-the-test-project-${randomBytes(12).toString('hex')}`,
    },
    requests: [],
    mistakes: [],
    maxRows: 1_000,

    fetch: async (input, init) => {
      const sent = new Request(input, init);
      sent.signal.throwIfAborted();
      const url = new URL(sent.url);
      const text = await sent.text();
      const request: DataRequest = {
        method: sent.method,
        target: url.pathname.replace(/^\/rest\/v1\//, ''),
        query: url.searchParams,
        headers: Object.fromEntries(sent.headers),
        body: text === '' ? undefined : (JSON.parse(text) as unknown),
      };
      if (url.origin !== fake.settings.url || !url.pathname.startsWith('/rest/v1/')) {
        throw new Error(`The engine asked ${url.origin}${url.pathname}, which is not its database.`);
      }
      fake.requests.push(request);
      for (const handler of [...interceptors]) {
        const interception = await handler(request);
        if (interception !== undefined) {
          return played(interception, sent.signal);
        }
      }
      return answer(request);
    },

    rows(name) {
      const table = tableOf(name);
      return selected(table, new URLSearchParams(), [...rowsOf(table).values()]);
    },

    intercept(handler) {
      interceptors.add(handler);
      return () => {
        interceptors.delete(handler);
      };
    },
  };
  return fake;
}
