/**
 * The shape of a row, taken from the types that the Supabase CLI generates from the schema
 * (CONTRACT.md 7.2). A store declares its row with `RowOf`, so the type check fails wherever the
 * code and the schema disagree.
 *
 * The generator does not see what a `check` constraint allows, and it knows no more of a `jsonb`
 * column than that it holds JSON. A store therefore names a narrower type for such a column: that
 * of what the engine writes there. No one else writes to the tables (6.7).
 */
import type { Database } from '../types/database';

export type Tables = Database['public']['Tables'];
export type TableName = keyof Tables;

/** A column that the table does not have, or a type that its column cannot hold, is an error. */
type Narrower<Table extends TableName, Columns> = {
  [Column in keyof Columns]: Column extends keyof Tables[Table]['Row']
    ? Tables[Table]['Row'][Column]
    : never;
};

/** One row of a table, with the narrower types of the columns that are named. */
export type RowOf<
  Table extends TableName,
  Columns extends Narrower<Table, Columns> = Record<never, never>,
> = {
  [Column in keyof Tables[Table]['Row']]: Column extends keyof Columns
    ? Columns[Column]
    : Tables[Table]['Row'][Column];
};
