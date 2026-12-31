/**
 * The tables and the signatures of the SQL functions that `supabase/migrations/` makes (CONTRACT.md
 * 6.7, 6.8), read from the SQL itself. The fake database of `fake-supabase.ts` is built from them, so
 * a column, a key or a check is written down in one place, the migration, and the fake cannot say
 * anything else.
 *
 * This is no SQL parser. It knows the kinds of statement that the migrations hold and fails at any
 * other. A later migration that it cannot read therefore fails every test on the fake database, and
 * does not go unnoticed. What a function does is not read: the fake has a copy of that, by hand.
 */
import { filesBelow, textOf } from './repository';

const FOLDER = 'supabase/migrations';

const TYPES = ['uuid', 'text', 'text[]', 'boolean', 'timestamptz', 'jsonb'] as const;
export type SqlType = (typeof TYPES)[number];

export interface Column {
  name: string;
  type: SqlType;
  notNull: boolean;
  /** What a row gets that names no value for the column. */
  byDefault: boolean | null;
  /** Declared `collate "C"`: its texts are ordered byte by byte, on every database (6.7). */
  bytewise: boolean;
}

export interface Key {
  name: string;
  columns: string[];
}

export interface Check extends Key {
  /** The values that the check lets through. */
  values: string[];
}

/** Every foreign key of the migrations deletes on cascade. */
export interface ForeignKey extends Key {
  table: string;
  references: string[];
}

export interface Table {
  name: string;
  columns: Map<string, Column>;
  primaryKey: Key;
  /** The unique constraints beside the primary key. */
  uniques: Key[];
  checks: Check[];
  foreignKeys: ForeignKey[];
}

export interface SqlFunction {
  name: string;
  args: Map<string, SqlType>;
  returns: 'void' | 'boolean';
}

export interface Schema {
  tables: Map<string, Table>;
  functions: Map<string, SqlFunction>;
}

const isType = (text: string): text is SqlType => TYPES.some((type) => type === text);

const typeOf = (text: string): SqlType => {
  if (!isType(text)) {
    throw new Error(`The migrations use the type ${text}, which the fake database does not know.`);
  }
  return text;
};

/** The parts of a list, cut at the commas that are in no parentheses. */
function partsOf(list: string): string[] {
  const parts = [''];
  let depth = 0;
  for (const character of list) {
    depth += character === '(' ? 1 : character === ')' ? -1 : 0;
    if (character === ',' && depth === 0) {
      parts.push('');
    } else {
      parts[parts.length - 1] += character;
    }
  }
  return parts.map((part) => part.trim());
}

const COLUMN =
  /^(\w+) ([a-z]+(?:\[\])?)( collate "C")?( not null)?(?: default (true|false))?$/;
const PRIMARY_KEY = /^constraint (\w+) primary key \(([^)]+)\)$/;
const UNIQUE = /^constraint (\w+) unique \(([^)]+)\)$/;
const CHECK = /^constraint (\w+) check \((\w+) in \(([^)]+)\)\)$/;
const FOREIGN_KEY =
  /^constraint (\w+) foreign key \(([^)]+)\) references public\.(\w+) \(([^)]+)\) on delete cascade$/;

function readTable(name: string, body: string): Table {
  const columns = new Map<string, Column>();
  const uniques: Key[] = [];
  const checks: Check[] = [];
  const foreignKeys: ForeignKey[] = [];
  let primaryKey: Key | undefined;

  for (const part of partsOf(body)) {
    const key = PRIMARY_KEY.exec(part);
    const unique = UNIQUE.exec(part);
    const check = CHECK.exec(part);
    const foreign = FOREIGN_KEY.exec(part);
    const column = COLUMN.exec(part);
    if (key !== null) {
      primaryKey = { name: key[1], columns: partsOf(key[2]) };
    } else if (unique !== null) {
      uniques.push({ name: unique[1], columns: partsOf(unique[2]) });
    } else if (check !== null) {
      const values = partsOf(check[3]).map((value) => value.replace(/^'(.*)'$/, '$1'));
      checks.push({ name: check[1], columns: [check[2]], values });
    } else if (foreign !== null) {
      const [, constraint, own, table, theirs] = foreign;
      foreignKeys.push({ name: constraint, columns: partsOf(own), table, references: partsOf(theirs) });
    } else if (column !== null) {
      const [, columnName, type, collated, notNull, byDefault] = column;
      columns.set(columnName, {
        name: columnName,
        type: typeOf(type),
        notNull: notNull !== undefined,
        byDefault: byDefault === undefined ? null : byDefault === 'true',
        bytewise: collated !== undefined,
      });
    } else {
      throw new Error(`The fake database cannot read this line of the table ${name}: ${part}`);
    }
  }

  if (primaryKey === undefined) {
    throw new Error(`The table ${name} has no primary key.`);
  }
  return { name, columns, primaryKey, uniques, checks, foreignKeys };
}

/** The statements of a file, each on one line. The body of a function is left out. */
function statementsOf(sql: string): string[] {
  return sql
    .replace(/--[^\n]*/g, '')
    .split('$$')
    .filter((_part, index) => index % 2 === 0)
    .join('…')
    .split(';')
    .map((statement) => statement.replace(/\s+/g, ' ').trim())
    .filter((statement) => statement !== '');
}

const CREATE_TABLE = /^create table if not exists public\.(\w+) \((.*)\)$/;
const CREATE_FUNCTION = /^create or replace function public\.(\w+) ?\(([^)]*)\) returns (void|boolean) /;
// What the fake database does not show: how fast a query is, and who may do what. It knows the
// service role alone, which has every right that the engine needs (6.7).
const NOT_SHOWN = [
  /^create index if not exists /,
  /^alter table public\.\w+ enable row level security$/,
  /^revoke all on table public\.\w+ from anon, authenticated, service_role$/,
  /^grant select, insert, update, delete on table public\.\w+ to service_role$/,
  /^revoke execute on function public\.\w+\([^)]*\) from public, anon, authenticated$/,
  /^grant execute on function public\.\w+\([^)]*\) to service_role$/,
];

/** What the migrations make, all of them together, in the order of their names. */
export function readMigrations(): Schema {
  const schema: Schema = { tables: new Map(), functions: new Map() };
  for (const file of filesBelow(FOLDER).sort()) {
    for (const statement of statementsOf(textOf(file))) {
      const table = CREATE_TABLE.exec(statement);
      const created = CREATE_FUNCTION.exec(statement);
      if (table !== null) {
        schema.tables.set(table[1], readTable(table[1], table[2]));
      } else if (created !== null) {
        const args = partsOf(created[2]).map((arg): [string, SqlType] => {
          const [name, type] = arg.split(' ');
          return [name, typeOf(type)];
        });
        schema.functions.set(created[1], {
          name: created[1],
          args: new Map(args),
          returns: created[3] === 'boolean' ? 'boolean' : 'void',
        });
      } else if (!NOT_SHOWN.some((known) => known.test(statement))) {
        throw new Error(`The fake database cannot read a statement of ${file}: ${statement.slice(0, 80)}`);
      }
    }
  }
  return schema;
}
