/**
 * What the public key of the project opens: nothing (CONTRACT.md 6.7, 8.1). Supabase offers every
 * table and every SQL function through its Data API, and its public key is made to be given away. So
 * the migrations take every right from it, and these tests try to use one.
 *
 * Both lists below are typed by the generated types, so a table or a function that the schema gains
 * fails the type check until it is tried here too.
 */
import { createClient } from '@supabase/supabase-js';
import type { SupabaseClient } from '@supabase/supabase-js';

import type { TableName, Tables } from '../../src/db/rows';
import type { Database } from '../../src/types/database';
import { storeTestFolder, storeTestMessage, storeTestTime as at } from '../helpers/mirror-store-suite';
import { newAccountIn } from '../helpers/supabase-stores-suite';
import { createTestStores, deleteTestAccounts, TEST_DATABASE } from '../helpers/test-stores';

type Functions = Database['public']['Functions'];
type Row = Record<string, unknown>;

/** The Data API without the types of the engine, so that one test can go over all of its tables. */
interface AnyDatabase {
  public: {
    Tables: Record<string, { Row: Row; Insert: Row; Update: Row; Relationships: [] }>;
    Views: Record<string, never>;
    Functions: Record<string, { Args: Row; Returns: unknown }>;
  };
}

const clientWith = (key: string): SupabaseClient<AnyDatabase> =>
  createClient<AnyDatabase>(TEST_DATABASE.url, key, {
    auth: { persistSession: false, autoRefreshToken: false, detectSessionInUrl: false },
  });

const LINK = 'link-of-the-stored-tree';

/** Every table, with the column that names the account. */
const OWNERS: { [Table in TableName]: keyof Tables[Table]['Row'] } = {
  accounts: 'id',
  sync_states: 'account_id',
  folders: 'account_id',
  messages: 'account_id',
  webhook_deliveries: 'account_id',
};

/** Every function, called in a way that would delete what the account has, if it could be called. */
const CALLS: { [Name in keyof Functions]: (accountId: string) => Functions[Name]['Args'] } = {
  upsert_messages: (accountId) => ({
    p_account_id: accountId,
    p_messages: [{ id: 'message', parent_folder_id: 'no-folder', fetched_at: at(60_000) }],
  }),
  replace_folder_messages: (accountId) => ({
    p_account_id: accountId,
    p_folder_id: 'inbox',
    p_synced_from: at(0),
    p_messages: [],
  }),
  store_folder_tree: (accountId) => ({
    p_account_id: accountId,
    p_old_link: LINK,
    p_new_link: 'link-of-another-tree',
    p_root_folder_id: 'root',
    p_folders: [],
  }),
};

describe('the public key of the project (6.7)', () => {
  const withPublicKey = clientWith(TEST_DATABASE.anonKey);
  const withSecretKey = clientWith(TEST_DATABASE.serviceRoleKey);
  let accountId: string;

  /** What the tables hold of the account, one row each. */
  const held = async (): Promise<Record<string, Row[]>> => {
    const rows: Record<string, Row[]> = {};
    for (const [table, owner] of Object.entries(OWNERS)) {
      const { data } = await withSecretKey.from(table).select().eq(owner, accountId).throwOnError();
      rows[table] = data;
    }
    return rows;
  };

  beforeEach(async () => {
    const stores = createTestStores();
    accountId = await newAccountIn(stores);
    await stores.syncStates.create(accountId);
    await stores.folders.storeTree(accountId, {
      oldLink: null,
      newLink: LINK,
      rootFolderId: 'root',
      folders: [storeTestFolder('inbox')],
    });
    await stores.messages.upsert(accountId, [storeTestMessage('message')]);
    await stores.deliveries.note([{ id: accountId, accountId, receivedAt: at(0) }]);
  });

  afterAll(deleteTestAccounts);

  test.each(Object.entries(OWNERS))('can neither read nor change %s', async (table, owner) => {
    const before = await held();
    const [row] = before[table];
    expect(row).toBeDefined();
    const rows = withPublicKey.from(table);

    for (const [what, attempt] of Object.entries({
      select: rows.select(),
      insert: rows.insert(row),
      update: rows.update(row).eq(owner, accountId),
      delete: rows.delete().eq(owner, accountId),
    })) {
      const { data, error } = await attempt;

      expect([what, data, error?.code, error?.message]).toEqual([
        what,
        null,
        '42501',
        `permission denied for table ${table}`,
      ]);
    }
    expect(await held()).toEqual(before);
  });

  // The functions run with the rights of their caller. One that could be called would fail at its
  // first table, with the same code: the words tell that it was not run at all (6.8).
  test.each(Object.entries(CALLS))('cannot call %s', async (name, argumentsFor) => {
    const before = await held();

    const { data, error } = await withPublicKey.rpc(name, argumentsFor(accountId));

    expect([data, error?.code, error?.message]).toEqual([
      null,
      '42501',
      `permission denied for function ${name}`,
    ]);
    expect(await held()).toEqual(before);
  });
});
