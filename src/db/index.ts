/**
 * The database layer (CONTRACT.md 6.7, 7.2): every store of the engine, on Supabase. A file in
 * `api/` gives `createSupabaseStores` to `createHandlers`. The tests give the stores in memory.
 *
 * The course has all of its database code in this one file. Here each table has a store of its own,
 * because each has two versions behind one interface (7.2): `accounts.ts` is the interface,
 * `accounts.supabase.ts` the version on Supabase and `accounts.memory.ts` the one in memory. This
 * file puts the first kind together.
 */
import type { Config } from '../middleware/config';
import type { AccountStore } from './accounts';
import { createSupabaseAccountStore } from './accounts.supabase';
import { createDatabaseClient } from './client';
import type { FolderStore } from './folders';
import { createSupabaseFolderStore } from './folders.supabase';
import type { MessageStore } from './messages';
import { createSupabaseMessageStore } from './messages.supabase';
import type { SyncStateStore } from './sync-states';
import { createSupabaseSyncStateStore } from './sync-states.supabase';
import type { WebhookDeliveryStore } from './webhook-deliveries';
import { createSupabaseWebhookDeliveryStore } from './webhook-deliveries.supabase';

/** Every store of the engine. */
export interface Stores {
  accounts: AccountStore;
  syncStates: SyncStateStore;
  folders: FolderStore;
  messages: MessageStore;
  deliveries: WebhookDeliveryStore;
}

/**
 * Makes the stores for the database that the settings name. It sends nothing: the first request
 * goes out with the first call of a method. A test gives a `fetch` of its own, below which it
 * fakes the database.
 */
export function createSupabaseStores(
  database: Config['database'],
  { fetch: send = fetch }: { fetch?: typeof fetch } = {},
): Stores {
  const client = createDatabaseClient(database, send);
  return {
    accounts: createSupabaseAccountStore(client),
    syncStates: createSupabaseSyncStateStore(client),
    folders: createSupabaseFolderStore(client),
    messages: createSupabaseMessageStore(client),
    deliveries: createSupabaseWebhookDeliveryStore(client),
  };
}
