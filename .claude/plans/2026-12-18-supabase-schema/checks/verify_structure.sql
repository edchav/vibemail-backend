-- Structure check for the VibeMail schema against CONTRACT.md section 6. Read-only.
-- Not a migration. It returns one row for every difference between the contract and
-- the database, so an empty result means they agree.
--
-- A function that returns event_trigger is left out. Such a function runs only as an
-- event trigger and cannot be called. The migrations create none. Supabase's own
-- rls_auto_enable() is one: a new project can come with it.
with
expected_columns (tbl, col, typ, not_null, coll, def) as (values
  ('accounts', 'id', 'uuid', true, null, null),
  ('accounts', 'microsoft_user_id', 'text', true, null, null),
  ('accounts', 'email', 'text', true, null, null),
  ('accounts', 'display_name', 'text', false, null, null),
  ('accounts', 'status', 'text', true, null, null),
  ('accounts', 'token_cache_ciphertext', 'text', false, null, null),
  ('accounts', 'granted_scopes', 'text', true, null, null),
  ('accounts', 'created_at', 'timestamp with time zone', true, null, null),
  ('accounts', 'updated_at', 'timestamp with time zone', true, null, null),
  ('folders', 'id', 'text', true, 'C', null),
  ('folders', 'account_id', 'uuid', true, null, null),
  ('folders', 'parent_folder_id', 'text', false, 'C', null),
  ('folders', 'display_name', 'text', true, null, null),
  ('folders', 'is_hidden', 'boolean', true, null, null),
  ('folders', 'well_known_name', 'text', false, null, null),
  ('folders', 'synced', 'boolean', true, null, 'false'),
  ('folders', 'synced_from', 'timestamp with time zone', false, null, null),
  ('folders', 'delta_link', 'text', false, null, null),
  ('folders', 'initial_synced_at', 'timestamp with time zone', false, null, null),
  ('folders', 'last_delta_at', 'timestamp with time zone', false, null, null),
  ('folders', 'updated_at', 'timestamp with time zone', true, null, null),
  ('sync_states', 'account_id', 'uuid', true, null, null),
  ('sync_states', 'root_folder_id', 'text', false, null, null),
  ('sync_states', 'folders_delta_link', 'text', false, null, null),
  ('sync_states', 'initial_synced_at', 'timestamp with time zone', false, null, null),
  ('sync_states', 'catch_up_requested_at', 'timestamp with time zone', false, null, null),
  ('sync_states', 'catch_up_started_at', 'timestamp with time zone', false, null, null),
  ('sync_states', 'subscription_id', 'text', false, null, null),
  ('sync_states', 'subscription_expires_at', 'timestamp with time zone', false, null, null),
  ('sync_states', 'client_state_hash', 'text', false, null, null),
  ('sync_states', 'updated_at', 'timestamp with time zone', true, null, null),
  ('messages', 'id', 'text', true, 'C', null),
  ('messages', 'account_id', 'uuid', true, null, null),
  ('messages', 'conversation_id', 'text', false, null, null),
  ('messages', 'internet_message_id', 'text', false, null, null),
  ('messages', 'parent_folder_id', 'text', true, 'C', null),
  ('messages', 'subject', 'text', false, null, null),
  ('messages', 'body_preview', 'text', true, null, null),
  ('messages', 'body_content_type', 'text', true, null, null),
  ('messages', 'body_content', 'text', true, null, null),
  ('messages', 'from_recipient', 'jsonb', false, null, null),
  ('messages', 'sender', 'jsonb', false, null, null),
  ('messages', 'to_recipients', 'jsonb', true, null, null),
  ('messages', 'cc_recipients', 'jsonb', true, null, null),
  ('messages', 'bcc_recipients', 'jsonb', true, null, null),
  ('messages', 'reply_to', 'jsonb', true, null, null),
  ('messages', 'received_date_time', 'timestamp with time zone', true, null, null),
  ('messages', 'sent_date_time', 'timestamp with time zone', false, null, null),
  ('messages', 'last_modified_date_time', 'timestamp with time zone', true, null, null),
  ('messages', 'is_read', 'boolean', true, null, null),
  ('messages', 'has_attachments', 'boolean', true, null, null),
  ('messages', 'importance', 'text', true, null, null),
  ('messages', 'inference_classification', 'text', false, null, null),
  ('messages', 'flag_status', 'text', true, null, null),
  ('messages', 'categories', 'text[]', true, null, null),
  ('messages', 'web_link', 'text', false, null, null),
  ('messages', 'fetched_at', 'timestamp with time zone', true, null, null),
  ('webhook_deliveries', 'id', 'uuid', true, null, null),
  ('webhook_deliveries', 'account_id', 'uuid', true, null, null),
  ('webhook_deliveries', 'received_at', 'timestamp with time zone', true, null, null)
),
actual_columns as (
  select c.relname::text as tbl, a.attname::text as col,
         format_type(a.atttypid, a.atttypmod) as typ, a.attnotnull as not_null,
         (select co.collname::text from pg_collation co
           where co.oid = a.attcollation and a.attcollation <> t.typcollation) as coll,
         pg_get_expr(d.adbin, d.adrelid) as def
    from pg_attribute a
    join pg_class c on c.oid = a.attrelid
    join pg_type t on t.oid = a.atttypid
    left join pg_attrdef d on d.adrelid = a.attrelid and d.adnum = a.attnum
   where c.relnamespace = 'public'::regnamespace and c.relkind = 'r'
     and a.attnum > 0 and not a.attisdropped
),
-- kind: p primary key, u unique, f foreign key, c check.
expected_constraints (tbl, name, kind, cols, ref_tbl, ref_cols, on_delete, check_expr) as (values
  ('accounts', 'accounts_pkey', 'p', 'id', null, null, null, null),
  ('accounts', 'accounts_microsoft_user_id_key', 'u', 'microsoft_user_id', null, null, null, null),
  ('accounts', 'accounts_status_check', 'c', 'status', null, null, null,
    '(status = ANY (ARRAY[''active''::text, ''reauth_required''::text]))'),
  ('folders', 'folders_pkey', 'p', 'account_id,id', null, null, null, null),
  ('folders', 'folders_account_id_fkey', 'f', 'account_id', 'accounts', 'id', 'c', null),
  ('folders', 'folders_well_known_name_check', 'c', 'well_known_name', null, null, null,
    '(well_known_name = ANY (ARRAY[''msgfolderroot''::text, ''inbox''::text, ''archive''::text, ''drafts''::text, ''sentitems''::text, ''deleteditems''::text, ''junkemail''::text, ''outbox''::text, ''conversationhistory''::text, ''syncissues''::text, ''conflicts''::text, ''localfailures''::text, ''serverfailures''::text, ''scheduled''::text, ''clutter''::text, ''searchfolders''::text, ''recoverableitemsdeletions''::text]))'),
  ('sync_states', 'sync_states_pkey', 'p', 'account_id', null, null, null, null),
  ('sync_states', 'sync_states_account_id_fkey', 'f', 'account_id', 'accounts', 'id', 'c', null),
  ('sync_states', 'sync_states_subscription_id_key', 'u', 'subscription_id', null, null, null, null),
  ('messages', 'messages_pkey', 'p', 'account_id,id', null, null, null, null),
  ('messages', 'messages_account_id_fkey', 'f', 'account_id', 'accounts', 'id', 'c', null),
  ('messages', 'messages_folder_fkey', 'f', 'account_id,parent_folder_id', 'folders', 'account_id,id', 'c', null),
  ('webhook_deliveries', 'webhook_deliveries_pkey', 'p', 'id', null, null, null, null),
  ('webhook_deliveries', 'webhook_deliveries_account_id_fkey', 'f', 'account_id', 'accounts', 'id', 'c', null)
),
actual_constraints as (
  select rel.relname::text as tbl, con.conname::text as name, con.contype::text as kind,
         (select string_agg(att.attname, ',' order by k.ord)
            from unnest(con.conkey) with ordinality as k(attnum, ord)
            join pg_attribute att on att.attrelid = con.conrelid and att.attnum = k.attnum) as cols,
         (select r.relname::text from pg_class r where r.oid = con.confrelid) as ref_tbl,
         (select string_agg(att.attname, ',' order by k.ord)
            from unnest(con.confkey) with ordinality as k(attnum, ord)
            join pg_attribute att on att.attrelid = con.confrelid and att.attnum = k.attnum) as ref_cols,
         case when con.contype = 'f' then con.confdeltype::text end as on_delete,
         pg_get_expr(con.conbin, con.conrelid) as check_expr
    from pg_constraint con
    join pg_class rel on rel.oid = con.conrelid
   where rel.relnamespace = 'public'::regnamespace
     and con.contype in ('p', 'u', 'f', 'c')
),
expected_indexes (name, def) as (values
  ('accounts_pkey', 'CREATE UNIQUE INDEX accounts_pkey ON public.accounts USING btree (id)'),
  ('accounts_microsoft_user_id_key', 'CREATE UNIQUE INDEX accounts_microsoft_user_id_key ON public.accounts USING btree (microsoft_user_id)'),
  ('folders_pkey', 'CREATE UNIQUE INDEX folders_pkey ON public.folders USING btree (account_id, id)'),
  ('sync_states_pkey', 'CREATE UNIQUE INDEX sync_states_pkey ON public.sync_states USING btree (account_id)'),
  ('sync_states_subscription_id_key', 'CREATE UNIQUE INDEX sync_states_subscription_id_key ON public.sync_states USING btree (subscription_id)'),
  ('messages_pkey', 'CREATE UNIQUE INDEX messages_pkey ON public.messages USING btree (account_id, id)'),
  ('messages_account_received_idx', 'CREATE INDEX messages_account_received_idx ON public.messages USING btree (account_id, received_date_time DESC, id DESC)'),
  ('messages_account_folder_received_idx', 'CREATE INDEX messages_account_folder_received_idx ON public.messages USING btree (account_id, parent_folder_id, received_date_time DESC, id DESC)'),
  ('webhook_deliveries_pkey', 'CREATE UNIQUE INDEX webhook_deliveries_pkey ON public.webhook_deliveries USING btree (id)'),
  ('webhook_deliveries_account_received_idx', 'CREATE INDEX webhook_deliveries_account_received_idx ON public.webhook_deliveries USING btree (account_id, received_at)')
),
actual_indexes as (
  select indexname::text as name, indexdef as def from pg_indexes where schemaname = 'public'
),
-- Every table: Row Level Security on, no policies, and service_role alone holds rights, exactly four.
expected_tables (tbl, rls, policies, grants) as (values
  ('accounts', true, 0, 'service_role=DELETE,INSERT,SELECT,UPDATE'),
  ('folders', true, 0, 'service_role=DELETE,INSERT,SELECT,UPDATE'),
  ('sync_states', true, 0, 'service_role=DELETE,INSERT,SELECT,UPDATE'),
  ('messages', true, 0, 'service_role=DELETE,INSERT,SELECT,UPDATE'),
  ('webhook_deliveries', true, 0, 'service_role=DELETE,INSERT,SELECT,UPDATE')
),
actual_tables as (
  select c.relname::text as tbl, c.relrowsecurity as rls,
         (select count(*)::int from pg_policy p where p.polrelid = c.oid) as policies,
         (select string_agg(g.grantee || '=' || g.privs, '; ' order by g.grantee)
            from (select case when a.grantee = 0 then 'PUBLIC' else a.grantee::regrole::text end as grantee,
                         string_agg(a.privilege_type, ',' order by a.privilege_type) as privs
                    from aclexplode(c.relacl) a
                   where a.grantee <> c.relowner
                   group by 1) g) as grants
    from pg_class c
   where c.relnamespace = 'public'::regnamespace and c.relkind = 'r'
),
-- The parameter names are part of what the engine calls: rpc() passes arguments by name.
expected_functions (signature, returns, security_definer, config, grants) as (values
  ('upsert_messages(p_account_id uuid, p_messages jsonb)',
    'void', false, 'search_path=""', 'service_role=EXECUTE'),
  ('replace_folder_messages(p_account_id uuid, p_folder_id text, p_synced_from timestamp with time zone, p_messages jsonb)',
    'void', false, 'search_path=""', 'service_role=EXECUTE'),
  ('store_folder_tree(p_account_id uuid, p_old_link text, p_new_link text, p_root_folder_id text, p_folders jsonb)',
    'boolean', false, 'search_path=""', 'service_role=EXECUTE')
),
actual_functions as (
  select p.proname || '(' || pg_get_function_identity_arguments(p.oid) || ')' as signature,
         pg_get_function_result(p.oid) as returns, p.prosecdef as security_definer,
         array_to_string(p.proconfig, '; ') as config,
         (select string_agg(g.grantee || '=' || g.privs, '; ' order by g.grantee)
            from (select case when a.grantee = 0 then 'PUBLIC' else a.grantee::regrole::text end as grantee,
                         string_agg(a.privilege_type, ',' order by a.privilege_type) as privs
                    from aclexplode(coalesce(p.proacl, acldefault('f', p.proowner))) a
                   where a.grantee <> p.proowner
                   group by 1) g) as grants
    from pg_proc p
   where p.pronamespace = 'public'::regnamespace
     and p.prorettype <> 'event_trigger'::regtype
),
problems as (
  select 'column' as kind, coalesce(e.tbl, a.tbl) || '.' || coalesce(e.col, a.col) as name,
         'expected ' || coalesce(to_jsonb(e)::text, 'no such column')
           || ', found ' || coalesce(to_jsonb(a)::text, 'no such column') as problem
    from expected_columns e
    full join actual_columns a on a.tbl = e.tbl and a.col = e.col
   where (e.typ, e.not_null, e.coll, e.def) is distinct from (a.typ, a.not_null, a.coll, a.def)
  union all
  select 'constraint', coalesce(e.name, a.name),
         'expected ' || coalesce(to_jsonb(e)::text, 'no such constraint')
           || ', found ' || coalesce(to_jsonb(a)::text, 'no such constraint')
    from expected_constraints e
    full join actual_constraints a on a.tbl = e.tbl and a.name = e.name
   where (e.kind, e.cols, e.ref_tbl, e.ref_cols, e.on_delete, e.check_expr)
         is distinct from (a.kind, a.cols, a.ref_tbl, a.ref_cols, a.on_delete, a.check_expr)
  union all
  select 'index', coalesce(e.name, a.name),
         'expected ' || coalesce(e.def, 'no such index') || ', found ' || coalesce(a.def, 'no such index')
    from expected_indexes e
    full join actual_indexes a on a.name = e.name
   where e.def is distinct from a.def
  union all
  select 'table', coalesce(e.tbl, a.tbl),
         'expected ' || coalesce(to_jsonb(e)::text, 'no such table')
           || ', found ' || coalesce(to_jsonb(a)::text, 'no such table')
    from expected_tables e
    full join actual_tables a on a.tbl = e.tbl
   where (e.rls, e.policies, e.grants) is distinct from (a.rls, a.policies, a.grants)
  union all
  select 'function', coalesce(e.signature, a.signature),
         'expected ' || coalesce(to_jsonb(e)::text, 'no such function')
           || ', found ' || coalesce(to_jsonb(a)::text, 'no such function')
    from expected_functions e
    full join actual_functions a on a.signature = e.signature
   where (e.returns, e.security_definer, e.config, e.grants)
         is distinct from (a.returns, a.security_definer, a.config, a.grants)
  union all
  select 'privilege', r.role || ' on ' || c.relname, r.role || ' can ' || p.priv
    from pg_class c
    cross join (values ('anon'), ('authenticated')) as r(role)
    cross join (values ('SELECT'), ('INSERT'), ('UPDATE'), ('DELETE'), ('TRUNCATE'), ('REFERENCES'), ('TRIGGER')) as p(priv)
   where c.relnamespace = 'public'::regnamespace and c.relkind = 'r'
     and has_table_privilege(r.role, c.oid, p.priv)
  union all
  select 'privilege', r.role || ' on ' || f.proname, r.role || ' can EXECUTE'
    from pg_proc f
    cross join (values ('anon'), ('authenticated')) as r(role)
   where f.pronamespace = 'public'::regnamespace
     and f.prorettype <> 'event_trigger'::regtype
     and has_function_privilege(r.role, f.oid, 'EXECUTE')
  union all
  select 'trigger', rel.relname || '.' || tg.tgname, 'the contract allows no triggers (6.7)'
    from pg_trigger tg
    join pg_class rel on rel.oid = tg.tgrelid
   where rel.relnamespace = 'public'::regnamespace and not tg.tgisinternal
)
select kind, name, problem from problems order by kind, name, problem;
