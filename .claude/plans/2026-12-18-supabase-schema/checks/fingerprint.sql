-- Fingerprint of the schema in public: columns, constraints, indexes, rights, policies,
-- triggers and functions. Read-only. Two runs give the same value when nothing changed.
select md5((
jsonb_build_object(
  'columns', (
    select jsonb_agg(jsonb_build_object(
             'table', c.relname, 'pos', a.attnum, 'column', a.attname,
             'type', format_type(a.atttypid, a.atttypmod), 'not_null', a.attnotnull,
             'default', pg_get_expr(d.adbin, d.adrelid),
             'collation', (select co.collname from pg_collation co
                            where co.oid = a.attcollation and a.attcollation <> t.typcollation))
           order by c.relname, a.attnum)
      from pg_attribute a
      join pg_class c on c.oid = a.attrelid
      join pg_type t on t.oid = a.atttypid
      left join pg_attrdef d on d.adrelid = a.attrelid and d.adnum = a.attnum
     where c.relnamespace = 'public'::regnamespace and c.relkind = 'r'
       and a.attnum > 0 and not a.attisdropped),
  'constraints', (
    select jsonb_agg(jsonb_build_object(
             'table', rel.relname, 'name', con.conname, 'def', pg_get_constraintdef(con.oid))
           order by rel.relname, con.conname)
      from pg_constraint con
      join pg_class rel on rel.oid = con.conrelid
     where rel.relnamespace = 'public'::regnamespace),
  'indexes', (
    select jsonb_agg(indexdef order by indexname)
      from pg_indexes where schemaname = 'public'),
  'tables', (
    select jsonb_agg(jsonb_build_object(
             'table', relname, 'rls', relrowsecurity, 'force_rls', relforcerowsecurity,
             'owner', relowner::regrole::text, 'acl', relacl::text)
           order by relname)
      from pg_class
     where relnamespace = 'public'::regnamespace and relkind = 'r'),
  'policies', (select count(*) from pg_policy p join pg_class c on c.oid = p.polrelid
                where c.relnamespace = 'public'::regnamespace),
  'triggers', (select count(*) from pg_trigger tg join pg_class rel on rel.oid = tg.tgrelid
                where rel.relnamespace = 'public'::regnamespace and not tg.tgisinternal),
  'functions', (
    select jsonb_agg(jsonb_build_object(
             'signature', p.oid::regprocedure::text, 'returns', pg_get_function_result(p.oid),
             'language', l.lanname, 'security_definer', p.prosecdef, 'config', p.proconfig,
             'owner', p.proowner::regrole::text, 'acl', p.proacl::text,
             'body_md5', md5(p.prosrc))
           order by p.proname)
      from pg_proc p
      join pg_language l on l.oid = p.prolang
     where p.pronamespace = 'public'::regnamespace)
)
)::text) as catalog_md5;
