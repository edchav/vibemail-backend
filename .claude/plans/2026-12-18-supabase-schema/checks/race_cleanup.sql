-- Race check, last step: remove the throwaway account. Everything it owns goes with it.
delete from public.accounts where id = '00000000-0000-4000-8000-0000000000a1';
select (select count(*) from public.accounts where id = '00000000-0000-4000-8000-0000000000a1')
     + (select count(*) from public.folders where account_id = '00000000-0000-4000-8000-0000000000a1')
     + (select count(*) from public.messages where account_id = '00000000-0000-4000-8000-0000000000a1')
     + (select count(*) from public.sync_states where account_id = '00000000-0000-4000-8000-0000000000a1') as rows_left;
