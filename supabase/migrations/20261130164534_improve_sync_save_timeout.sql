-- Only this version-checked transactional save gets extra time. PostgREST
-- hoists the function setting before the request so large snapshots can finish.
-- Permissions, revision conflict handling and all data remain unchanged.
begin;
alter function public.tms_save_snapshot(bigint,jsonb) set statement_timeout = '45s';
notify pgrst, 'reload schema';
commit;
