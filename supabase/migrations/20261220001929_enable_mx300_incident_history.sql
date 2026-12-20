-- Enable incident history for MX300. Existing records and grants unchanged.
begin;
alter table tms_incident_log.entry drop constraint entry_market_check,
  add constraint entry_market_check check (market in ('DO','JM','MX'));
create or replace function tms_incident_log.guard(p_market text) returns void
language plpgsql stable security definer set search_path='' as $$
begin
 if p_market is null or p_market not in ('DO','JM','MX') then
  raise exception using errcode='22023', message='País no válido.';
 end if;
 if p_market='MX' then
  perform tms_mx.guard('MX','routes','MX300',false);
  return;
 end if;
 if auth.uid() is null or not exists (
  select from public.tms_user_profiles p
  where p.auth_user_id=auth.uid() and p.activo is true and p.rol='Admin'
  and (p_market='DO' or exists(select from tms_jamaica.allowed_users j where j.auth_user_id=p.auth_user_id))
 ) then raise exception using errcode='42501',message='Sin acceso a la bitácora de este país.'; end if;
end $$;
create or replace function public.tms_incident_log_add(p_market text,p_id uuid,p_occurred_on date,p_description text,p_reference text,p_responsible text,p_status text) returns jsonb
language plpgsql volatile security definer set search_path='' as $$
declare v_row tms_incident_log.entry; v_author text;
begin
 perform tms_incident_log.guard(p_market);
 if p_market='MX' then
  perform tms_mx.guard('MX','routes','MX300',true);
 end if;
 if p_id is null or p_occurred_on not between date '2020-01-01' and date '2100-12-31' or p_occurred_on is null or
  coalesce(length(btrim(p_description)),0) not between 1 and 1500 or
  length(coalesce(btrim(p_reference),''))>150 or length(coalesce(btrim(p_responsible),''))>120 or
  p_status is null or p_status not in ('Pendiente','En proceso','Resuelta')
 then raise exception using errcode='22023',message='Completa los datos válidos de la incidencia.'; end if;
 select left(nullif(btrim(p.nombre),''),160) into v_author
 from public.tms_user_profiles p
 where p.auth_user_id=auth.uid() and p.activo is true and p.rol='Admin'
 order by nullif(btrim(p.nombre),'') nulls last
 limit 1;
 v_author := coalesce(v_author,'Cuenta ' || left(auth.uid()::text,8));
 insert into tms_incident_log.entry(id,market,occurred_on,description,reference,responsible,status,created_by_name,created_by)
 values(p_id,p_market,p_occurred_on,btrim(p_description),coalesce(btrim(p_reference),''),coalesce(btrim(p_responsible),''),p_status,v_author,auth.uid())
 on conflict(id) do nothing returning * into v_row;
 if not found then
  select * into v_row from tms_incident_log.entry where id=p_id and market=p_market and created_by=auth.uid();
  if not found or v_row.occurred_on<>p_occurred_on or v_row.description<>btrim(p_description) or
     v_row.reference<>coalesce(btrim(p_reference),'') or v_row.responsible<>coalesce(btrim(p_responsible),'') or v_row.status<>p_status
  then raise exception using errcode='22023',message='No se pudo verificar el guardado. Revisa el historial.'; end if;
 end if;
 return to_jsonb(v_row)-'created_by';
end $$;
commit;
