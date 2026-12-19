-- Candidate only. Additive operations journal; existing claims/calendar are untouched.
begin;
create schema tms_incident_log;
revoke all on schema tms_incident_log from public, anon, authenticated;
create table tms_incident_log.entry (
 id uuid primary key,
 market text not null check (market in ('DO','JM')),
 occurred_on date not null check (occurred_on between date '2020-01-01' and date '2100-12-31'),
 description text not null check (length(description) between 1 and 1500),
 reference text not null check (length(reference)<=150),
 responsible text not null check (length(responsible)<=120),
 status text not null check (status in ('Pendiente','En proceso','Resuelta')),
 created_at timestamptz not null default statement_timestamp(),
 created_by_name text not null check (length(created_by_name) between 1 and 160),
 created_by uuid not null
);
create index incident_log_market_date on tms_incident_log.entry(market,occurred_on desc,created_at desc,id);
alter table tms_incident_log.entry enable row level security;
revoke all on tms_incident_log.entry from public, anon, authenticated;
create function tms_incident_log.guard(p_market text) returns void
language plpgsql stable security definer set search_path='' as $$
begin
 if p_market is null or p_market not in ('DO','JM') then
  raise exception using errcode='22023', message='País no válido.';
 end if;
 if auth.uid() is null or not exists (
  select from public.tms_user_profiles p
  where p.auth_user_id=auth.uid() and p.activo is true and p.rol='Admin'
  and (p_market='DO' or exists(select from tms_jamaica.allowed_users j where j.auth_user_id=p.auth_user_id))
 ) then raise exception using errcode='42501',message='Sin acceso a la bitácora de este país.'; end if;
end $$;
revoke all on function tms_incident_log.guard(text) from public, anon, authenticated;
create function public.tms_incident_log_read(p_market text,p_from date,p_to date) returns jsonb
language plpgsql stable security definer set search_path='' as $$
declare v_rows jsonb;
begin
 perform tms_incident_log.guard(p_market);
 if p_from is null or p_to is null or p_from<date '2020-01-01' or p_to>date '2100-12-31' or p_to-p_from not between 0 and 365 then
   raise exception using errcode='22023',message='Selecciona un período válido de hasta un año.';
 end if;
 select coalesce(jsonb_agg(to_jsonb(e)-'created_by' order by e.occurred_on desc,e.created_at desc,e.id),'[]'::jsonb) into v_rows
 from (select * from tms_incident_log.entry where market=p_market and occurred_on between p_from and p_to order by occurred_on desc,created_at desc,id limit 5001) e;
 if jsonb_array_length(v_rows)>5000 then raise exception using errcode='54000',message='Hay más de 5000 casos; consulta por mes o semana.'; end if;
 return v_rows;
end $$;
create function public.tms_incident_log_add(p_market text,p_id uuid,p_occurred_on date,p_description text,p_reference text,p_responsible text,p_status text) returns jsonb
language plpgsql volatile security definer set search_path='' as $$
declare v_row tms_incident_log.entry; v_author text;
begin
 perform tms_incident_log.guard(p_market);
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
revoke all on function public.tms_incident_log_read(text,date,date) from public, anon, authenticated;
revoke all on function public.tms_incident_log_add(text,uuid,date,text,text,text,text) from public, anon, authenticated;
grant execute on function public.tms_incident_log_read(text,date,date) to authenticated;
grant execute on function public.tms_incident_log_add(text,uuid,date,text,text,text,text) to authenticated;
commit;
