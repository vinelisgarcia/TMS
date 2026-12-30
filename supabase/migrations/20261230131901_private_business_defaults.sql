create schema if not exists tms_private_config;
revoke all on schema tms_private_config from public, anon, authenticated, service_role;
create table if not exists tms_private_config.business_defaults(
  id boolean primary key default true check(id),
  payload jsonb not null check(jsonb_typeof(payload)='object'),
  updated_at timestamptz not null default now()
);
alter table tms_private_config.business_defaults enable row level security;
revoke all on all tables in schema tms_private_config from public, anon, authenticated, service_role;
create or replace function public.tms_business_defaults_read()
returns jsonb language plpgsql stable security definer set search_path='' set statement_timeout='10s' as $$
declare
  v_role text;
  v_p jsonb;
  v_payload jsonb;
  v_allowed boolean;
begin
  if auth.uid() is null then
    raise exception using errcode='42501',message='Sesión requerida.';
  end if;
  select p.rol into v_role from public.tms_user_profiles p where p.activo and p.auth_user_id=auth.uid();
  if v_role is null then
    raise exception using errcode='42501',message='Perfil activo requerido.';
  end if;
  select s.valor->v_role into v_p from public.tms_settings s where s.clave='role_permissions';
  -- Existing UI permits cost read only for Admin and the roles with cost dashboards/reports.
  v_allowed:=v_role='Admin' or (v_role in ('Solo lectura','Almacén') and
    (coalesce(v_p#>>'{dashboard,ver}','true')='true' or coalesce(v_p#>>'{reportes,ver}','true')='true'));
  if not v_allowed then return null; end if;
  select d.payload into v_payload from tms_private_config.business_defaults d where d.id;
  if v_payload is null then raise exception using errcode='55000',message='Tarifas no configuradas.'; end if;
  if v_role<>'Admin' then v_payload:=v_payload-'reminders';end if;
  return v_payload;
end $$;
revoke all on function public.tms_business_defaults_read() from public,anon,authenticated,service_role;
grant execute on function public.tms_business_defaults_read() to authenticated;
