-- Jamaica invoice and material records do not enter the legacy RD snapshot.
create table tms_jamaica.transit_state (
  id smallint primary key check(id=1),
  revision bigint not null default 0 check(revision>=0),
  rows jsonb not null default '[]'::jsonb check(jsonb_typeof(rows)='array')
);
insert into tms_jamaica.transit_state(id) values (1);
alter table tms_jamaica.transit_state enable row level security;
revoke all on tms_jamaica.transit_state from public, anon, authenticated;

create function public.tms_jm_transit_read() returns jsonb
language plpgsql stable security definer set search_path='' as $$
begin
 perform tms_jamaica.require_admin();
 return (select jsonb_build_object('revision',revision,'rows',rows) from tms_jamaica.transit_state where id=1);
end;
$$;

create function public.tms_jm_transit_save(p_expected_revision bigint,p_rows jsonb) returns jsonb
language plpgsql volatile security definer set search_path='' as $$
declare v_revision bigint;
begin
 perform tms_jamaica.require_admin();
 if p_rows is null or jsonb_typeof(p_rows) is distinct from 'array' then raise exception 'Lista de materiales inválida.'; end if;
 if jsonb_array_length(p_rows)>7000 or pg_column_size(p_rows)>5500000 then raise exception 'La lista de materiales excede el límite.'; end if;
 select revision into strict v_revision from tms_jamaica.transit_state where id=1 for update;
 if p_expected_revision is distinct from v_revision then raise exception using errcode='40001',message='Los materiales de Jamaica cambiaron.'; end if;
 if exists (
   select from jsonb_array_elements(p_rows) r where jsonb_typeof(r) is distinct from 'object'
     or r->>'pais' is distinct from 'JM'
     or coalesce(length(btrim(r->>'id')),0) not between 1 and 100
     or coalesce(length(btrim(r->>'factura')),0) not between 1 and 140
     or coalesce(length(btrim(r->>'codigoMaterial')),0) not between 1 and 100
     or jsonb_typeof(r->'cantidad') is distinct from 'number'
     or case when jsonb_typeof(r->'cantidad')='number' then (r->>'cantidad')::numeric<=0 or (r->>'cantidad')::numeric>1e10 else false end
 ) then raise exception 'Solo se guardan líneas válidas de factura de Jamaica.'; end if;
 if exists (select from jsonb_array_elements(p_rows) r group by r->>'id' having count(*)>1) then raise exception 'Hay identificadores duplicados.'; end if;
 update tms_jamaica.transit_state set revision=revision+1,rows=p_rows where id=1 returning revision into v_revision;
 return jsonb_build_object('revision',v_revision,'rows',p_rows);
end;
$$;
revoke all on function public.tms_jm_transit_read() from public, anon, authenticated;
revoke all on function public.tms_jm_transit_save(bigint,jsonb) from public, anon, authenticated;
grant execute on function public.tms_jm_transit_read() to authenticated;
grant execute on function public.tms_jm_transit_save(bigint,jsonb) to authenticated;
