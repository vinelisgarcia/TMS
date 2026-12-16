-- Importaciones Jamaica is detached from RD and the shared application snapshot.
-- Requires the Jamaica dispatch migration; reuse its restricted administrator gate.
create table tms_jamaica.import_state (
    id smallint primary key check (id = 1),
    revision bigint not null default 0 check (revision >= 0)
);
insert into tms_jamaica.import_state(id) values (1);

create table tms_jamaica.import_shipments (
    id uuid primary key default pg_catalog.gen_random_uuid(),
    ref text not null check (length(ref) <= 80),
    bl text not null check (length(bl) <= 80),
    ref_key text generated always as (upper(btrim(ref))) stored,
    bl_key text generated always as (upper(btrim(bl))) stored,
    origin text not null check (length(origin) <= 140),
    destination text not null check (length(destination) <= 140),
    etd date check (etd between date '2020-01-01' and date '2100-12-31'),
    eta date check (eta between date '2020-01-01' and date '2100-12-31'),
    customs text not null check (customs in ('pendiente','en_aduana','liberado')),
    received date check (received between date '2020-01-01' and date '2100-12-31'),
    notes text not null check (length(notes) <= 1500),
    check (ref_key <> '' or bl_key <> ''),
    check (etd is null or eta is null or etd <= eta),
    check (etd is null or received is null or etd <= received),
    unique (ref_key, bl_key)
);

alter table tms_jamaica.import_state enable row level security;
alter table tms_jamaica.import_shipments enable row level security;
revoke all on tms_jamaica.import_state, tms_jamaica.import_shipments from public, anon, authenticated;

create function public.tms_jm_imports_read() returns jsonb
language plpgsql stable security definer set search_path = ''
as $$
begin
    perform tms_jamaica.require_admin();
    return (select jsonb_build_object(
      'revision', s.revision, 'rows', coalesce((
        select jsonb_agg(jsonb_build_object(
          'id', i.id, 'country', 'JM', 'ref', i.ref, 'bl', i.bl,
          'origin', i.origin, 'destination', i.destination,
          'etd', coalesce(to_char(i.etd,'YYYY-MM-DD'),''),
          'eta', coalesce(to_char(i.eta,'YYYY-MM-DD'),''),
          'customs', i.customs,
          'received', coalesce(to_char(i.received,'YYYY-MM-DD'),''),
          'notes', i.notes
        ) order by i.eta nulls last, i.ref_key, i.bl_key)
        from tms_jamaica.import_shipments i
      ), '[]'::jsonb)
    ) from tms_jamaica.import_state s where s.id = 1);
end;
$$;

-- Existing rows may be explicitly edited with their read ID. Without an ID, only
-- the complete normalized [ref, bl] key matches; an omitted row is never deleted.
-- RPC accepts all ten named fields as strings, plus an optional existing ID.
create function public.tms_jm_imports_save(p_expected_revision bigint,p_rows jsonb) returns jsonb
language plpgsql volatile security definer set search_path = ''
as $$
declare
    v_revision bigint;
    v_seen uuid[] := array[]::uuid[];
    v_row jsonb;
    v_key text;
    v_date text;
    v_id uuid;
    v_ref text;
    v_bl text;
    v_origin text;
    v_destination text;
    v_notes text;
    v_etd date;
    v_eta date;
    v_received date;
    v_customs text;
    v_required constant text[] := array['country','ref','bl','origin','destination','etd','eta','customs','received','notes'];
begin
    perform tms_jamaica.require_admin();
    if jsonb_typeof(p_rows) is distinct from 'array' then
        raise exception using errcode='22023', message='La carga de embarques Jamaica debe ser una lista.';
    end if;
    if jsonb_array_length(p_rows) not between 1 and 250 or octet_length(p_rows::text) > 1000000 then
        raise exception using errcode='22023', message='La carga de Jamaica debe contener entre 1 y 250 embarques y no superar 1 MB.';
    end if;

    select revision into strict v_revision from tms_jamaica.import_state where id = 1 for update;
    if p_expected_revision is distinct from v_revision then
        raise exception using errcode='40001', message='Importaciones Jamaica cambió. Actualiza antes de guardar.';
    end if;

    for v_row in select value from jsonb_array_elements(p_rows)
    loop
        if jsonb_typeof(v_row) is distinct from 'object' then
            raise exception using errcode='22023', message='Cada embarque debe enviarse como un objeto.';
        end if;
        if not (v_row ?& v_required) or
           exists (select 1 from jsonb_object_keys(v_row) as k(key)
                   where k.key <> 'id' and not (k.key = any(v_required))) then
            raise exception using errcode='22023', message='Los campos del embarque Jamaica no coinciden con el formato requerido.';
        end if;
        foreach v_key in array v_required loop
            if jsonb_typeof(v_row -> v_key) is distinct from 'string' then
                raise exception using errcode='22023', message=format('El campo %s debe ser texto.', v_key);
            end if;
        end loop;
        if v_row ->> 'country' is distinct from 'JM' then
            raise exception using errcode='22023', message='Solo se guardan embarques con país de destino JM.';
        end if;

        v_ref := btrim(v_row ->> 'ref', E' \t\r\n');
        v_bl := btrim(v_row ->> 'bl', E' \t\r\n');
        v_origin := btrim(v_row ->> 'origin', E' \t\r\n');
        v_destination := btrim(v_row ->> 'destination', E' \t\r\n');
        v_notes := btrim(v_row ->> 'notes', E' \t\r\n');
        v_customs := v_row ->> 'customs';
        if (v_ref = '' and v_bl = '') or length(v_ref)>80 or length(v_bl)>80 or
           v_ref ~ '[[:cntrl:]]' or v_bl ~ '[[:cntrl:]]' or
           length(v_origin)>140 or length(v_destination)>140 or length(v_notes)>1500 then
            raise exception using errcode='22023', message='Revisa los campos: se requiere Referencia o BL y hay límites de longitud.';
        end if;
        if v_customs not in ('pendiente','en_aduana','liberado') then
            raise exception using errcode='22023', message='Estado de aduana Jamaica inválido.';
        end if;
        foreach v_key in array array['etd','eta','received'] loop
            v_date := v_row ->> v_key;
            if v_date <> '' and v_date !~ '^[0-9]{4}-[0-9]{2}-[0-9]{2}$' then
                raise exception using errcode='22023', message=format('%s debe tener formato AAAA-MM-DD o estar vacío.', v_key);
            end if;
        end loop;
        v_etd := nullif(v_row ->> 'etd','')::date;
        v_eta := nullif(v_row ->> 'eta','')::date;
        v_received := nullif(v_row ->> 'received','')::date;
        if exists (select 1 from unnest(array[v_etd,v_eta,v_received]) as d(day)
                   where d.day < date '2020-01-01' or d.day > date '2100-12-31') or
           v_eta < v_etd or v_received < v_etd then
            raise exception using errcode='22023', message='Revisa el rango de fechas: la ETA y la recepción no pueden preceder la salida.';
        end if;

        if v_row ? 'id' then
            if jsonb_typeof(v_row -> 'id') is distinct from 'string' or
               (v_row ->> 'id') !~ '^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$' then
                raise exception using errcode='22023', message='Identificador de embarque Jamaica inválido.';
            end if;
            v_id := (v_row ->> 'id')::uuid;
            update tms_jamaica.import_shipments
              set ref=v_ref, bl=v_bl, origin=v_origin, destination=v_destination,
                  etd=v_etd, eta=v_eta, customs=v_customs, received=v_received, notes=v_notes
             where id=v_id;
            if not found then
                raise exception using errcode='22023', message='El embarque Jamaica que intentas editar no existe.';
            end if;
        else
            insert into tms_jamaica.import_shipments(ref,bl,origin,destination,etd,eta,customs,received,notes)
            values (v_ref,v_bl,v_origin,v_destination,v_etd,v_eta,v_customs,v_received,v_notes)
            on conflict (ref_key,bl_key) do update set
              ref=excluded.ref,bl=excluded.bl,origin=excluded.origin,destination=excluded.destination,
              etd=excluded.etd,eta=excluded.eta,customs=excluded.customs,received=excluded.received,notes=excluded.notes
            returning id into v_id;
        end if;
        if v_id = any(v_seen) then
            raise exception using errcode='22023', message='La carga contiene un embarque Jamaica duplicado.';
        end if;
        v_seen := array_append(v_seen,v_id);
    end loop;

    if (select count(*) from tms_jamaica.import_shipments) > 2000 then
        raise exception using errcode='22023', message='Importaciones Jamaica alcanzó el límite de 2.000 embarques.';
    end if;
    update tms_jamaica.import_state set revision=revision+1 where id=1 returning revision into v_revision;
    return jsonb_build_object('revision',v_revision);
exception
    when unique_violation then
        raise exception using errcode='23505', message='La combinación Referencia y BL ya existe en Jamaica.';
    when invalid_datetime_format or datetime_field_overflow then
        raise exception using errcode='22023', message='Un embarque contiene una fecha calendario inválida.';
end;
$$;

revoke all on function public.tms_jm_imports_read() from public, anon, authenticated;
revoke all on function public.tms_jm_imports_save(bigint,jsonb) from public, anon, authenticated;
grant execute on function public.tms_jm_imports_read() to authenticated;
grant execute on function public.tms_jm_imports_save(bigint,jsonb) to authenticated;
