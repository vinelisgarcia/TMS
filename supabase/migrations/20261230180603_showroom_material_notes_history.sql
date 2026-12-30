-- Showroom notes are independent of imported inventory snapshots. No existing
-- operational records are migrated or modified, and no role is broadened.
create schema tms_showroom_notes;
revoke all on schema tms_showroom_notes from public, anon, authenticated, service_role;

create table tms_showroom_notes.notes (
 id uuid primary key,
 code text not null check (code = btrim(code) and char_length(code) between 1 and 120),
 note text not null check (char_length(btrim(note)) between 1 and 2000),
 author_id uuid not null,
 author_email text not null,
 created_at timestamptz not null default clock_timestamp(),
 updated_at timestamptz,
 deleted_at timestamptz,
 revision bigint not null default 1 check (revision >= 1),
 history jsonb not null default '[]'::jsonb check (jsonb_typeof(history) = 'array')
);
create index showroom_notes_material on tms_showroom_notes.notes (code, created_at desc) where deleted_at is null;
alter table tms_showroom_notes.notes enable row level security;
revoke all on table tms_showroom_notes.notes from public, anon, authenticated, service_role;

-- Replay exact action UUIDs safely even after a network failure or a later edit.
create table tms_showroom_notes.actions (
 id uuid primary key,
 note_id uuid not null references tms_showroom_notes.notes(id),
 actor_id uuid not null,
 code text not null,
 operation text not null check (operation in ('append','edit','delete')),
 expected_revision bigint not null,
 input_note text,
 result_revision bigint not null,
 at timestamptz not null default clock_timestamp()
);
alter table tms_showroom_notes.actions enable row level security;
revoke all on table tms_showroom_notes.actions from public, anon, authenticated, service_role;

create function public.tms_showroom_notes_read(p_code text)
returns jsonb language plpgsql stable security definer set search_path='' as $$
begin
 if auth.uid() is null or not public.tms_showroom_allowed('ver') then
  raise exception using errcode='42501',message='Tu perfil no puede consultar las notas del showroom.';
 end if;
 if p_code is null or p_code<>btrim(p_code) or char_length(p_code) not between 1 and 120 then
  raise exception using errcode='22023',message='Referencia no válida.';
 end if;
 return coalesce((select jsonb_agg(jsonb_build_object(
  'id',n.id,'code',n.code,'text',n.note,'authorId',n.author_id,'by',n.author_email,
  'at',n.created_at,'updatedAt',n.updated_at,'revision',n.revision,'history',n.history
 ) order by n.created_at desc,n.id)
 from tms_showroom_notes.notes n where n.code=p_code and n.deleted_at is null),'[]'::jsonb);
end;
$$;
revoke all on function public.tms_showroom_notes_read(text) from public,anon,authenticated,service_role;
grant execute on function public.tms_showroom_notes_read(text) to authenticated;

create function public.tms_showroom_note_write(
 p_code text,p_id uuid,p_action_id uuid,p_action text,p_expected_revision bigint,p_note text
) returns jsonb language plpgsql security definer set search_path='' set statement_timeout='15s' as $$
declare
 v_actor uuid:=auth.uid(); v_email text:=auth.jwt()->>'email';
 v_prior tms_showroom_notes.actions%rowtype; v_note tms_showroom_notes.notes%rowtype;
 v_text text:=case when p_action='delete' then null else btrim(p_note) end;
 v_at timestamptz:=clock_timestamp(); v_revision bigint;
begin
 if v_actor is null or nullif(v_email,'') is null or not(public.tms_showroom_allowed('ver') and public.tms_showroom_allowed('editar')) then
  raise exception using errcode='42501',message='Tu perfil no puede modificar notas del showroom.';
 end if;
 if p_code is null or p_code<>btrim(p_code) or char_length(p_code) not between 1 and 120 or p_id is null or p_action_id is null
  or p_action is null or p_action not in ('append','edit','delete') or p_expected_revision is null
  or (p_action='append' and p_expected_revision<>0) or (p_action<>'append' and p_expected_revision<1)
  or (p_action<>'delete' and (v_text is null or char_length(v_text) not between 1 and 2000))
 then raise exception using errcode='22023',message='La nota no es válida.'; end if;
 -- Serialise retries of a single action independently of inventory snapshots.
 perform pg_catalog.pg_advisory_xact_lock(pg_catalog.hashtextextended(p_action_id::text,0));
 select * into v_prior from tms_showroom_notes.actions a where a.id=p_action_id;
 if found then
  if v_prior.actor_id is distinct from v_actor or v_prior.code is distinct from p_code
   or v_prior.note_id is distinct from p_id or v_prior.operation is distinct from p_action
   or v_prior.expected_revision is distinct from p_expected_revision or v_prior.input_note is distinct from v_text
  then raise exception using errcode='22023',message='La solicitud ya existe con otros datos.'; end if;
  return jsonb_build_object('id',p_id,'revision',v_prior.result_revision,'changed',false);
 end if;
 if p_action='append' then
  -- Only exact codes already present in Showroom, or with existing Showroom
  -- history from an earlier inventory, can receive a note.
  if not exists (select 1 from public.tms_showroom_state s,
   lateral jsonb_array_elements(coalesce(s.payload#>'{sources,ct,materials}','[]'::jsonb)||coalesce(s.payload#>'{sources,ad,materials}','[]'::jsonb)) m where s.id and m->>'code'=p_code)
   and not exists (select 1 from tms_showroom_notes.notes n where n.code=p_code)
  then raise exception using errcode='22023',message='La referencia no está registrada en el showroom.';end if;
  insert into tms_showroom_notes.notes(id,code,note,author_id,author_email,created_at)
  values(p_id,p_code,v_text,v_actor,v_email,v_at) on conflict do nothing returning revision into v_revision;
  if not found then raise exception using errcode='22023',message='La nota ya existe con otros datos.';end if;
 else
  select * into v_note from tms_showroom_notes.notes n where n.id=p_id and n.code=p_code for update;
  if not found or v_note.author_id is distinct from v_actor then
   raise exception using errcode='42501',message='Solo puedes modificar tus propias notas.';
  end if;
  if v_note.revision is distinct from p_expected_revision or v_note.deleted_at is not null then
   raise exception using errcode='40001',message='Esta nota cambió en otra sesión. Conserva tu texto y revisa su versión actual.';
  end if;
  if p_action='edit' then
   update tms_showroom_notes.notes n set note=v_text,updated_at=v_at,revision=n.revision+1,
    history=n.history||jsonb_build_array(jsonb_build_object('text',v_note.note,'at',coalesce(v_note.updated_at,v_note.created_at),'revision',v_note.revision))
   where n.id=p_id returning n.revision into v_revision;
  else
   update tms_showroom_notes.notes n set deleted_at=v_at,revision=n.revision+1 where n.id=p_id returning n.revision into v_revision;
  end if;
 end if;
 insert into tms_showroom_notes.actions(id,note_id,actor_id,code,operation,expected_revision,input_note,result_revision,at)
 values(p_action_id,p_id,v_actor,p_code,p_action,p_expected_revision,v_text,v_revision,v_at);
 return jsonb_build_object('id',p_id,'revision',v_revision,'changed',true);
end;
$$;
revoke all on function public.tms_showroom_note_write(text,uuid,uuid,text,bigint,text) from public,anon,authenticated,service_role;
grant execute on function public.tms_showroom_note_write(text,uuid,uuid,text,bigint,text) to authenticated;
