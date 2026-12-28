create or replace function public.tms_inventory_append_manual_comment(
 p_expected_revision bigint,p_code text,p_note text,p_id uuid,p_at timestamptz
) returns jsonb
language plpgsql security definer
set search_path = ''
set statement_timeout = '45s'
as $$
declare
 v_revision bigint;
 v_existing jsonb;
 v_comments jsonb;
 v_manual jsonb;
 v_entries jsonb;
 v_prior jsonb;
 v_actor text;
 v_prev text := coalesce(current_setting('tms.inventory_write',true),'');
 v_manual_prev text:=coalesce(current_setting('tms.inventory_manual_comment_write',true),'');
begin
 if auth.uid() is null or not (public.tms_inventory_allowed('ver') and public.tms_inventory_allowed('editar')) then
  raise exception using errcode='42501',message='Tu perfil no permite añadir comentarios.';
 end if;
 v_actor := auth.jwt()->>'email';
 if nullif(v_actor,'') is null or p_expected_revision is null or p_expected_revision<0
   or nullif(btrim(p_code),'') is null or p_code<>btrim(p_code) or char_length(p_code)>120
   or nullif(btrim(p_note),'') is null or char_length(p_note)>2000 or p_id is null or p_at is null
 then raise exception using errcode='22023',message='El comentario no es válido.'; end if;
 select revision into v_revision from public.tms_inventory_sync_state where id for update;
 if v_revision is distinct from p_expected_revision then
  raise exception using errcode='40001',message='Otra sesión actualizó el inventario. Conserva el comentario y actualiza la versión compartida.';
 end if;
 select payload into v_existing from public.tms_inventory_state where id;
 if not found then raise exception using errcode='23503',message='Falta el inventario compartido.'; end if;
 v_comments:=coalesce(v_existing->'articleComments','{"version":1,"byCode":{},"imports":[]}'::jsonb);
 if v_comments->'version' is distinct from '1'::jsonb then
  raise exception using errcode='22023',message='Versión de comentarios no admitida.';
 end if;
 v_manual:=coalesce(v_comments->'manualByCode','{}'::jsonb);
 v_entries:=coalesce(v_manual->p_code,'[]'::jsonb);
 if not (exists (select 1 from jsonb_array_elements(coalesce(v_existing#>'{sources,ct,materials}','[]'::jsonb)) x where x->>'code'=p_code)
  or exists (select 1 from jsonb_array_elements(coalesce(v_existing#>'{sources,ad,materials}','[]'::jsonb)) x where x->>'code'=p_code)
  or coalesce(v_existing#>'{counting,catalog}','{}'::jsonb)?p_code
  or coalesce(v_comments->'byCode','{}'::jsonb)?p_code or v_manual?p_code)
 then raise exception using errcode='22023',message='La referencia no está registrada.'; end if;
 select x into v_prior from jsonb_array_elements(v_entries) x where x->>'id'=p_id::text limit 1;
 if found then
  if v_prior->>'text'=p_note and v_prior->>'by'=v_actor then
   return jsonb_build_object('revision',v_revision,'changed',false);
  end if;
  raise exception using errcode='22023',message='El comentario ya existe con otros datos.';
 end if;
 -- Append only to the existing private JSON revision; existing audit/guard
 -- triggers, historical notes, other materials and inventory quantities remain.
 v_entries:=v_entries||jsonb_build_array(jsonb_build_object('id',p_id::text,'code',p_code,'text',p_note,'by',v_actor,'authorId',auth.uid()::text,
  'at',to_char(p_at at time zone 'UTC','YYYY-MM-DD"T"HH24:MI:SS.MS"Z"')));
 v_comments:=jsonb_set(v_comments,'{manualByCode}',jsonb_set(v_manual,array[p_code],v_entries,true),true);
 perform set_config('tms.inventory_write','on',true);
 perform set_config('tms.inventory_manual_comment_write','on',true);
 update public.tms_inventory_state set payload=jsonb_set(v_existing,'{articleComments}',v_comments,true) where id;
 update public.tms_inventory_sync_state set revision=revision+1,updated_at=clock_timestamp() where id returning revision into v_revision;
 perform set_config('tms.inventory_manual_comment_write',v_manual_prev,true);
 perform set_config('tms.inventory_write',v_prev,true);
 return jsonb_build_object('revision',v_revision,'changed',true);
end;
$$;
revoke all on function public.tms_inventory_append_manual_comment(bigint,text,text,uuid,timestamptz) from public,anon,authenticated,service_role;
grant execute on function public.tms_inventory_append_manual_comment(bigint,text,text,uuid,timestamptz) to authenticated;

-- Protect manual notes from stale or unrelated whole-inventory saves. Normal
-- inventory changes and historical imports remain on the existing path.
create or replace function public.tms_inventory_guard_manual_comments()
returns trigger language plpgsql set search_path='' as $$
begin
 if coalesce(old.payload#>'{articleComments,manualByCode}','{}'::jsonb)
    is distinct from coalesce(new.payload#>'{articleComments,manualByCode}','{}'::jsonb)
    and coalesce(current_setting('tms.inventory_manual_comment_write',true),'')<>'on'
 then
  raise exception using errcode='42501',message='Actualiza el TMS para guardar comentarios manuales sin modificar otros apuntes.';
 end if;
 return new;
end;
$$;
revoke all on function public.tms_inventory_guard_manual_comments() from public,anon,authenticated,service_role;
create trigger tms_inventory_guard_manual_comments before update on public.tms_inventory_state
 for each row execute function public.tms_inventory_guard_manual_comments();

create or replace function public.tms_inventory_manage_manual_comment(
 p_expected_revision bigint,p_code text,p_id uuid,p_action text,p_note text,p_action_id uuid,p_at timestamptz
) returns jsonb
language plpgsql security definer
set search_path = ''
set statement_timeout = '45s'
as $$
declare
 v_revision bigint;v_existing jsonb;v_comments jsonb;v_entries jsonb;v_entry jsonb;v_pos integer;
 v_actor text;v_current jsonb;
 v_prev text:=coalesce(current_setting('tms.inventory_write',true),'');
 v_manual_prev text:=coalesce(current_setting('tms.inventory_manual_comment_write',true),'');
begin
 if auth.uid() is null or not (public.tms_inventory_allowed('ver') and public.tms_inventory_allowed('editar')) then
  raise exception using errcode='42501',message='Tu perfil no permite modificar comentarios.';
 end if;
 v_actor:=auth.jwt()->>'email';
 if nullif(v_actor,'') is null or p_id is null or p_action_id is null or p_at is null or p_expected_revision is null
  or nullif(btrim(p_code),'') is null or char_length(p_code)>120 or p_action is null or p_action not in ('edit','delete')
  or (p_action='edit' and (nullif(btrim(p_note),'') is null or char_length(p_note)>2000))
 then raise exception using errcode='22023',message='El comentario no es válido.'; end if;
 select revision into v_revision from public.tms_inventory_sync_state where id for update;
 if v_revision is distinct from p_expected_revision then
  raise exception using errcode='40001',message='Otra sesión actualizó el inventario. Conserva el comentario antes de continuar.';
 end if;
 select payload into v_existing from public.tms_inventory_state where id;
 if not found then raise exception using errcode='23503',message='Falta el inventario compartido.'; end if;
 v_comments:=v_existing->'articleComments';
 v_entries:=v_comments#>array['manualByCode',p_code];
 select value,(ord-1)::integer into v_entry,v_pos from jsonb_array_elements(coalesce(v_entries,'[]'::jsonb)) with ordinality as x(value,ord) where value->>'id'=p_id::text;
 if not found or (case when v_entry?'authorId' then v_entry->>'authorId' is distinct from auth.uid()::text else v_entry->>'by' is distinct from v_actor end) then
  raise exception using errcode='42501',message='Solo puedes modificar tus propios comentarios.';
 end if;
 if v_entry->>'lastActionId'=p_action_id::text then
  return jsonb_build_object('revision',v_revision,'changed',false);
 end if;
 if v_entry?'deletedAt' then raise exception using errcode='22023',message='El comentario fue eliminado.'; end if;
 if p_action='edit' then
  v_current:=jsonb_build_object('text',v_entry->'text','at',coalesce(v_entry->'updatedAt',v_entry->'at'));
  v_entry:=v_entry||jsonb_build_object('history',coalesce(v_entry->'history','[]'::jsonb)||jsonb_build_array(v_current),
   'text',p_note,'updatedAt',to_char(p_at at time zone 'UTC','YYYY-MM-DD"T"HH24:MI:SS.MS"Z"'));
 else
  v_entry:=v_entry||jsonb_build_object('deletedAt',to_char(p_at at time zone 'UTC','YYYY-MM-DD"T"HH24:MI:SS.MS"Z"'));
 end if;
 v_entry:=v_entry||jsonb_build_object('lastActionId',p_action_id::text);
 v_entries:=jsonb_set(v_entries,array[v_pos::text],v_entry,false);
 v_comments:=jsonb_set(v_comments,array['manualByCode',p_code],v_entries,false);
 perform set_config('tms.inventory_write','on',true);
 perform set_config('tms.inventory_manual_comment_write','on',true);
 update public.tms_inventory_state set payload=jsonb_set(v_existing,'{articleComments}',v_comments,false) where id;
 update public.tms_inventory_sync_state set revision=revision+1,updated_at=clock_timestamp() where id returning revision into v_revision;
 perform set_config('tms.inventory_manual_comment_write',v_manual_prev,true);
 perform set_config('tms.inventory_write',v_prev,true);
 return jsonb_build_object('revision',v_revision,'changed',true);
end;
$$;
revoke all on function public.tms_inventory_manage_manual_comment(bigint,text,uuid,text,text,uuid,timestamptz) from public,anon,authenticated,service_role;
grant execute on function public.tms_inventory_manage_manual_comment(bigint,text,uuid,text,text,uuid,timestamptz) to authenticated;
