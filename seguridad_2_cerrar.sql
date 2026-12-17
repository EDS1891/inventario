-- PASO 2. Ejecutar en Supabase > SQL Editor DESPUÉS de publicar la app nueva.
-- Cierra el acceso a deposito_state. No modifica ni elimina datos.
--
--   admin, admin-palacio    todo
--   receptor_reposiciones   ve y guarda todo, menos la lista de usuarios
--   receptor, solo-vista    solo ven (el receptor confirma sus entregas con una función)
--   sin iniciar sesión      nada
-- Nadie puede borrar filas desde la app.
--
-- Para volver atrás: alter table public.deposito_state disable row level security;
--   grant all on public.deposito_state to anon, authenticated;
begin;

do $$ declare p record; begin
  for p in select policyname from pg_policies where schemaname = 'public' and tablename = 'deposito_state' loop
    execute format('drop policy %I on public.deposito_state', p.policyname);
  end loop;
end $$;

alter table public.deposito_state enable row level security;
revoke all on public.deposito_state from anon, authenticated;
grant select, insert, update on public.deposito_state to authenticated;

create policy ind_ver on public.deposito_state for select to authenticated
  using ((select public.ind_rol()) is not null);
create policy ind_insertar on public.deposito_state for insert to authenticated
  with check ((select public.ind_rol()) in ('admin', 'admin-palacio')
    or (id in (1, 3, 4) and (select public.ind_rol()) = 'receptor_reposiciones'));
create policy ind_editar on public.deposito_state for update to authenticated
  using ((select public.ind_rol()) in ('admin', 'admin-palacio')
    or (id in (1, 3, 4) and (select public.ind_rol()) = 'receptor_reposiciones'))
  with check ((select public.ind_rol()) in ('admin', 'admin-palacio')
    or (id in (1, 3, 4) and (select public.ind_rol()) = 'receptor_reposiciones'));

-- Esta función saltea las reglas de la tabla: ahora controla el rol ella misma
create or replace function public.upsert_row3(p_articles jsonb, p_deliveries jsonb, p_movimientos jsonb, p_next_del integer)
returns void language plpgsql security definer set search_path = '' as $$
begin
  if coalesce(public.ind_rol(), '') not in ('admin', 'admin-palacio', 'receptor_reposiciones') then
    raise exception 'Sin permiso para guardar' using errcode = '42501';
  end if;
  set local statement_timeout = '120s';
  update public.deposito_state
  set articles = p_articles, deliveries = p_deliveries, movimientos = p_movimientos,
      next_del = p_next_del, updated_at = now()
  where id = 3;
end $$;
revoke all on function public.upsert_row3(jsonb, jsonb, jsonb, integer) from public, anon;
grant execute on function public.upsert_row3(jsonb, jsonb, jsonb, integer) to authenticated;

-- Versión vieja que la app ya no usa: queda guardada, pero nadie puede llamarla
do $$ begin
  if to_regprocedure('public.save_deposito_row3(jsonb,jsonb,jsonb,integer)') is not null then
    revoke all on function public.save_deposito_row3(jsonb, jsonb, jsonb, integer) from public, anon, authenticated;
  end if;
end $$;

commit;

-- Control: tienen que aparecer 3 reglas: ind_editar, ind_insertar, ind_ver
select policyname, cmd, roles::text from pg_policies
where schemaname = 'public' and tablename = 'deposito_state' order by 1;
