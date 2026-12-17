-- PASO 1. Ejecutar en Supabase > SQL Editor ANTES de publicar la app nueva.
-- Solo agrega funciones y una tabla chica: no cambia permisos ni datos, la app actual sigue igual.
begin;

-- Usuario de la app (fila 2 de deposito_state) que corresponde a la sesión iniciada.
create or replace function public.ind_username() returns text
language sql stable set search_path = '' as $$
  select case lower(auth.jwt() ->> 'email')
    when 'compras@deposito.internal' then 'compras'
    else lower(auth.jwt() ->> 'email') end
$$;

-- Rol del usuario; null si no es usuario de indumentaria o está pendiente.
create or replace function public.ind_rol() returns text
language sql stable security definer set search_path = '' as $$
  select u ->> 'role'
  from public.deposito_state s, jsonb_array_elements(s.deliveries) u
  where s.id = 2 and lower(u ->> 'username') = public.ind_username()
    and coalesce(u ->> 'status', 'aprobado') = 'aprobado'
  limit 1
$$;

-- Quién ya fue agregado a la lista por registrarse. Si después un admin lo elimina,
-- no se vuelve a agregar solo. Nadie accede a esta tabla desde la app.
create table if not exists public.ind_registrados (
  user_id uuid primary key, creado timestamptz not null default now());
alter table public.ind_registrados enable row level security;
revoke all on public.ind_registrados from anon, authenticated;

-- Se llama al iniciar sesión. Devuelve el usuario; si se registró desde la app y es su
-- primer ingreso, lo agrega a la lista, siempre como receptor.
create or replace function public.ind_ingresar() returns jsonb
language plpgsql security definer set search_path = '' as $$
declare
  yo text := public.ind_username();
  lista jsonb; u jsonb; m jsonb;
begin
  if yo is null then return null; end if;
  select deliveries into lista from public.deposito_state where id = 2 for update;
  select x into u from jsonb_array_elements(lista) x where lower(x ->> 'username') = yo limit 1;
  if u is not null then return u - 'password'; end if;

  select raw_user_meta_data into m from auth.users
  where id = auth.uid() and email_confirmed_at is not null;
  if m is null or m ->> 'app' is distinct from 'indumentaria' then return null; end if;

  insert into public.ind_registrados(user_id) values (auth.uid()) on conflict do nothing;
  if not found then return null; end if; -- ya estuvo en la lista y un admin lo eliminó

  u := jsonb_build_object(
    'username', yo, 'email', yo, 'role', 'receptor', 'status', 'aprobado',
    'displayName', left(coalesce(nullif(trim(m ->> 'displayName'), ''), yo), 100),
    'telefono', left(coalesce(m ->> 'telefono', ''), 50),
    'cargo', left(coalesce(m ->> 'cargo', ''), 100),
    'categoria', left(coalesce(m ->> 'categoria', ''), 100),
    'division', left(coalesce(m ->> 'division', ''), 100));
  update public.deposito_state set deliveries = lista || jsonb_build_array(u) where id = 2;
  return u || '{"nuevo": true}'::jsonb; -- para que la app avise al administrador
end $$;

-- El receptor acepta o rechaza una entrega pendiente dirigida a él. Es lo único que
-- puede modificar. Al rechazar, el stock vuelve al depósito.
create or replace function public.ind_confirmar_entrega(p_id bigint, p_aceptar boolean, p_motivo text default '')
returns timestamptz
language plpgsql security definer set search_path = '' as $$
declare
  arts jsonb; dels jsonb; d jsonb; l jsonb; a jsonb;
  di int; ai int; si int; nuevo_id bigint; momento timestamptz := clock_timestamp();
begin
  if public.ind_rol() is null then raise exception 'Sin acceso' using errcode = '42501'; end if;
  select articles, deliveries into arts, dels from public.deposito_state where id = 1 for update;

  select x, (o - 1)::int into d, di from jsonb_array_elements(dels) with ordinality t(x, o)
  where x ->> 'id' = p_id::text limit 1;
  if d is null or lower(d ->> 'toUser') is distinct from public.ind_username() then
    raise exception 'La entrega no es tuya' using errcode = '42501';
  end if;
  if d ->> 'status' is distinct from 'pendiente' then
    raise exception 'La entrega ya no está pendiente' using errcode = 'P0001';
  end if;

  if not p_aceptar then
    for l in select * from jsonb_array_elements(coalesce(d -> 'lines', '[]')) loop
      -- Mismo criterio que al eliminar una entrega: primero código y ubicación, después código
      select (o - 1)::int into ai from jsonb_array_elements(arts) with ordinality t(x, o)
      where x ->> 'code' = l ->> 'code'
      order by (coalesce(l ->> 'ubic', '') <> '' and x ->> 'ubic' is not distinct from l ->> 'ubic') desc, o limit 1;
      if ai is null then -- el artículo salió de la lista al quedar sin stock
        select coalesce(max((x ->> 'id')::numeric), 0)::bigint + 1 into nuevo_id from jsonb_array_elements(arts) x;
        nuevo_id := greatest(nuevo_id, (extract(epoch from clock_timestamp()) * 1000)::bigint);
        arts := arts || jsonb_build_array(jsonb_build_object('id', nuevo_id, 'code', l ->> 'code',
          'name', coalesce(l ->> 'name', l ->> 'code'), 'cat', '', 'ubic', coalesce(l ->> 'ubic', ''),
          'sizes', '[]'::jsonb, 'photos', '[]'::jsonb));
        ai := jsonb_array_length(arts) - 1;
      end if;
      a := arts -> ai;
      select (o - 1)::int into si from jsonb_array_elements(coalesce(a -> 'sizes', '[]')) with ordinality t(x, o)
      where x ->> 'talle' = l ->> 'talle' limit 1;
      if si is null then
        arts := jsonb_set(arts, array[ai::text, 'sizes'], coalesce(a -> 'sizes', '[]') ||
          jsonb_build_array(jsonb_build_object('talle', l ->> 'talle', 'qty', (l ->> 'qty')::numeric, 'min', 0)));
      else
        arts := jsonb_set(arts, array[ai::text, 'sizes', si::text, 'qty'],
          to_jsonb(coalesce(nullif(a #>> array['sizes', si::text, 'qty'], '')::numeric, 0) + (l ->> 'qty')::numeric));
      end if;
    end loop;
  end if;

  d := d || jsonb_build_object('status', case when p_aceptar then 'aceptado' else 'rechazado' end,
    'confirmedAt', to_char(now() at time zone 'America/Montevideo', 'DD/MM/YYYY'));
  if not p_aceptar then d := d || jsonb_build_object('motivoRechazo', left(coalesce(p_motivo, ''), 1000)); end if;

  update public.deposito_state
  set articles = arts, deliveries = jsonb_set(dels, array[di::text], d), updated_at = momento
  where id = 1;
  return momento;
end $$;

revoke all on function public.ind_username(), public.ind_rol(), public.ind_ingresar(),
  public.ind_confirmar_entrega(bigint, boolean, text) from public, anon;
grant execute on function public.ind_username(), public.ind_rol(), public.ind_ingresar(),
  public.ind_confirmar_entrega(bigint, boolean, text) to authenticated;

commit;
