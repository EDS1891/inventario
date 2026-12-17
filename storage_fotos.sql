-- Ejecutar en Supabase > SQL Editor. Crea el lugar para las fotos de los artículos.
-- No toca deposito_state ni borra nada. Se puede ejecutar más de una vez.
-- Las fotos se ven con su enlace; subirlas requiere haber iniciado sesión.
insert into storage.buckets (id, name, public, file_size_limit, allowed_mime_types)
values ('indumentaria-fotos', 'indumentaria-fotos', true, 2097152, array['image/jpeg','image/png','image/webp'])
on conflict (id) do nothing;

do $$ begin
  if not exists (select 1 from pg_policies where schemaname = 'storage' and tablename = 'objects' and policyname = 'indumentaria_fotos_subir') then
    create policy indumentaria_fotos_subir on storage.objects for insert to authenticated
      with check (bucket_id = 'indumentaria-fotos');
  end if;
end $$;
