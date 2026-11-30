-- ============================================================
-- Tickets: solo la cuenta administradora (s.bazalarez@catapu.com)
-- ------------------------------------------------------------
-- Reemplaza las políticas "logueados pueden..." de tickets.sql, que
-- dejaban entrar a cualquier cuenta logueada. Con esto, aunque otro
-- usuario abra la consola del navegador, Supabase no le devuelve ni le
-- deja crear/editar tickets, eventos ni subir fotos.
-- Correr una vez en SQL Editor. Para cambiar de cuenta, cambia el correo
-- aquí y en CORREO_ADMIN (auth.js).
-- ============================================================

create or replace function public.es_admin() returns boolean
language sql stable as $$
  select lower(coalesce(auth.jwt() ->> 'email', '')) = 's.bazalarez@catapu.com'
$$;

-- tickets
drop policy if exists "logueados pueden leer tickets" on tickets;
drop policy if exists "logueados pueden crear tickets" on tickets;
drop policy if exists "logueados pueden actualizar tickets" on tickets;

create policy "admin lee tickets" on tickets
  for select to authenticated using (public.es_admin());
create policy "admin crea tickets" on tickets
  for insert to authenticated with check (public.es_admin());
create policy "admin actualiza tickets" on tickets
  for update to authenticated using (public.es_admin()) with check (public.es_admin());

-- ticket_eventos
drop policy if exists "logueados pueden leer eventos" on ticket_eventos;
drop policy if exists "logueados pueden crear eventos" on ticket_eventos;

create policy "admin lee eventos" on ticket_eventos
  for select to authenticated using (public.es_admin());
create policy "admin crea eventos" on ticket_eventos
  for insert to authenticated with check (public.es_admin());

-- fotos (bucket fotos-tickets). OJO: el bucket es público, así que una
-- URL directa de foto se sigue abriendo sin login (ver tickets.sql);
-- esto solo impide subir y listar desde la API.
drop policy if exists "logueados pueden subir fotos de tickets" on storage.objects;
drop policy if exists "logueados pueden ver fotos de tickets" on storage.objects;

create policy "admin sube fotos de tickets" on storage.objects
  for insert to authenticated with check (bucket_id = 'fotos-tickets' and public.es_admin());
create policy "admin ve fotos de tickets" on storage.objects
  for select to authenticated using (bucket_id = 'fotos-tickets' and public.es_admin());
