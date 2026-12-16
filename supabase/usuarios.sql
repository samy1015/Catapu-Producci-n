-- ============================================================
-- Usuarios y permisos (vista "Configuración" del dashboard)
-- ------------------------------------------------------------
-- Cada cuenta que entra al dashboard tiene una fila aquí con la lista
-- de permisos que el administrador le marcó en "Configuración". Sin
-- fila (o con activo = false) la cuenta no ve nada.
--
-- Claves de permiso (las mismas en configuracion.js, auth.js y la
-- función "produccion"):
--   produccion.resumen, produccion.equipos, produccion.pulidos
--   reparacion
--   equipos.2025, equipos.2026, equipos.EQUI. POR TEC., equipos.DEVOLUCIONES,
--   equipos.MUERTOS, equipos.PIEZA, equipos.REPARACION, equipos.REPARADOS
--   garantias, tickets
--   accion.registrar_equipos, accion.devoluciones, accion.editar
--
-- La cuenta administradora (es_admin(), ver permisos.sql) siempre tiene
-- todo y es la única que entra a "Configuración".
--
-- Correr una vez en SQL Editor (después de permisos.sql).
-- ============================================================

create table if not exists public.usuarios (
  correo text primary key check (correo = lower(correo)),
  nombre text not null default '',
  rol text not null default 'Personalizado',
  permisos text[] not null default '{}',
  activo boolean not null default true,
  actualizado timestamptz not null default now()
);

alter table public.usuarios enable row level security;

-- Cada uno puede leer SOLO su propia fila (para saber qué pestañas ver).
-- Crear / cambiar / desactivar lo hace la función "produccion" (service
-- role), y solo si quien lo pide es la cuenta administradora.
drop policy if exists "cada uno lee su fila" on public.usuarios;
create policy "cada uno lee su fila" on public.usuarios
  for select to authenticated
  using (correo = lower(coalesce(auth.jwt() ->> 'email', '')));

-- ¿La cuenta que llama tiene este permiso?
create or replace function public.tengo_permiso(p text) returns boolean
language sql stable security definer set search_path = public as $$
  select public.es_admin() or exists (
    select 1 from public.usuarios
    where correo = lower(coalesce(auth.jwt() ->> 'email', ''))
      and activo
      and p = any(permisos)
  )
$$;

-- ------------------------------------------------------------
-- Cuentas que ya existen: conservan lo que veían hasta hoy
-- (Producción, Reparación y Equipos, sin Garantías ni Tickets).
-- Las dos cuentas de edición de emergencia conservan "editar".
-- ------------------------------------------------------------
insert into public.usuarios (correo, rol, permisos)
select lower(email), 'Producción', array[
  'produccion.resumen', 'produccion.equipos', 'produccion.pulidos', 'reparacion',
  'equipos.2025', 'equipos.2026', 'equipos.EQUI. POR TEC.', 'equipos.DEVOLUCIONES',
  'equipos.MUERTOS', 'equipos.PIEZA', 'equipos.REPARACION', 'equipos.REPARADOS',
  'accion.registrar_equipos', 'accion.devoluciones'
]
from auth.users
where email is not null and lower(email) <> 's.bazalarez@catapu.com'
on conflict (correo) do nothing;

update public.usuarios
set permisos = array_append(permisos, 'accion.editar'), rol = 'Personalizado'
where correo in ('v.chappa@catapu.com', 'f.loayza@catapu.com')
  and not ('accion.editar' = any(permisos));

-- ------------------------------------------------------------
-- Tickets: ahora según el permiso "tickets" (antes solo el admin).
-- ------------------------------------------------------------
drop policy if exists "admin lee tickets" on tickets;
drop policy if exists "admin crea tickets" on tickets;
drop policy if exists "admin actualiza tickets" on tickets;
drop policy if exists "permiso lee tickets" on tickets;
drop policy if exists "permiso crea tickets" on tickets;
drop policy if exists "permiso actualiza tickets" on tickets;
create policy "permiso lee tickets" on tickets
  for select to authenticated using (public.tengo_permiso('tickets'));
create policy "permiso crea tickets" on tickets
  for insert to authenticated with check (public.tengo_permiso('tickets'));
create policy "permiso actualiza tickets" on tickets
  for update to authenticated using (public.tengo_permiso('tickets')) with check (public.tengo_permiso('tickets'));

drop policy if exists "admin lee eventos" on ticket_eventos;
drop policy if exists "admin crea eventos" on ticket_eventos;
drop policy if exists "permiso lee eventos" on ticket_eventos;
drop policy if exists "permiso crea eventos" on ticket_eventos;
create policy "permiso lee eventos" on ticket_eventos
  for select to authenticated using (public.tengo_permiso('tickets'));
create policy "permiso crea eventos" on ticket_eventos
  for insert to authenticated with check (public.tengo_permiso('tickets'));

drop policy if exists "admin sube fotos de tickets" on storage.objects;
drop policy if exists "admin ve fotos de tickets" on storage.objects;
drop policy if exists "permiso sube fotos de tickets" on storage.objects;
drop policy if exists "permiso ve fotos de tickets" on storage.objects;
create policy "permiso sube fotos de tickets" on storage.objects
  for insert to authenticated with check (bucket_id = 'fotos-tickets' and public.tengo_permiso('tickets'));
create policy "permiso ve fotos de tickets" on storage.objects
  for select to authenticated using (bucket_id = 'fotos-tickets' and public.tengo_permiso('tickets'));

-- ------------------------------------------------------------
-- Clave de los Apps Script: solo la necesitan Garantías y Tickets.
-- ------------------------------------------------------------
drop policy if exists "logueados pueden leer config" on config_privada;
drop policy if exists "permiso lee config" on config_privada;
create policy "permiso lee config" on config_privada
  for select to authenticated
  using (public.tengo_permiso('garantias') or public.tengo_permiso('tickets'));

-- ------------------------------------------------------------
-- Tablas de datos: el dashboard las lee a través de la función
-- "produccion" (que ya filtra por permisos), nunca directo. Se quita la
-- lectura directa para que nadie se salte los permisos desde la consola.
-- ------------------------------------------------------------
drop policy if exists "logueados leen equipos" on public.equipos;
do $$
declare t text;
begin
  foreach t in array array['entregas', 'reparados', 'devoluciones', 'muertos', 'piezas', 'reparacion'] loop
    execute format('drop policy if exists "logueados leen" on public.%I', t);
  end loop;
end $$;
