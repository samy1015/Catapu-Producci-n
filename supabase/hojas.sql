-- ============================================================
-- Migración de PRODUCCION.xlsx a la base de datos — Parte 2
-- Hojas: EQUI. POR TEC., REPARADOS, DEVOLUCIONES, MUERTOS, PIEZA, REPARACION
-- ------------------------------------------------------------
-- Igual que la parte 1 (equipos.sql, que debe estar corrida antes):
-- una tabla por hoja, una fila por fila del Excel (hoja + número de
-- fila = la llave). Mientras el Excel se siga llenando a mano, el Excel
-- manda: la Edge Function "produccion" copia aquí lo que cambió.
--
-- Correr una vez en SQL Editor. Después, en el dashboard: Equipos >
-- "Sincronizar Excel → BD" (solo la cuenta administradora).
-- ============================================================

-- EQUI. POR TEC. (equipos asignados a cada técnico)
create table if not exists public.entregas (
  hoja text not null, fila int not null,
  fecha date, hora text, origen text, imei text, mensaje text, tecnico text,
  fecha_cierre date, hora_cierre text, destino text, dias text, estado text,
  celdas jsonb not null default '{}', hash text not null default '',
  actualizado timestamptz not null default now(),
  primary key (hoja, fila)
);

-- REPARADOS (fallas reparadas: vista Reparación)
create table if not exists public.reparados (
  hoja text not null, fila int not null,
  fecha_reparacion date, modelo text, imei text, falla text, categoria text, tecnico text,
  celdas jsonb not null default '{}', hash text not null default '',
  actualizado timestamptz not null default now(),
  primary key (hoja, fila)
);

-- DEVOLUCIONES
create table if not exists public.devoluciones (
  hoja text not null, fila int not null,
  fecha date, modelo text, imei text, observacion text, responsable text,
  celdas jsonb not null default '{}', hash text not null default '',
  actualizado timestamptz not null default now(),
  primary key (hoja, fila)
);

-- MUERTOS
create table if not exists public.muertos (
  hoja text not null, fila int not null,
  fecha date, modelo text, imei text, motivo text,
  celdas jsonb not null default '{}', hash text not null default '',
  actualizado timestamptz not null default now(),
  primary key (hoja, fila)
);

-- PIEZA
create table if not exists public.piezas (
  hoja text not null, fila int not null,
  numero text, fecha date, imei text, modelo text, observacion text, lote text,
  responsable text, dias text,
  celdas jsonb not null default '{}', hash text not null default '',
  actualizado timestamptz not null default now(),
  primary key (hoja, fila)
);

-- REPARACION (equipos enviados a reparación; no confundir con REPARADOS)
create table if not exists public.reparacion (
  hoja text not null, fila int not null,
  numero text, fecha date, modelo text, imei text, falla text, responsable text, dias text,
  celdas jsonb not null default '{}', hash text not null default '',
  actualizado timestamptz not null default now(),
  primary key (hoja, fila)
);

-- Índices por IMEI (recorrido de un equipo) y RLS: leen las cuentas
-- logueadas; escribe solo la función (service role).
do $$
declare t text;
begin
  foreach t in array array['entregas', 'reparados', 'devoluciones', 'muertos', 'piezas', 'reparacion'] loop
    execute format('create index if not exists %I on public.%I (imei)', t || '_imei', t);
    execute format('alter table public.%I enable row level security', t);
    execute format('drop policy if exists "logueados leen" on public.%I', t);
    execute format('create policy "logueados leen" on public.%I for select to authenticated using (true)', t);
  end loop;
end $$;

-- Huellas de una hoja ({"fila": "hash"}) y la hoja completa (celdas por
-- fila), para cualquiera de las tablas de la migración.
create or replace function public.hashes_hoja(p_tabla text, p_hoja text) returns jsonb
language plpgsql stable as $$
declare r jsonb;
begin
  if p_tabla not in ('equipos', 'entregas', 'reparados', 'devoluciones', 'muertos', 'piezas', 'reparacion') then
    raise exception 'Tabla no permitida: %', p_tabla;
  end if;
  execute format('select coalesce(jsonb_object_agg(fila::text, hash), ''{}''::jsonb) from public.%I where hoja = $1', p_tabla)
    into r using p_hoja;
  return r;
end $$;

create or replace function public.celdas_hoja(p_tabla text, p_hoja text) returns json
language plpgsql stable as $$
declare r json;
begin
  if p_tabla not in ('equipos', 'entregas', 'reparados', 'devoluciones', 'muertos', 'piezas', 'reparacion') then
    raise exception 'Tabla no permitida: %', p_tabla;
  end if;
  execute format('select coalesce(json_agg(celdas order by fila), ''[]''::json) from public.%I where hoja = $1', p_tabla)
    into r using p_hoja;
  return r;
end $$;

revoke execute on function public.hashes_hoja(text, text) from public, anon, authenticated;
revoke execute on function public.celdas_hoja(text, text) from public, anon;
grant execute on function public.hashes_hoja(text, text) to service_role;
grant execute on function public.celdas_hoja(text, text) to authenticated, service_role;
