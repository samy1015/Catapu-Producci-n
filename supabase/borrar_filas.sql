-- ============================================================
-- Borrar filas
-- ------------------------------------------------------------
-- 1) Un equipo que estaba en PIEZA o REPARACION y se cierra con destino
--    ENCAJE o MUERTOS ya no está ahí: su fila se borra.
-- 2) En Equipos, modo edición: "Eliminar fila" (cualquier hoja). Como la tabla usa la fila del
-- Excel como llave, las filas de abajo suben una (igual que en el Excel
-- al borrar). La fila borrada se guarda en filas_borradas (para la
-- tarjeta del IMEI) y el borrado queda en cola_excel (borrar = true)
-- para hacerlo también en el Excel, en orden.
--
-- Correr en SQL Editor (después de bd_primero.sql). Se puede volver a
-- correr completo sin problema (la versión nueva reemplaza a la anterior).
-- ============================================================

alter table public.cola_excel add column if not exists borrar boolean not null default false;

create table if not exists public.filas_borradas (
  id bigint generated always as identity primary key,
  borrado timestamptz not null default now(),
  hoja text not null,
  fila int not null,      -- fila del Excel que tenía
  imei text,
  celdas jsonb not null,  -- la fila completa, como estaba
  motivo text             -- p. ej. "ENCAJE"
);
create index if not exists filas_borradas_imei on public.filas_borradas (imei);
-- Solo la función (service role): sin políticas.
alter table public.filas_borradas enable row level security;

-- Borra la fila p_fila de p_hoja si todavía tiene el IMEI p_imei (null =
-- fila sin IMEI), sube
-- las de abajo y anota el borrado en cola_excel. Usa el mismo candado que
-- insertar_filas. Devuelve false si esa fila ya no era ese equipo.
create or replace function public.borrar_fila(p_tabla text, p_hoja text, p_fila int, p_imei text, p_motivo text)
returns boolean
language plpgsql as $$
declare
  v_imei text;
  v_celdas jsonb;
begin
  if p_tabla not in ('equipos', 'entregas', 'reparados', 'devoluciones', 'muertos', 'piezas', 'reparacion') then
    raise exception 'Tabla no permitida: %', p_tabla;
  end if;
  perform pg_advisory_xact_lock(hashtext('insertar_filas/' || p_tabla || '/' || p_hoja));
  execute format('delete from public.%I where hoja = $1 and fila = $2 and imei is not distinct from $3 returning imei, celdas', p_tabla)
    into v_imei, v_celdas using p_hoja, p_fila, p_imei;
  if v_celdas is null then
    return false;
  end if;
  insert into public.filas_borradas (hoja, fila, imei, celdas, motivo) values (p_hoja, p_fila, v_imei, v_celdas, p_motivo);
  -- Las de abajo suben una (en dos pasos, para no chocar con la llave).
  execute format('update public.%I set fila = -fila where hoja = $1 and fila > $2', p_tabla) using p_hoja, p_fila;
  execute format('update public.%I set fila = -fila - 1 where hoja = $1 and fila < 0', p_tabla) using p_hoja;
  insert into public.cola_excel (hoja, fila, imei, valores, borrar)
    values (p_hoja, p_fila, regexp_replace(coalesce(v_imei, ''), '\D', '', 'g'), '{}', true);
  return true;
end $$;

revoke execute on function public.borrar_fila(text, text, int, text, text) from public, anon, authenticated;
grant execute on function public.borrar_fila(text, text, int, text, text) to service_role;
