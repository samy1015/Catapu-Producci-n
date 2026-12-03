-- ============================================================
-- Migración de PRODUCCION.xlsx — Parte 3: la base de datos manda
-- ------------------------------------------------------------
-- Desde ahora el dashboard lee y escribe SOLO en la base de datos. Cada
-- cambio queda además anotado en cola_excel, y la Edge Function
-- "produccion" lo copia al Excel por detrás, en orden. Antes de escribir
-- una fila del Excel confirma que tenga el IMEI esperado (si alguien
-- movió filas a mano, no se pisa nada: queda como "conflicto").
--
-- Correr una vez en SQL Editor (después de equipos.sql, hojas.sql y
-- edicion.sql).
-- ============================================================

create table if not exists public.cola_excel (
  id bigint generated always as identity primary key,
  creado timestamptz not null default now(),
  hoja text not null,                       -- pestaña del Excel
  fila int not null,                        -- fila del Excel
  nueva boolean not null default false,     -- fila nueva (en el Excel debe estar vacía)
  imei text not null default '',            -- IMEI que debe tener hoy esa fila en el Excel
  valores jsonb not null,                   -- {"índice de columna (A=0)": valor}
  formatos jsonb not null default '{}',     -- {"índice de columna": formato de número}
  estado text not null default 'pendiente', -- pendiente | hecho | error | conflicto
  intentos int not null default 0,
  error text,
  procesado timestamptz                     -- último intento
);
create index if not exists cola_excel_estado on public.cola_excel (estado, id);
-- Solo la función (service role): sin políticas.
alter table public.cola_excel enable row level security;

-- Candado para que una sola llamada a la vez escriba en el Excel.
insert into public.sync_estado (clave) values ('cola') on conflict (clave) do nothing;

-- Filas nuevas al final de una hoja: cada una recibe la fila siguiente a
-- la última (con un candado, para que dos guardados a la vez no tomen la
-- misma fila). p_filas: registros sin "hoja" ni "fila". Devuelve las
-- filas asignadas, en el mismo orden.
create or replace function public.insertar_filas(p_tabla text, p_hoja text, p_filas jsonb) returns int[]
language plpgsql as $$
declare
  base int;
  r int[];
begin
  if p_tabla not in ('equipos', 'entregas', 'reparados', 'devoluciones', 'muertos', 'piezas', 'reparacion') then
    raise exception 'Tabla no permitida: %', p_tabla;
  end if;
  perform pg_advisory_xact_lock(hashtext('insertar_filas/' || p_tabla || '/' || p_hoja));
  execute format('select coalesce(max(fila), 1) from public.%I where hoja = $1', p_tabla) into base using p_hoja;
  execute format('insert into public.%I select * from jsonb_populate_recordset(null::public.%I, $1)', p_tabla, p_tabla)
    using (
      select jsonb_agg(e || jsonb_build_object('hoja', p_hoja, 'fila', base + o) order by o)
      from jsonb_array_elements(p_filas) with ordinality as t(e, o)
    );
  select array_agg(base + o order by o) into r from generate_series(1, jsonb_array_length(p_filas)) as o;
  return r;
end $$;

revoke execute on function public.insertar_filas(text, text, jsonb) from public, anon, authenticated;
grant execute on function public.insertar_filas(text, text, jsonb) to service_role;
