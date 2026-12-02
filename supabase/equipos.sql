-- ============================================================
-- Migración de PRODUCCION.xlsx a la base de datos — Parte 1: hojas "2025" y "2026"
-- ------------------------------------------------------------
-- Cada fila de esas hojas es una fila de "equipos" (hoja + número de
-- fila del Excel = la llave). Mientras el Excel se siga llenando a mano,
-- la Edge Function "produccion" copia los cambios del Excel aquí
-- (sincronizarAnuales) y el dashboard lee de aquí, que es mucho más
-- rápido. Lo que guarda el dashboard (pulidos, chequeos, baterías…) se
-- escribe en el Excel y en esta tabla.
--
-- Correr una vez en SQL Editor. Después, en el dashboard: Equipos >
-- "Sincronizar 2025/2026" (solo la cuenta administradora) hace la carga
-- inicial.
-- ============================================================

create table if not exists public.equipos (
  hoja text not null,               -- "2025" / "2026"
  fila int not null,                -- número de fila en el Excel
  fecha date,                       -- FECHA (ingreso)
  modelo text,
  capacidad text,
  imei text,
  imei2 text,
  bateria_pct numeric,              -- % BATERIA tal como en el Excel (0.84 = 84%)
  ciclos text,
  grado text,
  color text,
  n_modelo text,                    -- N° MODELO
  pulidor text,
  fecha_pulido date,
  pulido text,
  habilitador text,
  fecha_cambio_bateria date,
  bateria text,                     -- técnico que cambió la batería (o "PASA")
  fecha_chequeo date,
  chequeo text,                     -- técnico que chequeó
  mancha_camara text,
  falla text,
  mensaje text,
  observaciones text,
  lote text,
  categorizo text,
  pieza_cambiada text,              -- PIEZA CAMBIADA (ORIGINAL)
  grado_origen text,
  celdas jsonb not null default '{}', -- la fila completa {encabezado: valor}, tal cual el Excel
  hash text not null default '',    -- huella de la fila del Excel (para copiar solo lo que cambió)
  actualizado timestamptz not null default now(),
  primary key (hoja, fila)
);

create index if not exists equipos_imei on public.equipos (imei);
create index if not exists equipos_imei2 on public.equipos (imei2);

-- Lectura para cualquier cuenta logueada (igual que hoy en el dashboard).
-- Escribir: solo la función (service role).
alter table public.equipos enable row level security;
drop policy if exists "logueados leen equipos" on public.equipos;
create policy "logueados leen equipos" on public.equipos
  for select to authenticated using (true);

-- Estado de la sincronización Excel -> base de datos. Solo la función.
create table if not exists public.sync_estado (
  clave text primary key,           -- "anuales"
  etag text,                        -- versión del Excel ya copiada
  columnas jsonb not null default '{}', -- encabezados de cada hoja, en orden (desde la columna A)
  version bigint not null default 0,    -- cambia cada vez que cambian los datos
  revisado timestamptz not null default 'epoch',
  sincronizado timestamptz,
  bloqueado_hasta timestamptz       -- evita dos sincronizaciones a la vez
);
alter table public.sync_estado enable row level security;

-- Huella de cada fila de una hoja: {"2": "abc…", "3": "…"}
create or replace function public.equipos_hashes(p_hoja text) returns jsonb
language sql stable as $$
  select coalesce(jsonb_object_agg(fila::text, hash), '{}'::jsonb) from public.equipos where hoja = p_hoja
$$;

-- Columnas del Resumen (mismo orden que COLUMNAS_PANEL en la función).
create or replace function public.equipos_panel() returns json
language sql stable as $$
  select coalesce(json_agg(json_build_array(
    coalesce(to_char(fecha_pulido, 'YYYY-MM-DD'), ''), coalesce(pulido, ''), coalesce(pulidor, ''),
    coalesce(to_char(fecha_cambio_bateria, 'YYYY-MM-DD'), ''), coalesce(bateria, ''),
    coalesce(to_char(fecha_chequeo, 'YYYY-MM-DD'), ''), coalesce(chequeo, ''),
    coalesce(modelo, ''), coalesce(capacidad, ''), coalesce(color, ''), coalesce(grado, ''),
    coalesce(lote, ''), coalesce(imei, '')
  ) order by hoja, fila), '[]'::json)
  from public.equipos
$$;

-- Una hoja completa, fila por fila (para Equipos > 2025 / 2026).
create or replace function public.equipos_hoja(p_hoja text) returns json
language sql stable as $$
  select coalesce(json_agg(celdas order by fila), '[]'::json) from public.equipos where hoja = p_hoja
$$;

-- Por defecto cualquiera (PUBLIC) puede ejecutar funciones: se cierra.
revoke execute on function public.equipos_hashes(text) from public, anon, authenticated;
revoke execute on function public.equipos_panel() from public, anon;
revoke execute on function public.equipos_hoja(text) from public, anon;
grant execute on function public.equipos_hashes(text) to service_role;
grant execute on function public.equipos_panel() to authenticated, service_role;
grant execute on function public.equipos_hoja(text) to authenticated, service_role;
