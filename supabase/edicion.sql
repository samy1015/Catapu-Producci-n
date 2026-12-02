-- ============================================================
-- Edición manual (emergencia) en Equipos
-- ------------------------------------------------------------
-- celdas_hoja ahora incluye el número de fila del Excel ("__fila") en
-- cada fila, para que el dashboard sepa qué celda del Excel editar.
-- Correr una vez en SQL Editor (después de hojas.sql).
-- ============================================================
create or replace function public.celdas_hoja(p_tabla text, p_hoja text) returns json
language plpgsql stable as $$
declare r json;
begin
  if p_tabla not in ('equipos', 'entregas', 'reparados', 'devoluciones', 'muertos', 'piezas', 'reparacion') then
    raise exception 'Tabla no permitida: %', p_tabla;
  end if;
  execute format(
    'select coalesce(json_agg(celdas || jsonb_build_object(''__fila'', fila) order by fila), ''[]''::json) from public.%I where hoja = $1',
    p_tabla
  ) into r using p_hoja;
  return r;
end $$;

revoke execute on function public.celdas_hoja(text, text) from public, anon;
grant execute on function public.celdas_hoja(text, text) to authenticated, service_role;
