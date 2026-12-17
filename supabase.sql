-- =====================================================================
-- Incidentes DVEN · base de datos Supabase (referencia; ya está aplicada en el proyecto)
-- Las tablas son privadas: la página solo accede mediante funciones que validan la contraseña.
-- =====================================================================
create extension if not exists pgcrypto with schema extensions;

create table if not exists public.inc_eventos (
  id integer primary key,                 -- N° Flash
  fecha date, empresa text, direccion text, tipo text,
  clasificacion text,                     -- CTP / STP / INCIDENTE OPERACIONAL
  asesor text, responsable_inv text, descripcion text,
  nota_estado text, nota_num text, arbol text, calificacion text, metodologia text,
  informe_final text, entrega_informe date, calidad text,
  creado timestamptz not null default now(), actualizado timestamptz not null default now(), actualizado_por text
);
create table if not exists public.inc_medidas (
  id uuid primary key default gen_random_uuid(),
  evento_id integer not null references public.inc_eventos(id) on delete cascade,
  orden integer not null default 0, medida text, responsable text, plazo date, plazo_txt text,
  estado text,                            -- Realizada / En proceso / Sin evidencia
  obs text
);
create table if not exists public.inc_historial (
  id bigint generated always as identity primary key, evento_id integer, accion text not null,
  quien text, detalle jsonb, creado timestamptz not null default now()
);
create table if not exists public.inc_config (clave text primary key, valor text not null);

alter table public.inc_eventos enable row level security;
alter table public.inc_medidas enable row level security;
alter table public.inc_historial enable row level security;
alter table public.inc_config enable row level security;
revoke all on public.inc_eventos, public.inc_medidas, public.inc_historial, public.inc_config from anon, authenticated;

-- Contraseña de acceso (se guarda cifrada). Para cambiarla, ejecutar en el SQL Editor:
--   update public.inc_config set valor = extensions.crypt('NUEVA_CONTRASEÑA', extensions.gen_salt('bf', 10)) where clave = 'acceso';
-- insert into public.inc_config (clave, valor) values ('acceso', extensions.crypt('CONTRASEÑA', extensions.gen_salt('bf', 10)));

-- Funciones (security definer) que usa la página:
--   inc_login(p_clave)                                         → true / false
--   inc_datos(p_clave)                                         → { eventos, medidas }
--   inc_guardar(p_clave, p_evento, p_medidas, p_quien, p_version) → guarda la ficha completa; avisa si otro la cambió entre medio
--   inc_eliminar(p_clave, p_id, p_quien)                       → elimina un evento (queda en el historial)
--   inc_historial_lista(p_clave, p_limite)                     → últimas modificaciones
-- Su definición completa está en la migración "incidentes_dven_base" del proyecto Supabase.
