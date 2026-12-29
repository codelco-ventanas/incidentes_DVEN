-- =====================================================================
-- Incidentes DVEN · base de datos Supabase (referencia; ya está aplicada en el proyecto)
-- Las tablas son privadas: la página solo accede mediante funciones que validan la cuenta de quien está conectado.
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

-- ---------------- acceso por persona (compartido con Registro de Empresas) ----------------
-- La cuenta y la sesión son las del MUP (mup_usuarios, mup_entrar, cabecera x-mup-sesion).
-- Dar acceso, en el SQL Editor (la persona ya debe existir en el MUP):
--   insert into public.sso_acceso (usuario_id, nombre) select id, 'NOMBRE APELLIDO APELLIDO' from public.mup_usuarios where correo = 'correo@...';
-- Quitar acceso:
--   delete from public.sso_acceso where nombre = 'NOMBRE APELLIDO APELLIDO';
-- Personas que pueden entrar a Incidentes DVEN y Registro de Empresas. Usan su cuenta del MUP (mup_usuarios).
create table if not exists public.sso_acceso (
  usuario_id uuid primary key references public.mup_usuarios(id) on delete cascade,
  nombre text not null check (btrim(nombre) <> ''),   -- como queda escrito en el historial
  creado timestamptz not null default now()
);
alter table public.sso_acceso enable row level security;
revoke all on public.sso_acceso from public, anon, authenticated;

-- nombre de quien está conectado (cabecera x-mup-sesion); corta si no hay sesión o no está en la lista
create or replace function public.sso_quien() returns text
language plpgsql stable security definer set search_path to 'public', 'extensions', 'pg_temp'
as $$
declare v_id uuid := public.mup_yo(); v_nombre text;
begin
  if v_id is null then raise exception 'Tu sesión venció. Vuelve a ingresar.' using errcode = '28000'; end if;
  select nombre into v_nombre from public.sso_acceso where usuario_id = v_id;
  if v_nombre is null then raise exception 'Tu usuario no tiene acceso a esta sección.' using errcode = '42501'; end if;
  return v_nombre;
end $$;

-- para la página: null si no hay sesión; si la hay, quién es y si tiene acceso
create or replace function public.sso_sesion() returns jsonb
language sql stable security definer set search_path to 'public', 'extensions', 'pg_temp'
as $$
  select jsonb_build_object('nombre', coalesce(a.nombre, u.nombre), 'correo', u.correo, 'acceso', a.usuario_id is not null)
  from public.mup_usuarios u left join public.sso_acceso a on a.usuario_id = u.id where u.id = public.mup_yo()
$$;

-- Funciones (security definer) que usa la página:
--   sso_sesion()                                 → { nombre, correo, acceso } o null si no hay sesión
--   inc_datos()                                  → { eventos, medidas }
--   inc_guardar(p_evento, p_medidas, p_version)  → guarda la ficha completa; avisa si otro la cambió entre medio
--   inc_eliminar(p_id)                           → elimina un evento (queda en el historial)
--   inc_historial_lista(p_limite)                → últimas modificaciones
-- Todas validan con sso_quien() y anotan ese nombre en el historial.
-- Su definición completa está en la migración "acceso_por_persona" del proyecto Supabase.
