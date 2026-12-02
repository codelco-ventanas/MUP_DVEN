-- =====================================================================
-- Mapa de Procesos Refinería División Ventanas · base de datos Supabase
-- Ejecutar UNA sola vez en: Supabase → SQL Editor → New query → Run
-- =====================================================================

-- 1) Tabla de subprocesos (los de tres números: 1.1.1, 5.4.4, etc.)
create table if not exists public.subprocesos (
  id          uuid primary key default gen_random_uuid(),
  proceso     text not null,              -- número del proceso padre: '1.1', '2.4', '6'...
  nombre      text not null,
  orden       integer not null default 0,
  validado    boolean not null default false,  -- gris = por validar · verde = validado
  actualizado timestamptz not null default now()
);

-- 2) Historial de cambios (para revisar o revertir errores)
create table if not exists public.historial (
  id            bigint generated always as identity primary key,
  accion        text not null,            -- validar · editar · agregar · eliminar
  proceso       text,
  subproceso_id uuid,
  antes         text,
  despues       text,
  creado        timestamptz not null default now()
);

-- 3) Acceso abierto: cualquiera con el link puede ver y editar (sin PIN ni cuentas)
alter table public.subprocesos enable row level security;
alter table public.historial   enable row level security;

drop policy if exists "leer subprocesos"     on public.subprocesos;
drop policy if exists "agregar subprocesos"  on public.subprocesos;
drop policy if exists "editar subprocesos"   on public.subprocesos;
drop policy if exists "eliminar subprocesos" on public.subprocesos;
create policy "leer subprocesos"     on public.subprocesos for select to anon, authenticated using (true);
create policy "agregar subprocesos"  on public.subprocesos for insert to anon, authenticated with check (true);
create policy "editar subprocesos"   on public.subprocesos for update to anon, authenticated using (true) with check (true);
create policy "eliminar subprocesos" on public.subprocesos for delete to anon, authenticated using (true);

drop policy if exists "leer historial"    on public.historial;
drop policy if exists "agregar historial" on public.historial;
create policy "leer historial"    on public.historial for select to anon, authenticated using (true);
create policy "agregar historial" on public.historial for insert to anon, authenticated with check (true);

-- 4) Actualización en vivo (Realtime)
do $$ begin
  alter publication supabase_realtime add table public.subprocesos;
exception when duplicate_object then null; end $$;

-- 6) Permisos de acceso para la página (rol anon)
grant usage on schema public to anon, authenticated;
grant select, insert, update, delete on public.subprocesos to anon, authenticated;
grant select, insert on public.historial to anon, authenticated;
grant usage, select on all sequences in schema public to anon, authenticated;

-- 5) Carga inicial: 57 subprocesos, todos "por validar"
insert into public.subprocesos (proceso, nombre, orden) values
  ('2.1', 'Bodega', 1),
  ('2.1', 'Adjudicaciones', 2),
  ('2.2', 'Logística', 1),
  ('2.2', 'Servicios', 2),
  ('2.3', 'Inversiones', 1),
  ('2.3', 'Control de Gestión', 2),
  ('2.3', 'Negocios (Estrategia)', 3),
  ('2.4', 'Identificación de Riesgos', 1),
  ('2.4', 'Evaluación de Riesgos', 2),
  ('2.4', 'Tratamiento de Riesgos', 3),
  ('2.4', 'Seguimiento y Revisión de Riesgos', 4),
  ('2.4', 'Comunicación y Reporte', 5),
  ('2.4', 'Análisis de Eventos Materializados', 6),
  ('2.4', 'Gestión de Lecciones Aprendidas', 7),
  ('2.6', 'Calidad', 1),
  ('2.6', 'Balance Metalúrgico', 2),
  ('3.1', 'Administración de Personas', 1),
  ('3.1', 'Desarrollo de Personas', 2),
  ('3.1', 'Relaciones Laborales', 3),
  ('3.2', 'Seguridad', 1),
  ('3.2', 'Higiene y Ergonomía', 2),
  ('3.2', 'Protección Industrial', 3),
  ('3.2', 'Emergencias', 4),
  ('3.2', 'Fiscalización de Terceros', 5),
  ('3.2', 'Salud Ocupacional', 6),
  ('3.2', 'Análisis', 7),
  ('4.2', 'Gestión de Permisos', 1),
  ('4.2', 'Gestión Ambiental', 2),
  ('1.1', 'Fusión scrap', 1),
  ('1.1', 'Moldeo ánodos', 2),
  ('1.1', 'Recuperado ánodos', 3),
  ('1.1', 'Tratamiento gases', 4),
  ('1.1', 'Matricería cobre', 5),
  ('1.1', 'Patio RAF', 6),
  ('1.3', 'Producción láminas iniciales', 1),
  ('1.3', 'Producción cátodos iniciales', 2),
  ('1.3', 'Renovación cátodos comerciales', 3),
  ('1.3', 'Inspección corto circuitos', 4),
  ('1.3', 'Control procesos y electrolito', 5),
  ('1.3', 'Electro-obtención y descobrización', 6),
  ('1.3', 'Actividades anexas y apoyo', 7),
  ('1.4', 'Recepción y almacenamiento de pulpa anódica', 1),
  ('1.4', 'Filtrado de Electrolitos (pulido y prensa)', 2),
  ('1.4', 'Retorno de electrolito hacia refinería', 3),
  ('1.4', 'Secado y enfriado', 4),
  ('1.4', 'Llenado de tolva y envasado de PRRC', 5),
  ('1.4', 'Operación de equipos de suministro', 6),
  ('1.4', 'Manejo de lotes de PRRC', 7),
  ('1.4', 'Manejo de metal Doré', 8),
  ('1.4', 'Limpieza y aseo industrial', 9),
  ('1.2', 'Recepción de Ánodos', 1),
  ('1.2', 'Operación MPA', 2),
  ('1.2', 'Carga / Descarga de Restos', 3),
  ('1.2', 'Pesaje de Producción de Cátodos y Subproductos', 4),
  ('1.2', 'Despacho Electrolito', 5),
  ('1.2', 'Descarga ácido sulfúrico', 6),
  ('1.2', 'Lavado químico de cátodos y control de RIL', 7);
