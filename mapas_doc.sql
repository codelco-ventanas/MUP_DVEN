-- Tabla de mapas de procesos (formato GCEO-MP-001) por proceso / subproceso
create table if not exists public.mapas_doc (
  proceso_id uuid primary key references public.procesos(id) on delete cascade,
  data jsonb not null default '{}'::jsonb,
  actualizado timestamptz not null default now(),
  actualizado_por text
);
alter table public.mapas_doc enable row level security;
create policy "mapas_doc_select" on public.mapas_doc for select to anon, authenticated using (true);
create policy "mapas_doc_insert" on public.mapas_doc for insert to anon, authenticated with check (true);
create policy "mapas_doc_update" on public.mapas_doc for update to anon, authenticated using (true) with check (true);
grant select, insert, update on public.mapas_doc to anon, authenticated;

-- v2: mapas también por actividad genérica (tabla subprocesos)
alter table public.mapas_doc add column if not exists id uuid not null default gen_random_uuid();
alter table public.mapas_doc drop constraint if exists mapas_doc_pkey;
alter table public.mapas_doc add primary key (id);
alter table public.mapas_doc alter column proceso_id drop not null;
alter table public.mapas_doc add constraint mapas_doc_proceso_id_key unique (proceso_id);
alter table public.mapas_doc add column if not exists subproceso_id uuid references public.subprocesos(id) on delete cascade;
alter table public.mapas_doc add constraint mapas_doc_subproceso_id_key unique (subproceso_id);
alter table public.mapas_doc add constraint mapas_doc_un_nodo check ((proceso_id is null) <> (subproceso_id is null));
