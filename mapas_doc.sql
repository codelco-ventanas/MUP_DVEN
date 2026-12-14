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
