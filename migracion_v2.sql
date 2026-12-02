create table if not exists public.procesos (
  id uuid primary key default gen_random_uuid(),
  clave text unique,
  padre_id uuid references public.procesos(id) on delete cascade,
  nivel integer not null,
  nombre text not null,
  orden integer not null default 0,
  banda text,
  entrega text not null default 'no',
  responsable text,
  validado boolean not null default false,
  actualizado timestamptz not null default now()
);
alter table public.procesos enable row level security;
drop policy if exists "leer procesos" on public.procesos;
drop policy if exists "agregar procesos" on public.procesos;
drop policy if exists "editar procesos" on public.procesos;
drop policy if exists "eliminar procesos" on public.procesos;
create policy "leer procesos" on public.procesos for select to anon, authenticated using (true);
create policy "agregar procesos" on public.procesos for insert to anon, authenticated with check (true);
create policy "editar procesos" on public.procesos for update to anon, authenticated using (true) with check (true);
create policy "eliminar procesos" on public.procesos for delete to anon, authenticated using (true);
grant select, insert, update, delete on public.procesos to anon, authenticated;
do $$ begin alter publication supabase_realtime add table public.procesos; exception when duplicate_object then null; end $$;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('R',null,0,'Refinería División Ventanas',0,null,'parcial','Claudio Flores Álvarez') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('L1',(select id from public.procesos where clave='R'),1,'Operaciones',1,'cv','no','David Ruíz Pérez') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('L2',(select id from public.procesos where clave='R'),1,'Administración',2,'h','parcial','Fabiola Araya Rodríguez') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('L3',(select id from public.procesos where clave='R'),1,'Personas y Seguridad',3,'h','parcial','Felipe Sánchez Fuenzalida') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('L4',(select id from public.procesos where clave='R'),1,'Sustentabilidad y Asuntos Externos',4,'h','ok','Marcela Pantoja Camus') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('L5',(select id from public.procesos where clave='R'),1,'Mantenimiento y Proyectos',5,'h','obs','Eduardo Toro González') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('L6',(select id from public.procesos where clave='R'),1,'Consejería Jurídica',6,'h','no','Felipe Sánchez Fuenzalida') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('L7',(select id from public.procesos where clave='R'),1,'Nuevos Negocios',7,'h','no','Isabel Venegas Fuentes') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('1.1',(select id from public.procesos where clave='L1'),2,'Refino a Fuego',1,null,'no','Diego Riquelme Toledo') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('1.2',(select id from public.procesos where clave='L1'),2,'Productos Metalúrgicos',2,null,'no','Diego Riquelme Toledo') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('1.3',(select id from public.procesos where clave='L1'),2,'Refinería Electrolítica',3,null,'no','Mario Baeza Vergara') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('1.4',(select id from public.procesos where clave='L1'),2,'Tratamiento de Precipitado Rico en Cobre',4,null,'no','Mario Baeza Vergara') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('2.1',(select id from public.procesos where clave='L2'),2,'Abastecimiento',1,null,'no','María Fernanda Pérez Retamal') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('2.2',(select id from public.procesos where clave='L2'),2,'Servicios y Logística',2,null,'no','Alberto Godoy Bautista') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('2.3',(select id from public.procesos where clave='L2'),2,'Inv., Control de Gestión y Negocios',3,null,'no','Caterina Barbieri Bastias') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('2.4',(select id from public.procesos where clave='L2'),2,'Riesgo y Control',4,null,'ok','Ivonne Valdebenito Figueroa') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('2.5',(select id from public.procesos where clave='L2'),2,'Excelencia Operacional',5,null,'no',null) on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('2.6',(select id from public.procesos where clave='L2'),2,'Calidad y Balance Metalúrgico',6,null,'no','Susana Altamirano Norambuena') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('3.1',(select id from public.procesos where clave='L3'),2,'Gestión de Personas',1,null,'no','Alejandra Palma Miranda') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('3.2',(select id from public.procesos where clave='L3'),2,'Seguridad y Salud Ocupacional',2,null,'no','Luis Quevedo Antecao') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('4.1',(select id from public.procesos where clave='L4'),2,'Gestión Comunitaria',1,null,'ok','Michelle Ureta Aguilera') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('4.2',(select id from public.procesos where clave='L4'),2,'Ambiente y Territorio',2,null,'ok','María Teresa Calderón') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('4.3',(select id from public.procesos where clave='L4'),2,'Comunicaciones',3,null,'ok','Diego Valderrama Villarroel') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('5.1',(select id from public.procesos where clave='L5'),2,'Confiabilidad',1,null,'obs','Gonzalo Herrera Ahumada') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('5.2',(select id from public.procesos where clave='L5'),2,'Planificación',2,null,'obs',null) on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('5.3',(select id from public.procesos where clave='L5'),2,'Ejecución',3,null,'obs','Pía Campos Ovalle') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('5.4',(select id from public.procesos where clave='L5'),2,'Suministros',4,null,'obs','Hernán Niculcar Gómez') on conflict (clave) do nothing;
insert into public.procesos (clave,padre_id,nivel,nombre,orden,banda,entrega,responsable) values ('5.5',(select id from public.procesos where clave='L5'),2,'Ingeniería y Proyectos',5,null,'obs','Gino Francino Moraga') on conflict (clave) do nothing;
alter table public.subprocesos add column if not exists proceso_id uuid references public.procesos(id) on delete cascade;
update public.subprocesos s set proceso_id = p.id from public.procesos p where p.clave = s.proceso and s.proceso_id is null;
alter table public.subprocesos alter column proceso drop not null;
