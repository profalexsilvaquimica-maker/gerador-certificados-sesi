create table public.cd_comunicados (
id uuid primary key default gen_random_uuid(), dados jsonb not null check (jsonb_typeof(dados)='object' and length(dados::text)<=60000), revisao integer not null default 1 check(revisao>0), atualizado_em timestamptz not null default now(), excluido boolean not null default false
);
alter table public.cd_comunicados enable row level security;
revoke all on public.cd_comunicados from anon, public;
grant select,insert,update on public.cd_comunicados to authenticated;
create policy cd_leitura on public.cd_comunicados for select to authenticated using (exists (select 1 from public.cd_usuarios u where u.user_id=(select auth.uid()) and u.ativo));
create policy cd_insercao on public.cd_comunicados for insert to authenticated with check (exists (select 1 from public.cd_usuarios u where u.user_id=(select auth.uid()) and u.ativo and u.papel in ('admin','editor')));
create policy cd_edicao on public.cd_comunicados for update to authenticated using (exists (select 1 from public.cd_usuarios u where u.user_id=(select auth.uid()) and u.ativo and u.papel in ('admin','editor'))) with check (exists (select 1 from public.cd_usuarios u where u.user_id=(select auth.uid()) and u.ativo and u.papel in ('admin','editor')));
alter publication supabase_realtime add table public.cd_comunicados;