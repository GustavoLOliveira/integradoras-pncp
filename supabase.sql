-- CRM de integradoras: cole tudo no SQL Editor do Supabase e clique em Run.
-- Pode rodar de novo sem problema (não apaga nada).
-- O painel usa a chave pública (publishable/anon). Ela só chega a quem abre o painel com a senha,
-- e as regras abaixo permitem ler, criar e alterar, mas nunca apagar.

create table if not exists public.crm (
  cnpj            text primary key,
  razao           text,
  status          text not null default 'Não contatado',
  responsavel     text,
  proximo_passo   text,
  data_proximo    date,
  notas           text,
  atualizado_em   timestamptz not null default now(),
  atualizado_por  text
);

create table if not exists public.crm_historico (
  id      bigint generated always as identity primary key,
  cnpj    text not null,
  quando  timestamptz not null default now(),
  quem    text,
  canal   text,
  status  text,
  nota    text
);
create index if not exists crm_historico_cnpj on public.crm_historico (cnpj, quando desc);

create table if not exists public.emails_renovados (
  cnpj            text primary key,
  emails          jsonb not null default '[]'::jsonb,
  fonte           text,
  consultado_em   timestamptz not null default now(),
  consultado_por  text
);

alter table public.crm              enable row level security;
alter table public.crm_historico    enable row level security;
alter table public.emails_renovados enable row level security;

drop policy if exists "painel le"     on public.crm;
drop policy if exists "painel cria"   on public.crm;
drop policy if exists "painel altera" on public.crm;
create policy "painel le"     on public.crm for select to anon using (true);
create policy "painel cria"   on public.crm for insert to anon with check (true);
create policy "painel altera" on public.crm for update to anon using (true) with check (true);

drop policy if exists "painel le"   on public.crm_historico;
drop policy if exists "painel cria" on public.crm_historico;
create policy "painel le"   on public.crm_historico for select to anon using (true);
create policy "painel cria" on public.crm_historico for insert to anon with check (true);

drop policy if exists "painel le"     on public.emails_renovados;
drop policy if exists "painel cria"   on public.emails_renovados;
drop policy if exists "painel altera" on public.emails_renovados;
create policy "painel le"     on public.emails_renovados for select to anon using (true);
create policy "painel cria"   on public.emails_renovados for insert to anon with check (true);
create policy "painel altera" on public.emails_renovados for update to anon using (true) with check (true);

grant select, insert, update on public.crm, public.emails_renovados to anon;
grant select, insert         on public.crm_historico               to anon;
grant usage on sequence public.crm_historico_id_seq to anon;
