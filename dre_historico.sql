-- Tabela do Historico de DRE (Central Financeira, Grupo Elohim)
-- Rodar UMA vez no Supabase da Central: SQL Editor > New query > colar > Run.
-- Seguro para rodar de novo: nao apaga nem altera dados existentes.

create table if not exists public.dre_historico (
  id             text primary key,            -- formato LOJA|AAAA-MM
  loja           text not null,
  mes            text not null,               -- AAAA-MM
  periodo        text,
  dados          jsonb not null default '{}'::jsonb,
  atualizado_por text,
  atualizado_em  timestamptz not null default now()
);

create index if not exists dre_historico_loja_mes_idx
  on public.dre_historico (loja, mes);

alter table public.dre_historico enable row level security;

drop policy if exists dre_historico_autenticados on public.dre_historico;
create policy dre_historico_autenticados
  on public.dre_historico
  for all
  to authenticated
  using (true)
  with check (true);
