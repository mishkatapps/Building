-- مطبق على مشروع mishkatapps-budget باسم bld_records_building_ledger
create table public.bld_records (
  user_id uuid not null default auth.uid() references auth.users(id) on delete cascade,
  id text not null check (length(id) <= 200), book_id text not null default '',
  type text not null check (type in ('book','entry','deal','due','price','cpi','snap','img','node')),
  data jsonb not null check (pg_column_size(data) < 400000), deleted boolean not null default false,
  updated_at bigint not null, synced_at timestamptz not null default clock_timestamp(),
  primary key (user_id, id));
create index bld_records_sync on public.bld_records (user_id, synced_at, id);
alter table public.bld_records enable row level security;
revoke all on public.bld_records from anon, authenticated;
grant select, insert, update on public.bld_records to authenticated;
create policy bld_records_own on public.bld_records for all to authenticated
  using (user_id = (select auth.uid())) with check (user_id = (select auth.uid()));
create function public.bld_records_touch() returns trigger language plpgsql set search_path = '' as $$
begin
  if tg_op = 'UPDATE' and new.updated_at < old.updated_at then return null; end if;
  new.synced_at := clock_timestamp(); return new;
end $$;
revoke execute on function public.bld_records_touch() from public, anon, authenticated;
create trigger bld_records_touch before insert or update on public.bld_records for each row execute function public.bld_records_touch();
