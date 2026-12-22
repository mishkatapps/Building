create table public.bld_accounts (
  user_id uuid primary key references auth.users(id) on delete cascade,
  email text not null, name text, created_at timestamptz not null default now(), last_seen timestamptz,
  trial_ends_at timestamptz not null, paid_until timestamptz, blocked boolean not null default false, note text not null default '');
create table public.bld_pricing (
  id boolean primary key default true check (id), year_price numeric check (year_price >= 0), currency text not null default 'جنيه',
  discount_percent numeric not null default 0 check (discount_percent between 0 and 100), discount_from date, discount_to date,
  payment_info text not null default '', trial_days int not null default 30 check (trial_days between 0 and 365), updated_at timestamptz not null default now());
create table public.bld_codes (
  code text primary key, note text not null default '', days int not null default 365 check (days between 1 and 1100), created_at timestamptz not null default now(),
  cancelled boolean not null default false, used_by uuid references auth.users(id) on delete set null, used_email text, used_at timestamptz);
alter table public.bld_accounts enable row level security;
alter table public.bld_pricing enable row level security;
alter table public.bld_codes enable row level security;
revoke all on public.bld_accounts, public.bld_pricing, public.bld_codes from anon, authenticated;
grant select on public.bld_pricing to anon, authenticated;
create policy bld_pricing_read on public.bld_pricing for select to anon, authenticated using (true);
insert into public.bld_pricing (payment_info) values ('حوّل قيمة الاشتراك عبر إنستاباي إلى: moshen2026@instapay' || chr(10) || 'ثم أرسل صورة التحويل وبريد حسابك إلى mishkatapps@gmail.com، ويصلك كود التفعيل.');
create function public.bld_active() returns boolean language sql stable security definer set search_path = '' as $$
  select public.is_app_owner() or exists (select 1 from public.bld_accounts a where a.user_id = auth.uid() and not a.blocked and greatest(a.trial_ends_at, coalesce(a.paid_until, a.trial_ends_at)) > now())
$$;
create function public.bld_status() returns jsonb language plpgsql security definer set search_path = '' as $$
declare r public.bld_accounts; d int; e text := lower(coalesce(auth.jwt() ->> 'email', ''));
begin
  if auth.uid() is null or e = '' or coalesce((auth.jwt() ->> 'is_anonymous')::boolean, false) then raise exception 'سجّل الدخول بحساب Google أولًا'; end if;
  select trial_days into d from public.bld_pricing where id;
  insert into public.bld_accounts (user_id, email, name, trial_ends_at, last_seen)
  values (auth.uid(), e, left(coalesce(auth.jwt() -> 'user_metadata' ->> 'full_name', auth.jwt() -> 'user_metadata' ->> 'name'), 120), now() + make_interval(days => coalesce(d, 30)), now())
  on conflict (user_id) do update set last_seen = now(), email = excluded.email returning * into r;
  return jsonb_build_object('email', r.email, 'now', now(), 'trial_ends_at', r.trial_ends_at, 'paid_until', r.paid_until,
    'state', case when public.is_app_owner() then 'owner' when r.blocked then 'blocked' when r.paid_until > now() then 'paid' when r.trial_ends_at > now() then 'trial' else 'expired' end);
end $$;
create function public.bld_redeem(p_code text) returns jsonb language plpgsql security definer set search_path = '' as $$
declare c public.bld_codes;
begin
  perform public.bld_status();
  if (select blocked from public.bld_accounts where user_id = auth.uid()) then raise exception 'هذا الحساب موقوف. تواصل مع مشكاة.'; end if;
  update public.bld_codes set used_by = auth.uid(), used_at = now(), used_email = (select email from public.bld_accounts where user_id = auth.uid())
    where code = upper(regexp_replace(coalesce(p_code, ''), '\s', '', 'g')) and used_at is null and not cancelled returning * into c;
  if not found then raise exception 'كود التفعيل غير صحيح أو سبق استخدامه'; end if;
  update public.bld_accounts set paid_until = greatest(now(), trial_ends_at, coalesce(paid_until, now())) + make_interval(days => c.days) where user_id = auth.uid();
  return public.bld_status();
end $$;
create function public.bld_admin_get() returns jsonb language plpgsql stable security definer set search_path = '' as $$
begin
  if not public.is_app_owner() then raise exception 'لصاحب التطبيق فقط'; end if;
  return jsonb_build_object('pricing', (select to_jsonb(p) from public.bld_pricing p where id),
    'accounts', coalesce((select jsonb_agg(to_jsonb(a) || jsonb_build_object('owner', exists (select 1 from public.app_owners o where lower(o.email) = lower(a.email))) order by coalesce(a.last_seen, a.created_at) desc) from public.bld_accounts a), '[]'),
    'codes', coalesce((select jsonb_agg(to_jsonb(c) order by c.created_at desc) from (select * from public.bld_codes order by created_at desc limit 500) c), '[]'));
end $$;
create function public.bld_admin_pricing(p_year numeric, p_currency text, p_discount numeric, p_from date, p_to date, p_payment text, p_trial int) returns void language plpgsql security definer set search_path = '' as $$
begin
  if not public.is_app_owner() then raise exception 'لصاحب التطبيق فقط'; end if;
  if coalesce(p_discount, 0) > 0 and (p_from is null or p_to is null or p_to < p_from) then raise exception 'حدد بداية الخصم ونهايته'; end if;
  update public.bld_pricing set year_price = p_year, currency = coalesce(nullif(trim(p_currency), ''), 'جنيه'), discount_percent = coalesce(p_discount, 0),
    discount_from = case when coalesce(p_discount, 0) > 0 then p_from end, discount_to = case when coalesce(p_discount, 0) > 0 then p_to end,
    payment_info = left(coalesce(p_payment, ''), 1000), trial_days = coalesce(p_trial, 30), updated_at = now() where id;
end $$;
create function public.bld_admin_codes(p_count int, p_note text) returns setof text language plpgsql security definer set search_path = '' as $$
declare c text;
begin
  if not public.is_app_owner() then raise exception 'لصاحب التطبيق فقط'; end if;
  for i in 1..greatest(1, least(coalesce(p_count, 1), 100)) loop
    c := 'BLD-' || upper(regexp_replace(substr(replace(gen_random_uuid()::text, '-', ''), 1, 12), '(....)(....)(....)', '\1-\2-\3'));
    insert into public.bld_codes (code, note) values (c, left(coalesce(p_note, ''), 200)); return next c;
  end loop;
end $$;
create function public.bld_admin_cancel_code(p_code text) returns void language plpgsql security definer set search_path = '' as $$
begin
  if not public.is_app_owner() then raise exception 'لصاحب التطبيق فقط'; end if;
  update public.bld_codes set cancelled = true where code = p_code and used_at is null; if not found then raise exception 'الكود مستخدم أو غير موجود'; end if;
end $$;
create function public.bld_admin_account(p_user uuid, p_trial timestamptz, p_paid timestamptz, p_blocked boolean, p_note text) returns void language plpgsql security definer set search_path = '' as $$
begin
  if not public.is_app_owner() then raise exception 'لصاحب التطبيق فقط'; end if;
  update public.bld_accounts set trial_ends_at = coalesce(p_trial, trial_ends_at), paid_until = p_paid, blocked = coalesce(p_blocked, false), note = left(coalesce(p_note, ''), 300) where user_id = p_user;
  if not found then raise exception 'الحساب غير موجود'; end if;
end $$;
revoke execute on function public.bld_active(), public.bld_status(), public.bld_redeem(text), public.bld_admin_get(), public.bld_admin_pricing(numeric,text,numeric,date,date,text,int), public.bld_admin_codes(int,text), public.bld_admin_cancel_code(text), public.bld_admin_account(uuid,timestamptz,timestamptz,boolean,text) from public, anon;
grant execute on function public.bld_active(), public.bld_status(), public.bld_redeem(text), public.bld_admin_get(), public.bld_admin_pricing(numeric,text,numeric,date,date,text,int), public.bld_admin_codes(int,text), public.bld_admin_cancel_code(text), public.bld_admin_account(uuid,timestamptz,timestamptz,boolean,text) to authenticated;
-- القراءة متاحة دائمًا لصاحب البيانات، والكتابة تتطلب تجربة أو اشتراكًا ساريًا
alter policy bld_records_own on public.bld_records using (user_id = (select auth.uid())) with check (user_id = (select auth.uid()) and (select public.bld_active()));
