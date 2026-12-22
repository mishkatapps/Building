-- الباقات وحد المشروعات
alter table public.bld_pricing add column plans jsonb not null default '[{"k":"basic","t":"الأساسية","n":3},{"k":"plus","t":"المتقدمة","n":10,"price":null},{"k":"pro","t":"المقاولون والمكاتب","n":null,"price":null}]'::jsonb;
alter table public.bld_accounts add column plan text not null default 'basic' check (plan in ('basic','plus','pro')), add column max_projects int check (max_projects between 0 and 1000);
alter table public.bld_codes add column plan text not null default 'basic' check (plan in ('basic','plus','pro'));
create function public.bld_limit(p_user uuid) returns int language sql stable security definer set search_path = '' as $$
  select case when exists (select 1 from public.app_owners o join public.bld_accounts a on lower(a.email) = lower(o.email) where a.user_id = p_user) then null
    else coalesce((select a.max_projects from public.bld_accounts a where a.user_id = p_user),
      (select (e ->> 'n')::int from public.bld_pricing p, jsonb_array_elements(p.plans) e where p.id and e ->> 'k' = coalesce((select plan from public.bld_accounts where user_id = p_user), 'basic'))) end
$$;
revoke execute on function public.bld_limit(uuid) from public, anon, authenticated;
-- الحد يُفحص عند إضافة مشروع أو استرجاعه فقط، فلا يتأثر تعديل المشروعات الموجودة
create function public.bld_check_limit() returns trigger language plpgsql security definer set search_path = '' as $$
declare u uuid; m int;
begin
  if new.type <> 'book' or new.deleted then return null; end if;
  if tg_op = 'UPDATE' then if old.type = 'book' and not old.deleted then return null; end if; end if;
  u := new.user_id; m := public.bld_limit(u);
  if m is not null and (select count(*) from public.bld_records r where r.user_id = u and r.type = 'book' and not r.deleted) > m then raise exception 'PROJECT_LIMIT'; end if;
  return null;
end $$;
revoke execute on function public.bld_check_limit() from public, anon, authenticated;
create trigger bld_records_limit after insert or update on public.bld_records for each row execute function public.bld_check_limit();
create or replace function public.bld_status() returns jsonb language plpgsql security definer set search_path = '' as $$
declare r public.bld_accounts; d int; e text := lower(coalesce(auth.jwt() ->> 'email', ''));
begin
  if auth.uid() is null or e = '' or coalesce((auth.jwt() ->> 'is_anonymous')::boolean, false) then raise exception 'سجّل الدخول بحساب Google أولًا'; end if;
  select trial_days into d from public.bld_pricing where id;
  insert into public.bld_accounts (user_id, email, name, trial_ends_at, last_seen)
  values (auth.uid(), e, left(coalesce(auth.jwt() -> 'user_metadata' ->> 'full_name', auth.jwt() -> 'user_metadata' ->> 'name'), 120), now() + make_interval(days => coalesce(d, 30)), now())
  on conflict (user_id) do update set last_seen = now(), email = excluded.email returning * into r;
  return jsonb_build_object('email', r.email, 'now', now(), 'trial_ends_at', r.trial_ends_at, 'paid_until', r.paid_until, 'plan', r.plan, 'limit', public.bld_limit(r.user_id),
    'state', case when public.is_app_owner() then 'owner' when r.blocked then 'blocked' when r.paid_until > now() then 'paid' when r.trial_ends_at > now() then 'trial' else 'expired' end);
end $$;
create or replace function public.bld_redeem(p_code text) returns jsonb language plpgsql security definer set search_path = '' as $$
declare c public.bld_codes; a public.bld_accounts; k text[] := array['basic','plus','pro'];
begin
  perform public.bld_status();
  select * into a from public.bld_accounts where user_id = auth.uid() for update;
  if a.blocked then raise exception 'هذا الحساب موقوف. تواصل مع مشكاة.'; end if;
  update public.bld_codes set used_by = auth.uid(), used_at = now(), used_email = a.email
    where code = upper(regexp_replace(coalesce(p_code, ''), '\s', '', 'g')) and used_at is null and not cancelled returning * into c;
  if not found then raise exception 'كود التفعيل غير صحيح أو سبق استخدامه'; end if;
  if a.paid_until > now() and array_position(k, c.plan) < array_position(k, a.plan) then raise exception 'هذا الكود لباقة أقل من باقتك الحالية. استخدمه بعد انتهائها أو تواصل مع مشكاة.'; end if;
  update public.bld_accounts set plan = c.plan, paid_until = greatest(now(), trial_ends_at, coalesce(paid_until, now())) + make_interval(days => c.days) where user_id = auth.uid();
  return public.bld_status();
end $$;
create function public.bld_admin_codes(p_count int, p_note text, p_plan text) returns setof text language plpgsql security definer set search_path = '' as $$
declare c text;
begin
  if not public.is_app_owner() then raise exception 'لصاحب التطبيق فقط'; end if;
  for c in select public.bld_admin_codes(p_count, p_note) loop update public.bld_codes set plan = p_plan where code = c; return next c; end loop;
end $$;
create function public.bld_admin_plan(p_user uuid, p_plan text, p_max int) returns void language plpgsql security definer set search_path = '' as $$
begin
  if not public.is_app_owner() then raise exception 'لصاحب التطبيق فقط'; end if;
  update public.bld_accounts set plan = p_plan, max_projects = p_max where user_id = p_user; if not found then raise exception 'الحساب غير موجود'; end if;
end $$;
create function public.bld_admin_plans(p_basic int, p_plus int, p_pro int, p_plus_price numeric, p_pro_price numeric) returns void language plpgsql security definer set search_path = '' as $$
begin
  if not public.is_app_owner() then raise exception 'لصاحب التطبيق فقط'; end if;
  if least(p_basic, p_plus, p_pro) < 1 or least(p_plus_price, p_pro_price) < 0 then raise exception 'راجع الأعداد والأسعار'; end if;
  update public.bld_pricing set updated_at = now(), plans = jsonb_build_array(jsonb_build_object('k','basic','t','الأساسية','n',p_basic), jsonb_build_object('k','plus','t','المتقدمة','n',p_plus,'price',p_plus_price), jsonb_build_object('k','pro','t','المقاولون والمكاتب','n',p_pro,'price',p_pro_price)) where id;
end $$;
revoke execute on function public.bld_admin_codes(int,text,text), public.bld_admin_plan(uuid,text,int), public.bld_admin_plans(int,int,int,numeric,numeric) from public, anon;
grant execute on function public.bld_admin_codes(int,text,text), public.bld_admin_plan(uuid,text,int), public.bld_admin_plans(int,int,int,numeric,numeric) to authenticated;
