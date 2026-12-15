-- Phạm vi theo Nhà máy > Xưởng > Chuyền
--  * Unit không còn cố định 2U01..2U03: chấp nhận mọi mã dạng <số>U<2 số> (vd 5U03). Nhà máy = "reg" + chữ số đầu (2U01 -> reg2).
--  * user_scopes thay cho user_units. Một dòng là một phạm vi được giao:
--        chỉ factory            -> cả nhà máy
--        unit (group null)      -> cả xưởng
--        unit + group_name      -> một chuyền
--  * Quyền GHI kiểm tra ở DB theo phạm vi; quyền XEM ẩn ở giao diện (đã chốt với người dùng).

-- 1. Cho phép mã unit động
alter table public.workers      drop constraint if exists workers_unit_check;
alter table public.plan_targets drop constraint if exists plan_targets_unit_check;
alter table public.workers      add constraint workers_unit_check      check (unit ~ '^[0-9]U[0-9]{2}$');
alter table public.plan_targets add constraint plan_targets_unit_check check (unit ~ '^[0-9]U[0-9]{2}$');
alter table public.workers add column if not exists factory text generated always as ('reg' || substr(unit, 1, 1)) stored;
create index if not exists workers_factory_idx on public.workers (factory, unit, group_name);

-- 2. Bảng phạm vi
create table public.user_scopes (
  id         bigint generated always as identity primary key,
  user_id    uuid not null references public.profiles(user_id) on delete cascade,
  factory    text,
  unit       text,
  group_name text,
  check ((factory is not null) or (unit is not null)),
  check (group_name is null or unit is not null),
  check (factory is null or (unit is null and group_name is null)),
  check (unit is null or unit ~ '^[0-9]U[0-9]{2}$'),
  unique nulls not distinct (user_id, factory, unit, group_name)
);
alter table public.user_scopes enable row level security;
create policy scopes_self_read   on public.user_scopes for select using (user_id = auth.uid() or public.is_admin());
create policy scopes_admin_write on public.user_scopes for all    using (public.is_admin()) with check (public.is_admin());

-- chuyển quyền xưởng cũ sang phạm vi mới
insert into public.user_scopes (user_id, unit)
  select user_id, unit from public.user_units on conflict do nothing;

-- 3. Hàm kiểm tra phạm vi
create or replace function public.in_scope(u text, g text) returns boolean
language sql stable security definer set search_path = public as $$
  select public.is_admin() or exists (
    select 1 from user_scopes s join profiles p using (user_id)
    where s.user_id = auth.uid() and p.active and (
         (s.factory is not null and s.factory = 'reg' || substr(u, 1, 1))
      or (s.unit = u and s.group_name is null)
      or (s.unit = u and s.group_name is not distinct from g)))
$$;

create or replace function public.can_edit_scope(u text, g text) returns boolean
language sql stable security definer set search_path = public as $$
  select public.is_admin() or (
    exists (select 1 from profiles where user_id = auth.uid() and role = 'editor' and active)
    and public.in_scope(u, g))
$$;

create or replace function public.can_edit_worker(wid text) returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from workers w where w.id = wid and public.can_edit_scope(w.unit, w.group_name))
$$;

-- 4. Policy ghi theo phạm vi
drop policy if exists workers_ins on public.workers;
drop policy if exists workers_upd on public.workers;
drop policy if exists records_ins on public.records;
drop policy if exists records_upd on public.records;
create policy workers_ins on public.workers for insert with check (public.can_edit_scope(unit, group_name));
create policy workers_upd on public.workers for update using (public.can_edit_scope(unit, group_name)) with check (public.can_edit_scope(unit, group_name));
create policy records_ins on public.records for insert with check (public.can_edit_worker(worker_id));
create policy records_upd on public.records for update using (public.can_edit_worker(worker_id)) with check (public.can_edit_worker(worker_id));

-- 5. Bỏ cơ chế cũ
drop function if exists public.can_edit_unit(text);
drop table if exists public.user_units;
alter table public.records drop constraint if exists records_unit_check;
