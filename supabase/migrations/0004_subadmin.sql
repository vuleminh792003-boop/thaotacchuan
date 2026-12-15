-- Admin nhỏ (subadmin): quản lý người dùng, tải file, cập nhật CN trong PHẠM VI của chính họ.
--  * admin  : toàn quyền
--  * subadmin: chỉ thấy/quản lý editor|viewer nằm trong phạm vi của mình (hoặc do mình tạo); chỉ giao phạm vi nằm trong phạm vi của mình;
--              không tạo/sửa được admin hoặc subadmin khác
--  * editor : nhập liệu trong phạm vi

-- 1. Vai trò mới + cột người tạo
alter table public.profiles drop constraint if exists profiles_role_check;
alter table public.profiles add constraint profiles_role_check check (role in ('admin','subadmin','editor','viewer'));
alter table public.profiles add column if not exists created_by uuid references auth.users(id) on delete set null;

-- 2. Hàm kiểm tra
create or replace function public.is_subadmin() returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from profiles where user_id = auth.uid() and role = 'subadmin' and active)
$$;

-- Phạm vi (f | u | g) có nằm trọn trong phạm vi của người đang đăng nhập không
create or replace function public.scope_within_mine(f text, u text, g text) returns boolean
language sql stable security definer set search_path = public as $$
  select public.is_admin() or (public.is_subadmin() and exists (
    select 1 from user_scopes m
    where m.user_id = auth.uid() and (
      case
        when f is not null then m.factory = f
        when g is null     then (m.factory = 'reg' || substr(u, 1, 1)) or (m.unit = u and m.group_name is null)
        else                    (m.factory = 'reg' || substr(u, 1, 1)) or (m.unit = u and (m.group_name is null or m.group_name = g))
      end)))
$$;

-- Người đăng nhập có quyền quản lý tài khoản `target` không
create or replace function public.manages(target uuid) returns boolean
language sql stable security definer set search_path = public as $$
  select public.is_admin() or (
    public.is_subadmin() and exists (
      select 1 from profiles t
      where t.user_id = target and t.role in ('editor','viewer') and (
        t.created_by = auth.uid()
        or (exists (select 1 from user_scopes where user_id = target)
            and not exists (select 1 from user_scopes s where s.user_id = target
                            and not public.scope_within_mine(s.factory, s.unit, s.group_name))))))
$$;

grant execute on function public.is_subadmin() to authenticated, service_role;
grant execute on function public.scope_within_mine(text, text, text) to authenticated, service_role;
grant execute on function public.manages(uuid) to authenticated, service_role;

-- 3. Quyền ghi dữ liệu: subadmin cũng được ghi trong phạm vi
create or replace function public.can_edit_scope(u text, g text) returns boolean
language sql stable security definer set search_path = public as $$
  select public.is_admin() or (
    exists (select 1 from profiles where user_id = auth.uid() and role in ('editor','subadmin') and active)
    and public.in_scope(u, g))
$$;

-- 4. Policy profiles / user_scopes
drop policy if exists profiles_self_read   on public.profiles;
drop policy if exists profiles_read        on public.profiles;
drop policy if exists profiles_sub_update  on public.profiles;
drop policy if exists profiles_admin_write on public.profiles;
create policy profiles_read         on public.profiles for select using (user_id = auth.uid() or public.is_admin() or public.manages(user_id));
create policy profiles_admin_write  on public.profiles for all    using (public.is_admin()) with check (public.is_admin());
create policy profiles_sub_update   on public.profiles for update using (public.manages(user_id)) with check (role in ('editor','viewer'));

drop policy if exists scopes_self_read   on public.user_scopes;
drop policy if exists scopes_read        on public.user_scopes;
drop policy if exists scopes_sub_insert  on public.user_scopes;
drop policy if exists scopes_sub_delete  on public.user_scopes;
drop policy if exists scopes_admin_write on public.user_scopes;
create policy scopes_read         on public.user_scopes for select using (user_id = auth.uid() or public.is_admin() or public.manages(user_id));
create policy scopes_admin_write  on public.user_scopes for all    using (public.is_admin()) with check (public.is_admin());
create policy scopes_sub_insert   on public.user_scopes for insert with check (public.manages(user_id) and public.scope_within_mine(factory, unit, group_name));
create policy scopes_sub_delete   on public.user_scopes for delete using (public.manages(user_id));

-- 5. PLAN theo ngày: subadmin sửa trong xưởng mình quản lý toàn xưởng
drop policy if exists plan_sub_write on public.plan_targets;
create policy plan_sub_write on public.plan_targets for all
  using (public.is_subadmin() and public.scope_within_mine(null, unit, null))
  with check (public.is_subadmin() and public.scope_within_mine(null, unit, null));
