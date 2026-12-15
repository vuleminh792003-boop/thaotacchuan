-- Theo dõi thao tác chuẩn CN — schema ban đầu (Supabase / Postgres)
-- Chạy trong Supabase SQL Editor hoặc `supabase db push`.

create table public.profiles (
  user_id      uuid primary key references auth.users(id) on delete cascade,
  username     text not null unique,
  display_name text,
  role         text not null default 'viewer' check (role in ('admin','editor','viewer')),
  active       boolean not null default true,
  created_at   timestamptz not null default now()
);

create table public.user_units (
  user_id uuid not null references public.profiles(user_id) on delete cascade,
  unit    text not null check (unit in ('2U01','2U02','2U03')),
  primary key (user_id, unit)
);

create table public.workers (
  id          text primary key,              -- unit_empNo (giữ id cũ khi import)
  unit        text not null check (unit in ('2U01','2U02','2U03')),
  group_name  text,
  emp_no      text not null,
  name        text not null,
  opt         text,
  style       text,
  scp         text,
  sup         text,
  trainer     text,
  note        text,
  moved       boolean not null default false,
  moved_note  text,
  moved_date  date,
  photo_path  text,                          -- Storage: worker-photos/<id>.jpg
  sort_order  bigint not null default 0,
  updated_at  timestamptz not null default now()
);
create index on public.workers (unit, group_name);
create index on public.workers (emp_no);

create table public.records (
  id         text primary key,               -- date_workerId
  date       date not null,
  worker_id  text not null references public.workers(id) on delete cascade,
  unit       text not null,                  -- denormalized, phục vụ RLS
  tt_num     numeric, tt_text   text,
  tt2_num    numeric, tt2_text  text,
  cl         smallint check (cl between 0 and 5),
  eff_num    numeric, eff_text  text,        -- eff_num là tỉ lệ (0.55), eff_text là "Vắng"...
  kq         text check (kq in ('V','X')),
  note       text,
  updated_by uuid references auth.users(id),
  updated_at timestamptz not null default now()
);
create index on public.records (date);
create index on public.records (worker_id, date);

-- PLAN theo ngày/xưởng cho sheet SUM (trước đây hard-code trong code)
create table public.plan_targets (
  date date not null,
  unit text not null check (unit in ('2U01','2U02','2U03')),
  plan integer not null default 0,
  primary key (date, unit)
);

-- ---------- helper cho RLS ----------
create or replace function public.is_admin() returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from profiles where user_id = auth.uid() and role = 'admin' and active)
$$;

create or replace function public.can_edit_unit(u text) returns boolean
language sql stable security definer set search_path = public as $$
  select public.is_admin() or exists (
    select 1 from profiles p join user_units uu using (user_id)
    where p.user_id = auth.uid() and p.active and p.role = 'editor' and uu.unit = u)
$$;

create or replace function public.is_active_user() returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from profiles where user_id = auth.uid() and active)
$$;

-- tự điền updated_at / updated_by
create or replace function public.touch_row() returns trigger language plpgsql as $$
begin
  new.updated_at := now();
  if tg_table_name = 'records' then new.updated_by := auth.uid(); end if;
  return new;
end $$;
create trigger t_workers_touch before insert or update on public.workers for each row execute function public.touch_row();
create trigger t_records_touch before insert or update on public.records for each row execute function public.touch_row();

-- ---------- RLS ----------
alter table public.profiles     enable row level security;
alter table public.user_units   enable row level security;
alter table public.workers      enable row level security;
alter table public.records      enable row level security;
alter table public.plan_targets enable row level security;

-- profiles / user_units: mỗi người đọc của mình, admin đọc/ghi tất cả
create policy profiles_self_read on public.profiles for select using (user_id = auth.uid() or public.is_admin());
create policy profiles_admin_write on public.profiles for all using (public.is_admin()) with check (public.is_admin());
create policy uu_self_read on public.user_units for select using (user_id = auth.uid() or public.is_admin());
create policy uu_admin_write on public.user_units for all using (public.is_admin()) with check (public.is_admin());

-- workers: mọi user hoạt động được xem; editor sửa trong xưởng được giao; admin xóa
create policy workers_read on public.workers for select using (public.is_active_user());
create policy workers_ins on public.workers for insert with check (public.can_edit_unit(unit));
create policy workers_upd on public.workers for update using (public.can_edit_unit(unit)) with check (public.can_edit_unit(unit));
create policy workers_del on public.workers for delete using (public.is_admin());

-- records: xem tất cả, ghi theo xưởng
create policy records_read on public.records for select using (public.is_active_user());
create policy records_ins on public.records for insert with check (public.can_edit_unit(unit));
create policy records_upd on public.records for update using (public.can_edit_unit(unit)) with check (public.can_edit_unit(unit));
create policy records_del on public.records for delete using (public.is_admin());

create policy plan_read on public.plan_targets for select using (public.is_active_user());
create policy plan_write on public.plan_targets for all using (public.is_admin()) with check (public.is_admin());

-- ---------- Realtime ----------
alter publication supabase_realtime add table public.workers, public.records;

-- ---------- Storage: ảnh công nhân ----------
insert into storage.buckets (id, name, public) values ('worker-photos', 'worker-photos', false)
on conflict (id) do nothing;
create policy photos_read on storage.objects for select using (bucket_id = 'worker-photos' and public.is_active_user());
create policy photos_write on storage.objects for insert with check (bucket_id = 'worker-photos' and public.is_active_user());
create policy photos_update on storage.objects for update using (bucket_id = 'worker-photos' and public.is_active_user());
