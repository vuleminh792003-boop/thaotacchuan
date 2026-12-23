-- Cho phép xóa tài khoản đã từng nhập dữ liệu: khi xóa, cột "người sửa" của các dòng đó tự về trống (dữ liệu giữ nguyên)
do $$
declare c text;
begin
  for c in select conname from pg_constraint where conrelid='public.records'::regclass and contype='f' and confrelid='auth.users'::regclass loop
    execute format('alter table public.records drop constraint %I', c);
  end loop;
  alter table public.records add constraint records_updated_by_fkey foreign key (updated_by) references auth.users(id) on delete set null;
end $$;