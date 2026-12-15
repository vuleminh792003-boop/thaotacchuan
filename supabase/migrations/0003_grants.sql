-- Cấp quyền Data API tường minh (khi tạo project KHÔNG bật "Grant API access to new tables automatically").
-- Chỉ role `authenticated` (đã đăng nhập) được truy cập; `anon` không có quyền gì trên dữ liệu.
-- Quyền thật sự vẫn do RLS ở 0001/0002 quyết định.
grant usage on schema public to anon, authenticated;

grant select, insert, update, delete on all tables in schema public to authenticated;
grant usage, select on all sequences in schema public to authenticated;
grant execute on all functions in schema public to authenticated;

-- bảng/hàm tạo sau này cũng nhận quyền tương tự
alter default privileges in schema public grant select, insert, update, delete on tables to authenticated;
alter default privileges in schema public grant usage, select on sequences to authenticated;
alter default privileges in schema public grant execute on functions to authenticated;

-- service_role (dùng trong Edge Function / script quản trị) cũng cần quyền tường minh
grant usage on schema public to service_role;
grant all on all tables in schema public to service_role;
grant all on all sequences in schema public to service_role;
grant execute on all functions in schema public to service_role;
alter default privileges in schema public grant all on tables to service_role;
alter default privileges in schema public grant all on sequences to service_role;
alter default privileges in schema public grant execute on functions to service_role;
