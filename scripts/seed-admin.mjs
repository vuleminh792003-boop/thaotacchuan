// Tạo tài khoản admin đầu tiên.
//   $env:SUPABASE_URL="https://xxxx.supabase.co"; $env:SUPABASE_SERVICE_ROLE_KEY="..."
//   node scripts/seed-admin.mjs <username> <password> ["Họ tên"]
// service_role key chỉ dùng trên máy bạn, KHÔNG đưa vào .env của frontend.
import { createClient } from '@supabase/supabase-js';

const [username, password, display] = process.argv.slice(2);
const url = process.env.SUPABASE_URL, key = process.env.SUPABASE_SERVICE_ROLE_KEY;
if (!url || !key || !username || !password) {
  console.error('Thiếu tham số. Cần SUPABASE_URL, SUPABASE_SERVICE_ROLE_KEY và: node scripts/seed-admin.mjs <username> <password> ["Họ tên"]');
  process.exit(1);
}
if (password.length < 6) { console.error('Mật khẩu tối thiểu 6 ký tự'); process.exit(1); }

const sb = createClient(url, key, { auth: { persistSession: false } });
const u = username.trim().toLowerCase();

const { data, error } = await sb.auth.admin.createUser({ email: `${u}@thaotac.local`, password, email_confirm: true });
if (error) { console.error('Lỗi tạo user:', error.message); process.exit(1); }

const { error: e2 } = await sb.from('profiles').insert({ user_id: data.user.id, username: u, display_name: display || u, role: 'admin', active: true });
if (e2) { await sb.auth.admin.deleteUser(data.user.id); console.error('Lỗi tạo profile:', e2.message); process.exit(1); }
console.log(`Đã tạo admin "${u}". Đăng nhập bằng tên đăng nhập này trên app.`);
