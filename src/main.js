import './style.css';
import { registerSW } from 'virtual:pwa-register';
import { configured } from './supabase.js';
import { ensureLogin } from './auth.js';
import { start, onStatus } from './store.js';

const $ = s => document.querySelector(s);

// Cập nhật phiên bản: hỏi người dùng thay vì tự tải lại giữa lúc đang nhập liệu
const updateSW = registerSW({ onNeedRefresh() { $('#upd').style.display = 'flex'; } });
$('#updgo').onclick = () => updateSW(true);

function showSync(s) {
  const el = $('#sync');
  if (!el) return;
  if (s.error) { el.className = 'err'; el.textContent = '⚠ ' + s.error; }
  else if (!s.online) { el.className = 'off'; el.textContent = 'Offline' + (s.pending ? ' · ' + s.pending + ' chờ gửi' : ''); }
  else if (s.pending) { el.className = 'wait'; el.textContent = 'Đang gửi ' + s.pending + '…'; }
  else { el.className = ''; el.textContent = '✓ Đã đồng bộ'; }
}

(async () => {
  if (!configured) {
    document.body.innerHTML = '<div class="empty">Chưa cấu hình Supabase. Tạo file <b>.env</b> từ <b>.env.example</b> (VITE_SUPABASE_URL, VITE_SUPABASE_ANON_KEY) rồi chạy lại.</div>';
    return;
  }
  await ensureLogin();
  onStatus(showSync);
  await start();
  await import('./app.js');
})().catch(e => { document.body.innerHTML = '<div class="empty">Lỗi khởi động: ' + String(e.message || e) + '</div>'; console.error(e); });
