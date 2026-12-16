import './style.css';
import { registerSW } from 'virtual:pwa-register';
import { configured } from './supabase.js';
import { ensureLogin } from './auth.js';
import { start, onStatus } from './store.js';

const $ = s => document.querySelector(s);

// Cập nhật bắt buộc: kiểm tra bản mới khi mở app, khi quay lại app và mỗi 60 giây.
// Có bản mới thì hiện hộp thoại chặn màn hình, chỉ có một nút "Cập nhật ngay" (không đóng được).
const updateSW = registerSW({
  immediate: true,
  onNeedRefresh() { $('#upd').style.display = 'flex'; },
  onRegistered(r) {
    if (!r) return;
    const chk = () => { if (navigator.onLine) r.update().catch(() => {}); };
    setInterval(chk, 60 * 1000);
    document.addEventListener('visibilitychange', () => { if (!document.hidden) chk(); });
    window.addEventListener('online', chk);
  },
});

$('#updgo').onclick = e => { e.target.disabled = true; e.target.textContent = 'Đang cập nhật…'; setTimeout(() => updateSW(true), 600); };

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
