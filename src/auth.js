import { sb } from './supabase.js';
import { stop } from './store.js';

// Nhà máy = "reg" + chữ số đầu của mã Unit (2U01 -> reg2, 5U03 -> reg5)
export const factoryOf = unit => 'reg' + String(unit || '').trim().charAt(0);
export const UNIT_RE = /^\dU\d{2}$/;

// Người dùng hiện tại + phạm vi.
//  scopes: [{factory}] cả nhà máy · [{unit}] cả xưởng · [{unit, group}] một chuyền
//  sees(unit, group): có được thấy không (admin thấy tất cả)
//  can(unit, group):  có được ghi không (admin; hoặc editor trong phạm vi)
export const ME = {
  id: null, username: '', name: '', role: 'viewer', scopes: [],
  isAdmin() { return this.role === 'admin'; },
  isManager() { return this.role === 'admin' || this.role === 'subadmin'; }, // admin lớn hoặc admin nhỏ
  // phạm vi s có nằm trọn trong phạm vi của mình không (admin nhỏ chỉ được giao phạm vi nằm trong phạm vi của mình)
  covers(s) {
    if (this.role === 'admin') return true;
    return this.scopes.some(m => s.factory ? m.factory === s.factory
      : s.group ? (m.factory === factoryOf(s.unit) || (m.unit === s.unit && (!m.group || m.group === s.group)))
      : (m.factory === factoryOf(s.unit) || (m.unit === s.unit && !m.group)));
  },
  sees(unit, group) {
    if (this.role === 'admin') return true;
    const f = factoryOf(unit);
    return this.scopes.some(s => (s.factory && s.factory === f) || (s.unit === unit && (!s.group || s.group === (group || ''))));
  },
  can(unit, group) { return this.role === 'admin' || ((this.role === 'editor' || this.role === 'subadmin') && this.sees(unit, group)); },
  scopeText() {
    if (this.role === 'admin') return 'toàn bộ';
    if (!this.scopes.length) return 'chưa được giao';
    return this.scopes.map(s => s.factory ? s.factory : s.group ? s.unit + '/' + s.group : s.unit).join(', ');
  },
};

const CACHE = 'thaotac.profile';
export const emailOf = u => String(u).trim().toLowerCase() + '@thaotac.local';
export const cleanUser = u => String(u || '').trim().toLowerCase().replace(/[^a-z0-9._-]/g, '');

async function loadProfile(user) {
  try {
    const [{ data: p, error }, { data: sc }] = await Promise.all([
      sb.from('profiles').select('*').eq('user_id', user.id).maybeSingle(),
      sb.from('user_scopes').select('factory,unit,group_name').eq('user_id', user.id),
    ]);
    if (error) throw error;
    if (!p) return null;
    const prof = {
      id: user.id, username: p.username, name: p.display_name || p.username, role: p.role, active: p.active,
      scopes: (sc || []).map(x => ({ factory: x.factory || null, unit: x.unit || null, group: x.group_name || null })),
    };
    localStorage.setItem(CACHE, JSON.stringify(prof));
    return prof;
  } catch (e) {
    // offline: dùng hồ sơ đã lưu lần đăng nhập trước
    try { const c = JSON.parse(localStorage.getItem(CACHE) || 'null'); if (c && c.id === user.id) return c; } catch (_) {}
    throw e;
  }
}
const apply = p => Object.assign(ME, { id: p.id, username: p.username, name: p.name, role: p.role, scopes: p.scopes || [] });

function loginUI(msg) {
  return new Promise(resolve => {
    const d = document.createElement('div');
    d.id = 'login';
    d.innerHTML = `<form><h2>Theo dõi thao tác chuẩn CN</h2>
      <input id="lu" name="username" autocomplete="username" placeholder="Mã nhân viên" autocapitalize="off" required>
      <input id="lp" name="password" type="password" autocomplete="current-password" placeholder="Mật khẩu" required>
      <div class="err" id="le">${msg || ''}</div>
      <button class="pri" type="submit" style="min-height:44px">Đăng nhập</button>
      <small style="color:var(--mute)">Tài khoản do quản trị viên cấp.</small></form>`;
    document.body.appendChild(d);
    // nhớ mã nhân viên lần trước; mật khẩu do trình duyệt/điện thoại tự đề nghị lưu (không tự lưu chữ trong app)
    try { const last = localStorage.getItem('thaotac.lastUser'); if (last) { d.querySelector('#lu').value = last; d.querySelector('#lp').focus(); } } catch (_) {}
    d.querySelector('form').onsubmit = async e => {
      e.preventDefault();
      const err = d.querySelector('#le'), btn = d.querySelector('button');
      btn.disabled = true; err.textContent = '';
      const { data, error } = await sb.auth.signInWithPassword({ email: emailOf(cleanUser(d.querySelector('#lu').value)), password: d.querySelector('#lp').value });
      if (error) { err.textContent = navigator.onLine ? 'Sai tên đăng nhập hoặc mật khẩu' : 'Cần có mạng để đăng nhập lần đầu'; btn.disabled = false; return; }
      try { localStorage.setItem('thaotac.lastUser', cleanUser(d.querySelector('#lu').value)); } catch (_) {}
      d.remove(); resolve(data.session.user);
    };
  });
}

export async function ensureLogin() {
  let msg = '';
  for (;;) {
    const { data } = await sb.auth.getSession();
    const user = data.session ? data.session.user : await loginUI(msg);
    try {
      const p = await loadProfile(user);
      if (p && p.active) { apply(p); return ME; }
      msg = p ? 'Tài khoản đã bị khóa' : 'Tài khoản chưa được cấp quyền';
    } catch (e) {
      // lỗi mạng/tạm thời: KHÔNG đăng xuất, giữ phiên để lần sau vào thẳng
      await retryUI('Chưa kiểm tra được quyền (' + (e.message || e) + ')');
      continue;
    }
    await sb.auth.signOut();
  }
}

function retryUI(msg) {
  return new Promise(resolve => {
    const d = document.createElement('div');
    d.id = 'login';
    d.innerHTML = `<form><h2>Theo dõi thao tác chuẩn CN</h2><div class="err">${msg}</div>
      <button class="pri" type="button" id="rt" style="min-height:44px">Thử lại</button>
      <button type="button" id="lo" style="min-height:44px">Đăng xuất</button></form>`;
    document.body.appendChild(d);
    d.querySelector('#rt').onclick = () => { d.remove(); resolve(); };
    d.querySelector('#lo').onclick = async () => { await sb.auth.signOut(); d.remove(); resolve(); };
  });
}

export async function logout() {
  localStorage.removeItem(CACHE);
  try { await stop(); } catch (_) {}
  await sb.auth.signOut();
  location.reload();
}
