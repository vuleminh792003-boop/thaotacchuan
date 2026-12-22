// Edge Function: admin tạo tài khoản / đặt lại mật khẩu. Chỉ gọi được bởi user có role = admin.
// Deploy: supabase functions deploy admin-users
import { createClient } from 'npm:@supabase/supabase-js@2';

const cors = {
  'Access-Control-Allow-Origin': '*',
  'Access-Control-Allow-Headers': 'authorization, x-client-info, apikey, content-type',
};
const json = (b: unknown, status = 200) =>
  new Response(JSON.stringify(b), { status, headers: { ...cors, 'Content-Type': 'application/json' } });

const UNIT_RE = /^[0-9]U[0-9]{2}$/;
const ROLES = ['admin', 'subadmin', 'editor', 'viewer'];
type Sc = { factory?: string | null; unit?: string | null; group_name?: string | null };
const fOf = (u: string) => 'reg' + String(u).charAt(0);
// phạm vi s có nằm trọn trong phạm vi mine không
const within = (s: Sc, mine: Sc[]) => mine.some((m) =>
  s.factory ? m.factory === s.factory
  : s.group_name ? (m.factory === fOf(s.unit!) || (m.unit === s.unit && (!m.group_name || m.group_name === s.group_name)))
  : (m.factory === fOf(s.unit!) || (m.unit === s.unit && !m.group_name)));

Deno.serve(async (req) => {
  if (req.method === 'OPTIONS') return new Response('ok', { headers: cors });
  try {
    const url = Deno.env.get('SUPABASE_URL')!;
    const anon = Deno.env.get('SUPABASE_ANON_KEY')!;
    const svc = Deno.env.get('SUPABASE_SERVICE_ROLE_KEY')!;

    const caller = createClient(url, anon, { global: { headers: { Authorization: req.headers.get('Authorization') ?? '' } } });
    const { data: { user } } = await caller.auth.getUser();
    if (!user) return json({ error: 'Chưa đăng nhập' }, 401);

    const admin = createClient(url, svc);
    const { data: me } = await admin.from('profiles').select('role,active').eq('user_id', user.id).maybeSingle();
    if (!me || !me.active || !['admin', 'subadmin'].includes(me.role)) return json({ error: 'Chỉ quản trị viên được thực hiện' }, 403);
    const isSuper = me.role === 'admin';
    let mine: Sc[] = [];
    if (!isSuper) mine = (await admin.from('user_scopes').select('factory,unit,group_name').eq('user_id', user.id)).data ?? [];
    // admin nhỏ chỉ được thao tác trên tài khoản editor/viewer do mình tạo hoặc nằm trọn trong phạm vi của mình
    const canManage = async (uid: string) => {
      if (isSuper) return true;
      if (uid === user.id) return false;
      const { data: t } = await admin.from('profiles').select('role,created_by').eq('user_id', uid).maybeSingle();
      if (!t || !['editor', 'viewer'].includes(t.role)) return false;
      if (t.created_by === user.id) return true;
      const { data: ts } = await admin.from('user_scopes').select('factory,unit,group_name').eq('user_id', uid);
      return !!ts && ts.length > 0 && ts.every((s) => within(s, mine));
    };

    const b = await req.json();

    if (b.action === 'create') {
      const username = String(b.username || '').trim().toLowerCase();
      if (!/^[a-z0-9._-]{2,40}$/.test(username)) return json({ error: 'Tên đăng nhập chỉ gồm a-z, 0-9, . _ -' }, 400);
      if (String(b.password || '').length < 6) return json({ error: 'Mật khẩu tối thiểu 6 ký tự' }, 400);
      if (!ROLES.includes(b.role)) return json({ error: 'Vai trò không hợp lệ' }, 400);
      if (!isSuper && !['editor', 'viewer'].includes(b.role)) return json({ error: 'Bạn chỉ được tạo tài khoản nhập liệu hoặc chỉ xem' }, 403);
      // phạm vi: {factory:'reg2'} cả nhà máy | {unit:'2U01'} cả xưởng | {unit:'2U01', group_name:'201S17'} một chuyền
      const scopes = (Array.isArray(b.scopes) ? b.scopes : []).map((s: Record<string, string>) => {
        if (s.unit) {
          if (!UNIT_RE.test(s.unit)) return null;
          return { unit: s.unit, group_name: s.group_name || null, factory: null };
        }
        if (s.factory && /^reg\d$/.test(s.factory)) return { factory: s.factory, unit: null, group_name: null };
        return null;
      }).filter(Boolean) as Record<string, string | null>[];

      if (!isSuper && scopes.some((s) => !within(s, mine))) return json({ error: 'Có phạm vi nằm ngoài phạm vi của bạn' }, 403);
      const { data: created, error: e1 } = await admin.auth.admin.createUser({
        email: `${username}@thaotac.local`, password: b.password, email_confirm: true,
      });
      if (e1) return json({ error: /already/i.test(e1.message) ? 'Tên đăng nhập đã tồn tại' : e1.message }, 400);
      const uid = created.user.id;

      const { error: e2 } = await admin.from('profiles').insert({
        user_id: uid, username, display_name: b.display_name || username, role: b.role, active: true, created_by: user.id,
      });
      if (!e2 && scopes.length) {
        const { error: e3 } = await admin.from('user_scopes').insert(scopes.map((s) => ({ user_id: uid, ...s })));
        if (e3) { await admin.auth.admin.deleteUser(uid); return json({ error: e3.message }, 400); }
      }
      if (e2) { await admin.auth.admin.deleteUser(uid); return json({ error: e2.message }, 400); }
      return json({ ok: true, user_id: uid });
    }

    if (b.action === 'reset_password') {
      if (String(b.password || '').length < 6) return json({ error: 'Mật khẩu tối thiểu 6 ký tự' }, 400);
      if (!(await canManage(b.user_id))) return json({ error: 'Không có quyền với tài khoản này' }, 403);
      const { error } = await admin.auth.admin.updateUserById(b.user_id, { password: b.password, user_metadata: { pw_changed: b.password !== '123456' } });
      if (error) return json({ error: error.message }, 400);
      return json({ ok: true });
    }

    // sửa tên hiển thị và/hoặc mã nhân viên (tên đăng nhập)
    if (b.action === 'update') {
      if (!(await canManage(b.user_id))) return json({ error: 'Không có quyền với tài khoản này' }, 403);
      const { data: cur } = await admin.from('profiles').select('username').eq('user_id', b.user_id).maybeSingle();
      if (!cur) return json({ error: 'Không tìm thấy tài khoản' }, 404);
      const patch: Record<string, string> = {};
      if (typeof b.display_name === 'string') patch.display_name = b.display_name.trim().slice(0, 100) || cur.username;
      let oldEmail: string | null = null;
      if (typeof b.username === 'string' && b.username.trim().toLowerCase() !== cur.username) {
        const username = b.username.trim().toLowerCase();
        if (!/^[a-z0-9._-]{2,40}$/.test(username)) return json({ error: 'Mã nhân viên chỉ gồm a-z, 0-9, . _ -' }, 400);
        const { data: dup } = await admin.from('profiles').select('user_id').eq('username', username).maybeSingle();
        if (dup) return json({ error: 'Mã nhân viên đã tồn tại' }, 400);
        oldEmail = `${cur.username}@thaotac.local`;
        const { error: e1 } = await admin.auth.admin.updateUserById(b.user_id, { email: `${username}@thaotac.local`, email_confirm: true });
        if (e1) return json({ error: /already|registered/i.test(e1.message) ? 'Mã nhân viên đã tồn tại' : e1.message }, 400);
        patch.username = username;
      }
      if (Object.keys(patch).length) {
        const { error: e2 } = await admin.from('profiles').update(patch).eq('user_id', b.user_id);
        if (e2) {
          if (oldEmail) await admin.auth.admin.updateUserById(b.user_id, { email: oldEmail, email_confirm: true });
          return json({ error: e2.message }, 400);
        }
      }
      return json({ ok: true });
    }

    // danh sách tài khoản đã đổi mật khẩu khỏi mặc định (chỉ trả về id, không trả mật khẩu)
    if (b.action === 'pw_status') {
      const changed: string[] = [];
      for (let page = 1; page <= 20; page++) {
        const { data, error } = await admin.auth.admin.listUsers({ page, perPage: 1000 });
        if (error) return json({ error: error.message }, 400);
        for (const u of data.users) if ((u.user_metadata as Record<string, unknown>)?.pw_changed) changed.push(u.id);
        if (data.users.length < 1000) break;
      }
      return json({ ok: true, changed });
    }
    if (b.action === 'delete') {
      if (b.user_id === user.id) return json({ error: 'Không thể tự xóa chính mình' }, 400);
      if (!(await canManage(b.user_id))) return json({ error: 'Không có quyền với tài khoản này' }, 403);
      const { error } = await admin.auth.admin.deleteUser(b.user_id);
      if (error) return json({ error: error.message }, 400);
      await admin.from('profiles').delete().eq('user_id', b.user_id);
      return json({ ok: true });
    }

    return json({ error: 'Hành động không hợp lệ' }, 400);
  } catch (e) {
    return json({ error: String((e as Error).message || e) }, 500);
  }
});
