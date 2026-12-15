// Lớp dữ liệu: giữ nguyên API db.collection(name).onSnapshot / doc(id).set|get|delete
// mà app cũ dùng, nhưng chạy trên Supabase + IndexedDB (offline-first).
//
//  - Đọc: cache IndexedDB -> tải server (phân trang) -> Realtime cập nhật liên tục
//  - Ghi: cập nhật bộ nhớ ngay (optimistic) -> outbox IndexedDB -> đẩy lên server
//         chỉ gửi các CỘT thay đổi (patch) để 2 người sửa 2 ô khác nhau không ghi đè nhau
import { openDB } from 'idb';
import { sb } from './supabase.js';

const TABLES = { workers: 'workers', records: 'records' };
const PAGE = 1000;

// ---------- chuyển đổi dạng app <-> dạng DB ----------
const num = v => (typeof v === 'number' && isFinite(v) ? v : null);
const txt = v => (typeof v === 'string' && v !== '' ? v : null);
const str = v => (v == null || v === '' ? null : String(v));

function workerToRow(id, w) {
  const row = {
    id,
    unit: w.unit,
    group_name: str(w.group),
    emp_no: String(w.empNo ?? ''),
    name: w.name ?? '',
    opt: str(w.opt),
    style: str(w.style),
    scp: str(w.scp),
    sup: str(w.sup),
    trainer: str(w.trainer),
    note: str(w.note),
    moved: !!w.moved,
    moved_note: str(w.movedNote),
    moved_date: w.movedDate || null,
    sort_order: Number(w.order) || 0,
  };
  if (w.photoPath !== undefined) row.photo_path = w.photoPath || null;
  return row;
}
function rowToWorker(r, urls) {
  const w = {
    unit: r.unit, group: r.group_name || '', empNo: r.emp_no, name: r.name,
    opt: r.opt || '', style: r.style || '', scp: r.scp || '', sup: r.sup || '', trainer: r.trainer || '',
    note: r.note || '', order: Number(r.sort_order) || 0,
  };
  if (r.moved) { w.moved = true; if (r.moved_note) w.movedNote = r.moved_note; if (r.moved_date) w.movedDate = r.moved_date; }
  if (r.photo_path) { w.photoPath = r.photo_path; if (urls && urls[r.photo_path]) w.photoUrl = urls[r.photo_path]; }
  return w;
}
function recToRow(id, r, unit) {
  return {
    id, date: r.date, worker_id: r.w, unit,
    tt_num: num(r.tt), tt_text: txt(r.tt),
    tt2_num: num(r.tt2), tt2_text: txt(r.tt2),
    cl: r.cl == null || r.cl === '' || isNaN(Number(r.cl)) ? null : Number(r.cl),
    eff_num: num(r.eff), eff_text: txt(r.eff),
    kq: r.kq || null, note: str(r.note),
  };
}
function rowToRec(r) {
  const o = { date: r.date, w: r.worker_id };
  const j = (n, t) => (n != null ? Number(n) : t != null ? t : undefined);
  const tt = j(r.tt_num, r.tt_text), tt2 = j(r.tt2_num, r.tt2_text), eff = j(r.eff_num, r.eff_text);
  if (tt !== undefined) o.tt = tt;
  if (tt2 !== undefined) o.tt2 = tt2;
  if (r.cl != null) o.cl = Number(r.cl);
  if (eff !== undefined) o.eff = eff;
  if (r.kq) o.kq = r.kq;
  if (r.note) o.note = r.note;
  return o;
}
const IDENT = { workers: ['unit', 'emp_no', 'name'], records: ['date', 'worker_id', 'unit'] };
const SKIP = new Set(['id', 'updated_at', 'updated_by', 'created_at']);

function diff(table, base, row) {
  const patch = {};
  for (const k of Object.keys(row)) {
    if (SKIP.has(k)) continue;
    const a = base ? base[k] : undefined, b = row[k];
    if (!base || a === undefined ? true : String(a ?? '') !== String(b ?? '')) patch[k] = b;
  }
  for (const k of IDENT[table]) patch[k] = row[k]; // luôn gửi cột định danh (cần cho RLS/NOT NULL)
  return patch;
}

// ---------- trạng thái ----------
const mem = { workers: new Map(), records: new Map() };   // hàng DB hiện hiển thị (đã gồm thay đổi chưa đồng bộ)
const base = { workers: new Map(), records: new Map() };  // hàng DB lần cuối từ server
const pending = new Map();                                // 'table|id' -> {op, patch}
const listeners = { workers: new Set(), records: new Set() };
const statusL = new Set();
let urls = {}, idb = null, started = false, flushing = false, flushTimer = null, emitT = {};
let lastError = '';

const status = () => ({ online: navigator.onLine, pending: pending.size, error: lastError });
const notifyStatus = () => statusL.forEach(f => { try { f(status()); } catch (_) {} });
export const onStatus = f => { statusL.add(f); f(status()); return () => statusL.delete(f); };

function snapshot(table) {
  const docs = [];
  for (const [id, row] of mem[table]) {
    const data = table === 'workers' ? rowToWorker(row, urls) : rowToRec(row);
    docs.push({ id, data: () => data });
  }
  return { docs };
}
function emit(table) {
  clearTimeout(emitT[table]);
  emitT[table] = setTimeout(() => { const s = snapshot(table); listeners[table].forEach(f => { try { f(s); } catch (e) { console.error(e); } }); }, 40);
}

const isNet = e => !navigator.onLine || /fetch|network|timeout|failed to/i.test(String(e && (e.message || e))) || (e && (e.status === 0 || e.status >= 500));

// ---------- IndexedDB ----------
async function openIdb() {
  idb = await openDB('thaotac', 1, {
    upgrade(d) {
      d.createObjectStore('workers', { keyPath: 'id' });
      d.createObjectStore('records', { keyPath: 'id' });
      d.createObjectStore('outbox', { keyPath: 'k' });
      d.createObjectStore('meta');
    },
  });
}
const saveRows = async (table, rows) => {
  const tx = idb.transaction(table, 'readwrite');
  await tx.store.clear();
  for (const r of rows) tx.store.put(r);
  await tx.done;
};

function applyServer(table, row) {
  base[table].set(row.id, row);
  const p = pending.get(table + '|' + row.id);
  mem[table].set(row.id, p && p.op === 'set' ? { ...row, ...p.patch } : row);
}
function removeServer(table, id) {
  base[table].delete(id);
  if (!pending.has(table + '|' + id)) mem[table].delete(id);
}

async function signUrls() {
  const paths = [...mem.workers.values()].map(w => w.photo_path).filter(p => p && !urls[p]);
  if (!paths.length || !navigator.onLine) return;
  try {
    const { data } = await sb.storage.from('worker-photos').createSignedUrls(paths, 60 * 60 * 12);
    (data || []).forEach(d => { if (d.signedUrl) urls[d.path] = d.signedUrl; });
    emit('workers');
  } catch (_) {}
}

async function fetchAll(table) {
  const out = [];
  for (let from = 0; ; from += PAGE) {
    const { data, error } = await sb.from(TABLES[table]).select('*').order('id').range(from, from + PAGE - 1);
    if (error) throw error;
    out.push(...data);
    if (data.length < PAGE) break;
  }
  return out;
}

async function pull() {
  if (!navigator.onLine) return;
  try {
    for (const t of ['workers', 'records']) {
      const rows = await fetchAll(t);
      base[t].clear();
      const seen = new Set();
      rows.forEach(r => { applyServer(t, r); seen.add(r.id); });
      // hàng chỉ có ở máy (chưa đẩy lên) thì giữ lại, còn lại là hàng đã bị xóa trên server
      for (const id of [...mem[t].keys()]) if (!seen.has(id) && !pending.has(t + '|' + id)) mem[t].delete(id);
      await saveRows(t, rows);
      emit(t);
    }
    signUrls();
  } catch (e) { lastError = 'Không tải được dữ liệu: ' + (e.message || e); notifyStatus(); }
}

function subscribe() {
  const ch = sb.channel('app-data');
  for (const t of ['workers', 'records']) {
    ch.on('postgres_changes', { event: '*', schema: 'public', table: t }, p => {
      if (p.eventType === 'DELETE') removeServer(t, p.old.id);
      else applyServer(t, p.new);
      if (t === 'workers') signUrls();
      emit(t);
    });
  }
  ch.subscribe(st => { if (st === 'SUBSCRIBED') pull(); }); // sau khi nối lại, tải bù những gì bỏ lỡ
}

// ---------- outbox ----------
async function queue(table, id, op, patch) {
  const k = table + '|' + id, prev = pending.get(k);
  let item;
  if (op === 'del') item = { k, table, id, op: 'del', ts: Date.now() };
  else item = { k, table, id, op: 'set', patch: { ...(prev && prev.op === 'set' ? prev.patch : {}), ...patch }, ts: Date.now() };
  pending.set(k, item);
  await idb.put('outbox', item);
  notifyStatus();
  clearTimeout(flushTimer);
  flushTimer = setTimeout(flush, 400);
}

export async function flush() {
  if (flushing || !navigator.onLine || !started) return;
  flushing = true;
  try {
    const items = [...pending.values()].sort((a, b) => a.ts - b.ts);
    for (const it of items) {
      try {
        let error;
        if (it.op === 'del') ({ error } = await sb.from(it.table).delete().eq('id', it.id));
        else ({ error } = await sb.from(it.table).upsert({ id: it.id, ...it.patch }, { onConflict: 'id' }));
        if (error) throw error;
        const cur = pending.get(it.k);
        if (cur && cur.ts === it.ts) { pending.delete(it.k); await idb.delete('outbox', it.k); }
        else if (cur) continue; // có thay đổi mới hơn trong lúc gửi: vòng sau gửi tiếp
        lastError = '';
      } catch (e) {
        if (isNet(e)) break; // mất mạng: giữ nguyên hàng đợi
        // lỗi quyền/dữ liệu: bỏ thay đổi này để không kẹt hàng đợi, báo cho người dùng
        lastError = 'Không lưu được (' + (e.message || e) + ')';
        pending.delete(it.k); await idb.delete('outbox', it.k);
        const b = base[it.table].get(it.id);
        if (b) mem[it.table].set(it.id, b); else mem[it.table].delete(it.id);
        emit(it.table);
      }
    }
  } finally { flushing = false; notifyStatus(); if (pending.size && navigator.onLine) { clearTimeout(flushTimer); flushTimer = setTimeout(flush, 5000); } }
}

// ---------- ảnh công nhân ----------
async function uploadPhoto(id, dataUrl) {
  const blob = await (await fetch(dataUrl)).blob();
  const path = id.replace(/[^\w.-]/g, '_') + '_' + Date.now() + '.jpg';
  const { error } = await sb.storage.from('worker-photos').upload(path, blob, { contentType: 'image/jpeg', upsert: true });
  if (error) throw new Error('Tải ảnh lỗi: ' + error.message);
  const { data } = await sb.storage.from('worker-photos').createSignedUrl(path, 60 * 60 * 12);
  if (data) urls[path] = data.signedUrl;
  return path;
}

// ---------- API giống db cũ ----------
function collection(name) {
  const table = TABLES[name];
  if (!table) throw new Error('collection không hỗ trợ: ' + name);
  return {
    onSnapshot(cb) {
      listeners[name].add(cb);
      if (started) cb(snapshot(name));
      return () => listeners[name].delete(cb);
    },
    doc(id) {
      return {
        async get() {
          const row = mem[name].get(id);
          const data = row ? (name === 'workers' ? rowToWorker(row, urls) : rowToRec(row)) : undefined;
          return { exists: !!row, id, data: () => data };
        },
        async set(d) {
          let row;
          if (name === 'workers') {
            const w = { ...d };
            if (typeof w.photoData === 'string' && w.photoData.startsWith('data:')) w.photoPath = await uploadPhoto(id, w.photoData);
            else if (w.photoPath === undefined && mem.workers.get(id)) w.photoPath = mem.workers.get(id).photo_path;
            row = workerToRow(id, w);
          } else {
            const wk = mem.workers.get(d.w);
            if (!wk) throw new Error('Không tìm thấy công nhân ' + d.w);
            row = recToRow(id, d, wk.unit);
          }
          const prev = mem[name].get(id);
          const patch = diff(name, base[name].get(id) && !pending.has(name + '|' + id) ? base[name].get(id) : prev, row);
          mem[name].set(id, { ...(prev || {}), ...row });
          emit(name);
          await queue(name, id, 'set', patch);
        },
        async delete() {
          mem[name].delete(id); base[name].delete(id);
          if (name === 'workers') for (const [rid, r] of mem.records) if (r.worker_id === id) mem.records.delete(rid);
          emit(name); if (name === 'workers') emit('records');
          await queue(name, id, 'del');
        },
      };
    },
  };
}

export const db = { collection };

export async function start() {
  if (started) return db;
  await openIdb();
  // nạp cache + hàng đợi chưa gửi để mở app được ngay cả khi không có mạng
  for (const t of ['workers', 'records']) (await idb.getAll(t)).forEach(r => applyServerCached(t, r));
  for (const it of await idb.getAll('outbox')) {
    pending.set(it.k, it);
    if (it.op === 'set') mem[it.table].set(it.id, { ...(mem[it.table].get(it.id) || { id: it.id }), ...it.patch });
    else mem[it.table].delete(it.id);
  }
  started = true;
  emit('workers'); emit('records'); notifyStatus();
  window.addEventListener('online', () => { notifyStatus(); pull(); flush(); });
  window.addEventListener('offline', notifyStatus);
  document.addEventListener('visibilitychange', () => { if (!document.hidden) { flush(); } });
  subscribe();
  pull().then(flush);
  return db;
}
function applyServerCached(t, r) { base[t].set(r.id, r); mem[t].set(r.id, r); }

export async function stop() {
  started = false;
  await sb.removeAllChannels();
  mem.workers.clear(); mem.records.clear(); base.workers.clear(); base.records.clear(); pending.clear();
  if (idb) { for (const s of ['workers', 'records', 'outbox']) await idb.clear(s); }
}
