import { createClient } from '@supabase/supabase-js';

const url = import.meta.env.VITE_SUPABASE_URL;
const key = import.meta.env.VITE_SUPABASE_ANON_KEY;

export const configured = !!(url && key && !url.includes('YOUR-PROJECT'));

// Khi chưa cấu hình .env vẫn tạo client giả để app hiện thông báo thay vì crash.
export const sb = createClient(configured ? url : 'https://placeholder.supabase.co', configured ? key : 'placeholder', {
  auth: { persistSession: true, autoRefreshToken: true },
  realtime: { params: { eventsPerSecond: 10 } },
});
