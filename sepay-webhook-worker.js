// ZeraSalon — Cloudflare Worker nhận Webhook từ SePay và tự động gia hạn Salon trên Supabase 24/7
// Hướng dẫn cài đặt trên Cloudflare Workers:
// 1. Tạo 1 Worker mới trên Cloudflare (ví dụ: zerasalon-sepay-webhook)
// 2. Dán toàn bộ code file này vào Worker và bấm Deploy
// 3. (Khuyến nghị) Thêm Environment Variable: SEPAY_API_KEY (trùng với API Key bạn đặt trên SePay)
// 4. Dán URL Worker (https://zerasalon-sepay-webhook.<subdomain>.workers.dev) vào SePay → Webhooks → URL

const DEFAULT_SUPABASE_URL = 'https://ufvsmunxwxawmogeajje.supabase.co';
const DEFAULT_SUPABASE_KEY = 'sb_publishable_NdXFaLYtSumrce6FVbfZwQ_8mm7busK';

function jsonRes(data, status = 200) {
  return new Response(JSON.stringify(data), {
    status,
    headers: {
      'Content-Type': 'application/json; charset=utf-8',
      'Access-Control-Allow-Origin': '*',
    },
  });
}

function addDaysFromISO(baseISO, days) {
  const now = new Date();
  const today = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
  const startStr = baseISO && baseISO > today ? baseISO : today;
  const d = new Date(startStr + 'T00:00:00Z');
  d.setUTCDate(d.getUTCDate() + Number(days || 30));
  return d.toISOString().slice(0, 10);
}

async function sbRequest(env, path, opts = {}) {
  const url = (env.SUPABASE_URL || DEFAULT_SUPABASE_URL).replace(/\/+$/, '');
  const key = env.SUPABASE_KEY || DEFAULT_SUPABASE_KEY;
  const res = await fetch(`${url}/rest/v1/${path}`, {
    ...opts,
    headers: {
      apikey: key,
      Authorization: `Bearer ${key}`,
      'Content-Type': 'application/json',
      ...(opts.headers || {}),
    },
  });
  if (!res.ok) {
    const txt = await res.text();
    throw new Error(`Supabase ${res.status}: ${txt.slice(0, 200)}`);
  }
  if (res.status === 204) return null;
  const txt = await res.text();
  return txt ? JSON.parse(txt) : null;
}

export default {
  async fetch(request, env) {
    if (request.method === 'OPTIONS') {
      return new Response(null, {
        headers: {
          'Access-Control-Allow-Origin': '*',
          'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
          'Access-Control-Allow-Headers': 'Content-Type, Authorization',
        },
      });
    }

    if (request.method === 'GET') {
      return jsonRes({ ok: true, service: 'ZeraSalon SePay Webhook', status: 'ready' });
    }

    if (request.method !== 'POST') {
      return jsonRes({ success: false, message: 'Method not allowed' }, 405);
    }

    try {
      // Kiểm tra API Key nếu đã cấu hình SEPAY_API_KEY trong Cloudflare Worker Variables
      if (env.SEPAY_API_KEY) {
        const auth = request.headers.get('Authorization') || '';
        const expected = `Apikey ${env.SEPAY_API_KEY}`;
        if (auth.trim() !== expected && auth.trim() !== `Bearer ${env.SEPAY_API_KEY}`) {
          return jsonRes({ success: false, message: 'Unauthorized Apikey' }, 401);
        }
      }

      const payload = await request.json();

      // Chỉ xử lý giao dịch tiền VÀO tài khoản
      if (payload.transferType && String(payload.transferType).toLowerCase() !== 'in') {
        return jsonRes({ success: true, ignored: 'not_incoming_transfer' });
      }

      const textToScan = `${payload.content || ''} ${payload.description || ''} ${payload.code || ''}`.toUpperCase();
      const match = textToScan.match(/ZERA\d{6}/);
      if (!match) {
        return jsonRes({ success: true, ignored: 'no_zera_order_code' });
      }

      const orderCode = match[0];
      const amount = Number(payload.transferAmount || 0);
      const txId = String(payload.id || payload.referenceCode || 'SEPAY');

      // 1. Tìm đơn hàng khớp mã trên Supabase
      const orders = await sbRequest(
        env,
        `zera_payment_orders?order_code=eq.${encodeURIComponent(orderCode)}&select=*&limit=1`
      );
      const order = orders && orders[0];
      if (!order) {
        return jsonRes({ success: true, ignored: 'order_not_found', orderCode });
      }
      if (order.status === 'paid') {
        return jsonRes({ success: true, already_paid: true, orderCode });
      }
      if (amount < Number(order.amount || 0)) {
        return jsonRes({
          success: true,
          ignored: 'insufficient_amount',
          orderCode,
          received: amount,
          required: order.amount,
        });
      }

      // 2. Đánh dấu đơn hàng đã thanh toán
      await sbRequest(env, `zera_payment_orders?id=eq.${encodeURIComponent(order.id)}`, {
        method: 'PATCH',
        headers: { Prefer: 'return=minimal' },
        body: JSON.stringify({
          status: 'paid',
          sepay_tx_id: txId,
          paid_at: new Date().toISOString(),
        }),
      });

      // 3. Tự động gia hạn thêm ngày & mở khóa cho Chủ Salon tương ứng
      const tenants = await sbRequest(
        env,
        `zera_tenants?id=eq.${encodeURIComponent(order.tenant_id)}&select=id,expires_at,plan,status&limit=1`
      );
      const tenant = tenants && tenants[0];
      let newExpiresAt = '';
      if (tenant) {
        newExpiresAt = addDaysFromISO(tenant.expires_at, order.days);
        await sbRequest(env, `zera_tenants?id=eq.${encodeURIComponent(tenant.id)}`, {
          method: 'PATCH',
          headers: { Prefer: 'return=minimal' },
          body: JSON.stringify({
            plan: order.plan_name,
            expires_at: newExpiresAt,
            status: 'active',
            updated_at: new Date().toISOString(),
          }),
        });
      }

      return jsonRes({
        success: true,
        orderCode,
        tenantId: order.tenant_id,
        newExpiresAt,
        txId,
      });
    } catch (err) {
      return jsonRes({ success: false, error: err.message }, 500);
    }
  },
};
